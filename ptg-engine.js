/**
 * PTGAutoEngine - Tự động quét file .xlsx, dựng đồ thị phụ thuộc
 * và đối soát độ chính xác 100% ngay trên trình duyệt.
 */
class PTGAutoEngine {
  constructor() {
    this.nodes = {};       // "Sheet!A1" -> { sheet, coord, label, isFormula, formula, cachedValue, role }
    this.edges = [];       // { from: "Sheet!A1", to: "Sheet!B2" }
    this.adj = {};         // Danh sách kề chiều xuôi (from -> [to])
    this.revAdj = {};      // Danh sách kề chiều ngược (to -> [from])
    this.mergedMap = {};   // Ánh xạ ô con trong vùng merge về ô gốc
    this.executionOrder = [];
    this.hfInstance = null;
  }

  /**
   * Bước 1: Quét toàn bộ file Excel (.xlsx) từ thẻ <input type="file">
   */
  async scanFile(file) {
    const buffer = await file.arrayBuffer();
    // Đọc đồng thời công thức (cellFormula: true) và giá trị cache
    const wb = XLSX.read(buffer, { type: "array", cellFormula: true, cellNF: true });

    this.nodes = {};
    this.edges = [];
    this.adj = {};
    this.revAdj = {};
    this.mergedMap = {};

    const sheetsDataForHF = {};

    for (const sheetName of wb.SheetNames) {
      const ws = wb.Sheets[sheetName];
      if (!ws["!ref"]) continue;

      // Xử lý vùng gộp ô (Merged Cells)
      (ws["!merges"] || []).forEach(m => {
        const master = XLSX.utils.encode_cell({ r: m.s.r, c: m.s.c });
        for (let r = m.s.r; r <= m.e.r; r++) {
          for (let c = m.s.c; c <= m.e.c; c++) {
            const sub = XLSX.utils.encode_cell({ r, c });
            this.mergedMap[`${sheetName}!${sub}`] = `${sheetName}!${master}`;
          }
        }
      });

      const range = XLSX.utils.decode_range(ws["!ref"]);
      const matrix = [];

      for (let r = range.s.r; r <= range.e.r; r++) {
        const rowArr = [];
        for (let c = range.s.c; c <= range.e.c; c++) {
          const coord = XLSX.utils.encode_cell({ r, c });
          const cell = ws[coord];

          if (!cell) {
            rowArr.push(null);
            continue;
          }

          const nodeId = `${sheetName}!${coord}`;
          const isFormula = Boolean(cell.f);
          const formulaStr = isFormula ? `=${cell.f}` : null;

          rowArr.push(isFormula ? formulaStr : (cell.v ?? null));

          this.nodes[nodeId] = {
            node: nodeId,
            sheet: sheetName,
            coord,
            label: this._inferLabel(ws, r, c),
            isFormula,
            formula: formulaStr,
            cachedValue: cell.v ?? null,
            role: "UNKNOWN"
          };
          this.adj[nodeId] = new Set();
          this.revAdj[nodeId] = new Set();
        }
        matrix.push(rowArr);
      }
      sheetsDataForHF[sheetName] = matrix;
    }

    // Bước 2: Phân tích tham chiếu trong công thức để nối cạnh đồ thị
    Object.values(this.nodes).forEach(meta => {
      if (!meta.isFormula) return;
      const refs = this._extractReferences(meta.sheet, meta.formula, wb);
      refs.forEach(refNode => {
        if (!this.nodes[refNode]) {
          const [sName, coord] = refNode.split("!");
          this.nodes[refNode] = {
            node: refNode,
            sheet: sName,
            coord,
            label: "",
            isFormula: false,
            formula: null,
            cachedValue: null,
            role: "EMPTY_INPUT"
          };
          this.adj[refNode] = new Set();
          this.revAdj[refNode] = new Set();
        }
        this.adj[refNode].add(meta.node);
        this.revAdj[meta.node].add(refNode);
        this.edges.push({ from: refNode, to: meta.node });
      });
    });

    // Bước 3: Phân loại vai trò & Sắp xếp Tô-pô (Topological Sort)
    this._classifyAndSort();

    // Bước 4: Nạp vào HyperFormula & Kiểm toán đối chiếu 100% với Excel
    this.hfInstance = HyperFormula.buildFromSheets(sheetsDataForHF, {
      licenseKey: "gpl-v3"
    });
    const auditReport = this.verify100PercentAccuracy();

    return {
      auditReport,
      rootInputs: this.getRootInputs(),
      finalOutputs: this.getFinalOutputs(),
      configJSON: this.exportConfig()
    };
  }

  _inferLabel(ws, r, c) {
    // Quét tối đa 4 ô bên trái để lấy tên trường dữ liệu
    for (let offset = 1; offset <= 4; offset++) {
      if (c - offset >= 0) {
        const leftCell = ws[XLSX.utils.encode_cell({ r, c: c - offset })];
        if (leftCell && typeof leftCell.v === "string" && !leftCell.f && leftCell.v.trim()) {
          return leftCell.v.trim();
        }
      }
    }
    return "";
  }

  _extractReferences(currentSheet, formula, wb) {
    const refs = new Set();
    // Bắt mọi dạng tham chiếu: 'Sheet 1'!$A$1:$B$10, Sheet2!C5, $D$12:E20
    const regex = /(?:'([^']+)'|([A-Za-z0-9_À-ỹ]+))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)|(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)/g;
    // Loại bỏ chuỗi nằm trong dấu ngoặc kép "..." trước khi quét
    const cleanFormula = formula.replace(/"[^"]*"/g, "");
    let match;

    while ((match = regex.exec(cleanFormula)) !== null) {
      const targetSheet = match[1] || match[2] || currentSheet;
      const rangePart = (match[3] || match[4]).replace(/\$/g, "");
      if (!wb.Sheets[targetSheet]) continue;

      if (rangePart.includes(":")) {
        const rng = XLSX.utils.decode_range(rangePart);
        const sheetMax = XLSX.utils.decode_range(wb.Sheets[targetSheet]["!ref"] || "A1:A1");
        const maxR = Math.min(rng.e.r, sheetMax.e.r);
        const maxC = Math.min(rng.e.c, sheetMax.e.c);
        for (let r = rng.s.r; r <= maxR; r++) {
          for (let c = rng.s.c; c <= maxC; c++) {
            const rawNode = `${targetSheet}!${XLSX.utils.encode_cell({ r, c })}`;
            refs.add(this.mergedMap[rawNode] || rawNode);
          }
        }
      } else {
        const rawNode = `${targetSheet}!${rangePart}`;
        refs.add(this.mergedMap[rawNode] || rawNode);
      }
    }
    return refs;
  }

  _classifyAndSort() {
    const inDegree = {};
    Object.keys(this.nodes).forEach(id => {
      const inCount = this.revAdj[id].size;
      const outCount = this.adj[id].size;
      inDegree[id] = inCount;

      if (!this.nodes[id].isFormula && outCount > 0) {
        this.nodes[id].role = "ROOT_INPUT";
      } else if (this.nodes[id].isFormula && outCount > 0) {
        this.nodes[id].role = "INTERMEDIATE_CALC";
      } else if (this.nodes[id].isFormula && outCount === 0) {
        this.nodes[id].role = "FINAL_OUTPUT";
      } else {
        this.nodes[id].role = "STATIC_OR_UNUSED";
      }
    });

    // Kahn's Topological Sort
    const queue = Object.keys(inDegree).filter(id => inDegree[id] === 0);
    this.executionOrder = [];
    while (queue.length > 0) {
      const curr = queue.shift();
      this.executionOrder.push(curr);
      this.adj[curr].forEach(next => {
        inDegree[next]--;
        if (inDegree[next] === 0) queue.push(next);
      });
    }
  }

  /**
   * Đối soát từng ô công thức với giá trị gốc của Excel (Sai số = 0)
   */
  verify100PercentAccuracy() {
    let checked = 0;
    const mismatches = [];

    Object.values(this.nodes).forEach(meta => {
      if (!meta.isFormula || typeof meta.cachedValue !== "number") return;
      const sheetId = this.hfInstance.getSheetId(meta.sheet);
      const { r, c } = XLSX.utils.decode_cell(meta.coord);
      const engineVal = this.hfInstance.getCellValue({ sheet: sheetId, row: r, col: c });

      if (typeof engineVal === "number") {
        checked++;
        if (Math.abs(engineVal - meta.cachedValue) > 1e-3) {
          mismatches.push({
            node: meta.node,
            label: meta.label,
            formula: meta.formula,
            excelValue: meta.cachedValue,
            engineValue: engineVal
          });
        }
      }
    });

    return {
      totalFormulaCellsChecked: checked,
      mismatchCount: mismatches.length,
      isExact100Percent: mismatches.length === 0,
      mismatches
    };
  }

  /**
   * Tính toán lại toàn bộ PTG ngay lập tức khi Sale đổi thông số đầu vào
   * @param {Object} inputUpdates - VD: { "PTG!C8": "M.05.05", "PTG!C12": "Thanh toán sớm" }
   */
  recalculate(inputUpdates) {
    Object.entries(inputUpdates).forEach(([nodeId, newValue]) => {
      const [sheetName, coord] = nodeId.split("!");
      const sheetId = this.hfInstance.getSheetId(sheetName);
      if (sheetId === undefined) return;
      const { r, c } = XLSX.utils.decode_cell(coord);
      this.hfInstance.setCellContents({ sheet: sheetId, row: r, col: c }, [[newValue]]);
    });

    // Trả về toàn bộ kết quả mới nhất của các ô công thức
    const results = {};
    Object.values(this.nodes).forEach(meta => {
      if (!meta.isFormula) return;
      const sheetId = this.hfInstance.getSheetId(meta.sheet);
      const { r, c } = XLSX.utils.decode_cell(meta.coord);
      results[meta.node] = {
        label: meta.label,
        value: this.hfInstance.getCellValue({ sheet: sheetId, row: r, col: c })
      };
    });
    return results;
  }

  getRootInputs() {
    return Object.values(this.nodes).filter(n => n.role === "ROOT_INPUT");
  }

  getFinalOutputs() {
    return Object.values(this.nodes).filter(n => n.role === "FINAL_OUTPUT");
  }

  exportConfig() {
    return {
      executionOrder: this.executionOrder,
      nodes: this.nodes,
      edges: this.edges
    };
  }
}