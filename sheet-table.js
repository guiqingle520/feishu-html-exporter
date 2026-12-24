(() => {
  if (globalThis.feishuSheetTable) return;

  const maxCells = 60000;

  function checkSize(rows, columns) {
    if (!Number.isSafeInteger(rows) || !Number.isSafeInteger(columns) ||
        rows < 1 || columns < 1 || rows * columns > maxCells) {
      throw new Error("工作表为空，或范围超过 60,000 个单元格，请先缩小导出范围");
    }
  }

  function rectangle(rows, columns, merges) {
    checkSize(rows, columns);
    const covered = new Uint8Array(rows * columns);
    const starts = new Map();
    for (const merge of merges) {
      const { row, column, rowSpan, colSpan } = merge;
      if (![row, column, rowSpan, colSpan].every(Number.isSafeInteger) ||
          row < 0 || column < 0 || rowSpan < 1 || colSpan < 1 ||
          row + rowSpan > rows || column + colSpan > columns) {
        throw new Error("无法确认合并单元格的范围");
      }
      for (let y = row; y < row + rowSpan; y++) {
        for (let x = column; x < column + colSpan; x++) {
          const key = y * columns + x;
          if (covered[key]) throw new Error("工作表包含重叠的合并范围");
          covered[key] = 1;
        }
      }
      starts.set(row * columns + column, merge);
    }
    return { covered, starts };
  }

  function fromWorksheet(worksheet, utils, firstRowHeader) {
    if (!worksheet?.["!ref"]) throw new Error("所选工作表没有可导出的单元格");
    const range = utils.decode_range(worksheet["!ref"]);
    const ranges = worksheet["!merges"] || [];
    for (const merge of ranges) {
      range.s.r = Math.min(range.s.r, merge.s.r);
      range.s.c = Math.min(range.s.c, merge.s.c);
      range.e.r = Math.max(range.e.r, merge.e.r);
      range.e.c = Math.max(range.e.c, merge.e.c);
    }
    const rows = range.e.r - range.s.r + 1;
    const columns = range.e.c - range.s.c + 1;
    const merges = ranges.map(({ s, e }) => ({
      row: s.r - range.s.r, column: s.c - range.s.c, rowSpan: e.r - s.r + 1, colSpan: e.c - s.c + 1
    }));
    const { covered, starts } = rectangle(rows, columns, merges);
    const values = [];
    let noCachedFormulas = 0;
    let textSize = 0;
    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < columns; c++) {
        const key = r * columns + c;
        if (covered[key] && !starts.has(key)) continue;
        const cell = worksheet[utils.encode_cell({ r: r + range.s.r, c: c + range.s.c })];
        if (!cell) continue;
        if (cell.f && cell.v == null) noCachedFormulas++;
        const text = cell.v == null ? "" : String(cell.w ?? cell.v);
        textSize += text.length;
        if (textSize > 1500000) throw new Error("工作表文字过多，请先缩小导出范围");
        if (text) values.push([key, text]);
      }
    }
    if (!values.length) throw new Error("所选工作表没有可导出的内容");
    const widths = Array.from({ length: columns }, (_, i) => {
      const width = worksheet["!cols"]?.[i + range.s.c];
      return Number(width?.wpx || width?.wch * 8) || 80;
    });
    return { rows, columns, merges, values, widths, firstRowHeader, noCachedFormulas };
  }

  function fromAccessibleGrid(grid) {
    const rows = Number(grid.getAttribute("aria-rowcount"));
    const columns = Number(grid.getAttribute("aria-colcount"));
    try { checkSize(rows, columns); } catch { return null; }
    const renderedRows = [...grid.querySelectorAll('[role="row"]')]
      .filter(row => row.closest('[role="grid"], [role="table"], [role="treegrid"]') === grid);
    const cells = [];
    const values = [];
    let header = false;
    for (const [index, row] of renderedRows.entries()) {
      const rowIndex = Number(row.getAttribute("aria-rowindex") || index + 1) - 1;
      let columnIndex = 1;
      for (const cell of row.querySelectorAll('[role="gridcell"], [role="cell"], [role="columnheader"], [role="rowheader"]')) {
        if (cell.closest('[role="row"]') !== row) continue;
        const column = Number(cell.getAttribute("aria-colindex") || columnIndex) - 1;
        const rowSpan = Number(cell.getAttribute("aria-rowspan") || 1);
        const colSpan = Number(cell.getAttribute("aria-colspan") || 1);
        const text = cell.getAttribute("aria-label") || cell.innerText;
        cells.push({ row: rowIndex, column, rowSpan, colSpan });
        if (text) values.push([rowIndex * columns + column, text]);
        if (rowIndex === 0 && cell.getAttribute("role") === "columnheader") header = true;
        columnIndex = column + colSpan + 1;
      }
    }
    try {
      if (!values.length || !rectangle(rows, columns, cells).covered.every(Boolean)) return null;
    } catch {
      return null;
    }
    return {
      rows, columns, values, firstRowHeader: header,
      merges: cells.filter(cell => cell.rowSpan > 1 || cell.colSpan > 1)
    };
  }

  function toTable(model) {
    const { rows, columns, merges, values, widths, firstRowHeader } = model;
    const { covered, starts } = rectangle(rows, columns, merges);
    const text = new Map(values);
    const table = document.createElement("table");
    table.setAttribute("data-export-sheet-table", "");
    if (widths) {
      const group = document.createElement("colgroup");
      const validWidths = widths.map(width => Math.max(32, Math.min(360, width)));
      const total = validWidths.reduce((sum, width) => sum + width, 0);
      for (const width of validWidths) {
        const column = document.createElement("col");
        column.style.width = 100 * width / total + "%";
        group.append(column);
      }
      table.append(group);
      table.style.width = "min(100%, " + total + "px)";
    }
    // A cell merged across the first two rows must stay in one row group.
    const separateHeader = firstRowHeader && !merges.some(merge => merge.row === 0 && merge.rowSpan > 1);
    const header = separateHeader ? table.createTHead() : null;
    const body = table.createTBody();
    for (let r = 0; r < rows; r++) {
      const row = (r === 0 && header ? header : body).insertRow();
      for (let c = 0; c < columns; c++) {
        const key = r * columns + c;
        const merge = starts.get(key);
        if (covered[key] && !merge) continue;
        const cell = document.createElement(r === 0 && firstRowHeader ? "th" : "td");
        cell.textContent = text.get(key) || "";
        if (merge) {
          if (merge.rowSpan > 1) cell.rowSpan = merge.rowSpan;
          if (merge.colSpan > 1) cell.colSpan = merge.colSpan;
        }
        row.append(cell);
      }
    }
    return table;
  }

  globalThis.feishuSheetTable = { fromWorksheet, fromAccessibleGrid, toTable };
})();
