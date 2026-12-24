(() => {
  if (globalThis.feishuSheetCanvas) return;

  const gridWidth = 40;
  const gridHeight = 24;
  const fonts = ["Arial", "Calibri", "Segoe UI", "Tahoma", "Microsoft YaHei", "SimHei", "SimSun"];
  const apColumns = [
    ["1", "2-3", "4-6", "7-8", "9-10"],
    ["1", "1-10", "2-3", "4-5", "6-7", "8-10"],
    ["1", "1-10", "2-4", "5-6", "7-10"],
    ["H", "M", "L"]
  ];
  const templates = new Map();

  function bitmap(canvas) {
    const { width, height } = canvas;
    const pixels = canvas.getContext("2d", { willReadFrequently: true }).getImageData(0, 0, width, height).data;
    return {
      width, height,
      ink(x, y) {
        const i = (y * width + x) * 4;
        return pixels[i + 3] >= 140 && pixels[i] + pixels[i + 1] + pixels[i + 2] < 450;
      }
    };
  }

  function runs(length, present) {
    const centers = [];
    let start = -1;
    for (let i = 0; i <= length; i++) {
      if (i < length && present(i)) {
        if (start < 0) start = i;
      } else if (start >= 0) {
        centers.push(Math.floor((start + i - 1) / 2));
        start = -1;
      }
    }
    return centers;
  }

  function horizontal(image, y, left, right) {
    let count = 0;
    for (let x = left; x < right; x++) {
      if (image.ink(x, y)) count++;
    }
    return count / (right - left);
  }

  function textShape(image, left, top, right, bottom) {
    let x0 = right, x1 = left, y0 = bottom, y1 = top;
    for (let y = top; y < bottom; y++) {
      for (let x = left; x < right; x++) {
        if (image.ink(x, y)) {
          x0 = Math.min(x0, x);
          x1 = Math.max(x1, x);
          y0 = Math.min(y0, y);
          y1 = Math.max(y1, y);
        }
      }
    }
    if (x0 > x1 || y0 > y1) return null;
    const width = x1 - x0 + 1;
    const height = y1 - y0 + 1;
    const occupancy = new Float32Array(gridWidth * gridHeight);
    for (let y = 0; y < gridHeight; y++) {
      for (let x = 0; x < gridWidth; x++) {
        let ink = 0;
        for (const dy of [0.25, 0.75]) {
          for (const dx of [0.25, 0.75]) {
            if (image.ink(x0 + Math.floor((x + dx) * width / gridWidth),
                          y0 + Math.floor((y + dy) * height / gridHeight))) ink++;
          }
        }
        occupancy[y * gridWidth + x] = ink / 4;
      }
    }
    return { occupancy, ratio: width / height, x0, x1, y0, y1 };
  }

  function textTemplates(text, bold) {
    const key = (bold ? "bold:" : "normal:") + text;
    if (templates.has(key)) return templates.get(key);
    const canvas = document.createElement("canvas");
    canvas.width = 350;
    canvas.height = 70;
    const context = canvas.getContext("2d", { willReadFrequently: true });
    const variants = [];
    for (const font of fonts) {
      for (const size of [16, 20, 25, 30]) {
        context.clearRect(0, 0, canvas.width, canvas.height);
        context.font = (bold ? "700 " : "400 ") + size + 'px "' + font + '", sans-serif';
        context.textBaseline = "top";
        context.fillText(text, 6, 6);
        const shape = textShape(bitmap(canvas), 0, 0, canvas.width, canvas.height);
        if (shape) variants.push(shape);
      }
    }
    templates.set(key, variants);
    return variants;
  }

  function distance(a, b) {
    let different = 0;
    let total = 0;
    for (let i = 0; i < a.occupancy.length; i++) {
      different += Math.abs(a.occupancy[i] - b.occupancy[i]);
      total += Math.max(a.occupancy[i], b.occupancy[i]);
    }
    return different / total + 0.32 * Math.abs(Math.log(a.ratio / b.ratio));
  }

  function rank(shape, values, bold) {
    return values.map(value => ({
      value, cost: Math.min(...textTemplates(value, bold).map(template => distance(shape, template)))
    })).sort((a, b) => a.cost - b.cost);
  }

  function match(shape, values, bold = false) {
    if (!shape) return null;
    const ranked = rank(shape, values, bold);
    return ranked[0].cost <= 0.53 && (!ranked[1] || ranked[1].cost - ranked[0].cost >= 0.07)
      ? ranked[0].value : null;
  }

  function matchAny(shape, valid, distractors, bold = false) {
    if (!shape) return null;
    const ranked = rank(shape, [...valid, ...distractors], bold);
    const best = ranked[0];
    const bestDistractor = ranked.find(item => !valid.includes(item.value));
    return valid.includes(best.value) && best.cost <= 0.53 &&
      (!bestDistractor || bestDistractor.cost - best.cost >= 0.07) ? best.value : null;
  }

  function matchCell(image, shape, column) {
    const values = apColumns[column];
    const value = match(shape, values);
    if (value || !shape || column !== 2) return value;

    const [first, second] = rank(shape, values, false);
    if (first.cost > 0.53 || ![first.value, second.value].every(text => /^[17]-10$/.test(text))) return null;
    // Recheck the leading digit independently when the shared suffix masks the difference.
    let split = shape.x0 + 1;
    for (; split < shape.x1; split++) {
      let ink = false;
      for (let y = shape.y0; y <= shape.y1; y++) {
        if (image.ink(split, y)) { ink = true; break; }
      }
      if (!ink) break;
    }
    if (split >= shape.x1 || split - shape.x0 < 2) return null;
    const leading = textShape(image, shape.x0, shape.y0, split, shape.y1 + 1);
    return match(leading, ["1", "7"]) === first.value[0] ? first.value : null;
  }

  function headerMatches(image, columns, rows) {
    const top = rows[0] + 3, bottom = rows[1] - 3;
    for (const [index, label] of ["S", "O", "D"].entries()) {
      const shape = textShape(image, columns[index] + 3, top, columns[index + 1] - 3, bottom);
      if (match(shape, ["S", "O", "D", "0", "8"], true) !== label) return false;
    }
    const left = columns[3] + 3, right = columns[4] - 3;
    const split = Math.floor((top + bottom) / 2);
    const title = textShape(image, left, top, right, split);
    const abbreviation = textShape(image, left, split, right, bottom);
    return Boolean(match(title, ["措施优先级"], true) &&
      matchAny(abbreviation, ["AP", "(AP)"], ["S", "O", "D", "RPN", "SOD"], true));
  }

  function fromCanvas(canvas) {
    if (!canvas || canvas.width < 150 || canvas.height < 100 || canvas.width * canvas.height > 6000000) return null;
    let image;
    try { image = bitmap(canvas); } catch { return null; }
    const columns = runs(image.width, x => {
      let ink = 0;
      for (let y = 0; y < image.height; y++) if (image.ink(x, y)) ink++;
      return ink >= image.height * 0.75;
    });
    if (columns.length !== 5 || columns.some((x, i) => i > 0 && x - columns[i - 1] < 24)) return null;
    const rows = runs(image.height, y => horizontal(image, y, columns[3] + 4, columns[4] - 4) >= 0.8);
    if (rows.length < 3 || rows.length > 450 || image.height - rows.at(-1) > 65 ||
        !headerMatches(image, columns, rows)) return null;
    const heights = rows.slice(2).map((y, i) => y - rows[i + 1]).sort((a, b) => a - b);
    const median = heights[Math.floor(heights.length / 2)];
    if (median < 9 || heights.some(height => height < median * 0.64 || height > median * 1.42)) return null;

    const values = [[0, "S"], [1, "O"], [2, "D"], [3, "措施优先级（AP）"]];
    const merges = [];
    const rowCount = rows.length - 1;
    for (let column = 0; column < 4; column++) {
      const left = columns[column] + 4, right = columns[column + 1] - 4;
      if (horizontal(image, rows[1], left, right) < 0.65) return null;
      for (let row = 1; row < rowCount;) {
        let next = row + 1;
        while (next < rowCount && horizontal(image, rows[next], left, right) < 0.65) next++;
        if (column >= 2 && next !== row + 1) return null;
        const shape = textShape(image, left, rows[row] + 3, right, rows[next] - 3);
        const value = matchCell(image, shape, column);
        if (!value) return null;
        values.push([row * 4 + column, value]);
        if (next > row + 1) merges.push({ row, column, rowSpan: next - row, colSpan: 1 });
        row = next;
      }
    }
    // Require the full severity range and terminal row before trusting a painted AP grid.
    const seen = new Map(values);
    const severities = new Set(values.filter(([cell]) => cell > 0 && cell % 4 === 0).map(([, value]) => value));
    const last = (rowCount - 1) * 4;
    if (!apColumns[0].every(value => severities.has(value)) ||
        seen.get(last) !== "1" || seen.get(last + 1) !== "1-10" || seen.get(last + 2) !== "1-10") return null;

    return {
      rows: rowCount, columns: 4, values, merges, firstRowHeader: true,
      widths: columns.slice(1).map((x, index) => x - columns[index])
    };
  }

  globalThis.feishuSheetCanvas = { fromCanvas };
})();
