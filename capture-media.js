(() => {
  if (globalThis.feishuCaptureMedia) return;

  const boardPreviewSelector = ".whiteboard_layer";
  const boardCanvasSelector = "canvas.whiteboad-x-normal-canvas";
  const boardViewerSelector = ".whiteboard-view-container.is-fullscreen";
  const boardCloseSelector = 'button[data-e2e="wb-fullscreen-close"]';

  function boardDrawingBounds(pixels, width, height) {
    // A common color in all four corners provides a background for measuring the drawing.
    const colors = new Uint32Array(pixels.buffer, pixels.byteOffset, pixels.byteLength / 4);
    const background = colors[0];
    if (colors[width - 1] !== background || colors[colors.length - width] !== background ||
        colors[colors.length - 1] !== background) return null;
    let left = width, top = height, right = -1, bottom = -1;
    for (let y = 0; y < height; y++) {
      for (let x = 0; x < width; x++) {
        if (colors[y * width + x] === background) continue;
        left = Math.min(left, x);
        top = Math.min(top, y);
        right = Math.max(right, x);
        bottom = Math.max(bottom, y);
      }
    }
    return right < left ? null : { left, top, width: right - left + 1, height: bottom - top + 1 };
  }

  function pngBlob(canvas) {
    return new Promise(resolve => canvas.toBlob(resolve, "image/png"));
  }

  async function pngData(canvas) {
    const blob = await pngBlob(canvas);
    if (!blob) return null;
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(blob);
    });
  }

  function boardImage(block, preview) {
    const layers = [...block.querySelectorAll(boardCanvasSelector)].filter(canvas => {
      const box = canvas.getBoundingClientRect();
      return canvas.width && canvas.height && box.width && box.height &&
        getComputedStyle(canvas).visibility === "visible";
    });
    if (!layers.length) return null;
    const rect = layers[0].getBoundingClientRect();
    if (preview && layers[0].width * layers[0].height > 24000000) return null;
    const canvas = document.createElement("canvas");
    let output = canvas;
    try {
      canvas.width = layers[0].width;
      canvas.height = layers[0].height;
      const context = canvas.getContext("2d");
      const scaleX = canvas.width / rect.width;
      const scaleY = canvas.height / rect.height;
      for (const layer of layers) {
        const bounds = layer.getBoundingClientRect();
        context.drawImage(layer, (bounds.left - rect.left) * scaleX, (bounds.top - rect.top) * scaleY,
          bounds.width * scaleX, bounds.height * scaleY);
      }
      const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data;
      let alpha = 3;
      while (alpha < pixels.length && !pixels[alpha]) alpha += 4;
      if (alpha >= pixels.length) return null;
      const bounds = boardDrawingBounds(pixels, canvas.width, canvas.height);
      if (preview) {
        // A complete redraw should grow on both axes, preserve the drawing's proportions, and leave a margin.
        if (!bounds) return null;
        const widthGain = bounds.width / preview.boardBounds.width;
        const heightGain = bounds.height / preview.boardBounds.height;
        if (widthGain < 1.1 || heightGain < 1.1 ||
            Math.abs(Math.log(widthGain / heightGain)) > 0.12 ||
            bounds.left < 3 || bounds.top < 3 || bounds.left + bounds.width > canvas.width - 3 ||
            bounds.top + bounds.height > canvas.height - 3) return null;
        const padding = 16;
        const left = Math.max(0, bounds.left - padding);
        const top = Math.max(0, bounds.top - padding);
        output = document.createElement("canvas");
        output.width = Math.min(canvas.width, bounds.left + bounds.width + padding) - left;
        output.height = Math.min(canvas.height, bounds.top + bounds.height + padding) - top;
        output.getContext("2d").drawImage(canvas, left, top, output.width, output.height,
          0, 0, output.width, output.height);
      }
      const image = document.createElement("img");
      const ready = pngData(output).then(data => {
        if (!data) return false;
        image.src = data;
        return true;
      }, () => false);
      image.alt = "飞书画板";
      image.style.cssText = "display:block;max-width:100%;height:auto";
      image.style.width = preview ? preview.copy.style.width : rect.width + "px";
      const width = output.width;
      const height = output.height;
      return { image, bounds, ready, pixels: width * height, width, height };
    } catch {
      return null;
    } finally {
      if (output !== canvas) output.width = 0;
      canvas.width = 0;
    }
  }

  function openBoardInDocument(root, scroller) {
    const viewer = document.querySelector(boardViewerSelector);
    const close = viewer?.querySelector(boardCloseSelector);
    if (!close) return null;

    // The open board's canvas lives in the fullscreen viewer instead of its inline preview.
    const viewport = scroller.getBoundingClientRect();
    const candidates = [...root.querySelectorAll(".docx-whiteboard-block")].filter(block => {
      const preview = block.querySelector(boardPreviewSelector);
      if (!preview || preview.querySelector(boardCanvasSelector)) return false;
      const rect = preview.getBoundingClientRect();
      return rect.height && rect.bottom > viewport.top && rect.top < viewport.bottom;
    });
    const selected = candidates.filter(block => block.querySelector(".whiteboard-block_container__selected"));
    // A unique match gives capture() the block ID it needs to reopen the same board.
    const board = selected.length === 1 ? selected[0] : candidates.length === 1 ? candidates[0] : null;
    return board ? { key: board.dataset.blockId, viewer, close } : null;
  }

  function showBoardViewer(canvas) {
    const rect = canvas.getBoundingClientRect();
    canvas.dispatchEvent(new MouseEvent("dblclick", {
      bubbles: true, cancelable: true, view: window, detail: 2,
      clientX: rect.left + rect.width / 2, clientY: rect.top + rect.height / 2
    }));
  }

  function captureSheet(block, viewport, previous, pending) {
    const surface = block.querySelector(".embed-spreadsheet, .embed-spreadsheet-wrap, .spreadsheet-wrap") || block;
    const blockBounds = block.getBoundingClientRect();
    const surfaceBounds = surface.getBoundingClientRect();
    const rect = surfaceBounds.height + 90 < blockBounds.height ? blockBounds : surfaceBounds;
    const width = Math.round(rect.width);
    const height = Math.round(rect.height);
    if (!width || !height || width * height > 24000000) return previous;

    const layers = [...surface.querySelectorAll("canvas")].filter(canvas =>
      canvas.width && canvas.height && getComputedStyle(canvas).visibility === "visible");
    const grid = layers.filter(canvas => canvas.matches(".spreadsheet-canvas"));
    const primary = (grid.length ? grid : layers).reduce((largest, canvas) =>
      !largest || canvas.width * canvas.height > largest.width * largest.height ? canvas : largest, null);
    if (!primary) return previous;
    const bounds = primary.getBoundingClientRect();
    const start = Math.max(0, Math.round(Math.max(viewport.top, bounds.top) - rect.top));
    const end = Math.min(height, Math.round(Math.min(viewport.bottom, bounds.bottom) - rect.top));
    if (!bounds.width || end <= start) return previous;

    const tile = document.createElement("canvas");
    try {
      tile.width = width;
      tile.height = end - start;
      const context = tile.getContext("2d", { willReadFrequently: true });
      for (const layer of layers) {
        const box = layer.getBoundingClientRect();
        if (box.width && box.height) {
          context.drawImage(layer, box.left - rect.left, box.top - rect.top - start, box.width, box.height);
        }
      }
      const pixels = new Uint32Array(context.getImageData(0, 0, width, tile.height).data.buffer);
      let index = 1;
      while (index < pixels.length && pixels[index] === pixels[0]) index++;
      if (index === pixels.length) return previous;
      const coverage = new Uint8Array(tile.height);
      // A transparent canvas, spinner, or empty backing layer is not sheet data.
      for (let row = 0; row < tile.height; row++) {
        const offset = row * width;
        for (let x = 0; x < width; x++) {
          const pixel = pixels[offset + x];
          if ((pixel >>> 24) && (pixel & 0xffffff) !== 0xffffff) {
            coverage[row] = 1;
            break;
          }
        }
      }
      if (!coverage.some(Boolean)) return previous;
      const first = coverage.indexOf(1);
      const last = coverage.lastIndexOf(1) + 1;
      if (previous && (previous.width !== width || previous.height !== height)) {
        // Canvas coordinates changed during layout. Keep frames from the new layout together.
        previous = null;
      }
      const result = previous || {
        width, height, strips: [],
        coverage: new Uint8Array(height),
        scrollable: surface.scrollHeight > surface.clientHeight + 28 &&
          /^(auto|scroll)$/.test(getComputedStyle(surface).overflowY)
      };
      const top = start + first;
      const bottom = start + last;
      let opaque = true;
      for (let i = first * width; i < last * width; i++) {
        if ((pixels[i] >>> 24) !== 255) { opaque = false; break; }
      }
      const data = pngBlob(tile).catch(() => null);
      pending.push(data);
      // An opaque strip replaces all earlier strips that it fully covers.
      if (opaque) result.strips = result.strips.filter(strip => strip.top < top || strip.bottom > bottom);
      result.strips.push({ top, bottom, first, data });
      result.coverage.fill(1, top, bottom);
      return result;
    } catch {
      return previous;
    } finally {
      tile.width = 0;
    }
  }

  function sheetCoverage(sheet) {
    if (!sheet) return { painted: false, complete: false };
    const start = sheet.coverage.indexOf(1);
    if (start < 0) return { painted: false, complete: false };
    const end = sheet.coverage.lastIndexOf(1) + 1;
    let gaps = 0;
    for (let row = start; row < end && gaps <= 8; row++) {
      if (!sheet.coverage[row]) gaps++;
    }
    const complete = !sheet.scrollable && start <= 36 && sheet.coverage.length - end <= 36 && gaps <= 8;
    return { painted: true, complete };
  }

  async function composeSheet(sheet) {
    const canvas = Object.assign(document.createElement("canvas"), { width: sheet.width, height: sheet.height });
    try {
      const context = canvas.getContext("2d");
      for (const { top, bottom, first, data } of sheet.strips) {
        const blob = await data;
        if (!blob) throw new Error("Sheet strip encoding failed");
        const bitmap = await createImageBitmap(blob);
        try {
          context.drawImage(bitmap, 0, first, sheet.width, bottom - top, 0, top, sheet.width, bottom - top);
        } finally {
          bitmap.close();
        }
      }
      return canvas;
    } catch {
      canvas.width = 0;
      return null;
    }
  }

  async function sheetImage(canvas) {
    const data = await pngData(canvas);
    if (!data) return null;
    const image = document.createElement("img");
    image.src = data;
    image.alt = "飞书电子表格";
    image.style.cssText = "display:block;max-width:100%;height:auto";
    return image;
  }

  function renderedBitable(paints) {
    if (!paints?.length) return null;
    const footer = paints.find(({ text }) => /^\d+\s*条记录$/.test(text.trim()));
    if (!footer) return null;
    const expected = Number.parseInt(footer.text, 10);
    const headerY = Math.min(...paints.map(paint => paint.originY));
    const headers = paints.filter(paint => paint.originY === headerY && paint.text.trim())
      .sort((a, b) => a.x - b.x);
    if (!expected || expected > 500 || !headers.length || headers.length > 64) return null;

    const firstColumn = headers[0].x;
    const body = paints.filter(paint => paint.originY > headerY + 4 && paint.originY < footer.originY);
    const rowNumbers = body.filter(({ x, text }) =>
      x < firstColumn * 0.55 && /^\d+$/.test(text.trim())).sort((a, b) => a.originY - b.originY);
    if (rowNumbers.length !== expected || rowNumbers.some((paint, index) => Number(paint.text) !== index + 1)) {
      return null;
    }
    const cells = rowNumbers.map(() => headers.map(() => []));
    const closest = (items, value, field) => items.reduce((winner, item, index) =>
      Math.abs(item[field] - value) < Math.abs(items[winner][field] - value) ? index : winner, 0);
    for (const paint of body) {
      if (paint.x < firstColumn * 0.55) continue;
      const row = closest(rowNumbers, paint.originY, "originY");
      const column = closest(headers, paint.originX, "x");
      cells[row][column].push(paint);
    }
    const columns = headers.length;
    const values = headers.map(({ text }, index) => [index, text]);
    for (const [row, entries] of cells.entries()) {
      for (const [column, cell] of entries.entries()) {
        const lines = new Map();
        for (const { text, x, y } of cell.sort((a, b) => a.y - b.y || a.x - b.x)) {
          lines.set(y, (lines.get(y) || "") + text);
        }
        values.push([(row + 1) * columns + column, [...lines.values()].join("\n")]);
      }
    }
    return { rows: expected + 1, columns, values, merges: [], firstRowHeader: true };
  }

  async function cropExportViewport(data, rect, viewWidth, viewHeight) {
    if (!data?.startsWith("data:image/png;")) return null;
    const source = new Image();
    source.src = data;
    await source.decode();
    const xScale = source.naturalWidth / viewWidth;
    const yScale = source.naturalHeight / viewHeight;
    const left = Math.round(rect.left * xScale);
    const top = Math.round(rect.top * yScale);
    const width = Math.round(rect.right * xScale) - left;
    const height = Math.round(rect.bottom * yScale) - top;
    if (left < 0 || top < 0 || left + width > source.naturalWidth || top + height > source.naturalHeight ||
        width < 1 || height < 1 || width * height > 24000000) return null;
    const canvas = Object.assign(document.createElement("canvas"), { width, height });
    try {
      canvas.getContext("2d").drawImage(source, left, top, width, height, 0, 0, width, height);
      const png = await pngData(canvas);
      if (!png) return null;
      const image = document.createElement("img");
      image.src = png;
      image.alt = "飞书嵌入组件截图";
      image.style.cssText = "display:block;max-width:100%;height:auto";
      image.style.width = rect.width + "px";
      return image;
    } finally {
      canvas.width = 0;
    }
  }

  function upgradeCoverImageUrl(url) {
    if (typeof url !== "string" || !url) return null;
    let parsed;
    try {
      parsed = new URL(url);
    } catch {
      return null;
    }
    if (!/^https?:$/i.test(parsed.protocol)) return null;
    const match = parsed.pathname.match(/^(.*\/(?:space\/)?api\/box\/stream\/download)\/v2\/cover\/([^/?#]+)\/?$/i);
    if (!match) return null;
    parsed.pathname = match[1] + "/preview/" + match[2] + "/";
    for (const param of ["width", "height", "policy", "shape", "fallback_source"]) {
      parsed.searchParams.delete(param);
    }
    parsed.searchParams.set("preview_type", "16");
    return parsed.href !== url ? parsed.href : null;
  }

  globalThis.feishuCaptureMedia = {
    boardPreviewSelector,
    boardCanvasSelector,
    boardViewerSelector,
    boardImage,
    openBoardInDocument,
    showBoardViewer,
    captureSheet,
    sheetCoverage,
    composeSheet,
    sheetImage,
    renderedBitable,
    cropExportViewport,
    upgradeCoverImageUrl
  };
})();
