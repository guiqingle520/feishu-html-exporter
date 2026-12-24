(() => {
  if (globalThis.feishuHtmlExporter) return;

  const properties = [
    "color", "background-color", "font-family", "font-size", "font-weight",
    "font-style", "line-height", "letter-spacing", "white-space", "word-break",
    "overflow-wrap", "text-align", "text-indent", "text-decoration-line",
    "text-decoration-color", "text-decoration-style", "text-decoration-thickness",
    "vertical-align", "display", "box-sizing", "margin", "padding",
    "border-top", "border-right", "border-bottom", "border-left", "border-radius",
    "border-collapse", "border-spacing", "table-layout", "list-style-type",
    "list-style-position", "align-items", "justify-content", "flex-direction",
    "flex-wrap", "flex-grow", "gap", "column-gap", "object-fit",
    "fill", "stroke", "stroke-width", "fill-opacity", "stroke-opacity", "opacity"
  ];
  const ignored = [
    "script", "style", "link", "meta", "iframe", "object", "embed", "button",
    "input", "textarea", "audio", "video", "form", "foreignObject",
    ".docx-block-zero-space", ".sticky-row-wrapper",
    ".docx-block-menu", ".bear-virtual-pre-renderer", ".fold-wrapper"
  ].join(",");
  const raster = /^data:image\/(?:png|jpeg|gif|webp|avif|bmp|x-icon);/i;
  const svgNamespace = "http://www.w3.org/2000/svg";
  const svgTags = new Set(["svg", "g", "path", "rect", "circle", "ellipse", "line",
    "polyline", "polygon", "text", "tspan", "defs", "clipPath", "mask", "linearGradient",
    "radialGradient", "stop", "title", "desc", "use", "pattern"]);
  const svgAttributes = new Set(["viewBox", "preserveAspectRatio", "width", "height",
    "id", "d", "x", "y", "x1", "y1", "x2", "y2", "cx", "cy", "rx", "ry", "r",
    "points", "transform", "clip-path", "clip-rule", "mask", "fill-rule", "offset",
    "stop-color", "stop-opacity", "gradientUnits", "gradientTransform", "href"]);
  const htmlTags = new Set(["div", "span", "p", "h1", "h2", "h3", "h4", "h5",
    "h6", "table", "thead", "tbody", "tfoot", "tr", "td", "th", "caption", "col",
    "colgroup", "ul", "ol", "li", "pre", "code", "blockquote", "a", "img", "br",
    "hr", "strong", "em", "b", "i", "u", "s", "sup", "sub", "mark", "figure",
    "figcaption", "section", "article"]);
  const nextRender = () => new Promise(resolve => setTimeout(resolve, 240));
  const escape = value => String(value).replace(/[&<>"']/g, c =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

  function blobData(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(blob);
    });
  }

  function toPng(image) {
    const width = image.naturalWidth || image.width;
    const height = image.naturalHeight || image.height;
    if (!width || !height) return null;
    try {
      if (image instanceof HTMLCanvasElement) return image.toDataURL("image/png");
      const canvas = document.createElement("canvas");
      canvas.width = width;
      canvas.height = height;
      canvas.getContext("2d").drawImage(image, 0, 0);
      return canvas.toDataURL("image/png");
    } catch {
      return null;
    }
  }

  async function getImage(url) {
    if (raster.test(url)) return url;
    if (/^(https?:|blob:)/i.test(url)) {
      const modes = new URL(url).origin === location.origin ? ["include"] : ["omit", "include"];
      for (const credentials of modes) {
        try {
          const response = await fetch(url, { credentials, signal: AbortSignal.timeout(4500) });
          if (response.ok) {
            const result = await blobData(await response.blob());
            if (raster.test(result)) return result;
          }
        } catch {
          // Try the next credential mode or the already rendered canvas fallback.
        }
      }
    }
    return null;
  }

  function stickyRows(table) {
    if (!table.matches("table.table.header-row")) return [];
    const block = table.closest(".docx-table-block");
    const header = [...(block?.querySelectorAll("table.sticky-row-wrapper") || [])]
      .find(candidate => candidate.closest(".docx-table-block") === block);
    const existingIds = new Set([...table.rows].flatMap(row =>
      [...row.cells].map(cell => cell.dataset.blockId).filter(Boolean)));
    return [...(header?.rows || [])].filter(row =>
      ![...row.cells].some(cell => existingIds.has(cell.dataset.blockId)));
  }

  function restoreGrid(table) {
    const cells = [...table.rows].flatMap(row => [...row.cells]);
    const sides = ["Top", "Right", "Bottom", "Left"];
    const border = cells.flatMap(cell => sides.map(side => cell.style["border" + side]))
      .find(value => value && !value.includes("none") && !value.includes("hidden")) ||
      "1px solid rgb(222, 224, 227)";
    table.style.borderCollapse = "collapse";
    for (const element of [table, ...cells]) {
      for (const side of sides) {
        const style = element.style["border" + side + "Style"];
        if (!style || style === "none") element.style["border" + side] = border;
      }
    }
  }

  function virtualChildren(block) {
    return [...block.querySelectorAll(".render-unit-wrapper")].filter(wrapper =>
      wrapper.closest("[data-block-id]") === block &&
      [...wrapper.children].some(child => child.hasAttribute("data-block-id")));
  }

  function boardImage(block) {
    const layers = [...block.querySelectorAll(".whiteboad-x-normal-canvas")].filter(canvas =>
      canvas.width && canvas.height && canvas.getBoundingClientRect().width &&
      getComputedStyle(canvas).visibility === "visible");
    if (!layers.length) return null;
    const rect = layers[0].getBoundingClientRect();
    const canvas = document.createElement("canvas");
    canvas.width = layers[0].width;
    canvas.height = layers[0].height;
    const context = canvas.getContext("2d");
    const scaleX = canvas.width / rect.width;
    const scaleY = canvas.height / rect.height;
    try {
      for (const layer of layers) {
        const bounds = layer.getBoundingClientRect();
        context.drawImage(layer, (bounds.left - rect.left) * scaleX, (bounds.top - rect.top) * scaleY,
          bounds.width * scaleX, bounds.height * scaleY);
      }
      if (!context.getImageData(0, 0, canvas.width, canvas.height).data.some(
        (value, index) => index % 4 === 3 && value > 0)) return null;
      const image = document.createElement("img");
      image.src = canvas.toDataURL("image/png");
      image.alt = "飞书画板";
      image.style.cssText = "display:block;max-width:100%;height:auto;width:" + rect.width + "px";
      return image;
    } catch {
      return null;
    }
  }

  function readNode(source, pending, imageCache, stats, slotOwner) {
    if (source.nodeType === Node.TEXT_NODE) return document.createTextNode(source.data);
    if (!(source instanceof Element) || source.matches(ignored)) return null;
    const computed = getComputedStyle(source);
    if (computed.display === "none" || computed.visibility === "hidden" ||
        computed.opacity === "0") return null;

    const svg = source.namespaceURI === svgNamespace;
    const tag = source.localName;
    if (svg && !svgTags.has(tag)) return null;
    const target = svg ? document.createElementNS(svgNamespace, tag) :
      document.createElement(tag === "canvas" ? "img" : htmlTags.has(tag) ? tag : "div");

    for (const property of properties) {
      const value = computed.getPropertyValue(property);
      if (value && !/url\s*\(/i.test(value)) target.style.setProperty(property, value);
    }
    if (target.style.display === "contents" && tag === "img") target.style.display = "inline";
    if (["table", "col", "img", "canvas", "svg"].includes(tag)) {
      const { width, height } = source.getBoundingClientRect();
      if (width > 0) target.style.width = width + "px";
      if (height > 0 && !["table", "col"].includes(tag)) target.style.height = height + "px";
    }
    if (slotOwner && source.matches(".render-unit-wrapper") &&
        source.closest("[data-block-id]") === slotOwner &&
        [...source.children].some(child => child.hasAttribute("data-block-id"))) {
      target.setAttribute("data-export-virtual", "");
      return target;
    }

    if (svg) {
      for (const { name, value } of source.attributes) {
        if (svgAttributes.has(name) && (name !== "href" || value.startsWith("#")) &&
            (!/url\s*\(/i.test(value) || /^url\(#[\w:-]+\)$/.test(value))) {
          target.setAttribute(name, value);
        }
      }
    } else {
      for (const name of ["colspan", "rowspan", "span", "start", "scope", "alt", "dir"]) {
        if (source.hasAttribute(name)) target.setAttribute(name, source.getAttribute(name));
      }
      if (tag === "a") {
        const link = source.href || "";
        if (/^(https?:|mailto:)/i.test(link)) {
          target.href = link;
          target.rel = "noreferrer noopener";
        }
      }
    }

    const embed = (url, image, apply) => {
      if (!url) { stats.missingImages++; return; }
      // Retain a canvas fallback before the editor can recycle this image.
      let data = imageCache.get(url);
      if (!data) {
        const fallback = image && toPng(image);
        data = getImage(url).then(result => {
          if (!result && !fallback) imageCache.delete(url);
          return result || fallback;
        });
        imageCache.set(url, data);
      }
      pending.push(data.then(result => {
        if (result) { apply(result); stats.images++; }
        else stats.missingImages++;
      }));
    };

    if (tag === "img") {
      embed(source.currentSrc || source.src, source, data => { target.src = data; });
    } else if (tag === "canvas") {
      const data = toPng(source);
      if (data && raster.test(data)) { target.src = data; stats.images++; }
      else stats.missingImages++;
    } else {
      const background = computed.backgroundImage.match(/^url\(["']?(.*?)["']?\)$/);
      if (background) {
        embed(background[1], null, data => {
          target.style.backgroundImage = 'url("' + data + '")';
          target.style.backgroundSize = computed.backgroundSize;
          target.style.backgroundPosition = computed.backgroundPosition;
          target.style.backgroundRepeat = computed.backgroundRepeat;
        });
      }
      for (const child of source.childNodes) {
        const copy = readNode(child, pending, imageCache, stats, slotOwner);
        if (copy) target.append(copy);
      }
      if (source.matches(".docx-table-block table.table")) {
        for (const row of stickyRows(source)) {
          const copy = readNode(row, pending, imageCache, stats);
          if (copy) target.createTHead().append(copy);
        }
        restoreGrid(target);
      }
      if (source.matches(".docx-table-block")) {
        target.style.maxWidth = "100%";
        target.style.overflowX = "auto";
      }
    }
    return target;
  }

  async function capture(progress = () => {}) {
    const root = document.querySelector(".docx-page-block .page-block-children");
    const scroller = root?.closest(".bear-web-x-container");
    const heading = document.querySelector(".docx-page-block h1.page-block-content");
    if (!root || !scroller || !heading) throw new Error("未找到正文，请等待文档加载后重试");

    const title = heading.innerText.replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]/g, "").trim()
      || "飞书文档";
    const width = Math.max(640, root.clientWidth);
    const originalTop = scroller.scrollTop;
    const blocks = new Map();
    const images = new Map();
    const imageTasks = [];
    const front = {};
    const frontStats = { images: 0, missingImages: 0 };
    const tablePositions = new Map();
    const blockPositions = new Map();
    const nested = new Map();
    const liveBlock = key => root.querySelector('[data-block-id="' + CSS.escape(key) + '"]');
    let bottomPasses = 0;

    function readWindow(top, retryKey) {
      const bottom = top + scroller.clientHeight;
      const scrollerTop = scroller.getBoundingClientRect().top;
      for (const block of root.querySelectorAll("[data-block-id]")) {
        const parentBlock = block.parentElement.closest("[data-block-id]");
        if (parentBlock && root.contains(parentBlock)) continue;
        const rect = block.getBoundingClientRect();
        const y = rect.top - scrollerTop + top;
        if (!rect.height || y + rect.height < top - 250 || y > bottom + 250) continue;

        const key = block.dataset.blockId;
        blockPositions.set(key, y);
        if (retryKey && retryKey !== key) continue;
        const wrappers = virtualChildren(block);
        for (const [index, wrapper] of wrappers.entries()) {
          const slot = key + ":" + index;
          if (!nested.has(slot)) nested.set(slot, new Map());
          const children = nested.get(slot);
          for (const child of wrapper.children) {
            const id = child.dataset.blockId;
            const bounds = child.getBoundingClientRect();
            if (!id || !bounds.height || bounds.bottom < scrollerTop - 250 ||
                bounds.top > scrollerTop + scroller.clientHeight + 250) continue;
            const score = (child.innerText || "").trim().length +
              child.querySelectorAll("table.table tr, img[src], canvas").length * 50;
            if ((children.get(id)?.score ?? -1) >= score) continue;
            const stats = { images: 0, missingImages: 0 };
            const copy = readNode(child, imageTasks, images, stats);
            if (copy) children.set(id, { copy, score, offset: bounds.top - rect.top, stats });
          }
        }
        if (block.matches(".docx-table-block")) tablePositions.set(key, y);
        const tableRows = [...block.querySelectorAll("table.table")]
          .reduce((count, table) => count + table.rows.length + stickyRows(table).length, 0);
        const textLength = (block.textContent || "").trim().length;
        const mediaCount = [...block.querySelectorAll("img, canvas, svg, table")]
          .filter(node => !(node instanceof HTMLImageElement) || node.complete && node.naturalWidth).length;
        const score = textLength + mediaCount * 500;
        const existing = blocks.get(key);
        if (existing && (existing.tableRows > tableRows ||
            !retryKey && existing.tableRows === tableRows && existing.score >= score)) continue;
        const stats = { images: 0, missingImages: 0 };
        const tasks = [];
        let copy;
        if (block.matches(".docx-whiteboard-block")) {
          copy = boardImage(block);
          if (copy) stats.images++;
        } else {
          copy = readNode(block, tasks, images, stats, block);
        }
        if (!copy) continue;
        const copiedWrappers = [...copy.querySelectorAll("[data-export-virtual]")];
        for (const [index, wrapper] of copiedWrappers.entries()) {
          wrapper.setAttribute("data-export-virtual", key + ":" + index);
          wrapper.replaceChildren();
        }
        copy.setAttribute("data-export-block", key);
        const candidate = { copy, y, score, stats, tableRows };
        const ready = Promise.all(tasks).then(() => {
          if (retryKey && (!existing || tableRows > existing.tableRows ||
              stats.missingImages < existing.stats.missingImages &&
              stats.images >= existing.stats.images && score >= existing.score)) {
            blocks.set(key, candidate);
          }
        });
        if (!retryKey) {
          blocks.set(key, candidate);
          imageTasks.push(ready);
        } else {
          return ready;
        }
      }
    }

    try {
      scroller.scrollTo({ top: 0, behavior: "instant" });
      await nextRender();
      const coverSource = document.querySelector(".doc-cover-image");
      const cover = coverSource && readNode(coverSource, imageTasks, images, frontStats);
      const headingCopy = readNode(heading, imageTasks, images, frontStats);
      if (cover) cover.style.cssText = "display:block;width:100%;height:auto";
      front.cover = cover;
      front.heading = headingCopy;
      const step = Math.max(150, Math.floor(scroller.clientHeight * 0.65));
      // Scan back as well to pick up content that finished loading behind the first pass.
      let reverse = false;
      for (let position = 0; ; position = reverse ? Math.max(0, position - step) : position + step) {
        scroller.scrollTo({ top: position, behavior: "instant" });
        await nextRender();
        const top = scroller.scrollTop;
        const bottom = top + scroller.clientHeight;
        readWindow(top);
        const ratio = Math.min(1, bottom / scroller.scrollHeight);
        progress(Math.min(99, Math.round(reverse ? 70 + (1 - ratio) * 30 : ratio * 70)));

        if (reverse && top < 3) break;
        if (!reverse && bottom >= scroller.scrollHeight - 3) {
          bottomPasses++;
          if (bottomPasses >= 2) {
            reverse = true;
            position = top;
          }
        } else {
          bottomPasses = 0;
        }
      }
      for (const [key, y] of blockPositions) {
        if (blocks.has(key)) continue;
        scroller.scrollTo({ top: y - scroller.clientHeight / 3, behavior: "instant" });
        await nextRender();
        await readWindow(scroller.scrollTop, key);
      }
      for (const [key, y] of tablePositions) {
        if (blocks.get(key)?.tableRows) continue;
        scroller.scrollTo({ top: y - scroller.clientHeight / 3, behavior: "instant" });
        await nextRender();
        await nextRender();
        readWindow(scroller.scrollTop);
      }
      await Promise.all(imageTasks);
      for (const [key, block] of blocks) {
        if (!block.stats.missingImages) continue;
        scroller.scrollTo({ top: block.y - scroller.clientHeight / 3, behavior: "instant" });
        await nextRender();
        const visibleImages = [...(liveBlock(key)?.querySelectorAll("img") || [])];
        await Promise.race([
          Promise.allSettled(visibleImages.map(image => image.decode())),
          new Promise(resolve => setTimeout(resolve, 1500))
        ]);
        await readWindow(scroller.scrollTop, key);
      }
    } finally {
      scroller.scrollTo({ top: originalTop, behavior: "instant" });
    }

    const ordered = [...blocks.values()].sort((a, b) => a.y - b.y);
    if (!ordered.length) throw new Error("正文未加载，请重试");
    for (const item of ordered) {
      for (const wrapper of item.copy.querySelectorAll("[data-export-virtual]")) {
        const children = [...(nested.get(wrapper.getAttribute("data-export-virtual"))?.values() || [])]
          .sort((a, b) => a.offset - b.offset);
        wrapper.replaceChildren(...children.map(child => child.copy));
        for (const child of children) {
          item.stats.images += child.stats.images;
          item.stats.missingImages += child.stats.missingImages;
        }
      }
    }
    const body = ordered.map(item => item.copy.outerHTML).join("\n");
    const html = '<!doctype html>\n<html lang="zh-CN"><head><meta charset="utf-8">' +
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; ' +
      'img-src data:; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">' +
      '<title>' + escape(title) + '</title><style>' +
      'body{margin:0;background:#fff;color:#1f2329;font-family:system-ui,sans-serif}' +
      'main{box-sizing:content-box;margin:auto;padding:48px 24px;width:min(' + width + 'px,calc(100% - 48px));overflow-wrap:anywhere}' +
      'section{overflow-x:auto}img{max-width:100%}h1{font-size:32px;line-height:1.3;margin:0 0 24px}' +
      '</style></head><body>' + (front.cover?.getAttribute("src") ? front.cover.outerHTML : "") +
      '<main>' + (front.heading?.textContent.trim() ? front.heading.outerHTML :
        '<h1>' + escape(title) + '</h1>') + '<section>' +
      body + '</section></main></body></html>';

    return {
      html, title, blocks: ordered.length,
      missingBlocks: [...blockPositions.keys()].filter(key => !blocks.has(key)).length,
      missingTables: [...tablePositions.keys()].filter(key => !blocks.get(key)?.tableRows).length,
      images: ordered.reduce((count, item) => count + item.stats.images, frontStats.images),
      missingImages: ordered.reduce((count, item) => count + item.stats.missingImages, frontStats.missingImages),
      tables: ordered.reduce((count, item) => count + item.copy.querySelectorAll("table").length, 0)
    };
  }

  let busy = false;
  async function download() {
    if (busy) return;
    busy = true;
    const status = document.createElement("div");
    status.setAttribute("role", "status");
    status.style.cssText = "position:fixed;bottom:24px;right:24px;z-index:2147483647;" +
      "padding:12px 16px;border-radius:8px;color:white;background:#202124;font:14px system-ui";
    document.body.append(status);
    status.textContent = "正在读取正文…";
    try {
      const result = await capture(percent => { status.textContent = "正在读取正文… " + percent + "%"; });
      const url = URL.createObjectURL(new Blob([result.html], { type: "text/html;charset=utf-8" }));
      const link = document.createElement("a");
      link.href = url;
      link.download = result.title.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").slice(0, 120) + ".html";
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
      const warnings = [];
      if (result.missingBlocks) warnings.push(result.missingBlocks + " 个正文区块未加载");
      if (result.missingImages) warnings.push(result.missingImages + " 张图片无法内嵌");
      if (result.missingTables) warnings.push(result.missingTables + " 张表格未加载");
      status.textContent = ["已下载 HTML", ...warnings].join("，");
    } catch (error) {
      status.textContent = "导出失败：" + error.message;
    } finally {
      busy = false;
      setTimeout(() => status.remove(), 5000);
    }
  }

  globalThis.feishuHtmlExporter = { capture, download };
})();
