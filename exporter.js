(() => {
  const version = "0.1.15";
  if (globalThis.feishuHtmlExporter?.version === version) return;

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
  const {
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
  } = globalThis.feishuCaptureMedia;
  const nextRender = () => new Promise(resolve => setTimeout(resolve, 240));
  const escape = value => String(value).replace(/[&<>"']/g, c =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);

  function waitForScrollRender(root) {
    return new Promise(resolve => {
      const started = performance.now();
      let lastChange = started;
      let frame;
      const observer = new MutationObserver(() => { lastChange = performance.now(); });
      const finish = () => {
        observer.disconnect();
        cancelAnimationFrame(frame);
        clearTimeout(timeout);
        resolve();
      };
      const check = now => {
        if (now - started >= 120 && now - lastChange >= 80 &&
            !root.querySelector(".docx-block-loading-visible, [aria-busy='true']")) {
          finish();
        } else {
          frame = requestAnimationFrame(check);
        }
      };
      observer.observe(root, { childList: true, characterData: true, attributes: true, subtree: true });
      const timeout = setTimeout(finish, 240);
      frame = requestAnimationFrame(check);
    });
  }

  function compactStyles(ordered, front) {
    const groups = new Map();
    for (const root of [front.cover, front.heading, ...ordered.map(item => item.copy)]) {
      if (!root) continue;
      for (const node of [root, ...root.querySelectorAll("[style]")]) {
        const style = node.getAttribute("style");
        // Keep embedded images and unusual CSS tokens in their original attributes.
        if (!style || /[<>{}]|url\s*\(/i.test(style)) continue;
        const group = groups.get(style);
        if (group) group.push(node);
        else groups.set(style, [node]);
      }
    }
    const rules = [];
    for (const [style, nodes] of groups) {
      if (nodes.length < 3) continue;
      const name = "export-style-" + rules.length;
      const rule = "." + name + "." + name + "{" + style + "}";
      if (rule.length + nodes.length * name.length >= nodes.length * style.length) continue;
      // Outrank the built-in element and attribute selectors, as inline styles did.
      rules.push(rule);
      for (const node of nodes) {
        node.classList.add(name);
        node.removeAttribute("style");
      }
    }
    return rules;
  }

  function limitConcurrency(limit) {
    let active = 0;
    const queue = [];
    let next = 0;
    return run => new Promise((resolve, reject) => {
      const start = () => {
        active++;
        Promise.resolve().then(run).then(resolve, reject).finally(() => {
          active--;
          if (next < queue.length) queue[next++]();
          if (next === queue.length) {
            queue.length = 0;
            next = 0;
          }
        });
      };
      if (active < limit) start();
      else queue.push(start);
    });
  }

  function bumpStats(stats, field) {
    for (let current = stats; current; current = current.parent) current[field]++;
  }

  function blobData(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(blob);
    });
  }

  function snapshotImage(image) {
    const { naturalWidth, naturalHeight } = image;
    if (!naturalWidth || !naturalHeight) return null;
    try {
      const canvas = document.createElement("canvas");
      canvas.width = naturalWidth;
      canvas.height = naturalHeight;
      canvas.getContext("2d").drawImage(image, 0, 0);
      return canvas;
    } catch {
      return null;
    }
  }

  async function canvasData(canvas) {
    try {
      const blob = await new Promise(resolve => canvas.toBlob(resolve, "image/png"));
      return blob ? await blobData(blob) : null;
    } catch {
      return null;
    }
  }

  async function encodeImage(canvas) {
    if (!canvas) return null;
    try {
      return await canvasData(canvas);
    } finally {
      canvas.width = 0;
    }
  }

  async function embeddedResponse(response) {
    if (!response?.ok) return null;
    const result = await blobData(await response.blob());
    return raster.test(result) ? result : null;
  }

  async function measureImageData(dataUrl) {
    try {
      const img = new Image();
      img.src = dataUrl;
      await img.decode();
      return { width: img.naturalWidth, height: img.naturalHeight };
    } catch {
      return null;
    }
  }

  async function getImage(url) {
    if (/^(https?:|blob:)/i.test(url)) {
      const parsed = new URL(url);
      const modes = parsed.origin === location.origin ? ["include"] :
        /(^|\.)(feishu\.cn|larksuite\.com|larkoffice\.com)$/i.test(parsed.hostname) ? ["include", "omit"] :
          ["omit", "include"];
      for (const credentials of modes) {
        try {
          const result = await embeddedResponse(await fetch(url, { credentials, signal: AbortSignal.timeout(8000) }));
          if (result) return result;
        } catch {
          // Try the next credential mode or the already rendered canvas fallback.
        }
      }
    }
    return null;
  }

  function trustedOriginalImageUrl(url) {
    try {
      const parsed = new URL(url);
      if (parsed.protocol === "blob:" && parsed.origin === location.origin) return parsed.href;
      if (parsed.protocol === "https:" && !parsed.username && !parsed.password && !parsed.port &&
          /(^|\.)(feishu\.cn|larksuite\.com|larkoffice\.com)$/i.test(parsed.hostname)) {
        return parsed.href;
      }
    } catch {
      // An invalid original URL falls back to the displayed source.
    }
    return null;
  }

  async function fetchOriginalImage(url) {
    try {
      const data = await embeddedResponse(await fetch(url, {
        credentials: "same-origin", redirect: "error", signal: AbortSignal.timeout(8000)
      }));
      const dimensions = data && await measureImageData(data);
      return dimensions?.width && dimensions?.height ? { data, ...dimensions } : null;
    } catch {
      return null;
    }
  }

  function resolvePreferredImageUrl(source, inlineUrl, originalSources) {
    const block = source.closest(".docx-image-block[data-block-id]");
    if (block) {
      const info = originalSources?.get(block.dataset.blockId);
      if (info?.full) return null;
      if (info?.url && info.url !== inlineUrl &&
          (!info.width || !info.height || info.width > source.naturalWidth || info.height > source.naturalHeight)) {
        const original = trustedOriginalImageUrl(info.url);
        if (original) return trustedOriginalImageUrl(upgradeCoverImageUrl(original) || original);
      }
    }
    return trustedOriginalImageUrl(upgradeCoverImageUrl(inlineUrl));
  }

  function enableImageZoom(ordered) {
    const zoomableAlts = new Set(["飞书文档 - 图片", "飞书画板", "飞书电子表格", "飞书嵌入组件截图"]);
    let count = 0;
    for (const item of ordered) {
      const root = item.copy;
      if (!root) continue;
      const candidates = [...(root.matches("img") ? [root] : []), ...root.querySelectorAll("img")];
      for (const img of candidates) {
        if (!zoomableAlts.has(img.getAttribute("alt")) || img.closest("a") ||
            !img.getAttribute("src")?.startsWith("data:image/")) continue;
        const id = "export-zoom-" + (++count);
        const wrap = document.createElement("span");
        wrap.className = "export-zoom-wrap";
        const toggle = document.createElement("input");
        toggle.type = "checkbox";
        toggle.id = id;
        toggle.className = "export-zoom-toggle";
        toggle.setAttribute("aria-label", "放大查看图片");
        const stage = document.createElement("span");
        stage.className = "export-zoom-stage";
        const label = document.createElement("label");
        label.htmlFor = id;
        label.className = "export-zoom";
        label.title = "点击放大或还原";
        const close = document.createElement("label");
        close.htmlFor = id;
        close.className = "export-zoom-close";
        close.setAttribute("aria-label", "关闭大图");
        close.textContent = "✕";
        stage.append(label, close);
        wrap.append(toggle, stage);
        if (img === root) {
          const blockId = img.getAttribute("data-export-block");
          if (blockId !== null) {
            wrap.setAttribute("data-export-block", blockId);
            img.removeAttribute("data-export-block");
          }
          label.append(img);
          item.copy = wrap;
        } else {
          img.replaceWith(wrap);
          label.append(img);
        }
      }
    }
  }

  function imagePixels(nodes) {
    let pixels = 0;
    for (const image of nodes) {
      if (image.complete) pixels += image.naturalWidth * image.naturalHeight;
    }
    return pixels;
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
    table.style.padding = "0";
    table.style.margin = "0";
    table.style.maxWidth = "100%";
    const columns = [...table.querySelectorAll(":scope > colgroup > col, :scope > col")];
    const widths = columns.map(column => parseFloat(column.style.width) || 0);
    const totalWidth = widths.reduce((sum, width) => sum + width, 0);
    if (totalWidth) {
      for (const [index, column] of columns.entries()) {
        if (widths[index]) column.style.width = 100 * widths[index] / totalWidth + "%";
      }
      table.style.minWidth = "min(100%, " + columns.length * 32 + "px)";
    }
    for (const row of table.rows) {
      row.style.display = "table-row";
      for (const cell of row.cells) cell.style.display = "table-cell";
    }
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

  function structuredSheet(block, tasks, images, stats) {
    for (const grid of block.querySelectorAll('[role="grid"], [role="table"], [role="treegrid"]')) {
      const model = globalThis.feishuSheetTable.fromAccessibleGrid(grid);
      if (model) return globalThis.feishuSheetTable.toTable(model);
    }
    for (const table of block.querySelectorAll("table")) {
      if (table.closest('[aria-hidden="true"]') || !table.getBoundingClientRect().height ||
          !table.rows.length || !table.innerText.trim()) continue;
      const expected = Number(table.getAttribute("aria-rowcount"));
      if (expected ? expected !== table.rows.length : block.querySelector("canvas")) continue;
      if ([...table.rows].some((row, index) =>
        row.hasAttribute("aria-rowindex") && Number(row.getAttribute("aria-rowindex")) !== index + 1)) continue;
      const copy = readNode(table, tasks, images, stats);
      if (copy) {
        copy.setAttribute("data-export-sheet-table", "");
        restoreGrid(copy);
        return copy;
      }
    }
    return null;
  }

  function downloadFilename(title, incomplete, date = new Date()) {
    const stamp = [date.getFullYear(), date.getMonth() + 1, date.getDate(),
      date.getHours(), date.getMinutes(), date.getSeconds()]
      .map(value => String(value).padStart(2, "0")).join("");
    const name = title.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").slice(0, 110);
    return name + "_" + stamp + (incomplete ? " - 未完整.html" : ".html");
  }

  function onlineEmbed(kind, title) {
    const bitable = kind === "bitable";
    const note = document.createElement("p");
    note.setAttribute("data-export-online-embed", kind);
    note.textContent = (title || (bitable ? "多维表格" : "嵌入组件")) + " · ";
    const link = document.createElement("a");
    const original = new URL(location.href);
    original.search = "";
    original.hash = "";
    link.href = original.href;
    link.rel = "noreferrer noopener";
    link.textContent = "在飞书原文中查看";
    note.append(link);
    return note;
  }

  function readNode(source, pending, imageCache, stats, slotOwner, fixedHeader = false, tableBodyStats = null) {
    if (source.nodeType === Node.TEXT_NODE) return document.createTextNode(source.data);
    if (!(source instanceof Element) || source.matches(ignored)) return null;
    const rowCopy = imageCache.rows.get(source);
    if (rowCopy && !fixedHeader && tableBodyStats) {
      // Keep the fallback text for the coverage check without cloning this row twice.
      const placeholder = document.createElement("tr");
      placeholder.textContent = rowCopy.textContent;
      imageCache.rowFallbacks.set(placeholder, rowCopy);
      return placeholder;
    }
    const computed = getComputedStyle(source);
    if (!fixedHeader && (computed.display === "none" || computed.visibility === "hidden" ||
        computed.opacity === "0")) return null;
    if (source.matches(".docx-isv-block, [data-block-type='isv']")) return onlineEmbed("component");
    if (source.matches(".docx-base_refer-block, [data-block-type='base_refer']")) {
      const title = source.querySelector(".toolbar-embedded-doc-title")?.textContent.trim();
      return structuredSheet(source, pending, imageCache, stats) || onlineEmbed("bitable", title);
    }

    const svg = source.namespaceURI === svgNamespace;
    const tag = source.localName;
    if (svg && !svgTags.has(tag)) return null;
    const target = svg ? document.createElementNS(svgNamespace, tag) :
      document.createElement(tag === "canvas" ? "img" : htmlTags.has(tag) ? tag : "div");

    for (const property of properties) {
      if (fixedHeader && property === "opacity") continue;
      const value = computed.getPropertyValue(property);
      if (value && !/url\s*\(/i.test(value)) target.style.setProperty(property, value);
    }
    if (target.style.display === "contents" && tag === "img") target.style.display = "inline";
    if (["table", "col", "img", "canvas", "svg"].includes(tag)) {
      const { width, height } = source.getBoundingClientRect();
      if (width > 0) target.style.width = width + "px";
      if (height > 0 && !["table", "col"].includes(tag)) target.style.height = height + "px";
    }
    if (source.matches(".callout-block")) {
      target.style.position = "relative";
    }
    if (computed.position === "absolute" && source.matches(".callout-block > .callout-emoji-container")) {
      // The editor positions the icon against a comment wrapper that the export does not position.
      const container = source.parentElement;
      const box = container.getBoundingClientRect();
      const icon = source.getBoundingClientRect();
      target.style.position = "absolute";
      target.style.left = icon.left - box.left - container.clientLeft - (parseFloat(computed.marginLeft) || 0) + "px";
      target.style.top = icon.top - box.top - container.clientTop - (parseFloat(computed.marginTop) || 0) + "px";
      target.style.width = computed.width;
      target.style.height = computed.height;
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

    const embed = (url, image, apply, preferredUrl = null) => {
      if (!url) { bumpStats(stats, "missingImages"); return; }
      if (!preferredUrl && raster.test(url)) { apply(url); bumpStats(stats, "images"); return; }
      const baseWidth = image?.naturalWidth || 0;
      const baseHeight = image?.naturalHeight || 0;
      const cacheKey = preferredUrl ? JSON.stringify([url, preferredUrl, baseWidth, baseHeight]) : url;
      let entry = imageCache.entries.get(cacheKey);
      if (!entry) {
        entry = { snapshot: null, settled: false };
        // Start reading a local Blob before a virtualized image block can revoke its URL.
        const local = url.startsWith("blob:") ? fetch(url).catch(() => null) : null;
        let usedOriginal = false;
        const original = imageCache.fetch(async () => {
          if (preferredUrl) {
            let candidate = imageCache.originals.get(preferredUrl);
            if (!candidate) {
              candidate = fetchOriginalImage(preferredUrl).then(result => {
                if (!result) {
                  imageCache.originals.delete(preferredUrl);
                } else if (imageCache.memory) {
                  imageCache.cachedBytes += result.data.length;
                  imageCache.memory.add(result.data.length);
                }
                return result;
              });
              imageCache.originals.set(preferredUrl, candidate);
            }
            const upgraded = await candidate;
            if (upgraded && upgraded.width >= baseWidth && upgraded.height >= baseHeight &&
                (!baseWidth || !baseHeight ||
                 Math.abs(Math.log((upgraded.width / baseWidth) / (upgraded.height / baseHeight))) <= 0.12)) {
              local?.then(response => response?.body?.cancel?.()).catch(() => {});
              usedOriginal = true;
              return upgraded.data;
            }
          }
          if (local) {
            try { return await embeddedResponse(await local); } catch { return null; }
          }
          if (raster.test(url)) return url;
          return getImage(url);
        });
        entry.data = original.then(async result => {
          entry.settled = true;
          const snapshot = entry.snapshot;
          entry.snapshot = null;
          if (result && snapshot) snapshot.width = 0;
          // Prefer the original bytes and encode the saved pixels only for the fallback.
          let embedded;
          try {
            embedded = result || await encodeImage(snapshot);
          } finally {
            imageCache.memory?.add(-(entry.snapshotBytes ?? 0));
          }
          if (embedded && !usedOriginal && imageCache.memory) {
            // Cached raster data URLs are ASCII. Count one byte per character.
            imageCache.cachedBytes += embedded.length;
            imageCache.memory.add(embedded.length);
          }
          if (!embedded) imageCache.entries.delete(cacheKey);
          return embedded;
        });
        imageCache.entries.set(cacheKey, entry);
      }
      // Keep the rendered pixels before the editor can recycle the source.
      if (image && !entry.settled && !entry.snapshot) {
        entry.snapshot = snapshotImage(image);
        if (entry.snapshot && imageCache.memory) {
          entry.snapshotBytes = entry.snapshot.width * entry.snapshot.height * 4;
          imageCache.memory.add(entry.snapshotBytes);
        }
      }
      pending.push(entry.data.then(result => {
        if (result) { apply(result); bumpStats(stats, "images"); }
        else bumpStats(stats, "missingImages");
      }));
    };

    if (tag === "img") {
      const inlineUrl = source.currentSrc || source.src;
      embed(inlineUrl, source, data => { target.src = data; },
        resolvePreferredImageUrl(source, inlineUrl, imageCache.originalSources));
    } else if (tag === "canvas") {
      // toBlob captures the current pixels before the source canvas is recycled.
      let encoded = imageCache.canvases.get(source);
      if (!encoded) {
        encoded = canvasData(source);
        imageCache.canvases.set(source, encoded);
      }
      pending.push(encoded.then(data => {
        if (data) { target.src = data; bumpStats(stats, "images"); }
        else bumpStats(stats, "missingImages");
      }));
    } else {
      const background = computed.backgroundImage.match(/^url\(["']?(.*?)["']?\)$/);
      if (background) {
        const { backgroundSize, backgroundPosition, backgroundRepeat } = computed;
        embed(background[1], null, data => {
          target.style.backgroundImage = 'url("' + data + '")';
          target.style.backgroundSize = backgroundSize;
          target.style.backgroundPosition = backgroundPosition;
          target.style.backgroundRepeat = backgroundRepeat;
        });
      }
      let childStats = stats;
      if (tableBodyStats && tag === "tbody" &&
          source.parentElement?.matches(".docx-table-block table.table") &&
          source.parentElement.tBodies.length === 1) {
        childStats = { images: 0, missingImages: 0, parent: stats };
        tableBodyStats.set(target, childStats);
      }
      for (const child of source.childNodes) {
        const copy = readNode(child, pending, imageCache, childStats, slotOwner, fixedHeader, tableBodyStats);
        if (copy) target.append(copy);
      }
      if (source.matches(".docx-table-block table.table")) {
        const id = source.closest(".docx-table-block").dataset.blockId;
        if (id) target.setAttribute("data-export-table", id);
        for (const row of stickyRows(source)) {
          const copy = readNode(row, pending, imageCache, stats, null, true);
          if (copy) target.createTHead().append(copy);
        }
        if (![...target.rows].some(row => imageCache.rowFallbacks.has(row))) restoreGrid(target);
      }
      if (source.matches(".docx-table-block")) {
        const table = target.querySelector("table");
        if (table) target.replaceChildren(table);
      }
      if (source.matches(".docx-image-block")) {
        for (const image of target.querySelectorAll("img")) {
          const height = parseFloat(image.style.height);
          for (let parent = image.parentElement; height && parent !== target; parent = parent.parentElement) {
            if (Math.abs(parseFloat(parent.style.paddingTop) - height) < Math.max(4, height * 0.05)) {
              parent.style.paddingTop = "0px";
              break;
            }
          }
          image.style.height = "auto";
          image.style.maxWidth = "100%";
        }
      }
    }
    return target;
  }

  async function capture(progress = () => {}, workbookOverride, memory) {
    const started = performance.now();
    const root = document.querySelector(".docx-page-block .page-block-children");
    const scroller = root?.closest(".bear-web-x-container");
    const heading = document.querySelector(".docx-page-block h1.page-block-content");
    if (!root || !scroller || !heading) throw new Error("未找到正文，请等待文档加载后重试");

    const title = heading.innerText.replace(/[\u200b-\u200f\u202a-\u202e\u2060-\u206f\ufeff]/g, "").trim()
      || "飞书文档";
    const width = Math.max(640, root.clientWidth);
    const originalTop = scroller.scrollTop;
    const openBoard = openBoardInDocument(root, scroller);
    let restoreBoard = false;
    let scanFinished;
    let retriesFinished;
    const blocks = new Map();
    const originalImageSources = new Map();
    const images = {
      entries: new Map(), originals: new Map(), fetch: limitConcurrency(6), rows: new WeakMap(),
      rowFallbacks: new WeakMap(), canvases: new WeakMap(), originalSources: originalImageSources,
      memory, cachedBytes: 0
    };
    const imageTasks = [];
    const front = {};
    const frontStats = { images: 0, missingImages: 0 };
    const tablePositions = new Map();
    const blockPositions = new Map();
    const pendingBlocks = new Set();
    const loadedBlocks = new Set();
    const whiteboards = new Set();
    const offlineEmbeds = new Map();
    const nested = new Map();
    const sheets = new Map();
    const tableRowsById = new Map();
    const tableBodyStats = new WeakMap();
    const orderNodes = new Map();
    let orderHead = null;
    let orderTail = null;
    const outline = new Set();

    function insertOrder(key, nextKey) {
      if (orderNodes.has(key)) return;
      const node = { key, prev: null, next: null };
      orderNodes.set(key, node);
      if (nextKey === null) {
        node.prev = orderTail;
        if (orderTail) orderTail.next = node;
        else orderHead = node;
        orderTail = node;
      } else {
        const after = orderNodes.get(nextKey);
        node.prev = after.prev;
        node.next = after;
        if (after.prev) after.prev.next = node;
        else orderHead = node;
        after.prev = node;
      }
    }
    const seenHeadings = new Set();
    const liveBlock = key => root.querySelector('[data-block-id="' + CSS.escape(key) + '"]');
    const deadline = performance.now() + 180000;
    let hiddenAt = document.hidden ? performance.now() : null;
    let pausedTime = 0;
    let pauses = hiddenAt === null ? 0 : 1;
    let stable = false;

    function visibilityChanged() {
      if (document.hidden && hiddenAt === null) {
        hiddenAt = performance.now();
        pauses++;
        progress(null);
      } else if (!document.hidden && hiddenAt !== null) {
        pausedTime += performance.now() - hiddenAt;
        hiddenAt = null;
      }
    }

    const activeNow = () => (hiddenAt ?? performance.now()) - pausedTime;

    async function waitForVisible() {
      while (document.hidden) {
        progress(null);
        await new Promise(resolve => document.addEventListener("visibilitychange", resolve, { once: true }));
      }
    }

    async function scrollAndRender(position) {
      do {
        await waitForVisible();
        const pausesBeforeScroll = pauses;
        scroller.scrollTo({ top: position, behavior: "instant" });
        await waitForScrollRender(root);
        if (!document.hidden && pausesBeforeScroll === pauses) return;
      } while (true);
    }

    async function waitForBoard(find) {
      for (let attempt = 0; attempt < 5; attempt++) {
        await waitForVisible();
        const result = find();
        if (result) return result;
        await nextRender();
      }
      return null;
    }

    async function exportMessage(request) {
      try {
        return (await globalThis.chrome.runtime.sendMessage(request))?.result;
      } catch {
        return null;
      }
    }

    async function collectOriginalImages() {
      if (!globalThis.chrome?.runtime?.sendMessage) return;
      const pending = new Set();
      for (const block of root.querySelectorAll(".docx-image-block[data-block-id]")) {
        const key = block.dataset.blockId;
        if (!key || originalImageSources.has(key)) continue;
        const loaded = [...block.querySelectorAll("img")]
          .some(img => img.complete && img.naturalWidth > 0 && img.naturalHeight > 0);
        if (loaded) pending.add(key);
      }
      if (!pending.size) return;
      const keys = [...pending].slice(0, 128);
      let timer;
      const deadline = new Promise(resolve => { timer = setTimeout(resolve, 2000); });
      const batch = await Promise.race([exportMessage({ type: "export-image-sources", keys }), deadline])
        .finally(() => clearTimeout(timer));
      for (const key of keys) {
        originalImageSources.set(key, batch && Object.hasOwn(batch, key) ? batch[key] : null);
      }
    }

    async function captureBitable(key, y) {
      const height = scroller.clientHeight;
      const position = y - height / 3;
      // Remount the Bitable view so already-drawn text is painted again.
      const distance = Math.max(height * 4, 3500);
      const away = position >= distance ? position - distance : position + distance;
      await scrollAndRender(away);
      const message = { type: "export-bitable-paint", key };
      if (!await exportMessage({ ...message, start: true })) return null;
      let paints;
      try {
        await scrollAndRender(position);
        for (let attempt = 0; attempt < 5; attempt++) await nextRender();
      } finally {
        paints = await exportMessage(message);
      }
      const model = renderedBitable(paints);
      if (!model) return null;
      const table = globalThis.feishuSheetTable.toTable(model);
      table.setAttribute("data-export-bitable", "");
      const caption = table.createCaption();
      caption.textContent = "多维表格 · 当前视图的可见文字";
      return table;
    }

    function componentBounds(block) {
      const frames = [...block.querySelectorAll(".docx-isv-block iframe[src]")];
      const boxes = frames.map(frame => frame.getBoundingClientRect());
      if (!boxes.length || boxes.some(box => box.width < 1 || box.height < 1)) return null;
      const left = Math.min(...boxes.map(box => box.left));
      const top = Math.min(...boxes.map(box => box.top));
      const right = Math.max(...boxes.map(box => box.right));
      const bottom = Math.max(...boxes.map(box => box.bottom));
      const viewport = scroller.getBoundingClientRect();
      const { innerWidth, innerHeight } = window;
      if (left < Math.max(0, viewport.left) || top < Math.max(0, viewport.top) ||
          right > Math.min(innerWidth, viewport.right) || bottom > Math.min(innerHeight, viewport.bottom)) return null;
      if (boxes.some(box => !block.contains(document.elementFromPoint(
        box.left + box.width / 2, box.top + box.height / 2)))) return null;
      return { left, top, right, bottom, width: right - left, innerWidth, innerHeight };
    }

    async function captureReview(key, y) {
      await scrollAndRender(y - scroller.clientHeight / 3);
      const findBounds = () => {
        const block = liveBlock(key);
        return block && componentBounds(block);
      };
      if (!await waitForBoard(findBounds)) return null;
      await nextRender();
      await nextRender();
      const before = findBounds();
      if (!before || document.hidden || window.visualViewport?.scale !== 1) return null;
      const status = exportStatus;
      const oldVisibility = status?.style.visibility;
      let data;
      try {
        if (status) {
          status.style.visibility = "hidden";
          await nextRender();
        }
        data = await exportMessage({ type: "export-capture-viewport" });
      } finally {
        if (status) status.style.visibility = oldVisibility;
      }
      const after = findBounds();
      if (!data || document.hidden || !after ||
          Object.keys(before).some(name => Math.abs(before[name] - after[name]) > 1)) return null;
      return cropExportViewport(data, before, before.innerWidth, before.innerHeight);
    }

    async function sharpenBoard(key, item) {
      if (document.querySelector(boardViewerSelector)) return;
      await scrollAndRender(item.y - scroller.clientHeight / 3);
      const preview = await waitForBoard(() => {
        const element = liveBlock(key)?.querySelector(".whiteboard-view-container:not(.is-fullscreen)");
        return element?.querySelector(boardCanvasSelector) && element;
      });
      if (!preview || document.querySelector(boardViewerSelector)) return;
      if (globalThis.chrome?.runtime?.sendMessage) {
        const rendered = await exportMessage({ type: "export-whiteboard-image", key });
        const widthGain = rendered?.contentWidth / item.boardBounds?.width;
        const heightGain = rendered?.contentHeight / item.boardBounds?.height;
        if (rendered?.data?.startsWith("data:image/png;") &&
            widthGain >= 1.1 && heightGain >= 1.1 && Math.abs(Math.log(widthGain / heightGain)) <= 0.12) {
          const image = document.createElement("img");
          image.alt = "飞书画板";
          image.src = rendered.data;
          image.style.cssText = "display:block;max-width:100%;height:auto";
          image.style.width = item.copy.style.width;
          image.setAttribute("data-export-block", key);
          item.copy = image;
          return;
        }
      }
      if (!item.boardBounds) return;
      const canvas = preview.querySelector(boardCanvasSelector);
      const width = canvas.width;
      const height = canvas.height;
      const layoutWidth = preview.clientWidth;
      const layoutHeight = preview.clientHeight;
      if (!width || !height || !layoutWidth || !layoutHeight) return;
      const scale = Math.min(6, 10000 / Math.max(width, height), Math.sqrt(24000000 / (width * height)));
      if (scale < 1.1) return;
      const style = preview.getAttribute("style");
      try {
        // A larger layout box triggers a native redraw. The inverse transform preserves the visible size.
        preview.style.setProperty("width", Math.round(layoutWidth * scale) + "px", "important");
        preview.style.setProperty("height", Math.round(layoutHeight * scale) + "px", "important");
        preview.style.setProperty("transform-origin", "0 0", "important");
        preview.style.setProperty("transform", "scale(" + 1 / scale + ")", "important");
        const redrawn = await waitForBoard(() => {
          const layer = preview.querySelector(boardCanvasSelector);
          return layer && layer.width >= width * 1.1 && layer.height >= height * 1.1;
        });
        if (!redrawn) return;
        // The backing canvas can resize before the new drawing has been painted.
        await nextRender();
        if (!preview.isConnected || document.querySelector(boardViewerSelector)) return;
        const sharper = boardImage(preview, item);
        if (sharper && await sharper.ready) {
          sharper.image.setAttribute("data-export-block", key);
          item.copy = sharper.image;
        }
      } finally {
        if (style === null) preview.removeAttribute("style");
        else preview.setAttribute("style", style);
      }
    }

    function updateOutline() {
      for (const item of document.querySelectorAll(".catalogue__list-item[data-source-level][data-id]")) {
        if (Number(item.dataset.sourceLevel) > 0) outline.add(item.dataset.id);
      }
    }

    function pendingOutline() {
      return [...outline].filter(id => !seenHeadings.has(id)).length;
    }

    function readTableRows(block, viewport) {
      for (const table of block.querySelectorAll("table.table")) {
        const id = table.closest(".docx-table-block")?.dataset.blockId;
        const { top: tableTop, height } = table.getBoundingClientRect();
        if (!id || !height) continue;
        if (!tableRowsById.has(id)) tableRowsById.set(id, new Map());
        const known = tableRowsById.get(id);
        for (const body of table.tBodies) {
          for (const row of body.rows) {
            const keys = [...row.cells].map(cell => cell.dataset.blockId).filter(Boolean);
            const key = row.dataset.blockId || row.getAttribute("aria-rowindex") || keys[0];
            const bounds = row.getBoundingClientRect();
            if (!key || !bounds.height || bounds.bottom < viewport.top - 150 ||
                bounds.top > viewport.bottom + 150) continue;
            const value = row.innerText.trim().length;
            if ((known.get(key)?.value ?? -1) >= value) continue;
            const stats = { images: 0, missingImages: 0 };
            const before = imageTasks.length;
            const copy = readNode(row, imageTasks, images, stats);
            if (!copy) continue;
            known.set(key, { offset: bounds.top - tableTop, value, copy, stats });
            if (before === imageTasks.length && !stats.images && !stats.missingImages &&
                !row.querySelector(".render-unit-wrapper, table")) {
              images.rows.set(row, copy);
            }
          }
        }
      }
    }

    function readWindow(top, retryKeys, mountedBlocks, readyBoards) {
      // Reuse captures only while this window's DOM and pixels are current.
      images.rows = new WeakMap();
      images.canvases = new WeakMap();
      const bottom = top + scroller.clientHeight;
      const viewport = scroller.getBoundingClientRect();
      const scrollerTop = viewport.top;
      const nearby = [];
      for (const block of root.querySelectorAll("[data-block-id]")) {
        const parentBlock = block.parentElement.closest("[data-block-id]");
        if (parentBlock && root.contains(parentBlock)) continue;
        const rect = block.getBoundingClientRect();
        const y = rect.top - scrollerTop + top;
        if (!rect.height) continue;
        const key = block.dataset.blockId;
        mountedBlocks?.add(key);
        if (y + rect.height < top - 250 || y > bottom + 250) continue;
        nearby.push(key);
        blockPositions.set(key, y);
        if (block.matches(".docx-base_refer-block")) {
          offlineEmbeds.set(key, "bitable");
        } else if (block.matches(".docx-isv-block") || block.matches(".docx-grid-block") &&
            block.querySelector(".docx-isv-block") &&
            !block.querySelector("[data-block-type]:not([data-block-type='isv'], [data-block-type='grid_column'])")) {
          offlineEmbeds.set(key, "component");
        }
        const previewPending = Boolean(block.querySelector(".docx-block-loading-visible"));
        const imageNodes = [...block.querySelectorAll("img")];
        const imageBlock = block.dataset.blockType === "image";
        const imagePending = imageBlock && !imageNodes.some(image => image.complete && image.naturalWidth);
        const upscaled = imageBlock && imageNodes.some(image => image.complete && image.naturalWidth &&
          image.naturalWidth < image.getBoundingClientRect().width * 0.9);
        const loaded = !previewPending && !imagePending;
        if (loaded) {
          loadedBlocks.add(key);
          pendingBlocks.delete(key);
        } else if (!loadedBlocks.has(key)) {
          pendingBlocks.add(key);
        }
        if (block.dataset.recordId && /^heading/.test(block.dataset.blockType || "") &&
            block.innerText.trim()) seenHeadings.add(block.dataset.recordId);
        const retry = retryKeys?.has(key);
        if (block.matches(".docx-sheet-block, [data-block-type='sheet']")) {
          const sheet = sheets.get(key) || {};
          if (!sheet.table) {
            const stats = { images: 0, missingImages: 0 };
            const table = structuredSheet(block, imageTasks, images, stats);
            if (table) {
              delete sheet.frame;
              Object.assign(sheet, { table, stats });
            } else {
              sheet.frame = captureSheet(block, viewport, sheet.frame, imageTasks);
            }
          }
          sheets.set(key, sheet);
          blocks.set(key, { y, tableRows: 0, stats: { images: 0, missingImages: 0 } });
          continue;
        }
        readTableRows(block, viewport);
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
            const pixels = imagePixels(child.querySelectorAll("img"));
            const previous = children.get(id);
            if (previous && (previous.score > score || previous.score === score && previous.pixels >= pixels)) continue;
            const stats = { images: 0, missingImages: 0 };
            const copy = readNode(child, imageTasks, images, stats, undefined, false, tableBodyStats);
            if (copy) children.set(id, { copy, score, pixels, offset: bounds.top - rect.top, stats });
          }
        }
        if (block.matches(".docx-table-block")) tablePositions.set(key, y);
        const tableRows = [...block.querySelectorAll("table.table")]
          .reduce((count, table) => count + table.rows.length + stickyRows(table).length, 0);
        const textLength = (block.textContent || "").trim().length;
        const mediaCount = [...block.querySelectorAll("img, canvas, svg, table")]
          .filter(node => !(node instanceof HTMLImageElement) || node.complete && node.naturalWidth).length;
        const pixels = imagePixels(imageNodes);
        const score = textLength + mediaCount * 500;
        const existing = blocks.get(key);
        const recovered = loaded && existing && !existing.loaded;
        const sharper = existing && pixels > existing.pixels && tableRows === existing.tableRows;
        if (existing && (existing.tableRows > tableRows ||
            !retry && !recovered && !sharper && existing.tableRows === tableRows && existing.score >= score)) continue;
        const stats = { images: 0, missingImages: 0 };
        const tasks = [];
        let copy;
        let boardBounds;
        let boardPixels;
        if (block.matches(".docx-whiteboard-block")) {
          whiteboards.add(key);
          const board = readyBoards?.get(key) || boardImage(block);
          if (board) {
            copy = board.image;
            boardBounds = board.bounds;
            boardPixels = board.pixels;
            tasks.push(board.ready.then(ready => bumpStats(stats, ready ? "images" : "missingImages")));
          }
        } else {
          copy = readNode(block, tasks, images, stats, block, false, tableBodyStats);
        }
        if (!copy) continue;
        const copiedWrappers = [...copy.querySelectorAll("[data-export-virtual]")];
        for (const [index, wrapper] of copiedWrappers.entries()) {
          wrapper.setAttribute("data-export-virtual", key + ":" + index);
          wrapper.replaceChildren();
        }
        copy.setAttribute("data-export-block", key);
        const candidate = { copy, y, score, stats, tableRows, loaded, boardBounds, boardPixels, pixels, upscaled };
        if (retry || sharper) {
          imageTasks.push(Promise.all(tasks).then(() => {
            const current = blocks.get(key);
            if (!current || tableRows > current.tableRows || tableRows === current.tableRows &&
                (loaded && !current.loaded || pixels > current.pixels && score >= current.score &&
                 stats.images >= current.stats.images && stats.missingImages <= current.stats.missingImages ||
                 stats.missingImages < current.stats.missingImages &&
                 stats.images >= current.stats.images && score >= current.score)) {
              blocks.set(key, candidate);
            }
          }));
        } else {
          blocks.set(key, candidate);
          for (const task of tasks) imageTasks.push(task);
        }
      }
      let next = null;
      for (const key of nearby.reverse()) {
        insertOrder(key, next);
        next = key;
      }
    }

    let firstPassChanged = false;
    const firstPassObserver = new MutationObserver(() => { firstPassChanged = true; });
    document.addEventListener("visibilitychange", visibilityChanged);
    try {
      if (openBoard) {
        await waitForVisible();
        openBoard.close.click();
        for (let attempt = 0; attempt < 5 && openBoard.viewer.matches(boardViewerSelector); attempt++) {
          await nextRender();
          if (!openBoard.viewer.isConnected) break;
        }
        restoreBoard = !document.querySelector(boardViewerSelector);
      }
      await scrollAndRender(0);
      const coverSource = document.querySelector(".doc-cover-image");
      const cover = coverSource && readNode(coverSource, imageTasks, images, frontStats);
      const headingCopy = readNode(heading, imageTasks, images, frontStats);
      if (cover) {
        const objectPosition = getComputedStyle(coverSource).objectPosition;
        cover.style.cssText = "display:block;width:100%;height:clamp(160px,20vh,240px);object-fit:cover";
        if (objectPosition) cover.style.objectPosition = objectPosition;
      }
      front.cover = cover;
      front.heading = headingCopy;
      const step = Math.max(100, Math.floor(scroller.clientHeight * 0.75));
      const firstExtent = scroller.scrollHeight;
      const mountedBlocks = new Set();
      let coveredEnd = 0;
      let firstPassSettled = false;
      firstPassObserver.observe(root, { childList: true, characterData: true, attributes: true, subtree: true });
      let lastSignature = "";
      let highestExtent = 0;
      for (let pass = 0; pass < 4 && activeNow() < deadline; pass++) {
        const reverse = pass % 2 === 1;
        let endSince = 0;
        let position = reverse ? scroller.scrollHeight : 0;
        while (activeNow() < deadline) {
          // The initial scroll for the title and cover already settled this window.
          if (pass || position) await scrollAndRender(position);
          const top = scroller.scrollTop;
          const bottom = top + scroller.clientHeight;
          const extent = scroller.scrollHeight;
          highestExtent = Math.max(highestExtent, extent);
          const viewport = scroller.getBoundingClientRect();
          const loading = [...root.querySelectorAll(".docx-block-loading-visible, [aria-busy='true']")]
            .some(node => {
              const bounds = node.getBoundingClientRect();
              return bounds.height && bounds.bottom > viewport.top && bounds.top < viewport.bottom &&
                getComputedStyle(node).visibility !== "hidden";
            });
          updateOutline();
          if (pass === 0) {
            if (top > coveredEnd + 3 || extent !== firstExtent || loading) firstPassChanged = true;
            coveredEnd = Math.max(coveredEnd, bottom);
          }
          await collectOriginalImages();
          readWindow(top, null, pass === 0 && !firstPassChanged ? mountedBlocks : null);
          // Let a batch finish before collecting more fallback canvases from later windows.
          if (imageTasks.length >= 32) {
            await Promise.all(imageTasks);
            imageTasks.length = 0;
          }
          const ratio = Math.min(1, bottom / extent);
          progress(Math.min(98, Math.round(25 * (pass + (reverse ? 1 - ratio : ratio)))));
          if (reverse && top < 3) break;
          if (!reverse && bottom >= extent - 3) {
            endSince ||= activeNow();
            const settled = activeNow() - endSince;
            if ((!loading && settled >= 1500) || settled >= 4500) {
              if (pass === 0) firstPassSettled = !loading;
              break;
            }
          } else {
            endSince = 0;
          }
          position = reverse ? Math.max(0, top - step) : top + step;
        }
        if (pass === 0) {
          firstPassChanged ||= firstPassObserver.takeRecords().length > 0;
          firstPassObserver.disconnect();
          // A settled, unchanged first pass can finish early after it captures all mounted blocks.
          // Recycled DOM, virtual children, and tables still need the reverse pass.
          if (firstPassSettled && !firstPassChanged && mountedBlocks.size &&
              !tablePositions.size && !sheets.size && !nested.size && !pendingOutline() &&
              !pendingBlocks.size && [...mountedBlocks].every(key => blocks.has(key))) {
            stable = true;
            break;
          }
        }
        const rows = [...tableRowsById.values()].reduce((count, table) => count + table.size, 0);
        const painted = [...sheets.values()].reduce((count, sheet) =>
          count + (sheet.table?.rows.length || sheet.frame?.coverage.reduce((sum, row) => sum + row, 0) || 0), 0);
        const signature = [Math.round(scroller.scrollHeight / 4), blocks.size, rows, painted, seenHeadings.size,
          [...nested.values()].reduce((count, children) => count + children.size, 0)].join(":");
        // Once document coverage settles, revisit loading blocks at their recorded positions.
        if (pass > 0 && signature === lastSignature && !pendingOutline() &&
            scroller.scrollHeight + scroller.clientHeight >= highestExtent) {
          stable = true;
          break;
        }
        lastSignature = signature;
      }
      scanFinished = performance.now();
      await Promise.all(imageTasks);
      imageTasks.length = 0;
      // Measure the retry budget in visible time, with the clock paused while the tab is hidden.
      const retryDeadline = activeNow() + 30000;
      for (let retryPass = 0; retryPass < 2 && activeNow() < retryDeadline; retryPass++) {
        const retryPositions = [...blockPositions].filter(([key]) => {
          const block = blocks.get(key);
          const sheet = sheets.get(key);
          return !block || block.loaded === false || pendingBlocks.has(key) || block.stats.missingImages || block.upscaled ||
            tablePositions.has(key) && !block.tableRows ||
            sheet && !sheet.table && !sheetCoverage(sheet.frame).painted;
        }).sort(([, a], [, b]) => a - b);
        if (!retryPositions.length) break;
        for (let i = 0; i < retryPositions.length && activeNow() < retryDeadline;) {
          const firstY = retryPositions[i][1];
          const height = scroller.clientHeight;
          const keys = new Set();
          // Retry nearby block starts in one view and leave room for each block to render.
          while (i < retryPositions.length && retryPositions[i][1] <= firstY + height / 2) {
            keys.add(retryPositions[i++][0]);
          }
          await scrollAndRender(firstY - height / 3);
          const decodes = [];
          for (const key of keys) {
            for (const image of liveBlock(key)?.querySelectorAll("img") || []) {
              if (!image.complete || !image.naturalWidth) decodes.push(image.decode());
            }
          }
          if (decodes.length) {
            const decodeWait = Math.max(0, Math.min(1500, retryDeadline - activeNow()));
            await Promise.race([
              Promise.allSettled(decodes),
              new Promise(resolve => setTimeout(resolve, decodeWait))
            ]);
          }
          await waitForVisible();
          const waitingBoards = new Set([...keys].filter(key => whiteboards.has(key) &&
            !blocks.get(key)?.copy?.getAttribute("src")));
          const readyBoards = new Map();
          if (waitingBoards.size) {
            // A mounted canvas can still be blank while Feishu paints the preview.
            await waitForBoard(() => {
              if (activeNow() >= retryDeadline) return true;
              for (const key of waitingBoards) {
                const block = liveBlock(key);
                const board = block && boardImage(block);
                if (!board) continue;
                readyBoards.set(key, board);
                waitingBoards.delete(key);
              }
              return waitingBoards.size === 0;
            });
          }
          await collectOriginalImages();
          readWindow(scroller.scrollTop, keys, null, readyBoards);
          if (imageTasks.length >= 32) {
            await Promise.all(imageTasks);
            imageTasks.length = 0;
          }
        }
        await Promise.all(imageTasks);
        imageTasks.length = 0;
      }
      retriesFinished = performance.now();
      // Redraw whiteboards after the scroll passes so those passes use the original layout.
      const boardDeadline = activeNow() + 30000;
      for (const [key, item] of blocks) {
        if (activeNow() >= boardDeadline) break;
        if (whiteboards.has(key) && item.copy?.tagName === "IMG") await sharpenBoard(key, item);
      }
      if (globalThis.chrome?.runtime?.sendMessage) {
        const embedDeadline = activeNow() + 20000;
        for (const [key, kind] of offlineEmbeds) {
          const item = blocks.get(key);
          if (activeNow() >= embedDeadline) break;
          if (!item?.copy || kind === "bitable" && !item.copy.hasAttribute("data-export-online-embed")) continue;
          try {
            const y = blockPositions.get(key);
            const replacement = kind === "bitable" ? await captureBitable(key, y) : await captureReview(key, y);
            if (!replacement) continue;
            const wrapper = document.createElement("div");
            wrapper.setAttribute("data-export-block", key);
            wrapper.append(replacement);
            item.copy = wrapper;
            if (kind === "component") item.stats.images++;
          } catch {
            // The original link remains available if a snapshot cannot be captured.
          }
        }
      }
      await waitForVisible();
    } finally {
      firstPassObserver.disconnect();
      document.removeEventListener("visibilitychange", visibilityChanged);
      scroller.scrollTo({ top: originalTop, behavior: "instant" });
      if (restoreBoard && root.isConnected) {
        for (let attempt = 0; attempt < 5 && !document.querySelector(boardViewerSelector); attempt++) {
          await nextRender();
          const preview = liveBlock(openBoard.key)?.querySelector(boardPreviewSelector);
          const canvas = preview?.querySelector(boardCanvasSelector);
          if (!canvas || document.querySelector(boardViewerSelector)) continue;
          showBoardViewer(canvas);
          break;
        }
      }
    }

    const assemblyStarted = performance.now();
    const rank = new Map();
    for (let node = orderHead, index = 0; node; node = node.next, index++) {
      rank.set(node.key, index);
    }
    const ordered = [...blocks.entries()].sort(([a, first], [b, second]) =>
      rank.has(a) && rank.has(b) ? rank.get(a) - rank.get(b) : first.y - second.y
    ).map(([, block]) => block);
    if (!ordered.length) throw new Error("正文未加载，请重试");
    const sheetIds = [...sheets.keys()].sort((a, b) => (rank.get(a) ?? Infinity) - (rank.get(b) ?? Infinity));
    const overrideKey = workbookOverride && sheetIds[workbookOverride.number - 1];
    if (workbookOverride && !overrideKey) {
      throw new Error("没有找到指定序号的嵌入电子表格，请核对页内序号");
    }
    let missingSheets = 0;
    let structuredSheets = 0;
    let imageSheets = 0;
    for (const [key, sheet] of sheets) {
      const item = blocks.get(key);
      item.copy = document.createElement("div");
      item.copy.setAttribute("data-export-block", key);
      // Try a structured table first and encode the composed canvas only for the image fallback.
      const coverage = !sheet.table && key !== overrideKey ? sheetCoverage(sheet.frame) : null;
      const canvas = coverage?.painted ? await composeSheet(sheet.frame) : null;
      delete sheet.frame;
      const model = key === overrideKey ? workbookOverride.model :
        (coverage?.complete && canvas ? globalThis.feishuSheetCanvas.fromCanvas(canvas) : null);
      const table = model ? globalThis.feishuSheetTable.toTable(model) : sheet.table;
      if (table) {
        item.copy.append(table);
        structuredSheets++;
        if (!model) item.stats = sheet.stats;
        if (model?.noCachedFormulas) {
          missingSheets++;
          const note = document.createElement("p");
          note.textContent = "工作表中有 " + model.noCachedFormulas + " 个公式单元格未保存计算结果。";
          item.copy.append(note);
        }
      } else {
        const { painted, complete } = coverage;
        let image;
        if (painted && canvas) {
          try { image = await sheetImage(canvas); } catch { /* Report an incomplete sheet. */ }
        }
        if (image) {
          item.copy.append(image);
          item.stats.images++;
          imageSheets++;
        }
        if (!complete || !image) missingSheets++;
        const note = document.createElement("p");
        note.textContent = complete && image ? "此电子表格以静态图片保存。" :
          "此电子表格未能确认完整采集，请对照在线原文。";
        item.copy.append(note);
      }
      if (canvas) canvas.width = 0;
    }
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
      for (const table of item.copy.querySelectorAll("[data-export-table]")) {
        const rows = [...(tableRowsById.get(table.getAttribute("data-export-table"))?.values() || [])];
        const body = table.tBodies[0];
        if (!body || table.tBodies.length !== 1 || rows.length < body.rows.length ||
            rows.reduce((sum, row) => sum + row.value, 0) < body.innerText.trim().length) {
          let restored = false;
          for (const row of [...table.rows]) {
            const fallback = images.rowFallbacks.get(row);
            if (!fallback) continue;
            row.replaceWith(fallback.cloneNode(true));
            restored = true;
          }
          if (restored) restoreGrid(table);
          continue;
        }
        const oldStats = tableBodyStats.get(body);
        if (oldStats) {
          item.stats.images -= oldStats.images;
          item.stats.missingImages -= oldStats.missingImages;
        }
        rows.sort((a, b) => a.offset - b.offset);
        body.replaceChildren(...rows.map(row => row.copy));
        for (const row of rows) {
          item.stats.images += row.stats.images;
          item.stats.missingImages += row.stats.missingImages;
        }
        restoreGrid(table);
      }
    }
    const missingImages = ordered.reduce((count, item) => count + item.stats.missingImages, frontStats.missingImages);
    const missingBlocks = [...blockPositions.keys()].filter(key =>
      !blocks.has(key) || pendingBlocks.has(key) || blocks.get(key).loaded === false).length;
    const missingHeadings = pendingOutline();
    const missingTables = [...tablePositions.keys()].filter(key => !blocks.get(key)?.tableRows).length;
    const diagnostics = [];
    if (!stable) diagnostics.push("正文扫描尚未稳定");
    if (missingHeadings) diagnostics.push(missingHeadings + " 个目录章节未读到");
    if (missingBlocks) diagnostics.push(missingBlocks + " 个区块未加载");
    if (missingTables) diagnostics.push(missingTables + " 张表格未加载");
    if (missingSheets) diagnostics.push(missingSheets + " 张电子表格未确认完整");
    if (missingImages) diagnostics.push(missingImages + " 张图片未内嵌");
    const incomplete = diagnostics.length > 0;
    const tables = ordered.reduce((count, item) => count + item.copy.querySelectorAll("table").length, 0);
    const onlineEmbeds = ordered.reduce((count, { copy }) => count +
      copy.querySelectorAll("[data-export-online-embed]").length +
      Number(copy.hasAttribute("data-export-online-embed")), 0);
    enableImageZoom(ordered);
    const rules = compactStyles(ordered, front);
    const head = '<!doctype html>\n<html lang="zh-CN"><head><meta charset="utf-8">' +
      '<meta name="viewport" content="width=device-width,initial-scale=1">' +
      '<meta name="generator" content="Feishu HTML Exporter ' + version + '">' +
      '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; ' +
      'img-src data:; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">' +
      '<title>' + escape(title) + '</title><style>' +
      'body{margin:0;background:#fff;color:#1f2329;font-family:system-ui,sans-serif}' +
      'main{box-sizing:content-box;margin:auto;padding:48px 24px;width:min(' + width + 'px,calc(100% - 48px));overflow-wrap:anywhere}' +
      'section{overflow-x:auto}img{max-width:100%}h1{font-size:32px;line-height:1.3;margin:0 0 24px}' +
      '[data-export-online-embed]{margin:8px 0;padding:12px;border:1px solid #d9dce1;border-radius:8px;color:#526071;overflow-wrap:anywhere}' +
      '[data-export-sheet-table]{border-collapse:collapse;table-layout:fixed;max-width:100%;margin:12px 0}' +
      '[data-export-sheet-table] td,[data-export-sheet-table] th{border:1px solid #9ca3af;padding:5px 8px;white-space:pre-wrap;text-align:center;vertical-align:middle}' +
      '[data-export-sheet-table] th{background:#f0f1f2;font-weight:600}' +
      '.export-zoom-wrap,.export-zoom-stage,.export-zoom{display:contents}' +
      '.export-zoom-toggle,.export-zoom-close{display:none}' +
      '.export-zoom>img{cursor:zoom-in}' +
      '.export-zoom-toggle:checked+.export-zoom-stage{display:flex;position:fixed;inset:0;z-index:9999;overflow:auto;padding:24px;background:rgba(0,0,0,.85);box-sizing:border-box}' +
      '.export-zoom-toggle:checked+.export-zoom-stage>.export-zoom{display:block;margin:auto;cursor:zoom-out}' +
      '.export-zoom-toggle:checked+.export-zoom-stage img{width:auto!important;height:auto!important;max-width:none!important;max-height:none!important;background:#fff;box-shadow:0 8px 32px rgba(0,0,0,.45)}' +
      '.export-zoom-toggle:checked+.export-zoom-stage>.export-zoom-close{display:flex;align-items:center;justify-content:center;position:fixed;top:16px;right:20px;width:36px;height:36px;border-radius:50%;background:rgba(32,33,36,.85);color:#fff;font-size:18px;cursor:pointer;z-index:10000}' +
      '@media print{.export-zoom-toggle:checked+.export-zoom-stage,.export-zoom-toggle:checked+.export-zoom-stage>.export-zoom{display:contents}.export-zoom-close{display:none!important}}';
    const bodyStart = '</style></head><body>' + (front.cover?.getAttribute("src") ? front.cover.outerHTML : "") +
      '<main>' + (front.heading?.textContent.trim() ? front.heading.outerHTML :
        '<h1>' + escape(title) + '</h1>') +
      (incomplete ? '<p role="alert">这份导出未能确认完整。已读取 ' + ordered.length + ' 个区块。' +
        escape(diagnostics.join("，")) + '。</p>' : '') + '<section>';
    images.entries.clear();
    images.originals.clear();
    memory?.add(-images.cachedBytes);
    nested.clear();
    tableRowsById.clear();
    const parts = [head];
    for (const rule of rules) parts.push(rule);
    parts.push(bodyStart);
    let chunkBytes = 0;
    for (const [index, item] of ordered.entries()) {
      if (index) parts.push("\n");
      const chunk = new Blob([item.copy.outerHTML]);
      parts.push(chunk);
      if (memory) {
        chunkBytes += chunk.size;
        memory.add(chunk.size);
      }
      item.copy = null;
    }
    parts.push('</section></main></body></html>');

    const blob = new Blob(parts, { type: "text/html;charset=utf-8" });
    // The output Blob represents the same payload as its chunks.
    memory?.add(blob.size - chunkBytes);
    return {
      blob,
      timings: {
        scanMs: scanFinished - started,
        imageWaitAndRetryMs: retriesFinished - scanFinished,
        whiteboardAndRestoreMs: assemblyStarted - retriesFinished,
        assemblyMs: performance.now() - assemblyStarted
      },
      title, blocks: ordered.length, incomplete, missingSheets, structuredSheets, imageSheets,
      missingHeadings, missingTables, pauses,
      missingBlocks,
      images: ordered.reduce((count, item) => count + item.stats.images, frontStats.images),
      missingImages,
      tables, onlineEmbeds
    };
  }

  const heapLabel = "共享 JS 堆（含飞书页面）";
  const formatHeap = bytes => bytes === null ? "不可用" : (bytes / 1048576).toFixed(1) + " MiB";
  let busy = false;
  let exportStatus;

  async function download(workbookOverride) {
    if (busy) return;
    busy = true;
    const started = performance.now();
    exportStatus?.remove();
    const status = document.createElement("div");
    status.setAttribute("data-feishu-export-status", "");
    status.style.cssText = "position:fixed;bottom:24px;right:24px;z-index:2147483647;" +
      "max-width:calc(100vw - 48px);box-sizing:border-box;padding:12px 16px;" +
      "border-radius:8px;color:white;background:#202124;font:14px system-ui";
    const message = document.createElement("div");
    message.setAttribute("role", "status");
    message.textContent = "正在读取正文…";
    const memory = document.createElement("div");
    memory.style.cssText = "margin-top:6px;font-size:13px;font-variant-numeric:tabular-nums";
    const estimate = document.createElement("div");
    estimate.style.cssText = memory.style.cssText;
    estimate.title = "仅包含图片缓存、图片回退画布和 HTML Blob 的逻辑大小";
    const elapsed = document.createElement("div");
    elapsed.style.cssText = memory.style.cssText;
    const close = document.createElement("button");
    close.type = "button";
    close.textContent = "关闭";
    close.hidden = true;
    close.style.marginTop = "8px";
    function dismissStatus() {
      status.remove();
      if (exportStatus === status) exportStatus = null;
    }
    close.addEventListener("click", dismissStatus);
    status.append(message, memory, estimate, elapsed, close);
    document.body.append(status);
    exportStatus = status;

    let peak = null;
    const buffers = {
      bytes: 0,
      peak: 0,
      add(bytes) {
        this.bytes += bytes;
        this.peak = Math.max(this.peak, this.bytes);
      }
    };
    function updateStatus(finished = false) {
      const seconds = ((performance.now() - started) / 1000).toFixed(1);
      elapsed.textContent = (finished ? "本次导出耗时 " : "已用时 ") + seconds + " 秒";
      const bytes = performance.memory?.usedJSHeapSize;
      const current = Number.isFinite(bytes) && bytes >= 0 ? bytes : null;
      if (current !== null) peak = Math.max(peak ?? 0, current);
      const reading = heapLabel + " · " + (finished ? "结束时 " : "当前 ") + formatHeap(current) +
        " · 采样峰值 " + formatHeap(peak);
      if (memory.textContent !== reading) memory.textContent = reading;
      const estimateReading = "导出器缓冲区估算（部分） · " +
        (finished ? "结束时 " : "当前 ") + formatHeap(buffers.bytes) +
        " · 峰值 " + formatHeap(buffers.peak);
      if (estimate.textContent !== estimateReading) estimate.textContent = estimateReading;
    }

    updateStatus();
    const statusTimer = setInterval(updateStatus, 1000);
    try {
      const result = await capture(percent => {
        message.textContent = percent === null ? "已暂停，请回到当前飞书标签页继续导出" :
          "正在读取正文… " + percent + "%";
      }, workbookOverride, buffers);
      const url = URL.createObjectURL(result.blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = downloadFilename(result.title, result.incomplete);
      document.body.append(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
      const warnings = [];
      if (result.missingBlocks) warnings.push(result.missingBlocks + " 个正文区块未加载");
      if (result.missingImages) warnings.push(result.missingImages + " 张图片无法内嵌");
      if (result.missingTables) warnings.push(result.missingTables + " 张表格未加载");
      if (result.missingSheets) warnings.push(result.missingSheets + " 张电子表格未确认完整");
      if (result.missingHeadings) warnings.push(result.missingHeadings + " 个目录章节未加载");
      if (result.incomplete && !warnings.length) warnings.push("正文采集结果尚未稳定");
      if (result.imageSheets) warnings.push(result.imageSheets + " 张电子表格以图片保存");
      if (result.onlineEmbeds) warnings.push(result.onlineEmbeds + " 处嵌入内容需在线查看");
      message.textContent = ["已下载 HTML", ...warnings].join("，");
    } catch (error) {
      message.textContent = "导出失败：" + error.message;
    } finally {
      clearInterval(statusTimer);
      updateStatus(true);
      close.hidden = false;
      setTimeout(dismissStatus, 5000);
      busy = false;
    }
  }

  globalThis.feishuHtmlExporter = { version, capture, download, downloadFilename };
})();
