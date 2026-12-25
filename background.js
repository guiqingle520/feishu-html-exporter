const importMenu = "import-xlsx";
const defaultActionTitle = "下载当前文档为 HTML";

function requireDocument(tab) {
  const page = new URL(tab?.url || "about:blank");
  if (!tab?.id || !/(^|\.)(feishu\.cn|larksuite\.com)$/.test(page.hostname) ||
      !/^\/(wiki|docx)\//.test(page.pathname)) {
    throw new Error("请先打开飞书 Wiki 或新版云文档");
  }
}

async function startExport(tab, workbookOverride, expectedUrl) {
  requireDocument(tab);
  if (expectedUrl && tab.url.split("#")[0] !== expectedUrl.split("#")[0]) {
    throw new Error("原飞书标签页已切换文档，请重新打开 XLSX 导出窗口");
  }
  const target = { tabId: tab.id };
  const [injection] = await chrome.scripting.executeScript({
    target, files: ["sheet-table.js", "sheet-canvas.js", "capture-media.js", "exporter.js"]
  });
  await chrome.scripting.executeScript({
    target: { tabId: tab.id, documentIds: [injection.documentId] },
    args: [workbookOverride || null, expectedUrl || null],
    func: (override, url) => {
      if (url && location.href.split("#")[0] !== url.split("#")[0]) {
        throw new Error("原飞书标签页已切换文档");
      }
      void globalThis.feishuHtmlExporter.download(override);
    }
  });
  await chrome.action.setBadgeText({ tabId: tab.id, text: "" });
  await chrome.action.setTitle({ tabId: tab.id, title: defaultActionTitle });
}

async function showActionError(id, error) {
  if (id) {
    await chrome.action.setBadgeText({ tabId: id, text: "!" });
    await chrome.action.setTitle({ tabId: id, title: error.message });
  }
}

chrome.action.onClicked.addListener(tab => {
  startExport(tab).catch(error => showActionError(tab.id, error));
});

chrome.runtime.onInstalled.addListener(() => {
  chrome.contextMenus.removeAll(() => {
    chrome.contextMenus.create({
      id: importMenu, title: "选用 XLSX 工作表后导出", contexts: ["action"]
    });
  });
});

chrome.contextMenus.onClicked.addListener(async (info, tab) => {
  if (info.menuItemId !== importMenu) return;
  try {
    requireDocument(tab);
    const url = new URL(chrome.runtime.getURL("import.html"));
    url.searchParams.set("tab", tab.id);
    url.searchParams.set("source", tab.url.split("#")[0]);
    await chrome.windows.create({ url: url.href, type: "popup", width: 520, height: 455 });
  } catch (error) {
    await showActionError(tab?.id, error);
  }
});

function readBitablePaint(key, start) {
  // Run in the page world so the editor's Canvas calls are visible.
  const slot = Symbol.for("feishuHtmlExporter.bitablePaint");
  if (!start) return globalThis[slot]?.stop() ?? [];
  globalThis[slot]?.stop();
  const selector = '.docx-base_refer-block[data-block-id="' + CSS.escape(key) + '"]';
  const prototype = CanvasRenderingContext2D.prototype;
  const original = prototype.fillText;
  const paints = new Map();
  const replacement = function (text, x, y) {
    if (typeof text === "string" && this.canvas.clientWidth && this.canvas.closest(selector)) {
      let entries = paints.get(this.canvas);
      if (!entries) paints.set(this.canvas, entries = new Map());
      if (entries.size < 6000 && text.length <= 4000) {
        const matrix = this.getTransform();
        const px = Math.round(matrix.a * x + matrix.c * y + matrix.e);
        const py = Math.round(matrix.b * x + matrix.d * y + matrix.f);
        const originY = Math.round(matrix.f);
        entries.set(px + ":" + py, { text, x: px, y: py, originX: Math.round(matrix.e), originY });
      }
    }
    return Reflect.apply(original, this, arguments);
  };
  function stop() {
    clearTimeout(timeout);
    if (prototype.fillText === replacement) prototype.fillText = original;
    delete globalThis[slot];
    const canvases = [...paints].filter(([canvas]) => canvas.isConnected);
    canvases.sort((a, b) => b[1].size - a[1].size);
    return [...(canvases[0]?.[1].values() ?? [])];
  }
  const timeout = setTimeout(stop, 6500);
  globalThis[slot] = { stop };
  prototype.fillText = replacement;
  return true;
}

async function readOriginalImageSources(keys) {
  const findFiber = element => {
    const name = Object.keys(element).find(key =>
      key.startsWith("__reactFiber$") || key.startsWith("__reactInternalInstance$"));
    return name ? element[name] : null;
  };
  const findImageInstance = (block, img) => {
    const recordId = block.dataset.recordId;
    for (const start of [img, block.querySelector(".image-block"), block].filter(Boolean)) {
      let fiber = findFiber(start);
      for (let hops = 0; fiber && hops < 50; hops++, fiber = fiber.return) {
        const instance = fiber.stateNode;
        if (typeof instance !== "object" || instance === null || !instance.snapshot?.image?.token) continue;
        if (recordId && instance.record?.id && instance.record.id !== recordId) continue;
        return instance;
      }
    }
    return null;
  };
  const results = Object.create(null);
  const deferred = [];
  for (const key of keys) {
    const block = document.querySelector('.docx-image-block[data-block-id="' + CSS.escape(key) + '"]');
    const img = block?.querySelector("img");
    if (!img || !img.complete || !img.naturalWidth || !img.naturalHeight) continue;
    const instance = findImageInstance(block, img);
    if (!instance) {
      results[key] = { full: false, url: null, width: 0, height: 0, mimeType: "" };
      continue;
    }
    const meta = instance.snapshot.image;
    const width = Number(meta.width) || 0;
    const height = Number(meta.height) || 0;
    const mimeType = typeof meta.mimeType === "string" ? meta.mimeType : "";
    if (width > 0 && height > 0 && img.naturalWidth >= width && img.naturalHeight >= height) {
      results[key] = { full: true, width, height, mimeType };
      continue;
    }
    let url = "";
    try {
      if (typeof instance.imgSrcLoader?.getBaseDriveOriginSrc === "function") {
        url = instance.imgSrcLoader.getBaseDriveOriginSrc() || "";
      }
    } catch {
      url = "";
    }
    results[key] = {
      full: false,
      url: typeof url === "string" && /^(https?:|blob:)/i.test(url) ? url : null,
      width,
      height,
      mimeType
    };
    if (!results[key].url && typeof instance.getOriginalImageSrc === "function") {
      deferred.push({ key, instance });
    }
  }
  if (deferred.length) {
    let next = 0;
    let expired = false;
    let timer;
    const deadline = new Promise(resolve => {
      timer = setTimeout(() => { expired = true; resolve(); }, 1500);
    });
    const worker = async () => {
      while (!expired && next < deferred.length) {
        const { key, instance } = deferred[next++];
        try {
          const url = await instance.getOriginalImageSrc(false);
          if (!expired && typeof url === "string") results[key].url = url;
        } catch {
          // Keep the inline image when the editor cannot supply an original.
        }
      }
    };
    await Promise.race([Promise.all(Array.from({ length: Math.min(4, deferred.length) }, worker)), deadline]);
    clearTimeout(timer);
  }
  return results;
}

async function renderWhiteboardImage(key) {
  try {
    const block = document.querySelector('.docx-whiteboard-block[data-block-id="' + CSS.escape(key) + '"]');
    if (!block) return null;
    const findFiber = element => {
      const name = Object.keys(element).find(prop =>
        prop.startsWith("__reactFiber$") || prop.startsWith("__reactInternalInstance$"));
      return name ? element[name] : null;
    };
    const isUsableProxy = proxy =>
      typeof proxy?.app?.api?.getNodesBounds === "function" &&
      typeof proxy.app.api.getImageOffscreenCanvas === "function";
    const readProxy = fiber => {
      const value = fiber.memoizedProps?.value;
      if (typeof value?.getAppProxy === "function" && (!value.hasAppProxy || value.hasAppProxy())) {
        const proxy = value.getAppProxy();
        if (isUsableProxy(proxy)) return proxy;
      }
      const blockProxy = fiber.memoizedProps?.block?.appProxy;
      if (isUsableProxy(blockProxy)) return blockProxy;
      const nodeProxy = fiber.stateNode?.appProxy;
      if (isUsableProxy(nodeProxy)) return nodeProxy;
      const env = fiber.stateNode?.appEnv;
      if (typeof env?.getAppProxy === "function" && (!env.hasAppProxy || env.hasAppProxy())) {
        const proxy = env.getAppProxy();
        if (isUsableProxy(proxy)) return proxy;
      }
      return null;
    };
    const container = block.querySelector(".whiteboard-view-container:not(.is-fullscreen)");
    let appProxy = null;
    for (const start of [block.querySelector("canvas.whiteboad-x-normal-canvas"), container, block].filter(Boolean)) {
      let fiber = findFiber(start);
      for (let hops = 0; fiber && hops < 80; hops++, fiber = fiber.return) {
        appProxy = readProxy(fiber);
        if (appProxy) break;
      }
      if (appProxy) break;
    }
    if (!appProxy) return null;
    const { api, renderManager } = appProxy.app;
    const raw = api.getNodesBounds();
    if (!raw || !Number.isFinite(raw.minX) || !Number.isFinite(raw.maxX) ||
        !Number.isFinite(raw.minY) || !Number.isFinite(raw.maxY) ||
        raw.maxX <= raw.minX || raw.maxY <= raw.minY) {
      return null;
    }
    const bounds = { minX: raw.minX - 24, maxX: raw.maxX + 24, minY: raw.minY - 24, maxY: raw.maxY + 24 };
    const bw = bounds.maxX - bounds.minX;
    const bh = bounds.maxY - bounds.minY;
    const maxPixels = 24000000;
    const maxSide = 10000;
    let scale = Math.min(3, maxSide / Math.max(bw, bh), Math.sqrt(maxPixels / (bw * bh)));
    if (typeof renderManager?.imageWorker?.getValidScale === "function") {
      const valid = renderManager.imageWorker.getValidScale(bounds, scale);
      if (Number.isFinite(valid) && valid > 0) scale = Math.min(scale, valid);
    }
    if (!Number.isFinite(scale) || scale <= 0) return null;
    const computedBg = getComputedStyle(container || block).backgroundColor || "";
    const transparent = !computedBg || computedBg === "transparent" ||
      /^rgba\([^,]+,[^,]+,[^,]+,\s*0(?:\.0+)?\s*\)$/i.test(computedBg);
    const dark = document.documentElement.getAttribute("theme-mode") === "dark" ||
      document.body?.getAttribute("theme-mode") === "dark";
    const bgColor = transparent ? (dark ? "#1A1A1A" : "#ffffff") : computedBg;
    const canvas = api.getImageOffscreenCanvas(bounds, scale, bgColor);
    try {
      if (!canvas || canvas.width <= 0 || canvas.height <= 0 || canvas.width * canvas.height > 24500000) {
        return null;
      }
      const probe = document.createElement("canvas");
      try {
        probe.width = 64;
        probe.height = 64;
        const pctx = probe.getContext("2d");
        pctx.drawImage(canvas, 0, 0, 64, 64);
        const pixels = new Uint32Array(pctx.getImageData(0, 0, 64, 64).data.buffer);
        const first = pixels[0];
        let varied = false;
        for (let i = 1; i < pixels.length; i++) {
          if (pixels[i] !== first && (pixels[i] >>> 24) > 0) {
            varied = true;
            break;
          }
        }
        if (!varied) return null;
      } finally {
        probe.width = 0;
      }
      const blob = await new Promise(resolve => canvas.toBlob(resolve, "image/png"));
      if (!blob) return null;
      const data = await new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(reader.result);
        reader.onerror = () => reject(reader.error);
        reader.readAsDataURL(blob);
      });
      return typeof data === "string" && data.startsWith("data:image/png;")
        ? {
            data,
            contentWidth: (raw.maxX - raw.minX) * canvas.width / bw,
            contentHeight: (raw.maxY - raw.minY) * canvas.height / bh
          }
        : null;
    } finally {
      if (canvas) canvas.width = 0;
    }
  } catch {
    return null;
  }
}

async function captureExportViewport(sender) {
  const { id, windowId } = sender.tab;
  const isCurrent = async () => {
    const tab = await chrome.tabs.get(id);
    return tab.active && tab.windowId === windowId && tab.url === sender.url;
  };
  let switched = false;
  const activated = event => { if (event.windowId === windowId) switched = true; };
  chrome.tabs.onActivated.addListener(activated);
  try {
    if (!await isCurrent() || switched) return null;
    const image = await chrome.tabs.captureVisibleTab(windowId, { format: "png" });
    return await isCurrent() && !switched ? image : null;
  } finally {
    chrome.tabs.onActivated.removeListener(activated);
  }
}

chrome.runtime.onMessage.addListener((request, sender, respond) => {
  if (sender.id === chrome.runtime.id && sender.tab && sender.frameId === 0 && sender.documentId &&
      ["export-capture-viewport", "export-bitable-paint", "export-image-sources", "export-whiteboard-image"]
        .includes(request?.type)) {
    const capture = async () => {
      requireDocument({ id: sender.tab.id, url: sender.url });
      if (request.type === "export-capture-viewport") return captureExportViewport(sender);
      if (request.type === "export-image-sources") {
        if (!Array.isArray(request.keys) || !request.keys.length || request.keys.length > 128 ||
            !request.keys.every(k => typeof k === "string" && k.length > 0 && k.length <= 160)) return null;
        const [result] = await chrome.scripting.executeScript({
          target: { tabId: sender.tab.id, documentIds: [sender.documentId] },
          world: "MAIN", func: readOriginalImageSources, args: [request.keys]
        });
        return result?.result;
      }
      if (request.type === "export-whiteboard-image") {
        if (typeof request.key !== "string" || !request.key.length || request.key.length > 160) return null;
        const [result] = await chrome.scripting.executeScript({
          target: { tabId: sender.tab.id, documentIds: [sender.documentId] },
          world: "MAIN", func: renderWhiteboardImage, args: [request.key]
        });
        return result?.result;
      }
      if (typeof request.key !== "string" || request.key.length > 160) return null;
      const [result] = await chrome.scripting.executeScript({
        target: { tabId: sender.tab.id, documentIds: [sender.documentId] },
        world: "MAIN", func: readBitablePaint, args: [request.key, request.start === true]
      });
      return result?.result;
    };
    capture().then(result => respond({ result }), () => respond({ result: null }));
    return true;
  }
  if (sender.id !== chrome.runtime.id || !sender.url?.startsWith(chrome.runtime.getURL("import.html?")) ||
      request?.type !== "export-with-workbook") return;
  const run = async () => {
    const tab = await chrome.tabs.get(request.tabId);
    await chrome.tabs.update(tab.id, { active: true });
    await chrome.windows.update(tab.windowId, { focused: true });
    await startExport(tab, request.workbook, request.source);
  };
  run().then(() => respond({ ok: true }), error => respond({ error: error.message }));
  return true;
});
