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
      ["export-capture-viewport", "export-bitable-paint"].includes(request?.type)) {
    const capture = async () => {
      requireDocument({ id: sender.tab.id, url: sender.url });
      if (request.type === "export-capture-viewport") return captureExportViewport(sender);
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
