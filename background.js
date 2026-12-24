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

chrome.runtime.onMessage.addListener((request, sender, respond) => {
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
