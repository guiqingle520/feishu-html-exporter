chrome.action.onClicked.addListener(async ({ id, url }) => {
  if (!id) return;
  try {
    const page = new URL(url);
    if (!/(^|\.)(feishu\.cn|larksuite\.com)$/.test(page.hostname) ||
        !/^\/(wiki|docx)\//.test(page.pathname)) {
      throw new Error("请先打开飞书 Wiki 或新版云文档");
    }
    await chrome.scripting.executeScript({ target: { tabId: id }, files: ["exporter.js"] });
    await chrome.scripting.executeScript({
      target: { tabId: id },
      func: () => { void globalThis.feishuHtmlExporter.download(); }
    });
  } catch (error) {
    await chrome.action.setBadgeText({ tabId: id, text: "!" });
    await chrome.action.setTitle({ tabId: id, title: error.message });
  }
});
