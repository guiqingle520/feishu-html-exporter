const file = document.querySelector("#file");
const sheets = document.querySelector("#sheet");
const status = document.querySelector("#status");
const submit = document.querySelector("#submit");
const target = new URLSearchParams(location.search);
let workbookData;

file.addEventListener("change", async () => {
  workbookData = null;
  sheets.replaceChildren();
  sheets.disabled = submit.disabled = true;
  status.textContent = "";
  const input = file.files[0];
  if (!input) return;
  try {
    if (!/\.xlsx$/i.test(input.name) || input.size > 15 * 1024 * 1024) {
      throw new Error("请选择不超过 15 MB 的 XLSX 文件");
    }
    status.textContent = "正在读取工作簿…";
    const data = await input.arrayBuffer();
    if (file.files[0] !== input) return;
    const workbook = XLSX.read(data, { type: "array", bookSheets: true });
    for (const [index, name] of workbook.SheetNames.entries()) {
      sheets.add(new Option(name, String(index)));
    }
    if (!sheets.length) throw new Error("工作簿没有可选的工作表");
    workbookData = data;
    sheets.disabled = submit.disabled = false;
    status.textContent = "";
  } catch (error) {
    status.textContent = "读取失败：" + error.message;
  }
});

document.querySelector("#form").addEventListener("submit", async event => {
  event.preventDefault();
  if (!workbookData || submit.disabled) return;
  submit.disabled = true;
  try {
    const tabId = Number(target.get("tab"));
    const source = target.get("source");
    if (!Number.isInteger(tabId) || tabId < 1 || !source) throw new Error("找不到原飞书标签页");
    const workbook = XLSX.read(workbookData, {
      type: "array", sheets: [Number(sheets.value)], cellStyles: true, cellHTML: false
    });
    const sheet = workbook.Sheets[workbook.SheetNames[Number(sheets.value)]];
    const model = feishuSheetTable.fromWorksheet(sheet, XLSX.utils, document.querySelector("#headers").checked);
    status.textContent = "正在开始导出…";
    const result = await chrome.runtime.sendMessage({
      type: "export-with-workbook", tabId, source,
      workbook: { number: Number(document.querySelector("#position").value), model }
    });
    if (!result?.ok) throw new Error(result?.error || "无法启动导出");
    window.close();
  } catch (error) {
    status.textContent = "导出失败：" + error.message;
    submit.disabled = false;
  }
});
