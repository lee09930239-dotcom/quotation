# 給 Gemini 的規則（quotation）

- 只改這次任務需要的地方，不要重排、重新格式化沒動到的程式碼。
- 一次只改指定的函式或區塊；不要整份檔案重寫（輸出太長會被截斷，檔案會壞掉）。
- 不要寫死任何人名、公司內部資料或金鑰。GAS 的金鑰一律放「指令碼屬性」（PropertiesService）。
- 改了畫面或行為時，把該工具的版本號加一（找檔案裡的版本號，例如 VERSION、BUILD、version.json）。
- 不要改 `.github/` 底下的檔案。
- 改完用一兩句繁體中文說明改了什麼。

## 這個 repo
- 報價單網頁：`index.html`（畫面）、`engine.js`（計算），版號在 `version.json`。
