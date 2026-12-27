---
name: han-ji-piau-pian-tiau
description: >-
  Proofread, audit, or generate Taiwanese Hokkien (河洛文讀／台羅拼音) tone sandhi (變調)
  annotations in structured Excel workbooks (漢字注音 / 漢字注音【標變調】 / 漢字注音【AI標變調】).
  Use when the user asks to: (1) check, proofread, verify, or annotate Hokkien tone sandhi
  (變調) in an existing sandhi sheet with red highlights and Excel threaded comments (【註解】),
  or (2) generate an initial 漢字注音【AI標變調】 worksheet directly from a base-tone 漢字注音
  worksheet using Style B (gray/white fills + yellow advisory highlights with threaded comments).
---

# 漢字標變調校對標準（han-ji-piau-pian-tiau）

本技能確立「河洛文讀注音（台羅拼音）」Excel 活頁簿之**標變調檢核標準與作業流程**。所有校對作業皆採「**程式確定性檢核 → 語言學與體例審視 → 非破壞性紅底＋Excel【註解】標記 → 視覺驗證**」四階段執行，確保零公式失誤、不盲改作者原檔、且不誤判合理吟誦節奏。

---

## 工作表與儲存格規格

1. **工作表分工**：
   - `漢字注音`：**全本調**標注（由 `Piau-Im` 的 `a100.py` + `a300.py` 產出，Row `r+1` 可為調符本調或上標本調）；**不**做變調檢核，僅作為本調對照或「模式二」之生成來源。
   - `漢字注音【標變調】` / `漢字注音【標變調模版】`：人工已標變調工作表（適用**模式一：校對模式**）。
   - `漢字注音【AI標變調】`：由 AI 依 `漢字注音` 自動產製的初版標變調工作表（適用**模式二：AI 初版製作模式**）。
2. **儲存格座標（欄 `D:R`，每 4 列一組）**：
   - 第 `r - 1` 列（`4, 8, 12, ...`）：台語音標（TLPA 數字本調，如 `tai7`、`hak8`、`gak8`）。
   - 第 `r` 列（`5, 9, 13, ...`）：**【漢字儲存格】**。
     - **白色／無填滿**：該字讀**本調**。
     - **灰色（`#FFE8E8E8`）**：該字讀**變調**。
     - **黃色（`#FFFFEB9C`）**（方式 B 待確認標記）：誦讀節奏有彈性，或本調／破音字疑似有誤，附【註解】待作者終審。
     - **紅色（`#FFFF6B6B`）**（校對錯誤標記）：明確錯誤，附【註解】說明修正建議。
   - 第 `r + 1` 列（`6, 10, 14, ...`）：**【漢字標音儲存格】**（變調工作表統一採台羅拼音上標調號，本調如 `gak⁸`，變調如 `gak⁸⁻⁴`）。

---

## 模式一：既有變調表校對流程（四步驟）

### 步驟一：執行程式確定性檢核（必做）

執行 [audit_sandhi.ps1](./scripts/audit_sandhi.ps1)，對目標工作表進行 100% 機械檢核：

```powershell
& "$env:USERPROFILE\.gemini\config\skills\han-ji-piau-pian-tiau\scripts\audit_sandhi.ps1" `
  -WorkbookPath "<Excel絕對路徑>" `
  -SheetName "漢字注音【標變調】"
```

腳本會自動輸出並檢查：
1. **底色 ↔ 標音一致性**：灰底必含變調連字號 `⁻`，白底必不含 `⁻`。
2. **標點前誤標變調**：緊接標點符號或全篇末字卻標為灰底／變調者。
3. **本調一致性**：第 `r - 1` 列數字調號、第 `r + 1` 列原調上標，以及 `漢字注音` 工作表本調是否一致。
4. **變調公式算術**（自動區分 `-p/-t/-k` 與 `-h` 喉塞音入聲）：
   - 舒聲：`1→7`、`2→1`、`3→2`、`5→7`、`7→3`
   - 塞音入聲（`-p/-t/-k`）：`4→8`、`8→4`
   - 喉塞音入聲（`-h`）：`4→2`、`8→3`
5. **全文句讀總覽、全部句內白格停頓點清單、以及唯一 `(漢字, 本調)` 清單**。

### 步驟二：依體例規範進行語言學審視

審視前**必須**閱讀 [sandhi-style-guide.md](./references/sandhi-style-guide.md)，並逐行檢查以下四類項目：

1. **明確漏標變調（該變未變）**：動賓切斷、虛詞（`於/以/自/為/而/之/所/其/則/皆`）讀本調、實讀句尾助詞（`者/矣/也`）前字漏變、平行句式前後矛盾。
2. **明確過度變調（不該變卻變）**：完整主語名詞組尾（如 `……者｜謂語`、`致知｜在格物`）、前分句尾（如 `物格｜而後`）、介賓短語尾（如 `自天子｜以至於`、`以修身｜為本`）誤標變調。
3. **本調有誤連帶致變調值錯誤**：核對唯一 `(漢字, 本調)` 清單與參考文件中的易錯字表（必要時查詢教育部《臺灣台語常用詞辭典》確認文讀調類，不可憑記憶臆測）。
4. **嚴格區分「明確錯誤」與「核准體例彈性」**：
   - 凡符合 [sandhi-style-guide.md](./references/sandhi-style-guide.md) 所列之合理吟誦節奏（如四字句 2+2「大學｜之道」、五字句 3+2「定而后｜能靜」、單字主語接「有」連讀），**一律不判定為錯誤、不塗紅**，僅於文字報告中簡要說明即可。

### 步驟三：非破壞性紅底標記＋添加 Excel【註解】

- **嚴禁覆寫使用者原檔**：一律複製出新檔（建議檔名：`<原檔名>_校對.xlsx`）。
- 若有明確錯誤，將錯誤清單寫成 UTF-8 JSON 檔（陣列元素為 `{"Ref":"L37","Text":"...","Color":"red"}`），並執行 [annotate_sandhi.ps1](./scripts/annotate_sandhi.ps1)：

```powershell
& "$env:USERPROFILE\.gemini\config\skills\han-ji-piau-pian-tiau\scripts\annotate_sandhi.ps1" `
  -SourcePath "<原Excel絕對路徑>" `
  -OutputPath "<輸出Excel絕對路徑>" `
  -IssuesJsonPath "<錯誤清單JSON路徑>" `
  -SheetName "漢字注音【標變調】"
```

腳本規範：
- 針對【漢字儲存格】複製既有樣式後改塗**紅底 `#FFFF6B6B`**（保留字型、字級、對齊與框線）。
- 一律使用新版 Excel **【註解】（Threaded Comments）**，**不可**僅寫舊版【附註】（Notes）；作者顯示名稱預設為 `Antigravity 校對`。
- 寫入後自動驗證全部 OOXML 檔案格式正確（UTF-8 無 BOM、無 XML 宣告重複）。

### 步驟四：視覺驗證與精簡回報

1. 使用 `read_file`（`SpreadsheetOptions` 同時開啟 `data` 與 `visual`）抽查已標紅的列區間，確認紅底與【註解】正確渲染且未破壞版面。
2. 以繁體中文回覆，內容包含：
   - **檢核總覽**（總漢字數、灰／白格數、機械檢核項目是否全數通過）。
   - **明確錯誤清單表**（座標、漢字、句脈、目前標音、問題與建議修正）。
   - **合理體例說明（未塗紅）**及跨工作表同步提醒（如 `SRT漢字注音` 是否尚留舊版）。
   - **可點擊的輸出檔案 `file://` 連結**。

---

## 模式二：由《漢字注音》自動製作初版《漢字注音【AI標變調】》（方式 B）

當使用者交付已由 `a100.py` + `a300.py` 完成本調標音的活頁簿（內含 `漢字注音` 工作表），請求代為製作初版變調表時，依下列四步驟執行：

### 步驟一：萃取全文與本調資料
執行 [audit_sandhi.ps1](./scripts/audit_sandhi.ps1)（`-SheetName "漢字注音"`）取得所有【漢字儲存格】座標、TLPA 本調、台羅拼寫與唯一 `(漢字, 本調)` 清單。

### 步驟二：AI 依體例切分變調組並篩查存疑字（方式 B）
先閱讀 [sandhi-style-guide.md](./references/sandhi-style-guide.md)，逐句標定：
1. **`sandhiRefs`**：所有應讀變調之【漢字儲存格】座標清單（將自動塗**灰底 `#FFE8E8E8`** 並由腳本轉寫為上標變調如 `gak⁸⁻⁴`）。
2. **`advisory`**（方式 B **黃底 `#FFFFEB9C`＋Excel【註解】**）：僅標記兩類需作者終審之字格：
   - **本調／破音字存疑**（如依語義疑似應改讀破音字或另一調類；註解中載明目前本調與建議核對方向）。
   - **漢文吟誦節奏有明顯雙解**（如四字 2+2 vs 連讀、五字 2+3 vs 3+2、句中主謂停頓彈性；先依最自然讀法填入 `IsSandhi`，註解說明兩種讀法供作者決斷）。
   - *原則*：克制標黃數量，只標真正值得作者留意處，避免整片黃底增加複審負擔。

### 步驟三：呼叫腳本生成《漢字注音【AI標變調】》並自檢
1. 將 `sandhiRefs` 與 `advisory` 存為 UTF-8 JSON 檔，執行 [generate_sandhi_sheet.ps1](./scripts/generate_sandhi_sheet.ps1)：

```powershell
& "$env:USERPROFILE\.gemini\config\skills\han-ji-piau-pian-tiau\scripts\generate_sandhi_sheet.ps1" `
  -SourcePath "<原Excel絕對路徑>" `
  -OutputPath "<輸出Excel絕對路徑>" `
  -PlanJsonPath "<計畫JSON路徑>" `
  -SourceSheetName "漢字注音" `
  -TargetSheetName "漢字注音【AI標變調】"
```

2. 生成後**必須**立即對新工作表執行一次 [audit_sandhi.ps1](./scripts/audit_sandhi.ps1)（`-SheetName "漢字注音【AI標變調】"`），確認 0 筆底色不符、0 筆標點前誤變、0 筆變調公式算錯。

### 步驟四：視覺驗證與交付摘要
使用 `read_file`（`ContentLayers: ["data", "visual"]`）抽查新工作表 `漢字注音【AI標變調】` 確認灰／白／黃底色、上標變調字型與【註解】皆正確無誤，並附上統計摘要、全部黃底待確認清單表與輸出檔案 `file://` 連結。
