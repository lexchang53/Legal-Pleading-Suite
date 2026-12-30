# ⚖️ AI 法律訴訟書狀與研究自動化套件 (Legal Pleading Suite)
[![License: CC BY-NC-SA 4.0](https://img.shields.io/badge/license-CC--BY--NC--SA--4.0-lightgrey.svg)](LICENSE.md)
![Monorepo](https://img.shields.io/badge/structure-monorepo-blue)
![Taiwan Legal Workflow](https://img.shields.io/badge/focus-Taiwan%20Legal%20Workflow-2f855a)

本專案面向台灣法律實務工作者（律師、法務主管、司法研究者），整合 AI 爭點研究、官方裁判檢索、書狀撰寫、表格排版與 ODT 轉檔，形成一套模組化、可重複驗證的訴訟文件自動化工作流。

本專案的核心重點不是單一 Prompt，而是把複雜的法律工作徹底解耦為標準流水線：
**「案卷解析 ➔ 漸進式爭點研究與攻防沙盤推演 ➔ 官方裁判與實務檢索 ➔ 策略備忘錄固化 ➔ CRAC 訴狀/意見書生成 ➔ 專業 Word/ODT 排版」**。

> [!WARNING]
> **免責聲明**：本專案是法律工作輔助工具，不替代律師或使用者的專業判斷。任何草稿、書狀、附表或轉檔結果，在對外使用或提交法院前，仍應由使用者自行核對案件事實、法律依據、裁判引用、證據標號、頁碼與格式。

---

## 📑 目錄

- [專案特色](#-專案特色)
- [為什麼重構為解耦流水線？（架構演進考量）](#-為什麼重構為解耦流水線架構演進考量)
- [適用情境](#-適用情境)
- [核心模組一覽](#-核心模組一覽)
- [法源檢索依賴：twlegalrag-search（獨立 repo）](#-法源檢索依賴twlegalrag-search獨立-repo)
- [官方補充檢索（選配）：taiwan-legal-db MCP](#-官方補充檢索選配taiwan-legal-db-mcp)
- [私有知識庫擴充：Gemini Notebook、notebooklm-py 與 Obsidian](#-私有知識庫擴充gemini-notebooknotebooklm-py-與-obsidian)
- [環境安裝與先備依賴](#-環境安裝與先備依賴)
- [實戰工作流 (End-to-End Workflow)](#-實戰工作流-end-to-end-workflow)
- [輸出格式設定：Word 或 ODT](#-輸出格式設定word-或-odt)
- [書狀排版規格與範本調整指南](#-書狀排版規格與範本調整指南)
- [其他常用指令範例](#-其他常用指令範例)
- [開源授權與致謝](#-開源授權與致謝)
- [免責聲明](#-免責聲明)

---

## 🌟 專案特色

- **研究與排版解耦**：將「法律攻防思維」與「嚴苛格式排版」分離，避免 AI 在長對話中因負荷過載而產生幻覺或格式跑版。
- **漸進式爭點研究**：以爭點為單位展開人機多輪協同互動，攻防推演拍板後即時固化至策略備忘錄（`strategy_memo.md`）。
- **專業級裁判檢索與驗證**：整合 `tw-legal-rag` 引擎，具備「要件+效果」精準公式、正反雙向查證、四類法源嚴格隔離與審級廢棄過濾。
- **官方補充檢索（選配）**：可搭配 `taiwan-legal-db` MCP，補查歷審清單、行為時法與立法理由、最高法院決議與停止適用判例、訴願與準司法決定、憲法法庭卷宗、量刑統計等語義檢索未涵蓋之官方資料。
- **嚴謹的訴訟書狀論證架構**：草稿嚴格遵循 CRAC 論證格式、四層級大綱編號、狀首動詞表、年份紀元規範與證據接續編號。
- **表格型法律文件支援**：可輸出符合臺灣高等法院格式之爭點整理表、聲請調查證據表與 7 欄高院證據清單表。
- **DOCX / ODT 雙路徑**：預設輸出 Word（`.docx`），可用個人設定或 `--format` 改為 ODT，並透過進階 XML 堆疊修復原生支援 LibreOffice 之 Tab/Shift-Tab 大綱升降級與外側（Outside）行編號。
- **Monorepo 整合管理**：將研究、撰狀、表格、轉檔與卷證工具集中管理，便於維護與擴充。

---

## 💡 為什麼重構為解耦流水線？（架構演進考量）

在先前的版本中，系統曾嘗試將外部查詢與書狀排版全部擠在同一個書狀技能中，本次重構為「研究（`legal-research`）➔ 排版（`draft-pleading`）」標準流水線，主要基於以下實務考量：

1. **職責分離與減輕 Context 負擔**：
   舊架構將「爭點探討」、「法源檢索」與「書狀排版」全部塞在同一個技能中，導致 AI 的系統提示詞（Prompt）過於沉重，在產出長篇書狀時容易遺忘嚴格的排版格式或產生推論幻覺。
2. **擺脫脆弱的瀏覽器自動化依賴**：
   舊版依賴無頭瀏覽器模擬登入爬取網頁，極易因介面改版、Cookie 過期、網路延遲而中斷失敗。核心檢索已改由 `twlegalrag` 負責；選配的 `taiwan-legal-db` 雖會即時連線官網，但只用於補查，未安裝或暫時查不到時，研究與撰狀流程照常運作。
3. **原生 CLI 與裁判檢索專用工具的確定性**：
   改採專為台灣法律設計的 `tw-legal-rag` 原生 CLI 工具後，查詢速度達到毫秒級，且能直接取得精準的裁判字號、法官理由全文、審級歷史（廢棄檢驗）與引用封包驗證，使整條流水線具備極高的工程穩定度與法律真實性。

---

## 🎯 適用情境

本專案特別適合以下工作場景：

- 收到複雜案卷時，進行事實梳理、實體與程序爭點拆解、訴訟攻防策略擬定。
- 檢索臺灣法院歷年裁判、憲法裁判、主管機關函釋，並進行正反雙向案例查證。
- 撰寫民事起訴狀、答辯狀、準備書狀、上訴理由狀、憲法審查聲請書。
- 撰寫提供給客戶或企業內部的函文式法律意見書、契約審核風險分析備忘錄。
- 整理爭點、證據鏈與既有卷證，並延續同案既有書狀之證據編號脈絡。
- 需要輸出臺灣高等法院標準格式之證據清單、爭點整理表或調查證據表。
- 清理法院閱卷室掃描卷宗或電子卷證之浮水印與動態時間戳記。

---

## 🧩 核心模組一覽

| 模組目錄 | 類型 | 說明 |
|---|---|---|
| [`legal-research/`](legal-research/) | **核心研究** | 法律問題研究專用（尚未要寫書狀時使用）。先盤點卷證，再逐爭點討論、按需檢索裁判，將決定記錄於 `strategy_memo.md`。 |
| [`twlegalrag-search`](https://github.com/lexchang53/twlegalrag-search) | **法源檢索（外部依賴，必要）** | 臺灣法院裁判、107 個機關行政函釋與現行法條之語義檢索、效力查驗與引用防偽。**已獨立為單一 repo**，`legal-research` 以其為核心依賴，請另行安裝。 |
| [`taiwan-legal-db`](https://github.com/lawchat-oss/mcp-taiwan-legal-db) | **官方補充檢索（外部 MCP，選配）** | 即時查詢司法院、全國法規資料庫與各機關官網之關鍵字檢索與調卷工具。`legal-research` 以其補查 `twlegalrag` 未涵蓋之資料，不取代語義檢索與引用驗收。 |
| [`draft-pleading/`](draft-pleading/) | **書狀排版** | 訴訟書狀核心格式化引擎。讀取研究成果，依 CRAC 論證格式生成 Markdown 草稿，並以專屬引擎產出 Word 或 ODT 檔；另可將 ODT／DOCX 書狀轉回 Markdown。 |
| [`draft-pleading-const/`](draft-pleading-const/) | **憲法審查** | 憲法法庭裁判及法規範憲法審查聲請書專屬排版引擎。 |
| [`legal-opinion/`](legal-opinion/) | **意見書排版** | 函文式法律意見書、契約審核備忘錄格式化與排版引擎。 |
| [`pleading-table/`](pleading-table/) | **表格專項** | 自動生成臺灣高等法院標準直式表格（爭點整理表、聲請調查證據表、7 欄高院證據清單）。 |
| [`outline-docx/`](outline-docx/) | **大綱排版** | 將 Markdown 大綱排版為四層自動編號、懸掛縮排的 Word 或 ODT 檔。 |
| [`docx-to-odt/`](docx-to-odt/) | **轉檔修復** | DOCX 轉 ODT 與後處理。修復 XML 標籤、鎖定外側行號、關閉懸尾標點、支援原生 Tab 鍵大綱升降級。 |
| [`pdf-watermark-remover/`](pdf-watermark-remover/) | **卷證工具** | 無損移除法院電子卷證角落姓名、動態時間戳記與天平浮水印，支援解除唯讀密碼。 |

---

## 🔎 法源檢索依賴：twlegalrag-search（獨立 repo）

本套件的官方裁判、行政函釋與現行法條檢索，由 **[twlegalrag-search](https://github.com/lexchang53/twlegalrag-search)** 技能負責。該技能原本放在本套件內，2026-11 起獨立為單一 repo，不寫書狀的使用者也可以單獨安裝使用。

- `legal-research` 以它為**核心依賴**（軌道一：官方實務檢索），未安裝時無法進行官方裁判與函釋檢索。
- `draft-pleading` 在撰狀過程中臨時查證個別裁判字號時會選用它。

它與開發者版 `tw-legal-rag` skill 的關係與功能對照、安裝方式，以及 **TLR 連線金鑰的申請步驟**，請見 [twlegalrag-search 的 README](https://github.com/lexchang53/twlegalrag-search#readme)。

---

## 🧭 官方補充檢索（選配）：taiwan-legal-db MCP

[`mcp-taiwan-legal-db`](https://github.com/lawchat-oss/mcp-taiwan-legal-db)（LawChat 開源，MIT 授權）是一個 MCP 伺服器，在使用者查詢當下，從使用者自己的電腦即時連線司法院、法務部與各機關官網取得公開資料。`legal-research` 在對話開始時偵測是否掛載此 MCP；有則啟用「官方補充檢索」，沒有則自動跳過。

### 與 twlegalrag-search 的分工

| 研究需求 | 首選 | 補充／交叉核對 |
|---|---|---|
| 依爭點找實務見解（語義檢索） | `twlegalrag` | 需精確關鍵字或以裁判主文篩選勝敗方時，以 `taiwan-legal-db` 補查 |
| 裁判字號調卷 | `twlegalrag` | `twlegalrag` 查無時以 `taiwan-legal-db` 補查 |
| 裁判廢棄過濾 | `twlegalrag` 的 `case_history` | 擬納入定案結論之關鍵裁判，以 `taiwan-legal-db` 歷審清單交叉核對 |
| 現行法條 | `twlegalrag law` | — |
| 行為時法、修法沿革、立法理由 | `taiwan-legal-db` | `twlegalrag` 只有現行版本 |
| 行政函釋 | `twlegalrag` | 查無或效力未驗證時，以 `taiwan-legal-db` 補查官網全文與「停止適用」標示 |
| 判解（決議、法律問題座談、停止適用判例、大法庭裁定） | `taiwan-legal-db` | — |
| 訴願與準司法決定（公平會、採購申訴、保訓會、金管會裁罰等） | `taiwan-legal-db` | — |
| 憲法法庭受理中案件、卷內書狀、法庭之友意見書 | `taiwan-legal-db` | — |
| 量刑統計、司法統計 | `taiwan-legal-db` | 僅供風險評估，不作為法源 |

### 使用限制

- **正式文書引用門檻**：只經 `taiwan-legal-db` 取得的裁判，須再經 `twlegalrag` 調卷納入 bundle，才能通過 `check.py` 驗收；否則標記待律師裁量。
- **驗證碼來源維持關閉**：內政部、衛福部、勞動部訴願決定與醫事懲戒公告，官網設有驗證碼，`legal-research` 不啟用、不繞過，僅提供官網網址供使用者自行查詢。
- **快取時效**：裁判全文快取 30 天、法規條文快取 7 天，最新宣判或剛修正之條文請以官網核對。
- **使用責任**：此工具為非官方爬蟲，請求由使用者電腦發出。使用前請閱讀其 [免責聲明](https://github.com/lawchat-oss/mcp-taiwan-legal-db#免責聲明)，並遵守各網站的使用規定。

---

## 📚 私有知識庫擴充：Gemini Notebook、notebooklm-py 與 Obsidian

若您習慣將個人承辦案件的卷證資料、開庭筆錄、訪談音檔逐字稿或自行整理的法學筆記存放在私有知識庫中，本套件亦能完美搭配各類線上與本機方案：

### 1. 方案 A：Gemini Notebook (NotebookLM)
- **特色**：Google 原生 Gemini 2.5 驅動，適合直接上傳大型案卷檔案進行多文檔綜整。
- **專屬技能**：可安裝社群開源技能 [PleasePrompto/notebooklm-skill](https://github.com/PleasePrompto/notebooklm-skill) 或 [notebooklm-mcp](https://github.com/PleasePrompto/notebooklm-mcp)。
- **提示詞範例**：
  ```text
  請先讀取我 Gemini Notebook (NotebookLM) 中的「甲○○請求給付資遣費事件筆記本」，提取對造在上次準備程序中的主要抗辯點，並與工作區的案卷進行爭點比對。
  ```

### 2. 方案 B：極速查詢替代工具 `notebooklm-py`
- **特色**：針對 NotebookLM 瀏覽器查詢速度較緩慢之痛點，社群開發了非官方 Python API / CLI 工具 **[notebooklm-py (teng-lin)](https://github.com/teng-lin/notebooklm-py)**，支援直接透過指令或 API 高速檢索 NotebookLM 筆記本，適合追求極速響應之使用者自行整合。

### 3. 方案 C：本機知識庫（如 Obsidian 等）
- **特色**：Obsidian **100% 原生支援直接存放與內嵌 PDF 卷證**、Markdown 筆記與錄音檔，且具備本機資料絕對隱私安全之優勢。
- **使用方式**：使用者可將案件工作區直接建立在 Obsidian Vault 內，或透過本機文件搜尋讓 AI Agent 直接讀取資料夾內的 PDF 與 Markdown 筆記。

> [!NOTE]
> 以上私有知識庫與外部技能均為選配擴充，使用者可依辦案習慣與隱私偏好自行選擇與設置。

---

## 🛠️ 環境安裝與先備依賴

### 1. 先備條件

建議您至少具備以下環境：

- 具 **Agentic 能力** 的 AI Agent 或 AI Coding Assistant（推薦如 Google Antigravity、Claude Code、Codex app 等），且以具有 IDE 或類 IDE 工作介面者為佳。
- Python 3.10+
- Git（選配，若不熟悉指令可直接下載 ZIP 檔）
- Microsoft Word（或相容之文書處理軟體，如 LibreOffice Writer）
- Python 套件：`pip install python-docx lxml`
- LibreOffice（只有要輸出 ODT 時才需要，見[輸出格式設定](#-輸出格式設定word-或-odt)）

### 2. 法源檢索技能安裝：`twlegalrag-search`（重要必備）

本套件的官方裁判、行政函釋與法條檢索由獨立技能 **[twlegalrag-search](https://github.com/lexchang53/twlegalrag-search)** 負責，其檢索引擎為開源專案 **[tw-legal-rag (法律偵探 @aa0101181514)](https://github.com/aa0101181514/tw-legal-rag)** 的 `twlegalrag` CLI。

在啟用 `legal-research` 之前，請完成以下三件事（詳細步驟見 [twlegalrag-search 的 README](https://github.com/lexchang53/twlegalrag-search#readme)）：

1. **安裝 CLI**（需 2.3.1 以上）：
   ```bash
   pip install -U twlegalrag
   ```
2. **安裝 `twlegalrag-search` 技能**：將該 repo 放進 AI 工具的技能區。
3. **申請 TLR 連線金鑰**：TLR 服務自 **2026-10-30** 起需要登入，未設定憑證時查詢一律回 HTTP 401。請到 <https://dr-legal.com.tw/mcp/keys> 產生金鑰，寫入 `~/.twlegalrag/config.toml`，再以 `twlegalrag law 民法 184` 驗證。

### 3. 官方補充檢索安裝：`taiwan-legal-db`（選配）

不安裝也能使用本套件；安裝後 `legal-research` 會自動啟用補充檢索。

1. **安裝套件**（建議用 `uv` 或 `pipx` 裝成獨立工具）：
   ```bash
   uv tool install mcp-taiwan-legal-db
   ```
2. **註冊到 AI 工具**：
   - Claude Code：
     ```bash
     claude mcp add taiwan-legal-db mcp-taiwan-legal-db --scope user
     ```
   - 其他支援 MCP 的 AI 工具：在其 MCP 設定中新增 stdio 伺服器，名稱 `taiwan-legal-db`，指令 `mcp-taiwan-legal-db`。
3. **首次查詢裁判書**時會自動下載約 150MB 的 Chromium（僅一次），用於通過司法院網站的防爬檢查。
4. **升級**：`uv tool upgrade mcp-taiwan-legal-db`。

### 4. 本專案技能安裝說明

> [!WARNING]
> **不要**將整個 `Legal-Pleading-Suite/` 母目錄直接放入 AI 工具的技能區（Skills folder）。
> 多數 AI 工具只會偵測技能區中「直接可見」的技能目錄與其中的 `SKILL.md`，若您只是把整個解壓後的母目錄原封不動放進去，AI 工具通常**無法正確辨識**位於深層子目錄內的技能。

本專案採 Monorepo 結構管理，真正應加入 AI 工具技能區的，是前述的 **8 個核心技能子目錄**（`twlegalrag-search` 請依第 2 節另行安裝；`taiwan-legal-db` 為 MCP，依第 3 節安裝）：

- `legal-research/`
- `draft-pleading/`
- `draft-pleading-const/`
- `legal-opinion/`
- `pleading-table/`
- `outline-docx/`
- `docx-to-odt/`
- `pdf-watermark-remover/`

**正確安裝步驟：**
1. 下載或 Clone 整個 `Legal-Pleading-Suite/`。
2. 將上述 8 個子目錄個別移入或軟連結（Junction/Symlink）至您的 AI 工具技能區。
3. 確認每個技能目錄底下都可直接看到 `SKILL.md`。

> [!NOTE]
> 各技能須放在**同一層**資料夾。`pleading-table` 與 `draft-pleading-const` 會使用 `draft-pleading` 的程式與模板，必須一併安裝；輸出 ODT 時另需 `docx-to-odt`。說明文件中提到的 `closing-brief`、`pleading-proofread`、`third-instance-brief` 為選用技能，不在本套件內，未安裝時流程仍可走完。

### 5. 非技能檔案應放哪裡？

下列內容**不是技能**，不需要放進 AI 工具的技能區：
- `README.md`
- `LICENSE.md`
- `examples/`

將整個 `Legal-Pleading-Suite/` 保留在您自己的專案資料夾或工作區中作為說明文件與範本資源即可。

### 6. 進一步深入瞭解（進階參考文件）

本專案將嚴謹的法律撰稿規則與排版邏輯抽離至各模組獨立文件，若您想深入瞭解內部運作準則，請參考：
- **`draft-pleading/references/`**：包含草稿撰寫規則（`phase5-draft-rules.md`）、撰寫計畫要求（`phase3-writing-plan.md`）、研究紀律（`research-discipline.md`）、爭點整理狀操作手冊（`phase-c-issue-pleading.md`）與第三審書狀攻防（`pleading-third-instance.md`）。
- **`legal-research/references/`**：包含法律見解深度驗證準則（`verify-rules.md`）與檢索工具分工（`source-routing.md`）。
- **`pleading-table/references/`**：包含 JSON 資料規格（`json-schema.md`）、樣式規則（`template-rules.md`）與證據清單規則（`evidence-list-rules.md`）。
- **`examples/`**：保留兩份階段性產出示例（[`撰寫計畫.md`](examples/撰寫計畫.md) 與 [`訴訟策略備忘錄.md`](examples/訴訟策略備忘錄.md)）。

---

## 🚀 實戰工作流 (End-to-End Workflow)

本套件採取「人機協作式自動化」設計，依照法律實務的真實邏輯逐步推進：

### 步驟 1：案件資料準備

建議每個案件使用一個獨立工作資料夾，將相關卷證、既有書狀、筆錄、裁判、訪談資料集中管理。
- 支援直接讀取 `.pdf`、`.docx`、`.odt`、`.md`、`.txt` 格式。
- 若有掃描型或文字型 PDF 卷證，可先請 AI 進行 OCR 轉為 Markdown，以提高讀取精確度。
- 可選建立 `案件基本資料.txt` 記錄當事人稱謂、地址、法院、案由等；若基於隱私考量不提供，AI 會自動生成合規之隱私佔位符（如 `原告 [姓名] 住[地址]`），待排版後手動填入。

> [!TIP]
> 若您的系統環境已安裝全域工具 **Pandoc**，通常能進一步提升 AI 對於各類文件格式的轉換成功率與讀取效能。

### 步驟 2：法律問題研究與爭點攻防 (`legal-research`)

將案卷放入工作區後，以自然語言下達指令：

```text
請讀取工作目錄中的案件資料，分析本案的實體與程序爭點，並擬定訴訟攻防策略。
```

或直接提供事實案情：

```text
原告在113年1月1日借給被告50萬元，約定113年12月31日清償，利息年息10%，原告並於同日匯款至被告指定之銀行帳戶，有借據為憑。被告未曾給付利息，也不返還本金。原告於114年11月1日寄發存證信函催告後，被告仍未清償。請分析本案法律問題並擬定訴訟攻防策略。
```

1. **開案盤點與爭點拆解**：AI 先列出全部卷證、建立證據編號對照，再拆解實體與程序爭點。
2. **多輪攻防與實務檢索**：律師與 AI 逐一聚焦爭點進行辯論，按需調用 `twlegalrag-search` 進行正反雙向裁判檢索；若已安裝 `taiwan-legal-db`，另補查歷審、行為時法與立法理由、判解及訴願決定等資料。
3. **結論即時固化**：律師拍板確認後，AI 自動將結論、裁判字號與攻防要點寫入 `strategy_memo.md`。

### 步驟 3：啟動書狀起草 (`draft-pleading`)

爭點研究完成後，直接在對話中以自然語言指示：

```text
請依據我們方才討論的過程與結論，為原告撰寫一份民事起訴狀。
```

1. **階段性產出 — 撰寫計畫（需確認）**：AI 自動讀取上下文與備忘錄結論，整理訴之聲明、事實經過標題、CRAC 論點大綱與證據編號（原告甲證/被告乙證）。**AI 於此處強制中斷並等待律師確認**（可參考 [`examples/撰寫計畫.md`](examples/撰寫計畫.md)）。
2. **階段性產出 — 書狀 Markdown 草稿（需確認）**：律師確認計畫後，AI 生成結構嚴謹的書狀草稿，嚴格套用狀首動詞表、年份紀元規範與逐字裁判引號。**AI 再次等待律師確認**。

### 步驟 4：自動內部排版與轉檔

律師確認草稿後，AI 自動連續執行內部排版引擎：

```bash
python draft-pleading/scripts/build_pleading.py "草稿路徑.md"
```

- 自動完成 14pt 標楷體、26pt 行高、左側行號與不懸尾標點排版。
- 若需要附表格，自動交接 `pleading-table` 生成高院標準爭點表。
- 預設輸出 Word；設定或指定為 ODT 時，自動串接 `docx-to-odt` 轉檔並修復 LibreOffice 大綱架構。

---

## 📄 輸出格式設定：Word 或 ODT

`draft-pleading`、`pleading-table`、`draft-pleading-const`、`legal-opinion`、`outline-docx` 五個技能共用同一套設定，**未設定時一律輸出 Word（`.docx`）**，不需要安裝 LibreOffice。

### 改為預設輸出 ODT

在 `draft-pleading/` 資料夾內建立 `.pleading_preferences.json`（可複製 [`.pleading_preferences.example.json`](draft-pleading/.pleading_preferences.example.json) 後改名）：

```json
{
  "output_format": "odt",
  "show_top_date": false
}
```

- `output_format`：`docx`（只輸出 Word）、`odt`（只輸出 ODT）、`both`（兩份都留）。
- `show_top_date`：狀首是否顯示日期，與輸出格式無關。
- 此檔為個人設定，已列入 `.gitignore`。

### 只改這一次

執行時加上 `--format`：

```bash
python draft-pleading/scripts/build_pleading.py "草稿路徑.md" --format odt
```

優先順序：當次 `--format` ＞ 個人設定 ＞ Word。

### 輸出 ODT 的條件

- 需要 LibreOffice，以及放在同一層的 `docx-to-odt` 技能。目前自動轉檔只會在 Windows 的預設安裝路徑（`C:\Program Files\LibreOffice`）尋找 LibreOffice。
- 缺少任一項時：格式來自個人設定者，顯示 `[WARN]` 並改輸出 Word；當次以 `--format` 指定者，顯示 `[FAIL]` 並中止。
- 模板固定使用 Word 檔（`.docx`），輸出 ODT 時也不必另外準備 ODT 模板。

---

## 📐 書狀排版規格與範本調整指南

本套件的最終排版輸出高度依賴預設的 Word 範本檔。使用者可直接開啟下列範本檔查看或調整：

- [`draft-pleading/assets/pleading-tmpl.docx`](draft-pleading/assets/pleading-tmpl.docx)
- [`legal-opinion/assets/opinion-tmpl.docx`](legal-opinion/assets/opinion-tmpl.docx)

### 核心排版規格

- **字型與樣式**：全文預設使用 **標楷體**（英數字自動相容 Times New Roman）。
- **字型大小**：
  - 狀首書狀名稱：**20pt**
  - 正文內容：**14pt**
  - 頁碼、行編號、表格內文字：**12pt**
- **行距與段落**：內文行距固定為 **26pt**。
- **多層次結構**：系統嚴格支援 **四層級自動編號** 結構（`一、` ➔ `(一)` ➔ `1.` ➔ `(1)`），並配合懸掛縮排，確保法條引用與論點層次分明。
- **標點符號控制**：全域關閉「允許標點符號溢出邊界」，嚴格遵守 **標點符號不懸尾**（不超出右側邊界）之規範。
- **行編號（Line Numbering）**：
  - **DOCX 輸出**：行編號固定顯示於頁面 **左側**。
  - **ODT 轉換後**：若經由 `docx-to-odt` 處理，行編號會自動調整為頁面 **外側（Outside）**。
- **表格規格（高院格式）**：
  - 表格係參考 **臺灣高等法院** 的標準格式進行微調，並採直式表格設計。參考來源如下：
    - **爭點整理表、聲請調查證據表**：<https://tph.judicial.gov.tw/tw/cp-11612-2753624-3eb68-051.html>
    - **證據清單**：<https://tph.judicial.gov.tw/tw/cp-11612-2635254-efc7e-051.html>
  - 支援 **跨頁重複標題列**。

> [!IMPORTANT]
> **範本調整重要注意事項**：
> 1. **必須使用 Microsoft Word 進行調整**：若需修改段落樣式或多層次清單，務必使用 Microsoft Word。**請勿使用 LibreOffice Writer 修改範本檔**，因為範本檔案中的「段落樣式」與「多層次清單編號」是高度結合的，使用 Writer 編輯可能會導致兩者分離，造成排版引擎套用失敗。
> 2. **樣式命名規範**：本系統高度依賴範本中以「**書狀**」、「**爭點表**」及「**通用**」為名稱前綴的段落樣式（例如：`書狀_預設`、`爭點表_內容`、`通用_層級1` 等）。這些樣式定義了行高、縮排與對齊邏輯，請勿更名。
> 3. **自訂偏好**：
>    - **行高、縮排與間距**：請直接修改對應的「段落樣式」。
>    - **行編號格式**：在 Word 中是由「**字元樣式**」中的「**行號**」（Line Number）樣式控制。若需調整行編號的字型或大小，請修改該字元樣式。

---

## 💡 其他常用指令範例

### 1. 爭點整理狀（含表格）
```text
請讀取一審判決與上訴理由狀，撰寫一份附表格的民事爭點整理狀。
```

### 2. 製作高院格式 7 欄證據清單
```text
請讀取一審書狀及上訴理由狀，製作符合高等法院格式的證據清單表。
```

### 3. 憲法審查聲請書
```text
請將我們討論好的違憲論點素材，套入 draft-pleading-const 生成憲法法庭聲請書。
```

### 4. 轉成 ODT 檔案
```text
請幫我將這份書狀草稿轉成 ODT 檔。
```
在 Writer 或 Word 改過書狀後，可轉回 Markdown 草稿，並列出與舊草稿的差異：
```bash
python draft-pleading/scripts/odt_to_md.py "書狀.odt" --diff "舊草稿.md"
```

### 5. 一鍵批次修復舊 ODT 檔案
若您有舊的 ODT 書狀無法使用 Tab 鍵進行升降級，可直接使用隨附工具：
- **修復單一舊 ODT 檔案**：
  ```bash
  python docx-to-odt/scripts/fix_existing_odt.py "路徑/舊書狀.odt"
  ```
- **批次遞迴修復整個資料夾**：
  ```bash
  python docx-to-odt/scripts/fix_existing_odt.py "你的案件書狀資料夾路徑"
  ```

### 6. 移除法院電子卷證浮水印
```bash
python pdf-watermark-remover/scripts/remove_watermarks.py -i "原審卷宗.pdf" -o "乾淨卷宗.pdf"
```

### 7. 台灣法源檢索、函釋查驗與防偽驗收
```text
請幫我查詢最高法院關於違約金過高酌減之實務見解，並確認民法第252條現行條文與財政部相關印花稅函釋。
```
或直接使用 CLI 與引用檢查腳本：
```bash
# 1. 檢索與打包裁判理由
twlegalrag search "違約金 過高 酌減" -n 5
twlegalrag pack "違約金 過高 酌減" -o bundle.json -n 6

# 2. 檢索行政函釋並調閱全文與效力狀態
twlegalrag ref-search "建物管理維護契約 印花稅" --authority "財政部"
twlegalrag ref "台財稅第881945861號" --full

# 3. 查核現行法條原文與最後修正日
twlegalrag law 民法 252

# 4. 引用正確性與防偽確定性驗收（Exit code 0）
python <twlegalrag-search 技能資料夾>/scripts/check.py bundle.json pleading_draft.txt
```

### 8. 官方補充檢索（需安裝 `taiwan-legal-db`）
```text
本案借款發生於 108 年，請查民法第 205 條在 110 年修正前的條文與修正理由，並確認最高法院有無相關決議。
```
```text
這件最高法院判決有沒有被發回？請用 taiwan-legal-db 列出歷審。
```

---

## 📄 開源授權與致謝

- 本專案主體採用 **[CC BY-NC-SA 4.0](LICENSE.md)** 授權。
- 法源檢索技能 [`twlegalrag-search`](https://github.com/lexchang53/twlegalrag-search)（獨立 repo）的核心檢索引擎依賴於 [法律偵探 (@aa0101181514)](https://github.com/aa0101181514) 開發之開源工具 [tw-legal-rag](https://github.com/aa0101181514/tw-legal-rag)，特此致謝。
- 選配之官方補充檢索使用 [LawChat](https://lawchat.com.tw) 開源的 [mcp-taiwan-legal-db](https://github.com/lawchat-oss/mcp-taiwan-legal-db)（MIT 授權），特此致謝。
- 其他由本專案自行開發之模組，請以儲存庫內授權文件與模組說明為準。

---

## ⚖️ 免責聲明

本專案所產生的任何草稿、書狀、附表、圖表或轉檔結果，均不當然構成法律意見或最終可提交版本。使用者對於案件事實、法律判斷、引註正確性、程序合法性與最終文件內容，仍應重負最終確認責任。
