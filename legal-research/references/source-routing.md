# 法源檢索工具分工

本檔由 `SKILL.md` 移出，內容為檢索工具的選擇與使用規則。研究紀律（開案盤點、事實來源標記等）以 `draft-pleading/references/research-discipline.md` 為準。

---

## 一、官方實務檢索（核心必備 — `twlegalrag-search`）

- **依賴確認**：`twlegalrag-search` 為獨立技能（<https://github.com/lexchang53/twlegalrag-search>）。若環境中找不到此技能，**停止檢索**，提示使用者依該 repo 的 README 安裝技能並設定 TLR 連線金鑰；不得以 `taiwan-legal-db`、網頁爬蟲或其他檢索管道取代，亦不得憑記憶補寫裁判。
- **查詢詞建構**：以「**法律構成要件關鍵字 + 法律效果關鍵字**」組合（例：`競業禁止 違約金 過高`）；嚴禁跨法律效果擴展。
- **正反雙向查證**：正面檢索支持案例，反面檢索（加「駁回」「敗訴」）實務陷阱。
- **審級與廢棄過濾**：最高法院優先；嚴格檢查 `case_history` 排除已廢棄裁判。
- **同字號多文書**：以字號調卷時，逐筆檢視 `case_category` 與文書類別，不得只取第一筆（見 `draft-pleading/references/research-discipline.md` ④）。

## 二、官方補充檢索（可選擴充 — `taiwan-legal-db` MCP）

- **觸發條件**：環境具備 `taiwan-legal-db`（工具清單中有 `search_judgments`、`get_judgment`、`query_regulation`、`get_legislative_history` 等），且需求落在下方分工表中「`taiwan-legal-db`」欄位時調用。未配置則跳過，並告知律師可至官網查詢。
- **定位**：`taiwan-legal-db` 是即時查詢官方網站的**關鍵字檢索與調卷工具**，不做語義檢索，也不產出可供 `scripts/check.py` 驗收的 bundle。它補足 `twlegalrag` 的缺口，**不取代** `twlegalrag`。
- **其他法律檢索 MCP**：未列於本檔之其他法律檢索 MCP，不在本技能流程中使用。

## 三、`twlegalrag` 與 `taiwan-legal-db` 分工表

| 研究需求 | 首選 | 補充／交叉核對 |
|---|---|---|
| 依爭點找實務見解（概念式、語義式檢索） | `twlegalrag` | `taiwan-legal-db` 的 `search_judgments` 僅在需要**精確關鍵字**或以**裁判主文措辭篩選勝敗方**（`main_text`）時補查 |
| 裁判字號精確調卷 | `twlegalrag` | `twlegalrag` 查無時，以 `taiwan-legal-db` 的 `search_judgments`（`case_word` ＋ `case_number`）／`get_judgment` 補查 |
| 裁判廢棄過濾（歷審） | `twlegalrag` 的 `case_history` | **擬納入定案結論之關鍵裁判**，以 `taiwan-legal-db` 的 `get_judgment` 歷審清單交叉核對有無發回、廢棄 |
| 現行法條原文 | `twlegalrag law` | — |
| **行為時法、修法沿革、立法理由** | `taiwan-legal-db`（`query_regulation` 附沿革、`get_legislative_history`） | `twlegalrag law` 只有現行版本，跨修法年份案件一律以此補查 |
| 行政函釋（語義探索與效力 `status`） | `twlegalrag`（`ref-search` → `ref --full`） | `twlegalrag` 查無、或 `status` 為 `unknown` 時，以 `taiwan-legal-db` 的 `search_agency_interpretations`／`get_agency_interpretation` 補查官網全文與「停止適用」標示 |
| 智慧局專利、商標審查基準 | `taiwan-legal-db` | — |
| 不當勞動行為裁決 | `twlegalrag` | `taiwan-legal-db` 的 `search_administrative_decisions`（`source="不當勞動行為"`） |
| 釋字、憲判字 | `twlegalrag` | 需要**引用脈絡**（往前、往後追溯）或**大法官意見書**時，用 `taiwan-legal-db` 的 `get_citations`／`get_interpretation` |
| 憲法法庭受理中案件、卷內書狀、法庭之友意見書 | `taiwan-legal-db`（`search_constitutional_docket`／`get_constitutional_case_file`） | — |
| 判解：最高法院決議、法律問題座談、停止適用判例、院字／院解字、大法庭裁定 | `taiwan-legal-db`（`search_precedents`／`get_precedent`） | — |
| 訴願決定與準司法決定（公平會、採購申訴、保訓會、金管會裁罰、律師懲戒等） | `taiwan-legal-db`（`search_administrative_decisions`） | — |
| 立法院議案、公報、法規命令草案預告 | `taiwan-legal-db`（`search_legislative_records`） | — |
| 量刑統計、司法統計 | `taiwan-legal-db`（`get_sentencing_statistics`／`search_statistics`） | 僅供風險評估，不得作為法源 |
| 公開法學文獻（司法研究年報、國圖期刊索引、開放取用期刊） | `taiwan-legal-db`（`search_legal_literature`） | 學說須標明作者與文獻出處 |
| 地方自治法規、條約、交易所規章 | `taiwan-legal-db`（`search_other_regulations`） | — |

## 四、`taiwan-legal-db` 使用規則

1. **正式文書引用門檻**：經 `taiwan-legal-db` 找到的裁判，若擬引用於 `draft-pleading` 或 `legal-opinion` 產出之正式文書，必須能經 `twlegalrag` 依字號調卷確認並納入 bundle；無法納入者，在 `strategy_memo.md` 標記 🟡「僅經 taiwan-legal-db 核對」，由律師決定是否引用。
2. **「出錯」不等於「查無」**：工具回報官網驗證失敗、逾時或連線錯誤時，應告知律師「該來源暫時無法查詢」，不得記為查無資料；真正查無時，改換關鍵字或改用 `twlegalrag` 語義檢索。`search_judgments` 以案號＋keyword 合用可能誤回 0 筆，不得據此稱引文「查不到」，改以 `get_judgment` 抓全文核對。
3. **預設關閉的來源**：內政部、衛福部、勞動部訴願決定與醫事懲戒公告因官網設有驗證碼，工具預設不查詢，只回傳官網網址。直接將網址提供律師自行查詢，不得嘗試啟用或繞過。
4. **快取時效**：裁判全文快取 30 天、法規條文快取 7 天。日常研究不必特別處理；律師明確要求確認最新狀態（例如近期宣判或剛修正之條文）時，提示以官網核對。
5. **資料可能含個資**：部分訴願決定、懲戒決議未遮蔽當事人姓名，寫入 `strategy_memo.md` 時一律去識別化。
6. **查詢詞禁止含可識別資訊**：與 `twlegalrag` 相同，查詢詞只寫法律爭點，不得包含當事人姓名、公司名或機密事實。
