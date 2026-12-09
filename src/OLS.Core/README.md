# OLS.Core

此 .NET Standard 2.0 函式庫供 VSTO 與 Worker 共用。核心提供索引開啟閘門、郵件核准服務及本機全文搜尋的斷詞和比對。資料庫寫入由 Worker 負責，VSTO 增益集負責 Outlook 介面。

- Worker、VSTO 與 MCP 對同一索引傳入相同 Mutex 名稱、固定控制目錄、資料庫路徑及從部署設定取得的預期代次。`TryAcquireWriter` 取得 Mutex 和獨佔閘門後先持久化 `dirty`。寫入端完成開庫、復原及 `PERSIST_WAL` 設定後呼叫 `CompleteOpening`，並持有同執行緒的 `WriterLease` 至關庫。重建時以新代次取得下一份寫入租約。
- `TryPublishClean` 在獨佔閘門內執行宿主提供的提交、checkpoint 與關庫回呼。核心確認回呼成功、WAL 歸零及 SHM 可讀後才發布 `clean`。標記替換出現 I/O 或權限例外時，最多每隔 20 ms 重試三次。`TryAcquireOfflineReader` 自行驗證標記與附屬檔，呼叫端持共享租約至唯讀連線關閉。`Busy`、`RecoveryRequired`、`AccessDenied` 分別對應 `index_busy`、`index_recovery_required`、`index_access_denied`。
- 共用核准服務持有一份 `MailApprovalStore`。每次搜尋用 `IssueBinding` 簽發新的 token，續領時由宿主解析受信任的綁定。`RequestOrClaim` 與 `TryDecide` 接收信箱索引當下的內容版本，`WaitAndClaimAsync` 透過回呼在等待前與決策喚醒後各查一次。版本不符或郵件已刪除時，當前票據會進入 `approval_revoked`。窗格訂閱一次 `ApprovalRequested`，透過 `GetPendingSnapshots` 更新待審項目。宿主以 `MayReleaseBody`、當前授權與版本條件查詢對應正文。客戶端降權或郵件變更時，宿主分別呼叫 `RevokeAllForClient` 或 `RevokeAllForDocument`。

`tests/OLS.Core.Checks` 使用合成票據與索引檔驗證 Windows 跨程序鎖和核准行為。從專案根目錄使用 `.\.build\sdk-10.0.404\dotnet.exe` 或已安裝的同版 SDK。`net48` 建置需要 .NET Framework 4.8 開發套件。

```powershell
$dotnet = '.\.build\sdk-10.0.404\dotnet.exe'
$env:DOTNET_ROOT_X64 = (Resolve-Path '.\.build\sdk-10.0.404').Path
& $dotnet restore tests/OLS.Core.Checks --locked-mode
& $dotnet run --project tests/OLS.Core.Checks --framework net48 --no-restore
& $dotnet run --project tests/OLS.Core.Checks --framework net10.0 --no-restore
```

`Directory.Build.props` 將還原資產與建置輸出集中於 `.build`。

## 共用文字索引與查詢

- 以 `MailSearchIndexFields` 產生 `subject_tokens`、`body_tokens`、`code_keys`、`cjk_unigrams`。FTS5 用 `detail=full` 與 `ascii` tokenizer 保留 C# 產出的 Unicode 詞和詞序。索引中保存 `MailTextTokenizer.Version`，開庫時核對版本。對照表或詞序規則改版後需建立新版索引。
- CJK 主詞序存漢字、日文假名和韓文的相鄰雙字與詞尾單字。單字欄存每個位置的字，讓「林」可命中句首、句中與句尾。包含數字的 ASCII 型號以 `-`、`_`、`/`、`.` 拆成相鄰子段，完整鍵獨立保存。
- `MailSearchQuery.Parse` 將純文字與雙引號片語轉成 `MATCH` 參數。取得候選後，以 `Confirm` 核對原主旨及正文，再用回傳的欄位、UTF-16 起點和長度高亮。一段完整的無分隔符型號可匹配相同完整鍵，含分隔符或片語的查詢會核對相鄰子段。
- 引號內明確寫出的型號分隔符必須相符。`"M402-X90"` 要求連字號，`"m402 x90"` 接受相鄰的型號分隔符或空白。未加引號的純字母硬體詞 `USB-C` 接受同一欄位內相鄰的 `USB-C` 或 `USB C`，完整詞組用同一段範圍高亮。
- 對照表依 Unicode 17.0.0 編製。繁簡採單一目標且 UTF-16 等長的 Unihan 映射，多義與不等長的映射保留原字。大小寫採等長 simple case folding，另折疊全形 ASCII 和全形空格，顯示仍使用原文。對照表取材自 Unicode 17.0.0 字元資料庫的 Unihan 繁簡變體與 CaseFolding 資料，依上述等長規則選取。 [Unicode 字元資料](https://www.unicode.org/Public/17.0.0/ucd/) · [Unicode 資料授權](SearchData/Unicode-LICENSE.txt)
