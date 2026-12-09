# OLS 公開安裝包的發行規格

維護者署名為 OLS Maintainer。使用者以同一份簽署 EXE 安裝，支援 Windows x64 及傳統 64 位元 Outlook。GitHub 為公開下載來源。現行本機 Pilot 是獨立的離線測試流程。

## 本機與 Microsoft 外部補件

公開 Bundle 將 Microsoft 先決元件標記為外部檔案。缺件時 Burn 先找快取及安裝程式所在資料夾內的檔案，再考慮版本鎖定的 Microsoft URL。相同檔名的不同內容無法通過驗證。URL 到期或檔案發生變動時，由新版發行更新經核對的版本和雜湊。

離線時依安裝提示，將所需的 Microsoft 官方原檔放在 OLS EXE 同一個資料夾。精確檔名、固定來源及 SHA-256 在 [先決元件清單](../phase0/public-prerequisites.json)。Burn 以相同成品的 SHA-512 核對，不執行驗證失敗的檔案。

## 信任與簽署

公開簽署之前，需向 SignPath Foundation 確認既有發行資格以及 VSTO Utilities 的分發與簽署範圍。取得 SignPath 確認並完成正式 EXE 的驗收後，才可發布簽署 EXE。Windows 發行者簽章可查驗，實際的 Office 信任、SmartScreen 與機器管理政策由所在電腦執行。

維護者核對簽署提交及 Runner 收據，接著按相依順序交付原生 SQLCipher、Worker、AddIn 與 VSTO 清單、MSI custom action 與 bootstrapper、MSI、Burn engine、外層 EXE。公開開發流程的 GitHub Actions 不使用生產簽署金鑰。Microsoft 原檔保留原簽章。合併簽署請求須保留各層雜湊的輸入關係。詳見 [簽署交接清單](SIGNING-HANDOFF.md)。

從 Worker 簽完後的實際 11 檔生成 VSTO 的內嵌雜湊。從簽署後的應用程式、清單與 Worker 生成 MSI 與 bootstrapper 檢查的 PayloadHashes。兩份 VSTO 清單使用 ClickOnce 適用的簽署配置。Burn 引擎須拆出簽署、重嵌，再簽最終 EXE。

## 發行驗收

同一 EXE 雜湊對應封包解包稽核以及可還原 Windows x64 VM 的新裝、連網及同資料夾離線補件、篡改與缺檔、Outlook 首啟、1.0.0／1.0.2 升級、舊發行者轉換、降版阻擋、修復、回滾與保留／清除卸載。中央篩選在同機同資料驗證 19 與 50 封各至少五次首次套用，中位數須達到既有改善門檻。Worker 退場須在 1.5 秒內，結束碼 0，無殘留，WAL 為 0 bytes。

隨已放行的正式 EXE 提供 SHA-256、安裝與移除說明、[第三方聲明](../THIRD_PARTY_NOTICES.md)及 WiX 5.0.2 的適用來源與授權。GitHub Actions 的 unsigned 紀錄不等於乾淨機驗收。

## 獨立的可攜 Pre-release

可攜版使用 [Windows PowerShell 安裝流程](AGENT-INSTALL.md)。GitHub Actions 的 Portable Windows payload 工作流程在 main 上手動執行，輸出 ZIP、SHA-256 和隔離測試收據。ZIP 含 21 檔，版本清單驗證其餘 20 檔，ZIP 的 SHA-256 同時涵蓋清單本身。可攜 ZIP 由使用者電腦簽署兩份 VSTO 清單，程式檔不需正式 EXE 的簽署憑證。

使用同一份 ZIP 通過隔離驗證、Outlook 首次載入、搜尋、Worker 退場與保留資料卸載後，才能把 ZIP 和 SHA-256 放到獨立的 GitHub Pre-release，並使用 v1.0.3-portable.1 格式標記。現有的 public ZIP 與正式 EXE 測試流程各自保留。