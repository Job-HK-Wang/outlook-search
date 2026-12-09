# 簽署交接與申請清單

## SignPath Foundation 資格

提交申請時提供公開倉庫、MIT 授權、公開署名、下載頁及發行歷史、CI 收據和 [OLS 簽署政策](../CODE_SIGNING.md)。向 Foundation 核對現行公開發行資格，以及 VSTO Utilities 作為系統程式庫的處理方式。對 WiX Burn engine 及自行編譯的 SQLCipher／OpenSSL 分別取得簽署範圍確認。Foundation 須確認基金會憑證可用於此成品的 VSTO ClickOnce 雙層清單。來源公開後依 [Foundation 資格條款](https://signpath.org/terms) 申請及確認。

## 簽署交接順序

| 批次 | 交付簽署的檔案 | 完成後的下游步驟 |
| --- | --- | --- |
| 1 | 經核准的原生 SQLCipher x64 DLL | 用實際 DLL 雜湊建置 Worker 和原生載入檢查。 |
| 2 | OLS Worker 的 OLS 自有 EXE／DLL，以及下一步使用且可平行產出的 AddIn 自有共用組件 | 從 Worker 目錄的 11 個最終檔案計算內嵌目錄，之後才編譯 AddIn。 |
| 3 | OLS.AddIn.dll 及應用程式和部署清單 | 先簽 DLL，後更新並簽應用程式清單，再更新並簽部署清單。服務支援相依的 ClickOnce 批次時合併交付。 |
| 4 | OlsActions.dll、OlsBootstrapper.exe | 兩者共用從已簽署的應用程式與 Worker 檔案生成的 PayloadHashes，可送同一批。 |
| 5 | OLS-x64.msi | 核對 21 個安裝檔後，將已簽署 MSI 嵌入 Bundle。 |
| 6 | Burn engine | 拆出、簽署並重嵌進 Bundle。 |
| 7 | 最終 OLS 安裝 EXE | 驗簽外層、重驗引擎，核對內嵌 MSI、版本、先決元件清單與候選雜湊。 |

這張表描述依賴順序。實際核准次數取決於提供者支援的複合簽署配置，例如雙層 ClickOnce 智慧重封裝。參考 [SignPath 成品配置](https://docs.signpath.io/artifact-configuration/reference)。Microsoft 先決元件與 Utilities DLL 保留原始檔案。

每個簽署請求綁定審定 Git 提交、可信任的 GitHub Actions 執行、前一批已驗簽輸出與此次檔案清單。收到成品後核對名稱、SHA‑256、預期簽署者、完整簽章鏈和時間戳。完整發行候選還須重複驗證 Worker 的 11 個內嵌雜湊、ClickOnce 清單與 21 個安裝檔。本機 `Build-OlsOfflineInstaller.ps1 -Channel Release` 使用已核准的本地簽署憑證介面。SignPath 組織與簽章政策設定、雲端批次串接及 Azure／Windows 發行者信任實測等待資格與憑證設定。

## 發行收據

[公開安裝驗收](PUBLIC-RELEASE.md)綁定最終安裝 EXE 的 SHA‑256。驗收成功時再決定 GitHub Release 放行。公開原始碼工作流程只執行無簽章編譯與合成測試，簽署收據及乾淨機驗收另外核對。
