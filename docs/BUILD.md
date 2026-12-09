# 建置與合成測試

需要 Windows x64、PowerShell 7 及 **.NET SDK 10.0.404**。在倉庫根目錄執行 `dotnet --version` 應得到 `10.0.404`。[global.json](../global.json) 設定 `rollForward: disable`，其他 10.0.x SDK 或僅安裝 Runtime 都不足。建置 net48 另需 .NET Framework 4.8 Targeting Pack。編譯 Outlook 增益集及原生安裝器另需 Visual Studio 的 VSTO／Office 開發工具與 x64 C++ 工具鏈。

## 乾淨目錄的離線建置

先備妥相符 SDK 與完整的已核對 NuGet 套件快取。將 `NUGET_PACKAGES` 指向該快取，只用已取得的套件；這份草稿不含 SDK、套件快取與 SQLCipher DLL。在 PowerShell 切換到倉庫根目錄後執行：

```powershell
dotnet --version
foreach ($name in 'OLS.Core.Checks','OLS.Storage.Checks') {
    $project = "tests/$name/$name.csproj"
    dotnet restore $project --locked-mode --source $env:NUGET_PACKAGES -p:NuGetAudit=false
    if ($LASTEXITCODE) { throw "缺少離線建置相依或鎖定版本不符" }
    foreach ($tfm in 'net48','net10.0') {
        dotnet build $project -c Release -f $tfm --no-restore
        if ($LASTEXITCODE) { throw "建置失敗 $project $tfm" }
    }
}
```

兩個專案共用 [SqlCipherFixture.cs](../tests/SqlCipherFixture.cs)。預設輸出在倉庫自己的 `.build/bin`，不可從其他工作目錄複製產品程式碼或測試檔來補建置。

## 測試層次

| 項目 | 方式與所需條件 |
|---|---|
| Core | 執行 Release 版 OLS.Core.Checks，無參數測鎖與核准邏輯；另帶 `--tokenizer-check zh-TW` 測分詞。net48 執行 EXE，net10 可用相符的 x64 dotnet 執行 DLL。 |
| Storage | 使用 [測試語料](../tests/OLS.EvalCorpus/ranking_eval_v1.json) 與隔離的暫存目錄。OLS.Storage.Checks 的 `--step1a` 需要原生 SQLCipher DLL、其 SHA-256、全新 fixture 識別碼及上述語料。全套矩陣見 [SQLCipher 測試腳本](../phase0/Test-OlsSqlCipher.ps1)。不要使用 Outlook 的真實設定檔或索引。 |
| 安裝器和 Worker 交接 | 維護者需另外提供已審 EXE 解包、稽核收據、凍結基線、兩款 Runtime 與隔離測試 runner。[交接腳本](../phase0/Test-OlsPackagedWorkerHandoff.ps1) 不會僅憑這個原始碼倉庫完成同封包驗證。 |
| VSTO 與實機 | WPF 和存取拒絕合成測試無法證明 Outlook 首擊、實際郵件預覽或清單可見性。安裝、簽署與實機驗收另行處理。 |

## 候選簽署與路徑稽核設定

需要製作 Pilot 安裝包時，透過本機環境變數 `OLS_PILOT_CERTIFICATE_SUBJECT` 或 `Build-OlsOfflineInstaller.ps1` 的 `-PilotCertificateSubject` 指定核准憑證的完整主體，並提供證書指紋。簽署設定和簽署材料存放於倉庫外。

執行安裝包稽核時可用 `-PrivatePathMarker` 或本機 `OLS_PRIVATE_PATH_MARKER` 指定應攔截的私有目錄標記。通用路徑檢查可用 `phase0/Test-OlsInstallerPathAudit.ps1` 驗證。原始碼匯出工具需要提供同一次凍結基線、交接收據及其已核對的雜湊。

[圖示重現方式](assets/README.md)

缺少依賴時，記錄缺少的版本和未跑的測項。維護者的下載、簽署、登錄及部署腳本不屬於上述離線建置流程。


## GitHub Actions

[無簽章工作流程](../.github/workflows/ci.yml)固定使用 Windows Server 2022 Runner，先驗證 Visual Studio 的 VSTO 與 C++ 工具。它使用指定版本的 .NET SDK，核對原生相依項的版本與雜湊，編譯 Worker 和 AddIn，再執行 WPF、同步、郵件標籤與拒絕存取的合成測試。上傳成品只有測試收據。