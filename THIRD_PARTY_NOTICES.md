# OLS Pilot 1.0.3 第三方元件聲明與審查

本清單保留前一輪 Pilot 的元件與分發審查依據。OLS 自有程式碼採 [MIT](LICENSE)，第三方內容依下列條款。正式候選使用外部 Microsoft 先決元件，驗收時另以該版成品的清單為準。

本清單依 2026-12-08 候選 EXE、從該 EXE 解出的 MSI 和離線先決元件，以及原始碼的 NuGet 鎖檔核對。以 EXE SHA-256 `84FEC002E81CDE31EDABD58E17D9F92A6D4E192E49FAB57DBA4EA4196D2D2D71` 識別檢查對象。

## 原始碼草稿內含

| 內容 | 位置與使用方式 | 授權與聲明 |
|---|---|---|
| Unicode Character Database 17.0.0 衍生表 | `src/OLS.Core/SearchData/Unicode-17.0.0.txt`。`OLS.Core.csproj` 把等長 Unihan 與 simple case folding 資料及其授權嵌入 `OLS.Core.dll`。 | Unicode License V3。草稿已附 Unicode, Inc. 1991–2026 年版權與許可聲明，候選 MSI 的聲明也附該本文。保留資料、版本與聲明的對應。 [Unicode 17.0.0 資料](https://www.unicode.org/Public/17.0.0/ucd/) · [草稿授權全文](src/OLS.Core/SearchData/Unicode-LICENSE.txt) |

## 僅供建置或測試

下列六項出現在專案或測試的 `packages.lock.json`。逐項核對候選 Worker 的 `OLS.Worker.deps.json` 與解包目錄，均未列作此版 Worker 的 NuGet runtime dependency，亦無對應獨立 DLL。Windows/.NET Runtime 安裝項有自己的內容與授權。

| 元件 | 版本 | 授權證據 |
|---|---|---|
| System.Memory | 4.5.3 | 本機同版 NuGet 包附 MIT 本文及第三方聲明。 |
| System.Buffers | 4.4.0 | 本機同版 NuGet 包附 MIT 本文及第三方聲明。 |
| System.Numerics.Vectors | 4.4.0 | 本機同版 NuGet 包附 MIT 本文及第三方聲明。 |
| System.Runtime.CompilerServices.Unsafe | 4.5.2 | 本機同版 NuGet 包附 MIT 本文及第三方聲明。 |
| Microsoft.NETCore.Platforms | 1.1.0 | 本機同版 NuGet 包附 `dotnet_library_license.txt` 與 `ThirdPartyNotices.txt`，按該本文登錄。 |
| NETStandard.Library | 2.0.3 | 本機同版 NuGet 包附 MIT 本文及第三方聲明。 |
| .NET SDK、Visual Studio、WiX 工具鏈 | SDK 10.0.404、VS 2022、WiX 5.0.2 | 建置工具依自身許可條款使用。WiX SDK 與擴充套件的檔名及雜湊由建置收據固定，實際進入成品的程式碼另見下表。 |

## 隨候選 EXE 散布

### 進入應用程式或引導程式的元件

| 元件與版本 | 實際位置和依據 | 公開包應備文件與現況 |
|---|---|---|
| SQLCipher 4.20.0、SQLite 3.54.1 | `Worker/ols_sqlcipher_x64.dll`。本機凍結 SQLCipher 來源的 `VERSION` 與 build script 可對照。 | SQLCipher 為 BSD-3-Clause，SQLite 隨附 public-domain 說明。兩份完整原文均已保存在審查證據，候選 MSI 已附這兩份聲明。 [SQLCipher 來源](https://github.com/sqlcipher/sqlcipher/tree/v4.20.0) · [SQLite 版權](https://www.sqlite.org/copyright.html) |
| OpenSSL 3.5.9 | 編譯選項 `no-shared`，以 `libcrypto.lib` 靜態連入 `Worker/ols_sqlcipher_x64.dll`。 | Apache-2.0。凍結來源的 `LICENSE.txt` 已附在候選 MSI 聲明中，保留來源版權與適用歸屬聲明。 [OpenSSL 同版來源](https://github.com/openssl/openssl/tree/openssl-3.5.9) |
| Microsoft.Data.Sqlite.Core 10.0.15 | `Worker/Microsoft.Data.Sqlite.dll`。Worker 依賴清單、NuGet nuspec 及 EF Core 來源 commit `8e0f8ed2312954727f8919d7d1c2f78b483b4ee7` 一致對應。 | MIT。已取同 commit 完整原文。現有候選只複製 `PACKAGE.md`，發行材料需補 MIT 全文與權利聲明。 [原文](https://raw.githubusercontent.com/dotnet/dotnet/8e0f8ed2312954727f8919d7d1c2f78b483b4ee7/src/efcore/LICENSE.txt) |
| SQLitePCLRaw.core、SQLitePCLRaw.provider.dynamic_cdecl 2.1.13 | Worker 目錄各一個同名 DLL，兩者均列於 `.deps.json`。 | 兩份同版 nuspec 均宣告 Apache-2.0，版權為 Copyright 2014–2024 SourceGear, LLC。已有完整 Apache-2.0 原文，候選只列 core 的 nuspec，發行材料需附全文與兩項歸屬。未在這兩包找到獨立 NOTICE，仍需確認能逐版對應的上游是否另有適用聲明。 [core](https://www.nuget.org/packages/SQLitePCLRaw.core/2.1.13) · [provider](https://www.nuget.org/packages/SQLitePCLRaw.provider.dynamic_cdecl/2.1.13) · [Apache-2.0 全文](https://www.apache.org/licenses/LICENSE-2.0.txt) |
| WiX Toolset 5.0.2 Burn、dutil、balutil | Burn engine 進入包裝 EXE。實際原生編譯記錄將 `dutil.lib` 與 `balutil.lib` 鏈入 `OlsBootstrapper.exe`，其中 balutil 出自 BootstrapperApplicationApi 套件。 | 依 v5.0.2 MS-RL 第 3 節，對實際含上游程式碼的發行檔提供對應來源及授權，保留該版本的歸屬聲明。現有候選的通用 WiX 連結不足以確定含 OLS 自訂程式碼的 bootstrapping 成品已滿足要求。公開前準備對應來源、編譯設定及完整 MS-RL，並確認靜態連結檔的適用範圍。 [v5.0.2 授權全文](https://github.com/wixtoolset/wix/blob/v5.0.2/LICENSE.TXT) |
| Microsoft.Office.Tools.Common.v4.0.Utilities.dll | MSI 應用程式層，檔案版本 10.0.30319.1，組件版本 10.0.0.0。 | VS 2022 REDIST 按檔名列出，可依適用 Visual Studio 條款隨應用程式分發未修改的副本。發行前保存實際套件來源和該發行者適用的 Visual Studio 許可與合規紀錄。 [VS 2022 REDIST](https://learn.microsoft.com/en-us/visualstudio/releases/2022/redistribution#microsoft-visual-studio-tools-for-office) |
| Microsoft.Office.Tools.Outlook.v4.0.Utilities.dll | MSI 應用程式層，檔案版本 10.0.30319.1，組件版本 10.0.0.0。 | 同一 VS 2022 REDIST 小節逐檔列出。適用條件與驗收證據同上。 [VS 2022 REDIST](https://learn.microsoft.com/en-us/visualstudio/releases/2022/redistribution#microsoft-visual-studio-tools-for-office) |

### 隨 Burn 離線鏈交付的 Microsoft 安裝程式

三個解出安裝檔的 SHA-256 都與原建置收據吻合。再散布審查應分別對應各檔案的原始授權。

| 安裝檔與檔案版本 | 再散布證據及公開包待辦 |
|---|---|
| `ndp48-x86-x64-allos-enu.exe`，4.8.04115.00 | Microsoft 文件明列 .NET Framework 4.8 redistributable 與開發者隨應用程式部署方式，REDIST 有未修改的對應離線安裝類別。已從同一檔案讀出英文 EULA，其可散布程式碼條款要求保留原安裝程式且不可修改。發行時附適用條款並保留雜湊證據。 [4.8 部署指南](https://learn.microsoft.com/en-us/dotnet/framework/deployment/deployment-guide-for-developers) · [離線安裝器 REDIST 條款](https://learn.microsoft.com/en-us/visualstudio/releases/2026/redistribution#net-framework-462-and-later-versions) |
| `vstor_redist.exe`，10.0.60912.00 | Microsoft VSTO 安裝文件確認這個安裝檔是 Office 解決方案的 Runtime Redistributable。兩個 Utilities DLL 的 REDIST 條目沒有替代此 EXE 的條款。已從同一檔案讀出英文 EULA。它記載安裝與使用權，並對提供他人複製及轉讓設限。現有證據尚未將獨立的分發許可逐條對應到把原 EXE 內嵌在第三方離線包的形式。此項是離線包放行待辦。 [VSTO Runtime 官方說明](https://learn.microsoft.com/en-us/visualstudio/vsto/how-to-install-the-visual-studio-tools-for-office-runtime-redistributable?view=visualstudio) |
| `dotnet-runtime-10.0.15-win-x64.exe`，10.0.15.36629 | Microsoft 的 Windows .NET 產品散布採 .NET Library License。第 3 節已有物件碼再散布的條件。已從同版原始安裝鏈取出 Burn EULA 與 dotnet-host MSI 的 LICENSE.txt 及 ThirdPartyNotices.txt。公開包須保持程式內附用途，落實分發商及外部使用者條款、歸屬與通知要求。 [產品授權指引](https://github.com/dotnet/core/blob/main/license-information.md) · [.NET Library License](https://dotnet.microsoft.com/en-us/dotnet_library_license.htm) |

同批審查目錄保存實際解包的 `THIRD_PARTY_NOTICES.txt`、授權本文、NuGet 中繼資料與逐檔雜湊。這份原始碼聲明可用於後續更新公開包內文，尚需核對適用的上游 `NOTICE` 和 Microsoft 版本對應，並完成 WiX 對應來源交付。

## 隨附授權本文

- [Microsoft.Data.Sqlite.Core 10.0.15 MIT](third-party/Microsoft.Data.Sqlite.Core-10.0.15-MIT.txt)
- [SQLitePCLRaw 2.1.13 Apache-2.0](third-party/SQLitePCLRaw-2.1.13-Apache-2.0.txt)
- [WiX 5.0.2 MS-RL](third-party/WiX-5.0.2-MS-RL.txt)
