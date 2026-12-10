# Outlook Local Search（OLS）

OLS 是個人開發的 Windows 本機郵件搜尋增益集，適用於 **Windows x64 與傳統 Outlook x64**。這是 **1.0.3 Pilot 的公開原始碼候選**。OLS 自有程式碼採 MIT 授權，可從 GitHub Actions 取得已驗收的可攜試用版。

## 操作示範

[![OLS 操作預覽，搜尋、勾附件和選取原信](docs/assets/ols-feature-preview.gif)](docs/USAGE.md)

[看 1 分 55 秒操作影片與圖文說明](docs/USAGE.md) · [首次安裝可攜版](docs/AGENT-INSTALL.md)

## 使用方式

從 Outlook 功能區選「搜尋郵件」，輸入關鍵字或指定寄件者、主旨及日期。預設只搜尋目前資料夾，不含子資料夾。OLS 在目前 Windows 帳號下維護加密索引，搜尋面板會顯示已納入來源且符合保護政策的結果。

- **搜尋**會更新面板上的郵件卡片。單擊卡片可選取原信並嘗試將它帶入中央清單。
- **導入中央篩選**會變更目前 Outlook 資料夾的檢視。最多導入 50 封，背景可以繼續統計總數；用「還原清單」回到原檢視。
- **關閉退場 OLS** 可從浮球右鍵執行；要在同一個 Outlook 再次使用，可按功能區的「搜尋郵件」。

## 文件

- [建置環境與合成測試](docs/BUILD.md)
- [使用 PowerShell 或 Agent 安裝可攜版](docs/AGENT-INSTALL.md)
- [安裝、升級、修復與移除](docs/PILOT.md)
- [已知限制與問題回報](docs/REPORTING.md)
- [第三方元件與待補授權文件](THIRD_PARTY_NOTICES.md)

見 [MIT 授權](LICENSE)、[隱私政策](docs/PRIVACY.md)及 [Code signing policy](CODE_SIGNING.md)。第三方元件適用其各自的授權。
