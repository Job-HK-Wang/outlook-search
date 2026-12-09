# OLS 圖示來源

本候選的圖案由此專案新繪，包含置於深綠圓角底上的信封與放大鏡。[SVG 母稿](ols-mark.svg)只使用幾何圖形與純色，素材來源不依賴網路圖片、品牌商標或字型。

[產生腳本](generate-icons.py)使用 Python 3.12 與 Pillow 11.0.0。執行 `python docs/assets/generate-icons.py` 會寫入三個執行期資源。加上 `--check` 可比對輸出位元組。

| 資源 | 格式 |
|---|---|
| OLS.ico | 16、24、32、48、64、128、256 像素七層，供增益集、Worker 與安裝器引用 |
| OlsRibbon32.bmp | 32×32 不透明 RGB24，供功能區 IPictureDisp 使用 |
| OlsIcon.png | 512×512 RGB24，供文件與資產檢視使用 |
