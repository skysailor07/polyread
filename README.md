# PolyRead

Windows 桌面程式，可閱讀與編輯 PDF、Word、Excel、PowerPoint，並轉換 Word 與 PDF。全部在本機執行，不會上傳檔案。

## 使用

執行 `npm run dist` 後，會在 `release/` 產生兩個版本：

- `PolyRead-Setup-1.0.1.exe`：安裝版，會把 PolyRead 加進檔案總管的「開啟檔案」清單，不會更改預設程式。
- `PolyRead-Portable-1.0.1.exe`：免安裝版。

程式沒有數位簽章，第一次執行時 Windows SmartScreen 可能會顯示警告。

| 格式 | 閱讀 | 編輯 | 備註 |
| --- | --- | --- | --- |
| PDF | ✓ | 改文字、加文字、螢光筆、手繪、方框、圖片、簽名、頁面增刪與排序 | |
| DOCX / XLSX / PPTX | ✓ | ✓ | |
| DOC / XLS / PPT | ✓ | ✓ | 需要 Microsoft Office，開啟時轉成新格式，原檔不變 |

## 限制

- PDF「改文字」會蓋住舊字再寫上新字，舊字仍留在檔案裡，不能用來遮蔽機密。
- PDF 註記存檔後會成為頁面的一部分，重新開啟後無法再移動。
- PDF 轉 Word 會重建段落、有框線的表格與圖片；向量圖表不會保留，掃描檔不做文字辨識。
- Excel 的條件式格式會保留在檔案裡，但畫面上不顯示；不支援巨集與樞紐分析表的操作。
- PowerPoint 的動畫會保留在檔案裡，但播放時不顯示。

## 開發

```powershell
npm install
npm start          # 執行
npm run dist       # 打包到 release/
```

測試：`node test/formula.mjs`，以及 `bash test/run.sh pdf xlsx pptx docx misc`。設定環境變數 `POLY_EXE` 可改測打包後的程式。

## 授權

本專案採用 [MIT 授權](LICENSE)。

使用的 npm 套件依各自的授權條款，打包時會整理成 `dist/THIRD-PARTY-LICENSES.txt`。
