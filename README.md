# 請款項次統整

讀手寫米數的單線圖掃描檔，核對後統整每個項次有幾個，輸出 Excel。

- `app.py`：畫面（放掃描檔 → 核對米數 → 看結果）
- `scan.py`：讀掃描檔（印刷字、手寫米數、盤面框、調壓閥、軟管）
- `reader.py`：把圖面內容整理成請款明細
- `rules.py`：米數、尺寸、氣體 → 項次
- `updater.py`、`version.py`：檢查新版、自動更新
- `build_exe.py`：打包成 exe

[下載最新版](https://github.com/LPsT-CAD/billing-items/releases/latest)。使用時要自己準備 `對照表.xlsx`，這個檔、圖面和測試資料是內部資料，不放在 repo 和下載檔裡。

```
pip install rapidocr onnxruntime opencv-python pymupdf openpyxl tkinterdnd2 pillow truststore pyinstaller
python app.py
```
