# 請款項次統整

讀手寫米數的單線圖掃描檔，核對後統整每個項次有幾個，輸出 Excel。

- `app.py`：畫面（放掃描檔 → 核對米數 → 看結果）
- `scan.py`：讀掃描檔（印刷字、手寫米數、盤面框、調壓閥、軟管）
- `reader.py`：把圖面內容整理成請款明細
- `rules.py`：米數、尺寸、氣體 → 項次
- `build_exe.py`：打包成 exe

執行和打包都需要 `對照表.xlsx` 放在同一個資料夾。這個檔、圖面和測試資料是內部資料，不放在 repo。

```
pip install rapidocr onnxruntime opencv-python pymupdf openpyxl tkinterdnd2 pillow pyinstaller
python app.py
```
