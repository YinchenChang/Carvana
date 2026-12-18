# Carvana（CVNA）個股模型

命題＋營收線＋收支平衡＋信用風險。架構比照 company-models 的 Oracle v0.4（`docs/plan/個股模型原則_命題加營收分部.md`）與 CoreWeave 收支模型的收支精神。

## 資料、計算與成品（2026-12-18 起，比照 company-models「AI 供應鏈」的做法）
- **輸入**：`data/inputs/in.csv`——建置程式裡寫死的輸入列（一列一個輸入：名稱、基準、單位、標記、低、高、來源、說明、第二來源）。改輸入就改這份 CSV，不改建置程式的常數（兩邊不同時以 CSV 為準）。由其他輸入或事實總帳算出的列（`program_fields` 或不在表內）仍由程式產生。
- **事實總帳**：`data/facts/quarterly.csv`（季度與年度實績，一列一個項目）、`data/facts/other.csv`（債務明細、ABS 管理組合、上半年合計等）、`data/facts/sources.csv`（文件清單）。
- **計算**：`tools/textdb/engine.py`（從 company-models `tools/textdb` 複製，另加 IRR；對齊 LibreOffice 計算語意）。建置流程裡的 `soffice` 由替身 `tools/textdb/bin/soffice` 接手，不需要安裝 LibreOffice。
- **成品**：`dist/*.xlsx`（活頁簿，每格公式可查）與閱讀頁 `dist/*個股閱讀頁*.html`。成品是產出，不是事實來源；不要在 xlsx 上手改。

## 建置
```
bash model/build.sh model/dist/<日期>_Carvana個股模型_v<版本>.xlsx          # 建置＋程式重算＋逐格自我核對
SENS=1 JOBS=4 bash model/build.sh model/dist/<…>.xlsx                       # 改了輸入或公式時先重跑敏感度
python3 tools/reading_page/carvana.py model/dist/<…>個股閱讀頁<…>.html model/data/reading_page_ledger.json   # 閱讀頁
```

## 核對
- `python3 tools/textdb/engine.py model/dist/<…>.xlsx`：整本公式由程式重算，與檔內存值逐格比對（相對誤差 1e-9）。
- 搬家驗收（2026-12-18）：以 CSV 重建的 v0.3.2 與原成品（LibreOffice 重算）逐格比較，7,106 格中唯一差異是 Q!A1 說明文字裡的資料路徑；公式文字 0 差異。
