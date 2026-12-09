# 表單便利店（免費 Excel 表單範本站）

狀態：v1（2026-12-06）。部署方式：GitHub Pages，main 分支的 /docs 資料夾。正式網址：https://starksean2015-bit.github.io/forms/ 。站名為暫定，可改。

## 這是什麼
繁體中文的免費 Excel 表單範本下載站。靠搜尋流量累積訪客，之後用廣告、聯盟行銷與付費範本包變現。
目前 8 份範本：報價單、請款單、排班表、收支記帳表、庫存管理表、2027 行事曆、估價單、收據。

## 結構
- `gen_templates.py`：用 openpyxl 產生所有 .xlsx 到 `docs/`
- `build_site.py`：產生預覽圖與靜態網頁到 `docs/`（純 HTML/CSS，無外部資源）
- `docs/`：要部署的整個網站（所有檔案放同一層，不分子資料夾）（任何靜態主機都可以，例如 GitHub Pages、Cloudflare Pages）

## 重建
```
python3 gen_templates.py docs
python3 <xlsx skill>/scripts/recalc.py docs/<檔名>.xlsx 90   # 每個檔都要跑，total_errors 必須是 0
BASE_URL=https://正式網址 python3 build_site.py                      # 有 BASE_URL 才會輸出 sitemap.xml 與 canonical
```
需要 LibreOffice（soffice）、pdftoppm、Pillow。

## 新增一份範本
1. 在 `gen_templates.py` 加一個產生函式（沿用 put/merged/guide/page 這些 helper；淺黃色＝使用者填寫；附「使用說明」工作表與範例列）。
2. 跑 recalc 確認 0 錯誤，並用 data_only 讀回幾個關鍵儲存格核對數字。
3. 在 `build_site.py` 的 `T` 清單加一筆（slug、標題、描述、特色、步驟、常見問題）。
4. 重建、用瀏覽器看過手機版面再部署。

## 原則
- 內容要真的有用：公式必須驗算、法規或日期資料必須有官方來源（2027 假日依人事行政總處 2026/5/21 公布的 116 年辦公日曆表，全年放假 121 日）。
- 不寫假評價、不假冒任何機關或品牌、不放未經查證的數字。
- 「關於本站」頁已揭露內容以 AI 協助製作。

## 待辦（需要站長本人）
- 一次性：GitHub 帳號、連到 Claude、開一個空的公開 repo（之後由 Claude 自動推送更新）。
- 之後視流量：自有網域（AdSense 需要）、Google Search Console、廣告與聯盟帳號、收款帳戶。
