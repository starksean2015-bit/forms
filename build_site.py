# -*- coding: utf-8 -*-
"""產生「表單便利店」靜態網站到 docs/。
用法：BASE_URL=https://example.com python3 build_site.py   （BASE_URL 可省略；有填才會輸出 sitemap 與 canonical）
前置：先跑 gen_templates.py 產生 docs/*.xlsx。網站檔案全部放在 docs/ 同一層。"""
import os, json, html, subprocess, datetime, glob
from PIL import Image, ImageChops

ROOT = os.path.dirname(os.path.abspath(__file__))
DIST = os.path.join(ROOT, os.environ.get('OUT_DIR', 'docs'))
BASE = os.environ.get('BASE_URL', '').rstrip('/')
SITE = '表單便利店'
TAGLINE = '免費 Excel 表單範本，下載就能用'
TODAY = datetime.date.today().isoformat()

T = [
 dict(slug='quotation', file='quotation.xlsx', dl='報價單範本.xlsx', name='報價單', crop=1.0,
  title='報價單範本 Excel 免費下載｜自動計算小計、營業稅與總計',
  desc='免費報價單 Excel 範本：填入品名、數量、單價，自動算出金額、小計、5% 營業稅與含稅總計，A4 一頁可直接列印或轉 PDF。免註冊。',
  intro='接案、做生意最常用的一張單。這份報價單把公式都設定好了：填品名、數量、單價，金額、小計、營業稅和含稅總計會自己算出來，版面是 A4 直式一頁，存成 PDF 就能寄給客戶。',
  feats=['金額、項次、小計、營業稅、總計全部自動計算', '營業稅率可改（預設 5%，報未稅價改成 0% 即可）', '「報價有效至」依報價日期與有效天數自動帶出',
         '含備註／付款條件與雙方簽章欄', 'A4 直式一頁寬，列印或另存 PDF 不跑版'],
  steps=['下載後用 Excel 開啟（也可上傳到 Google 試算表使用）。', '把淺黃色欄位改成你的公司資料與客戶資料。', '在明細填品名、數量、單位、單價，其餘自動計算。', '檢查總計與付款條件後，另存成 PDF 寄給客戶。'],
  faq=[('報價單要含稅還是未稅？', '兩種都可以，重點是寫清楚。這份範本同時列出未稅小計、營業稅與含稅總計，客戶一眼就能看懂；如果你只報未稅價，把營業稅率改成 0% 即可。'),
       ('明細超過 15 項怎麼辦？', '在第 25 列上方插入新列，再把上一列的公式向下複製，小計會自動涵蓋新增的列。'),
       ('可以用 Google 試算表開嗎？', '可以。把檔案上傳到 Google 雲端硬碟後用 Google 試算表開啟，公式都能正常運作。'),
       ('可以放自己的 Logo 嗎？', '可以，直接在標題列插入圖片即可，不影響公式。')]),
 dict(slug='payment-request', file='payment-request.xlsx', dl='請款單範本.xlsx', name='請款單', crop=1.0,
  title='請款單範本 Excel 免費下載｜含匯款資訊、訂金自動扣除',
  desc='免費請款單 Excel 範本：自動計算小計、營業稅、合計，並扣除已收訂金算出本期請款金額，附匯款資訊欄與付款到期日，A4 一頁列印。',
  intro='案子做完要跟客戶請款時用。除了自動算出小計、營業稅與合計，還會扣掉已收的訂金，直接顯示「本期請款金額」，並附上匯款資訊欄，客戶收到就知道要匯多少、匯到哪裡、什麼時候前要匯。',
  feats=['小計、營業稅、合計自動計算', '已收訂金自動扣除，顯示本期請款金額', '「付款到期日」依請款日期與付款天數自動帶出', '內建匯款資訊欄（銀行、戶名、帳號）', 'A4 直式一頁寬，可直接列印或轉 PDF'],
  steps=['下載後用 Excel 或 Google 試算表開啟。', '填入公司資料、客戶資料、請款單號與請款日期。', '在明細填請款項目、數量、單價；有收過訂金就填在「已收款項」。', '確認匯款資訊後，另存成 PDF 寄給客戶。'],
  faq=[('請款單和發票一樣嗎？', '不一樣。請款單是通知客戶付款的文件，不是統一發票；需要開立發票時，仍要依規定另外開立。'),
       ('沒有收訂金怎麼填？', '把「已收款項」填 0，本期請款金額就會等於含稅總計。'),
       ('可以分期請款嗎？', '可以。每一期各存一份檔案，在明細寫清楚是第幾期款，並把前面已收的金額填在「已收款項」。'),
       ('營業稅可以不算嗎？', '把營業稅率改成 0% 即可。')]),
 dict(slug='shift-schedule', file='shift-schedule.xlsx', dl='排班表範本.xlsx', name='排班表', crop=0.62,
  title='排班表範本 Excel 免費下載｜自動帶日期星期、統計工時',
  desc='免費月排班表 Excel 範本：輸入年月自動帶出日期與星期，下拉選班別，自動統計每人各班天數、總工時與每日各班人數。可自訂班別。',
  intro='餐飲、門市、診所、工廠都用得到的月排班表。輸入年份和月份，日期與星期會自動帶出、週末自動上色；每天用下拉選單選班別，右邊會統計每個人的上班天數與總工時，下方會統計每天各班有幾個人。',
  feats=['輸入年月，自動帶出當月日期與星期，週末自動上色', '班別代號、名稱、工時都可以自訂', '下拉選單排班，不怕打錯字', '自動統計每人各班別天數與總工時', '自動統計每天各班別人數，人力夠不夠一看就知道', 'A4 橫式一頁寬，可直接列印張貼'],
  steps=['下載後開啟，在左上角填年份與月份。', '到「班別設定」工作表調整班別代號與每班工時。', '回到排班表填姓名，每天的格子用下拉選單選班別。', '檢查右側總工時與下方每日人數，確認後列印。'],
  faq=[('可以改成自己的班別嗎？', '可以。在「班別設定」工作表直接改代號、名稱與工時，排班表的下拉選單與統計會跟著更新。'),
       ('超過 15 個人怎麼辦？', '在第 20 列上方插入新列，再把上一列的公式向下複製即可。'),
       ('會自動檢查有沒有違反勞基法嗎？', '不會。排班仍要自行確認符合勞動基準法關於例假、休息日與輪班間隔等規定，這份表只負責統計天數與工時。'),
       ('下個月要重新做一份嗎？', '把檔案另存一份，改左上角的月份並清掉舊的班別就可以繼續用。')]),
 dict(slug='income-expense-ledger', file='income-expense-ledger.xlsx', dl='收支記帳表範本.xlsx', name='收支記帳表', crop=0.45,
  title='收支記帳表 Excel 範本免費下載｜自動月報表與類別統計',
  desc='免費收支記帳表 Excel 範本：逐筆記錄收入支出，自動計算餘額，並自動產生每月收支報表、長條圖與各類別金額占比。適合個人、接案者與小店。',
  intro='給個人、接案者和小店用的簡單記帳表。每筆收支記一列，餘額自動更新；另外兩個工作表會自動整理出每個月的收入、支出、結餘和長條圖，以及每個類別花了多少、占總支出多少。',
  feats=['逐筆記帳，餘額自動計算', '月報表自動彙總 12 個月收入、支出、結餘，附長條圖', '類別統計自動算出各類別金額與占比', '類別可自行增修，下拉選單同步更新', '可記 500 筆，不夠用向下複製即可'],
  steps=['下載後開啟，在「收支明細」填期初餘額。', '每筆收支填一列：日期、類別、說明、金額。', '到「月報表」看每月收支與圖表，到「類別統計」看錢花在哪裡。', '換年度時另存新檔，改「月報表」左上角的年份。'],
  faq=[('日期要怎麼輸入？', '用 2027/1/4 這種格式輸入，月報表才能正確歸到月份。'),
       ('可以新增自己的類別嗎？', '可以。在「類別統計」工作表的類別欄直接修改或新增（最多 20 個），明細的下拉選單會同步更新。'),
       ('公司可以用嗎？', '小規模的收支紀錄沒有問題；正式的會計帳與報稅仍建議使用會計軟體或交給記帳士、會計師。'),
       ('可以用手機記嗎？', '可以。上傳到 Google 試算表後，用手機 App 就能新增記錄。')]),
 dict(slug='inventory-tracker', file='inventory-tracker.xlsx', dl='庫存管理表範本.xlsx', name='庫存管理表', crop=0.5,
  title='庫存管理表 Excel 範本免費下載｜進出貨自動計算、低庫存提醒',
  desc='免費庫存管理表 Excel 範本：登記進貨出貨，自動計算現有庫存與庫存金額，低於安全庫存自動標示「需補貨」。適合小型店家、網拍與辦公室耗材管理。',
  intro='小店、網拍賣家、辦公室耗材都適用的庫存表。先建立品項，之後每次進貨或出貨記一列，現有庫存和庫存金額會自動算出來；庫存低於你設定的安全庫存時，會自動標示「需補貨」。',
  feats=['進貨、出貨逐筆登記，現有庫存自動計算', '低於安全庫存自動標示「需補貨」，沒貨標示「缺貨」', '自動計算每個品項與全部的庫存金額', '品號用下拉選單選，品名自動帶出', '可管理 100 個品項、1,000 筆進出貨'],
  steps=['下載後開啟，在「庫存總表」建立品項與期初庫存、安全庫存。', '每次進貨或出貨，到「進出貨明細」新增一列。', '回到「庫存總表」看現有庫存、庫存金額與需補貨的品項。'],
  faq=[('安全庫存要設多少？', '可以用「平均每天用量 × 補貨需要的天數」再加一點緩衝來估，之後依實際情況調整。'),
       ('品號一定要填嗎？', '要。品號是進出貨明細對應品項的依據，請用文字格式（例如 A001）而且不要重複。'),
       ('可以多人一起用嗎？', '可以。上傳到 Google 試算表並共用，大家就能同時登記進出貨。'),
       ('品項超過 100 個怎麼辦？', '選取最後幾列向下拖曳複製公式即可擴充。')]),
 dict(slug='calendar-2027', file='calendar-2027.xlsx', dl='2027行事曆.xlsx', name='2027 行事曆', crop=1.0,
  title='2027 行事曆 Excel 免費下載（民國 116 年）｜含國定假日與連假',
  desc='2027 年（民國 116 年）行事曆 Excel 免費下載：一頁式年曆、12 個月月曆與國定假日、9 個連假一覽，依人事行政總處辦公日曆表整理，可直接列印。',
  intro='2027 年（民國 116 年）的行事曆，放假日依行政院人事行政總處公布的辦公日曆表整理。檔案裡有一頁式年曆、12 張可以寫字的月曆，以及國定假日和連假一覽表，全部可以直接列印。',
  feats=['一頁式年曆：國定假日與補假標紅色，週末標灰藍色', '12 張月曆（A4 橫式），每天都有空間寫行程', '國定假日與補假一覽表', '9 個 3 天以上連假整理', '2027 年全年無補班日'],
  steps=['下載後用 Excel 或 Google 試算表開啟。', '「2027 年曆」適合貼在牆上；「1月」到「12月」適合當月計畫表。', '需要的頁面直接列印，版面已設定好。'],
  faq=[('2027 年春節放幾天？', '2 月 4 日（四，小年夜）到 2 月 10 日（三），共 7 天。除夕是 2 月 5 日，初一是 2 月 6 日。'),
       ('2027 年有幾個連假？', '3 天以上的連假共 9 個：元旦、春節、228、兒童節及清明節、勞動節、國慶日、光復節、行憲紀念日，以及年底跨年。'),
       ('2027 年要補班嗎？', '不用，全年沒有補班日。'),
       ('民間公司也照這份放假嗎？', '辦公日曆表適用於政府機關；民間企業的放假與出勤依勞動基準法及勞動部規定辦理，國定假日原則上相同。')]),
 dict(slug='estimate', file='estimate.xlsx', dl='估價單範本.xlsx', name='估價單', crop=1.0,
  title='估價單範本 Excel 免費下載｜材料、工資分開列，自動算稅與訂金',
  desc='免費估價單 Excel 範本：材料單價與工資單價分開填，自動算出各項金額、材料合計、工資合計、優惠折讓、5% 營業稅、含稅總計與訂金、尾款。適合裝潢、水電、維修估價，A4 一頁可直接列印或轉 PDF，免註冊。',
  intro='裝潢、水電、修繕、維修這類「連工帶料」的工作，客戶最想知道材料多少錢、工錢多少錢。這份估價單把材料單價和工資單價分成兩欄，填好數量就會算出每一項的金額，並分別加總材料與工資；優惠折讓、營業稅、訂金和尾款也都會自動算好。',
  feats=['材料單價、工資單價分開列，金額＝數量 ×（材料＋工資）自動計算', '材料合計、工資合計、未稅小計自動加總', '可填優惠折讓，營業稅以折讓後金額計算（稅率可改，預設 5%）',
         '訂金比例可調（預設 30%），訂金與完工尾款自動算出', '「估價有效至」依估價日期與有效天數自動帶出', 'A4 直式一頁寬，含備註與雙方簽章欄，列印或另存 PDF 不跑版'],
  steps=['下載後用 Excel 開啟（也可上傳到 Google 試算表使用）。', '把淺黃色欄位改成你的店家資料、客戶資料與施工地點。', '逐項填項目、數量、單位、材料單價與工資單價；只有材料或只有工資時，另一欄留白。', '確認折讓、稅率與訂金比例後，另存成 PDF 或列印給客戶簽名確認。'],
  faq=[('估價單和報價單有什麼不同？', '兩者在實務上常混用。一般來說，估價單是「預估」費用，常見於裝潢、修繕、維修這類要到現場才知道實際數量的工作，完工後可能依實際數量調整；報價單則偏向雙方確認後就照價成交的正式報價。賣的是規格固定的商品或服務，可以改用本站的報價單範本。'),
       ('只有工資、沒有材料的項目怎麼填？', '材料單價留白（或填 0），只填工資單價即可，金額一樣會自動計算；只有材料、沒有工資也一樣。'),
       ('估價單要含稅還是未稅？', '兩種都可以，重點是寫清楚。範本同時列出未稅小計、營業稅與含稅總計；只報未稅價時把營業稅率改成 0% 即可。實際要不要加收營業稅，要看你的營業登記與開立發票的方式，有疑問請洽所在地國稅局。'),
       ('明細超過 18 項怎麼辦？', '在第 28 列上方插入新列，再把上一列的公式向下複製，材料合計、工資合計與小計會自動涵蓋新增的列。')]),
 dict(slug='receipt', file='receipt.xlsx', dl='收據範本.xlsx', name='收據', crop=1.0,
  title='收據範本 Excel 免費下載｜金額自動轉國字大寫，一式兩聯',
  desc='免費收據 Excel 範本：填入收款項目、數量與單價，自動加總並把金額轉成國字大寫（壹貳參），一張 A4 印出收執聯與存根聯，第二聯自動帶入不用重填。可直接列印或轉 PDF，免註冊。',
  intro='收到管理費、租金、訂金或代收款時開給對方的收據。這份範本只要在上半張填一次，下半張的存根聯會自動帶入同樣內容；合計金額會自動換成「壹、貳、參」的國字大寫。印出來沿虛線裁開，一聯交給付款人、一聯自己留底。',
  feats=['合計金額自動轉成國字大寫（壹貳參…），沒用到的高位數自動補零防塗改', '一式兩聯：上半張收執聯、下半張存根聯，第二聯自動帶入', '明細 4 項，數量 × 單價自動算金額與合計', '收款方式下拉選單（現金、匯款、支票、信用卡、其他）', 'A4 直式一頁，列印後沿虛線裁開即可'],
  steps=['下載後用 Excel 開啟（也可上傳到 Google 試算表使用）。', '在上半張的淺黃色欄位填收據編號、日期、付款人、收款項目與金額。', '把收款單位改成你的公司、店家或單位資料，填上經手人。', '列印後沿虛線裁開，簽章後第一聯交給付款人，第二聯自己留存。'],
  faq=[('收據可以代替統一發票嗎？', '不行。依加值型及非加值型營業稅法第 32 條，營業人銷售貨物或勞務原則上要開立統一發票；營業性質特殊的營業人和小規模營業人才得掣發普通收據、免用統一發票。非營業人的收款（例如個人房東收租、社區管委會收管理費）通常以收據為憑。你的情況該開哪一種，請洽所在地國稅局。'),
       ('收據要貼印花稅票嗎？', '依印花稅法第 5 條、第 7 條，銀錢收據每件按金額千分之四，由立據人貼印花稅票；但兼具營業發票性質的銀錢收據不在課徵範圍，另外還有免稅規定。實際是否需要貼用，建議向所在地的地方稅稽徵機關確認。'),
       ('金額大寫前面為什麼有「零」？', '沒用到的高位數自動補「零」，是為了避免事後被加寫數字，這是填寫收據時常見的防塗改寫法。範本最高支援到仟萬位（99,999,999 元）。'),
       ('可以用 Google 試算表開嗎？', '可以。金額大寫是用一般函數（MID、MOD、INT）算出來的，不依賴 Excel 專屬的數字格式，上傳到 Google 試算表或用 LibreOffice 開啟都能運作。')]),
]

CSS = """
:root{--b:#1F5F7A;--bl:#E8F1F5;--t:#1d2a33;--m:#5b6b76;--l:#d9e2e8;--bg:#f7f9fb;--a:#C0392B}
*{box-sizing:border-box}html{-webkit-text-size-adjust:100%}
body{margin:0;font-family:"Noto Sans TC","PingFang TC","Microsoft JhengHei",system-ui,sans-serif;color:var(--t);background:var(--bg);line-height:1.75;font-size:17px}
a{color:var(--b)}img{max-width:100%;height:auto;display:block}
.wrap{max-width:960px;margin:0 auto;padding:0 20px}
header.site{background:#fff;border-bottom:1px solid var(--l)}
header.site .wrap{display:flex;align-items:center;justify-content:space-between;height:60px}
.logo{font-weight:800;font-size:20px;color:var(--b);text-decoration:none;letter-spacing:.02em}
nav a{margin-left:18px;text-decoration:none;color:var(--m);font-size:15px}
.hero{padding:44px 0 28px}.hero h1{font-size:32px;line-height:1.3;margin:0 0 12px}
.hero p{color:var(--m);margin:0;max-width:640px}
.pills{display:flex;flex-wrap:wrap;gap:8px;margin-top:18px;padding:0;list-style:none}
.pills li{background:var(--bl);color:var(--b);border-radius:999px;padding:4px 14px;font-size:14px;font-weight:600}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(270px,1fr));gap:18px;padding:8px 0 40px}
.card{background:#fff;border:1px solid var(--l);border-radius:12px;overflow:hidden;text-decoration:none;color:inherit;display:flex;flex-direction:column}
.card:hover{border-color:var(--b)}
.card .thumb{background:#eef2f5;height:200px;overflow:hidden;border-bottom:1px solid var(--l)}
.card .thumb img{width:100%;height:100%;object-fit:cover;object-position:left top}
.card .body{padding:14px 16px 16px}.card h2{font-size:19px;margin:0 0 4px}
.card p{margin:0;color:var(--m);font-size:15px;line-height:1.6}
.tag{display:inline-block;font-size:12px;font-weight:700;color:var(--b);background:var(--bl);border-radius:4px;padding:1px 7px;margin-top:10px}
main.page{background:#fff;border:1px solid var(--l);border-radius:12px;padding:28px 26px;margin:26px 0 40px}
.crumb{font-size:14px;color:var(--m);margin:22px 0 -8px}.crumb a{color:var(--m)}
main.page h1{font-size:28px;line-height:1.35;margin:0 0 10px}
main.page h2{font-size:21px;margin:34px 0 10px;padding-left:10px;border-left:4px solid var(--b)}
.meta{color:var(--m);font-size:15px;margin:0 0 18px}
.btn{display:inline-block;background:var(--b);color:#fff;text-decoration:none;font-weight:700;padding:13px 26px;border-radius:8px;font-size:18px}
.btn small{display:block;font-weight:400;font-size:13px;opacity:.85}
.shot{border:1px solid var(--l);border-radius:8px;margin:22px 0;background:#fff;max-height:640px;overflow:hidden}
ul.ck{padding-left:0;list-style:none}ul.ck li{padding-left:28px;position:relative;margin:6px 0}
ul.ck li:before{content:"✓";position:absolute;left:4px;color:var(--b);font-weight:800}
ol{padding-left:22px}ol li{margin:6px 0}
details{border:1px solid var(--l);border-radius:8px;padding:12px 16px;margin:10px 0;background:var(--bg)}
summary{font-weight:700;cursor:pointer}details p{margin:8px 0 0;color:#34444f}
.rel{display:flex;flex-wrap:wrap;gap:10px;padding:0;list-style:none}
.rel a{display:block;border:1px solid var(--l);border-radius:8px;padding:8px 14px;text-decoration:none;background:#fff}
.note{background:var(--bl);border-radius:8px;padding:14px 16px;font-size:15px}
footer{border-top:1px solid var(--l);background:#fff;padding:22px 0 30px;color:var(--m);font-size:14px}
footer a{color:var(--m)}
@media(max-width:600px){body{font-size:16px}.hero h1{font-size:26px}main.page{padding:20px 16px}main.page h1{font-size:23px}nav a{margin-left:12px}}
"""

e = html.escape


def shell(title, desc, body, path, ld=None):
    canon = f'<link rel="canonical" href="{BASE}/{path}">\n<meta property="og:url" content="{BASE}/{path}">' if BASE else ''
    ldj = f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>' if ld else ''
    return f"""<!DOCTYPE html>
<html lang="zh-Hant-TW">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{e(title)}</title>
<meta name="description" content="{e(desc)}">
<meta property="og:title" content="{e(title)}">
<meta property="og:description" content="{e(desc)}">
<meta property="og:type" content="website">
<meta property="og:site_name" content="{SITE}">
{canon}
<link rel="stylesheet" href="style.css">
{ldj}
</head>
<body>
<header class="site"><div class="wrap"><a class="logo" href="index.html">{SITE}</a>
<nav><a href="index.html">全部範本</a><a href="about.html">關於本站</a></nav></div></header>
{body}
<footer><div class="wrap">© {TODAY[:4]} {SITE}｜範本可自由用於個人與商業用途｜<a href="about.html">關於本站與使用條款</a></div></footer>
</body>
</html>
"""


def previews():
    os.makedirs(DIST, exist_ok=True)
    tmp = os.path.join(ROOT, 'prev')
    os.makedirs(tmp, exist_ok=True)
    for t in T:
        src = os.path.join(DIST, t['file'])
        stem = t['slug']
        subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', tmp, src], capture_output=True, timeout=180)
        pdf = os.path.join(tmp, t['file'].replace('.xlsx', '.pdf'))
        subprocess.run(['pdftoppm', '-r', '96', '-f', '1', '-l', '1', '-png', pdf, os.path.join(tmp, 'p_' + stem)], capture_output=True)
        png = sorted(glob.glob(os.path.join(tmp, 'p_' + stem + '*.png')))[0]
        im = Image.open(png).convert('RGB')
        box = ImageChops.difference(im, Image.new('RGB', im.size, (255, 255, 255))).getbbox()
        im = im.crop((max(box[0] - 14, 0), max(box[1] - 14, 0), min(box[2] + 14, im.width), min(box[3] + 14, im.height)))
        if t['crop'] < 1:
            im = im.crop((0, 0, im.width, int(im.height * t['crop'])))
        im = im.quantize(colors=128).convert('RGB')
        im.save(os.path.join(DIST, stem + '.png'), optimize=True)
        t['w'], t['h'] = im.size


def page_template(t):
    faq = ''.join(f'<details><summary>{e(q)}</summary><p>{e(a)}</p></details>' for q, a in t['faq'])
    rel = ''.join(f'<li><a href="{o["slug"]}.html">{e(o["name"])}範本</a></li>' for o in T if o is not t)
    size = os.path.getsize(os.path.join(DIST, t['file'])) // 1024
    body = f"""<div class="wrap">
<p class="crumb"><a href="index.html">全部範本</a> › {e(t['name'])}</p>
<main class="page">
<h1>{e(t['title'].split('｜')[0])}</h1>
<p class="meta">格式：Excel（.xlsx），可用 Google 試算表開啟｜免費、免註冊｜更新：{TODAY}</p>
<p>{e(t['intro'])}</p>
<p><a class="btn" href="{t['file']}" download="{e(t['dl'])}">下載 {e(t['name'])}範本<small>Excel 檔・約 {size} KB・免註冊</small></a></p>
<img class="shot" src="{t["slug"]}.png" width="{t['w']}" height="{t['h']}" alt="{e(t['name'])}範本預覽畫面" loading="lazy">
<h2>這份範本有什麼</h2>
<ul class="ck">{''.join(f'<li>{e(x)}</li>' for x in t['feats'])}</ul>
<h2>怎麼用</h2>
<ol>{''.join(f'<li>{e(x)}</li>' for x in t['steps'])}</ol>
<p class="note">淺黃色的格子是要你填的；其他格子有公式，會自動計算。檔案裡的「使用說明」工作表有更完整的說明。</p>
<h2>常見問題</h2>
{faq}
<h2>其他免費範本</h2>
<ul class="rel">{rel}</ul>
</main></div>"""
    ld = {'@context': 'https://schema.org', '@type': 'FAQPage',
          'mainEntity': [{'@type': 'Question', 'name': q, 'acceptedAnswer': {'@type': 'Answer', 'text': a}} for q, a in t['faq']]}
    return shell(f"{t['title']}｜{SITE}", t['desc'], body, f"{t['slug']}.html", ld)


def page_index():
    cards = ''.join(f"""<a class="card" href="{t['slug']}.html"><div class="thumb"><img src="{t["slug"]}.png" width="{t['w']}" height="{t['h']}" alt="{e(t['name'])}範本" loading="lazy"></div>
<div class="body"><h2>{e(t['name'])}</h2><p>{e(t['feats'][0])}</p><span class="tag">Excel</span></div></a>""" for t in T)
    body = f"""<div class="wrap">
<section class="hero"><h1>{TAGLINE}</h1>
<p>{'、'.join(t['name'] for t in T[:8])}等 {len(T)} 份範本。公式都設定好了，打開填資料就能用。</p>
<ul class="pills"><li>完全免費</li><li>免註冊、不用留 Email</li><li>Excel 與 Google 試算表都能開</li><li>可商業使用</li></ul></section>
<section class="grid">{cards}</section></div>"""
    ld = {'@context': 'https://schema.org', '@type': 'WebSite', 'name': SITE, 'description': TAGLINE}
    return shell(f'{SITE}｜{TAGLINE}', '免費 Excel 表單範本下載：' + '、'.join(t['name'] for t in T[:8]) + f'等 {len(T)} 份。公式已設定好，免註冊，可商業使用。', body, '', ld)


def page_about():
    body = """<div class="wrap"><main class="page">
<h1>關於本站與使用條款</h1>
<h2>這個網站在做什麼</h2>
<p>表單便利店提供工作上常用的 Excel 表單範本，全部免費下載，不需要註冊，也不用留 Email。每份範本都把公式設定好，並附上使用說明。</p>
<h2>範本怎麼做出來的</h2>
<p>本站的範本與說明文字以 AI 協助製作。每份範本上架前，都會用試算表軟體重新計算一次，確認公式沒有錯誤、範例數字正確。</p>
<h2>使用條款</h2>
<ul class="ck"><li>範本可以自由用於個人與商業用途，可以修改，也可以放上自己的公司名稱與 Logo。</li>
<li>請不要把範本原封不動拿去轉售，或重新上架到其他範本網站。</li>
<li>範本依「現況」提供。使用前請自行確認計算結果與內容符合你的需求；因使用範本產生的損失，本站不負賠償責任。</li></ul>
<h2>不是法律、稅務或會計意見</h2>
<p>範本與說明只是一般性的工具與資訊，不構成法律、稅務、會計或勞動法規上的專業意見。涉及報稅、開立發票、排班是否合法等問題，請以主管機關的規定為準，或洽詢專業人士。</p>
</main></div>"""
    return shell(f'關於本站與使用條款｜{SITE}', '表單便利店提供免費 Excel 表單範本。這裡說明範本的製作方式、使用條款與免責聲明。', body, 'about.html')


def main():
    os.makedirs(DIST, exist_ok=True)
    previews()
    open(os.path.join(DIST, 'style.css'), 'w', encoding='utf-8').write(CSS.strip() + '\n')
    pages = {'index.html': page_index(), 'about.html': page_about()}
    for t in T:
        pages[t['slug'] + '.html'] = page_template(t)
    for name, content in pages.items():
        open(os.path.join(DIST, name), 'w', encoding='utf-8').write(content)
    open(os.path.join(DIST, 'robots.txt'), 'w').write('User-agent: *\nAllow: /\n' + (f'Sitemap: {BASE}/sitemap.xml\n' if BASE else ''))
    if BASE:
        urls = ''.join(f'<url><loc>{BASE}/{"" if n == "index.html" else n}</loc><lastmod>{TODAY}</lastmod></url>' for n in pages)
        open(os.path.join(DIST, 'sitemap.xml'), 'w').write(f'<?xml version="1.0" encoding="UTF-8"?><urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">{urls}</urlset>')
    print('built', len(pages), 'pages;', sum(os.path.getsize(p) for p in glob.glob(DIST + '/**/*', recursive=True) if os.path.isfile(p)) // 1024, 'KB total')


if __name__ == '__main__':
    main()
