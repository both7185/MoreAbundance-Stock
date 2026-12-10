# PO Summary App (สรุปและรวมรายการใบสั่งซื้อ)

Upload any number of Thai PO PDFs → get the summary Excel in the exact layout of
`ตารางสรุปและรวมรายการใบสั่งซื้อวัตถุดิบประกอบอาหาร`, with live formulas.

**Sheet layout:** ลำดับ | หมวดหมู่ | รายการสินค้า | หน่วย | **จำนวนรวม** | ราคา/หน่วย | one *จำนวน* column per date | จำนวนเงินรวม | ทุน | ทุนรวม | กำไร | กำไรรวม.
A PO whose file name has a bracket tag gets its own column right after that date's normal column, in the order
normal → a tag with โฟม → a tag with เย็น → other tags. The header shows the tag as written in the file name, e.g. `(กล่องโฟม)`. `(อัพเดทใหม่)` alone is not a tag,
so `PO 14 ก.ย. 69 (อัพเดทใหม่)` goes in the normal column and `PO 14 ก.ย. 69 (มื้อเย็น - อัพเดทใหม่)` in the มื้อเย็น column.
If one column gets both a file and its อัพเดทใหม่ version, the screen warns so the old one can be removed.
จำนวนรวม is `=SUM(<date columns>)` and จำนวนเงินรวม is `=จำนวนรวม*ราคา/หน่วย`, so editing a day's quantity or a price updates the totals.
ทุน comes from the product list (blank if unknown); ทุนรวม = ทุน×จำนวนรวม, กำไร = ราคา/หน่วย−ทุน, กำไรรวม = กำไร×จำนวนรวม. ทุน can be edited in the 🗂️ tab or in 💰 ทุนสินค้า on the first page.

## Run

**Windows:** double-click `run.bat`. The first run creates `.venv` and installs the packages, then it opens http://localhost:8501.
Requirements: Python 3.10+ ("Add python.exe to PATH" ticked when installing) and internet access on the first run.
To copy the app to another PC, copy everything **except the `.venv` folder**. `run.bat` rebuilds a broken `.venv` automatically anyway.

**Any OS:**
```bash
python -m venv .venv
.venv/bin/pip install -r requirements.txt     # Windows: .venv\Scripts\pip ...
.venv/bin/streamlit run app.py
```

**4. เทียบราคาต่อหน่วยกับข้อมูลสินค้า** (bottom of the page) compares each item's ราคา/หน่วย in these POs with
**ราคาต่อหน่วย** in the product data: ✅ same, ❌ different (red row, with PO − Data), ➖ no price in the data yet,
⚠️ not in the product data. It is a check only: the POs, the table and the Excel do not change.
**💾 อัปเดตราคาต่อหน่วยใน Data** under it copies the price from the latest-dated PO of each product in the upload
into the product data (products already in the data only), after showing the list.

## Monthly total tab (📅 รวมยอดทั้งเดือน)

Upload all of a month's POs (many PDFs, or one `.zip` of the folder). You get an Excel file with two columns,
**ใบสั่งซื้อ** (the PO name from the file name) and **ยอดรวม**, plus **รวมทั้งเดือน** (`=SUM`) at the bottom.

* `(อัพเดทใหม่)` / `(อัปเดตใหม่)` in a file name is ignored for ordering and removed from the shown name.
  For example, `PO 14 ก.ย. 69 (มื้อเย็น - อัพเดทใหม่)` → `PO 14 ก.ย. 69 (มื้อเย็น)`.
* Rows are sorted by the date in the file name. On the same date the order is: no bracket → `(มื้อเย็น)` → `(กล่องโฟม)` → anything else.
  If a file name has no date, the PDF's ใช้ในวันที่ is used instead. The order lives in `SUFFIX_ORDER` in `monthly_report.py`.
* ยอดรวม is the printed `เป็นเงิน` of each PO by default. A switch uses the sum of qty × price instead.
  Some POs round their printed total to whole baht, and the screen flags those.

## Product data tab (🗂️ ข้อมูลสินค้า)

* Edit cells directly. Add a row with **+** on the table toolbar. Delete rows by ticking them and clicking the bin. Then press **💾 บันทึก**.
* **เรียงตาราง** sorts the view by หมวดหมู่ (Thai dictionary order), Sup no., ร้านหลัก or รายการ. It is for viewing only:
  the saved list order (ลำดับ) does not change. That order decides the sequence of products that share a Sup no. in the Excel.
* **ร้านหลัก** is a dropdown of shops. **Sup no. follows the shop automatically**, like the old XLOOKUP. To change a code
  or add a shop, use the 🏷️ tab.
* **ราคาต่อหน่วย** (before ทุน) is the selling price per unit as on the POs. The PO page compares against it (step 4).
* **ชื่อใน PO** lists other spellings used in POs, separated by `|` (e.g. `ปลาช่อน | ปลาช่อนสด`).
* Download as Excel, or import an Excel file such as `DATA P BOTH.xlsx`. Importing **replaces** the whole list.

## Sup code tab (🏷️ รหัส Sup)

`M-211`: position 1 **M** (Market) · position 2 **2** (ของสด) · positions 3-4 **11** (running number).

* **➕ เพิ่มร้านใหม่**: type the shop name and pick *Sup ตัวที่ 1* and *Sup ตัวที่ 2* from the dropdowns, which show each meaning in brackets.
  The last 2 digits are assigned automatically as the highest number already used **in that position-2 group** + 1.
  Groups are shared across letters, e.g. group 1 runs C-101, C-102, C-103, S-104 … S-107, so the next one is 08.
* **Shop list**: rename a shop or change its code, and every product of that shop follows. A shop that still has products cannot be deleted.
* **Code meanings**: add, edit or delete letters and digits. The row order of the *Sup ตัวที่ 1* table is the sort order of the Excel
  (A → C → M → S → X by default).
* Import / export `Sup no.xlsx` (both sheets: การตั้งชื่อ and ชื่อ Sup).

The **unmatched-items panel** in the daily tab uses the same dropdowns. Either pick an existing shop, or type a new shop name and choose
Sup ตัวที่ 1 / 2. The preview table shows the resulting Sup no. before you save.

## Stock page (📦 สต็อกสินค้า)

A separate page (sidebar), not linked to the PO features. Data: `stock.json`.

* **Table**: ชื่อสินค้า, รหัส, หมวด, จำนวนในสต็อก, หน่วย, ขั้นต่ำ, สถานะ, วันหมดอายุ, ประวัติ.
  Turn on ✏️ แก้ไขตาราง to edit ชื่อสินค้า / หมวด / หน่วย / ขั้นต่ำ, then press 💾 บันทึก. Moving an item to another หมวด gives it a new code:
  the category letter + the next number of that category (history follows the item).
* **Status** from ขั้นต่ำ: 0 = Out of stock (red), below ขั้นต่ำ = Low stock (orange), otherwise Available (green).
* **➕ สินค้าเข้า**: search by name or code, then เข้า / จำนวนในสต็อก (change it for a re-count) / วันหมดอายุ (optional) /
  วันที่บันทึก → ยอดหลังบันทึก. Taking stock out is done with 📤 เบิกสินค้าออก.
* **📤 เบิกสินค้าออก**: pick the delivery date (วันที่ส่งของ, not the day it is typed in) and the place it goes to
  (โรงเรียนนายร้อย จปร / โรงพยาบาลนายร้อย จปร / พลทหารโรงพยาบาล). Each date + place is one ใบเบิก, listed like folders:
  open it again to edit it, and make a new one for the next delivery day or another place. In a ใบเบิก, add items to the list:
  item → expiry lot (the earliest expiry is picked first; each lot shows how much is left) → จำนวน → ➕ เพิ่ม. The same item
  can be on several lines with different lots. Change จำนวน or delete lines in the table. The stock is cut when
  💾 บันทึกใบเบิก is pressed; saving an edited ใบเบิก changes the stock only by the difference, and 🗑️ ลบใบเบิกนี้ puts
  everything back into its lots. The history shows each change with หมายเหตุ "ใบเบิก ส่ง dd/mm/yyyy".
  📥 Download Excel (next to 💾 บันทึกใบเบิก) gives the saved ใบเบิก as a file (date and place in the heading and the file name): ลำดับ, รหัส, สินค้า, หมวด,
  วันหมดอายุ (ล็อต), จำนวนเบิก, หน่วย, หมายเหตุ (blank, for notes), with signature lines; set to print on one A4 page width.
* **วันหมดอายุ** lists every lot still in stock with its quantity, one per line (up to 3, then "…อีก N ล็อต").
  Click the cell to edit the dates / quantities, add or delete lots.
* **ประวัติ**: click 📜 ดูประวัติ at the end of a row to open that item's movements in a pop-up (closed with ✕).
  The 📜 ประวัติทั้งหมด button shows every item's movements in one pop-up. Kept for 90 days.
* **🆕 เพิ่มสินค้าใหม่**: name, code (suggested automatically) and หมวด only.
* **🗑️ ลบสินค้า**: search the item, tick the confirmation, delete. Its old movements stay in 📜 ประวัติทั้งหมด
  (marked ลบแล้ว), and its code is not reused while they are there.
* Codes: ของสด M · ของแปรรูป P · ผัก V · ผลไม้ F · เครื่องปรุง I · ของแห้ง D · เครื่องดื่ม B · ของหวาน S · อื่นๆ X (e.g. `I-001`).

## Price comparison page (⚖️ เทียบราคา)

A separate page (sidebar), not linked to the PO or stock features. Nothing is downloaded: the result is a table on the page.

* Upload **1. ไฟล์ราคา จปร** (columns used: รายการ, หน่วย, ราคาพค, ราคาซื้อ) and **2. ไฟล์ราคากลางบ้านราชวิถี**
  (รายการ, ราคากลาง/หน่วย, หน่วย), each as PDF or Excel (.xlsx). The columns are found from the header words (on each
  page of a PDF; the header row of an Excel sheet). Excel is the most exact.
* A PDF that holds text (e.g. printed from Google Sheets) is read directly. A **scanned** PDF (pages that are only pictures)
  is read with OCR (Tesseract, Thai), about 3 seconds a page: each page is turned upright, straightened, the table lines are
  found and every column is read on its own. Prices come out reliably; product names may have small spelling slips.
  Tesseract is installed on Streamlit Cloud by `packages.txt`; on a PC without it only text PDFs can be read.
* The same product of both files is shown on one row, with the two files as two column groups (จปร left, ราชวิถี right).
  Rows follow the ราชวิถี list (starting with กระชาย); items only in the จปร file come last. Filter: ทั้งหมด / มีทั้ง 2 ไฟล์ /
  ชื่อไม่ตรงกัน (ตรวจดู) / มีแค่ไฟล์ จปร / มีแค่ไฟล์ราชวิถี, plus a search box. An orange หน่วย cell means the two files use different units.
* Names that are the same (ignoring spaces) go on one row. Names that are **more than 70% similar** are paired
  automatically too (the most similar pair first, each item used once); their names are shaded yellow so they can be
  checked by eye, and the filter **ชื่อไม่ตรงกัน (ตรวจดู)** lists only them. Everything else stays unpaired. Nothing is
  saved: the page only reads the two uploaded files.

### Where the website keeps its data (Supabase, GitHub `data` branch as backup)

The disk on Streamlit Cloud is temporary, so the editable data (`products.csv`, `sup_codes.json`, `stock.json`)
is kept somewhere else (see `storage.py`):

| secrets | data kept in |
|---|---|
| `[supabase]` (+ `[github]`) | Supabase table `app_files`, one row per file. While `[github]` is set, every save is also copied to the `data` branch as a backup. |
| only `[github]` | the GitHub `data` branch (below) |
| none (`run.bat`) | the files in the folder |

Moving to Supabase (once):

1. Supabase dashboard → **SQL Editor** → New query → paste all of `supabase/schema.sql` → **Run**.
2. Streamlit app → **⋮ → Settings → Secrets**, add (keep the `[github]` block for now):
   ```toml
   [supabase]
   url = "https://xxxx.supabase.co"     # Project URL, without /rest/v1/
   key = "sb_secret_xxxxxxxx"           # Project Settings → API Keys → secret key (not the publishable key)
   ```
3. Open the app. Files Supabase does not have yet are copied once from the `data` branch (read only).
   Sidebar → **🗄️ ที่เก็บข้อมูล** → 🔍 เทียบข้อมูล shows whether Supabase and GitHub hold the same data.
4. When you are happy, remove the `[github]` block (or set `github_backup = false` under `[supabase]`)
   to stop the backup copy. The `data` branch stays on GitHub as it was.

If `[supabase]` is set but `schema.sql` has not been run, or the key is not the secret key, the app keeps
using GitHub only and says why at the top of the page. Every Supabase save keeps the previous version
in `app_file_history` (last 300 per file).

### GitHub `data` branch

The disk on Streamlit Cloud is temporary, and it is reset to the files on `main` at every deploy.
So the app keeps the editable data in a **separate branch, `data`**:

| branch | contains | written by |
|---|---|---|
| `main` | code, plus the starting copy of `products.csv` / `sup_codes.json` / `stock.json` | you (`git push`) |
| `data` | the live `products.csv`, `sup_codes.json` and `stock.json` | the app, on every 💾 save |

* The app downloads `data` when a page opens (at most once a minute) and commits there on every save.
  Pushing code to `main` never touches it, and a commit to `data` does not redeploy the app.
* The `data` branch is created automatically from `main` the first time the app runs with the secrets below.
* The history of every data change is on GitHub: switch to the `data` branch → *Commits*.
* ⚠️ After that, editing `products.csv` / `sup_codes.json` on your PC and pushing to `main` has **no effect** on the website.
  Change data on the website instead (the 🗂️ / 🏷️ tabs, including Excel import).
  To get the website's data onto your PC, run `git fetch` then `git checkout origin/data -- products.csv sup_codes.json`.

Setup (once):

1. On GitHub, go to **Settings → Developer settings → Personal access tokens → Fine-grained tokens → Generate new token**.
   Under Repository access choose *Only select repositories* (this repo). Under Permissions, set **Contents: Read and write**.
2. On share.streamlit.io, open the app → **⋮ → Settings → Secrets** and paste:
   ```toml
   [github]
   token  = "github_pat_xxxxxxxx"
   repo   = "your-name/your-repo"
   branch = "main"            # code branch
   path   = "products.csv"    # folder of the data files in the repo
   data_branch = "data"       # optional, default "data"
   ```

When running locally (`run.bat`) without secrets, the files in the folder are the data.

## Bill matching page (🔗 จับคู่บิล)

Pairs each transfer slip (Electronic bill from K PLUS / Krungsri ...) with the photo of its handwritten bill,
and makes a PDF of them. Nothing is saved: the pictures stay in memory while the page is open.
Every picture on the page can be clicked to see it large (click again or ✕ to close).

1. Upload **all** pictures in one box: slips and handwritten bills mixed (receipts, POS screens and chat screenshots
   count as bills). Pictures (jpg/png/webp) or `.zip` files (also zips inside the zip), any number, in file-name
   order (`_2` before `_10`).
   A second, optional box takes **order files** (PDF, e.g. `16-11.pdf`, `16-11.1.pdf`): see step 7.
2. Every picture is read once by **RapidOCR** (PP-OCR models on onnxruntime, in `requirements.txt`; it also reads
   handwritten digits), about 1-2 s a picture on Streamlit Cloud. Without it the page falls back to Tesseract
   (`packages.txt`), which reads handwriting poorly.
   * A picture with a masked account number (`xxx-x-x9503-x`) and an amount is a **slip**; its amount is the first
     amount on it. Everything else is a **bill**.
   * A bill's amount is the largest number on it that equals a slip amount. If none does, a number one digit away
     from exactly one slip amount is used and marked ⚠️ เดา. Otherwise it stays empty for the user to type.
   * On the user's three sets: all 160 pictures were sorted right, all 92 slip amounts were right, and about 80% of
     the bill amounts were found.
3. **① รอยืนยัน**: a bill and the one slip with the same amount, side by side. ✅ ยืนยัน (or ✅ ยืนยันทั้งหมด) moves
   them to ③. ✖ ไม่ใช่ only stops that pair from being suggested again; ↩️ ยกเลิก ✖ ไม่ใช่ brings them all back.
   When an amount has several slips, the bill is shown with all of them (ก, ข, ...) to pick one.
4. **② ยังไม่มีคู่**: bills with no matching slip (fix the amount, or pick a slip by hand) and slips with no bill
   (pick a bill by hand). The hand-pick lists **every** slip / bill, also ones rejected with ✖ and ones already
   paired (they move to the new pair). ↔ switches a picture between slip and bill when it was sorted wrong.
5. **➕ Groups**: several handwritten bills of one shop paid with one transfer, **or** one handwritten bill paid with
   several transfers (or several of each). In the ➕ section under ② pick the slips and the bills (both lists take
   several). Every picture has its amount under it and can be edited there. ✅ จับคู่เป็นกลุ่ม only works when **both
   totals are equal**; the line above it shows each total and the difference.
   * When 2-3 unpaired bills add up to one picked slip, or 2-3 unpaired slips add up to one picked bill, the section
     offers that set (ใช้ชุดนี้).
   * From a ② card: a bill can join a slip that is already paired (➕ รวมกลุ่มกับบิลเขียนมือเดิม), and a slip can join
     a bill that is already paired (➕ รวมกลุ่มกับบิลโอนเดิม).
6. **③ จับคู่แล้ว**: confirmed pairs and groups, with both totals. A pair's slip can be changed to any slip in the
   dropdown. ✏️ แก้กลุ่ม opens a group in the ➕ section to add or remove pictures or fix amounts; ↩️ ยกเลิกคู่ /
   ยกเลิกกลุ่ม sends them all back to ②.
7. **④ Preview และดาวน์โหลด PDF** (no order files): A4 portrait, like the Canva files. First every slip without a confirmed bill,
   one per page and centred, then one page per confirmed pair. Both groups follow the slip upload order. A tick box
   adds the unpaired bills at the end.
   On a pair page the bill is top-left and the slip bottom-right, **never covering each other**: the page is split
   side by side or top/bottom where the two pictures come out largest (`pair_layout`).
   A group page puts the bills in a grid (e.g. two side by side on top) with the slips below (one slip at the right,
   several side by side), or all in one grid with the slips in the last cells, whichever is larger (`group_layout`);
   nothing covers anything. A 1 bill + 1 slip page keeps the pair layout.
8. **Order files** (the ใบรับรองแทนใบเสร็จ PDFs made in Google Sheets; text PDFs, not scans): each file's lines
   (name + amount, down to the รวม row) are read, and each confirmed pair / group / lone slip is put on the line with
   its amount (a group with several slips counts as their total). Every order file gets **its own PDF**, with the receipts in the file's line order.
   * An amount found in several files (or more receipts than lines with that amount) is shown with its pictures
     and a ⚠️ เลือกไฟล์ dropdown; receipts whose amount is in no file can be added to a file by hand (they go last).
   * Lines with no receipt are listed (❌ in each file's table).
   * Each output's name starts as the uploaded file's name and can be edited. One button per file, plus a .zip of
     all. A tick box puts the order file's own pages in front.
   * The one-file output (everything, not by order file) is still there as the last download.
9. **Preview** (at the end of ④, `bill_match_preview.py`): every page of the chosen output file, one under the other,
   as it will print. Changes are kept per output file, and the downloads use them (the PDF matches the preview).
   * Drag a picture to move it; drag a corner to resize it (the shape is kept). ⤢ เต็มหน้า fills the page.
   * The paired pictures (🔒 จับคู่แล้ว) can be moved and resized on their page but **not removed**.
   * ＋ แทรกหน้า between the pages (and ＋ เพิ่มหน้าท้ายไฟล์ at the end) adds an empty page; 🗑 removes a page that
     was added by hand. The automatic pages cannot be removed.
   * "เพิ่มรูปหรือ PDF": extra pictures, or PDFs **split into one picture per page**. They appear in the tray on the
     left, with the uploaded pictures that are in no PDF yet. Drag one onto a page (an empty page: it fills the page),
     onto a ＋ (a new page with it), or click it and then click a page. Pictures placed by hand can be dragged to
     another page and removed (✕ เอาออก or Delete).
   * ↶ ย้อนกลับ / Ctrl+Z undoes, ↺ จัดใหม่ puts a page's paired pictures back, ↺ ล้างที่แก้ในไฟล์นี้ drops every change
     to the file. Arrow keys nudge the selected picture (Shift: 10 pt).
   * The editor is a Streamlit custom component (`st.components.v2`, no build step) inside a fragment, so a change only
     reruns the preview part. When pairs change later, edits stay on the pages whose pictures are the same, and the
     added pages stay after the page they followed (`bill_match.compose`).

## Stack

| Layer | Choice | Why |
|---|---|---|
| UI | **Streamlit** | Multi-file upload, editable review tables, and download in about 150 lines; no frontend build |
| PDF | **PyMuPDF** (`find_tables` + `get_texttrace`) + **fontTools** | Table grid detection plus glyph-level access, needed to repair the Thai text (see below) |
| Excel | **openpyxl** | Writes formulas, merged headers, fills, borders and freeze panes |
| Glue | pandas | Only for the on-screen tables |

## Files

| File | Purpose |
|---|---|
| `app.py` | Streamlit UI: upload → check each file → preview/edit categories → download |
| `po_extractor.py` | PDF → `PurchaseOrder` (PO no., วันที่, ใช้ในวันที่, items, printed total) |
| `report_builder.py` | Group by (name, unit, price), split qty by date, build the styled workbook |
| `catalog.json` | Name/unit aliases (e.g. ปี๊บ → ปิ๊บ) |
| `storage.py` | Where the data files are saved: Supabase (with GitHub backup), GitHub only, or local |
| `supabase_store.py` / `supabase/schema.sql` | Supabase table `app_files` access / the SQL that creates it |
| `datastore.py` | Sync of the data files with the GitHub `data` branch |
| `products.py` | Product list logic: matching, Sup no. sort, Excel import/export, GitHub save |
| `products.csv` | **Product list (Data)**: หมวดหมู่, รายการ, หน่วยนับ, ทุน, ร้านหลัก, Sup no., ชื่อใน PO. Edited in the 🗂️ tab |
| `sup_codes.py` | Sup no. codes: meanings, shop list, next running number, Excel import/export |
| `sup_codes.json` | **Sup codes**: meaning of position 1 (A/C/M/S/X) and position 2 (0-9), and every shop → Sup no. Edited in the 🏷️ tab |
| `stock.py` / `stock_page.py` | Stock page: data logic (codes, status, lots, history) / Streamlit UI |
| `stock.json` | **Stock**: items with quantity, ขั้นต่ำ and expiry lots, plus 90 days of movements. Edited on the 📦 page |
| `price_compare.py` / `compare_page.py` | Price comparison page: reading the price-list PDFs (text or OCR) and matching names / Streamlit UI |
| `bill_match.py` / `bill_match_page.py` / `bill_match_preview.py` | Bill matching page: sorting and reading the pictures (RapidOCR), suggesting pairs, reading order files, building the PDFs / Streamlit UI / the page editor of the Preview (drag, resize, insert pages) |
| `packages.txt` | System packages for Streamlit Cloud: Tesseract OCR with Thai, for scanned price lists (and the bill page when RapidOCR is missing) |

## Things worth knowing

**Broken Thai text in the PDFs.** These POs are exported from Word with TH SarabunPSK, which writes a faulty
ToUnicode table. As a result, pdfplumber and plain PyMuPDF return `น ้าตาล`, `น าตาล`, `ชิ น`, `ซีอิ๊วด า`, and the
garbage differs per file. The extractor ignores that table. It maps each glyph ID back to Unicode through the
embedded font's own cmap, folds Thai presentation forms (U+F700–F71A), and rebuilds `ำ`. Both sample files
come out clean and reconcile to their printed `เป็นเงิน` totals to the satang.

**Which date makes the columns.** Both sample POs have the header `วันที่ ๒ ตุลาคม ๒๕๖๙`. Your template
splits by `ใช้ในวันที่` (6 and 7 ต.ค.), so that is the default. The sidebar switches to the header date. You can also
type a date per file in step 1 if one can't be read. POs that land on the same date are summed into one column pair.

**Name/unit aliases.** To reproduce the template exactly, `catalog.json` renames
`ซีอิ๊วขาวตราง่วนเชียง → ซีอิ๊วขาวง่วนเชียง`, `คื่นช่าย → คืนช่าย`, and `ปี๊บ → ปิ๊บ`. Edit or empty these maps as
you like, or switch them off in the sidebar.

**Categories and sort order (Data).** Each PO item is looked up by name in `products.csv`, ignoring spaces
and any extra spellings listed in **ชื่อใน PO**. หมวดหมู่ comes from the product list. Rows are sorted by
**Sup no.**: the letter in the order A → C → M → S → X, then the number (A-001, A-002 …), then the row order of the product list.
Items not in the list go to the bottom with a blank หมวดหมู่, and the daily tab offers to link them or add them.
Sup no. appears on the web page only; it is not a column in the Excel file.

**Checks shown per file.** Each line's qty × price is compared with the printed amount, the sum is compared with the printed total,
row numbers must be continuous, and both dates must be found. The Excel also keeps the template's
`Original PO Total` and `Variance Check` rows.

**Limits.** The PDFs must be text-based, which these are. A scanned or photographed PO has no text layer and would need OCR first.
The parser expects this PO form's 8-column table (ลำดับ | รายการ | หน่วยนับ | จำนวน | หน่วยละ บาท/สต. | จำนวนเงิน บาท/สต.).
It re-reads the header row when present, so moved columns are handled.
