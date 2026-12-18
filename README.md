# Packing Material Dashboard — Malpani Products Pvt Ltd

A Power BI–style web dashboard built from your two Excel files:

1. **Stock report** (`2 Daily Stock Report Packing Material.xlsx`) — Current Stock, No Of Month Stock, Consumption sheets
2. **Daily PO list** (`17.12.2026.xlsx`) — open purchase orders with delivery dates, GR quantities and prices

It gives a complete overview (stock health, zero-stock & low-cover risks, PO ageing, supplier-wise pending value) and a **one-click follow-up mail button** for every late or part-supplied PO. It runs free on **GitHub Pages** and updates itself whenever you replace the two Excel files in the repo.

---

## ▶️ Open it now (on this computer)

Double-click `index.html` — the dashboard opens with the sample data built from your current files (as on **18.12.2026**).

To refresh with newer files any time:
- Click **📦 Stock Report .xlsx** and pick the latest stock report, and **🧾 PO List .xlsx** for the latest PO list — **or simply drag & drop the files onto the page**.
- Everything is parsed in your browser (SheetJS). Nothing leaves your machine.

## ☁️ Put it on GitHub (so it is accessible anywhere)

This folder is already a complete GitHub-ready site (static HTML/CSS/JS + a GitHub Pages workflow in `.github/workflows/pages.yml`).

**One-time setup**

1. Re-login to GitHub once (the saved token on this PC has expired):
   ```
   gh auth login -h github.com
   ```
2. Double-click **`publish-to-github.bat`** (it creates the repo `packing-material-dashboard`, pushes this folder, and enables GitHub Pages).
   - Or manually:
     ```
     gh repo create packing-material-dashboard --public --source=. --push
     ```
     Then in the repo: **Settings → Pages → Build and deployment → Source: GitHub Actions**.
3. Wait ~1 minute, then open:
   `https://<your-username>.github.io/packing-material-dashboard/`

**⚠️ Privacy note:** this repo currently contains your stock/PO Excel files in `data/stock.xlsx` + `data/po.xlsx` (and the same data in `data/sample-data.js` + `data/cleaned/*.csv`) so the site works immediately. Only make the repo **public** if that data is okay to publish. If it is not: create the repo as **private** (GitHub Pages on a private repo needs a paid plan), or delete `data/stock.xlsx`, `data/po.xlsx`, `data/sample-data.js` and `data/cleaned/` before pushing — the dashboard will then simply start empty and you (or anyone opening it) can drag & drop the Excel files locally. The mail-draft and KPI features all still work that way.

## 🔄 Weekly update (the “upload files → dashboard updates” flow)

On GitHub Pages the page auto-loads these two files from the repo on every visit:

| Repo file | Replace with |
|---|---|
| `data/stock.xlsx` | Latest *Daily Stock Report Packing Material* file |
| `data/po.xlsx` | Latest daily PO list (e.g. `17.12.2026.xlsx`) |

So your weekly job is just: **upload the two new Excel files into `data/` with those exact names** (GitHub web UI → repo → `data/` → Add file → Upload, or `git push`). The live dashboard rebuilds itself on the next page load — no code changes, no Power BI refresh.

> The “as-on” date defaults to the date printed on the stock report; you can override it in the date picker at the top and all late calculations update instantly.

Optional: to also regenerate the offline sample data + Power BI CSVs from the committed files, run:
```
python tools/build_sample_data.py
```
(this reads `data/stock.xlsx` + `data/po.xlsx` and rewrites `data/sample-data.js` and `data/cleaned/*.csv`.)

## ✉️ Late-PO follow-up mails

- **PO table:** filter *“⏰ All late”* (default) — every row has **✉ Draft Mail**. Red = late with **no supply yet**, amber = late **part-supplied**.
- **Supplier summary:** one row per supplier with all their late lines; **✉ Mail Supplier** drafts **one mail listing every pending PO in a table** (PO no, dates, item, balance qty, days overdue).
- **“Draft one mail per late supplier”** queues a draft per supplier: open it in your mail app, send, and the next draft appears automatically.
- The draft opens in a preview popup first — fill the supplier’s **To:** address (e-mail IDs are not in the Excel files), edit the wording if you like, then click **✉ Open in my mail app** (uses `mailto:` → Outlook/Windows Mail/your default app) or **Copy draft**.
- Add your name/designation/phone once in the top-right box; it is saved in the browser and used in every sign-off.
- The tone is polite but firm and time-bound (“request your confirmation today itself”), and tables/exports (CSV buttons) are included for records.

## 📊 What the dashboard shows

The page is organised into **tabs** in the top bar (each tab shows only its own information; the URL hash — e.g. `#pos` — selects a tab directly):

- **📊 Overview tab — KPIs + Action Centre:** items tracked, zero-stock %, low cover (<2 months), slow/excess (>6 months), open PO lines/POs/suppliers, late lines split (no-supply vs part-supplied), late balance value, due-in-7-days.
- **Action Centre:** auto-generated priorities — zero-stock items with regular consumption, low-stock items that also have a late PO (chase those suppliers first), worst late supplier, oldest overdue PO, deliveries due this week, slow-moving blockage, total pending PO value.
- **Charts:** stock-health donut, late lines by supplier, overdue ageing buckets, top consumption items, items by packing category, pending PO value by supplier.
- **Tables:** full stock table and full PO table (search + filters + supplied-progress bars), CSV export for late POs / all POs.

## 🧩 Power BI Desktop

Cleaned, ready-to-import tables are in `data/cleaned/` (`stock.csv`, `po.csv`); step-by-step Power BI instructions and DAX measures are in **`powerbi/README-PowerBI.md`**. The web dashboard above is the hosted, always-updated equivalent — use Power BI only if your team specifically needs a `.pbix`.

## 📁 Folder map

```
index.html, style.css, app.js     the dashboard (no build step)
data/stock.xlsx, data/po.xlsx     ← replace these two on GitHub to update the live dashboard
data/sample-data.js               built-in copy of the current data (offline fallback)
data/cleaned/*.csv                Power BI-ready tables
tools/build_sample_data.py        regenerates sample-data.js + CSVs from the two Excel files
powerbi/README-PowerBI.md         Power BI Desktop steps + DAX
.github/workflows/pages.yml       GitHub Pages deployment
publish-to-github.bat             one-click repo create + push + Pages
```
