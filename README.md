# CTG South Dashboard — Excel → HTML auto-update

`index.html` is the dashboard. Its data lives inside the file as `const NAME = …;` blocks.
When you upload a new Excel to `data/`, GitHub Actions rebuilds those blocks and commits the new `index.html`.
Design, layout and features are never touched by the script — only data blocks.

## Daily use (3 steps)
1. On GitHub open the repo → `data/` folder → delete the old `.xlsx` and **Add file → Upload files** the new one
   (keep **exactly one** `.xlsx` in `data/`; any file name is fine).
   Open/save it in Excel first so formula results are stored in the file.
2. Commit directly to `main`.
3. Open the **Actions** tab → "Update dashboard from Excel" turns green in ~1 minute → `index.html` is updated
   (GitHub Pages / your host picks it up automatically).

> বাংলায় সংক্ষেপে: `data/` ফোল্ডারে পুরোনো Excel মুছে নতুনটি আপলোড করুন (Excel-এ খুলে Save করে নিন) → `main`-এ Commit করুন →
> Actions ট্যাবে সবুজ টিক এলে `index.html` নিজে থেকে আপডেট হয়ে যাবে। HTML বা স্ক্রিপ্ট হাতে এডিট করতে হবে না।

## What updates automatically
All Excel sheets → dashboard modules (TSA Target vs Achievement, By Partner, KPI, Price List, Distribution, Base, Partner Winner, YLP).
New months are picked up from the sheet headers and appear in the month dropdowns; the latest month becomes the default.
Details and the sheet → block map: `HANDOFF.md`.

## One-time setup
- Push this whole folder to a GitHub repo (keep `.github/workflows/update-dashboard.yml`; `_gitignore` is `.gitignore`).
- Repo → Settings → Actions → General → Workflow permissions → **Read and write permissions**.
- (Optional) Settings → Pages → deploy from branch `main`, folder `/ (root)`.

## File structure
```
index.html                        dashboard (template + output)
data/CTG_South.xlsx               the only file you replace
scripts/build_dashboard.py        Excel → index.html data blocks
scripts/smoke_test.py             optional browser test
.github/workflows/update-dashboard.yml   automation
HANDOFF.md                        architecture, decisions, troubleshooting (for the next person/Claude)
```

## Run locally
```
pip install openpyxl
python scripts/build_dashboard.py --check   # dry run: which blocks would change
python scripts/build_dashboard.py           # rewrite index.html
```

## Troubleshooting (short)
- "keep exactly ONE .xlsx" → leave a single workbook in `data/`.
- Empty/zero values → the Excel was not saved by Excel (no cached formula values): open, Save, re-upload.
- Action fails → open the run log; the script prints which sheet/block failed. Full table in `HANDOFF.md` §7.
- Action green but site unchanged → check the "Auto-update dashboard data from Excel" commit and the Pages cache.

See `HANDOFF.md` for how it works and how to continue from another account.
