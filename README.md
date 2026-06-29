# Goodgudi Weekly Store Review

A small web app. Your team uploads the weekly **Reorder export** (`.xls`/`.xlsx`) and downloads a
multi-tab review workbook that flags underperforming SKUs per store.

## What it does
For every SKU it computes a **size-adjusted expected sale** per store (SKU weekly total × that store's
value-share), then flags any store selling **< 50%** of its expected. Each flag is split into:
- **Stock-out** — store stock 0 but warehouse has stock → replenish.
- **Display/Visibility** — store had enough stock but didn't sell → fix merchandising.
- **Under-stocked** (separate tab) — store sold through nearly all it had → send more stock.

Built-in safeguards: bulk-order spikes capped, tiny-average noise filtered, unfulfillable stock-outs
hidden, non-selling locations (e.g. MTH) auto-excluded.

## Run it locally (test before hosting)
```
pip install -r requirements.txt
streamlit run app.py
```
Opens at http://localhost:8501

## Host it free on Streamlit Community Cloud (one-time, ~10 min)
1. Create a free **GitHub** account → make a new repository (e.g. `goodgudi-store-review`).
2. Upload these two files to it: `app.py` and `requirements.txt`
   (GitHub web: *Add file → Upload files → Commit*).
3. Go to **https://share.streamlit.io** → sign in with the same GitHub account.
4. **Create app** → pick the repo, branch `main`, main file `app.py` → **Deploy**.
5. You get a permanent URL like `https://goodgudi-store-review.streamlit.app`. Share it with the team.

Each week: open the URL → upload the export → download the workbook. No installs for the team.

### Keeping it private (optional)
In the app's **Settings → Sharing** on Streamlit Cloud, set it to private and add your team's
email addresses. Only they can open it.

## Settings (sidebar)
- **Min SKU sales** (default 12/wk) — ignore slow movers.
- **Min expected to flag** (default 4/wk) — drop tiny-average noise.
- **Bulk cap** (default 4× typical) — neutralise one-off bulk orders.

## If store codes change
Edit the `NAME` dictionary at the top of `app.py`. Store columns are auto-detected from any
`<CODE> 30D Sold Qty` + `<CODE> Stk` pair, so new stores are picked up automatically.
