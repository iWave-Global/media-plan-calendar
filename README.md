# Media Plan Calendar (iWave Global)

A static website that replaces the monthly *Media Plan Calendar* Excel sheets
(Form No: iG-QMSFR-MK-01-R1.0-MP). It runs entirely in the browser and is hosted free on **GitHub Pages**.

- **Dashboard**: totals, published / pending / planned, posts per month by channel, content mix, topics, overdue items, published posts that still have no link, and what's coming up in the next 14 days.
- **Calendar**: month view, plus a *Planner* view that uses the same layout as the Excel form (weeks × Social Media / Email / Events / Long Videos / Short Videos). Click a day to add a post, click a post to edit it, and drag posts to move them.
- **All posts**: a sortable table. You can change a post's status inline and add the post link (LinkedIn, YouTube, blog…) in one click.
- **Filters**: search, period, channel, status, content type, topic/product line, and has link / missing link.
- **Export Excel**: one sheet per month in the calendar template (green = published, red = pending, clickable post links), plus an optional "Post List" sheet.
- **Import Excel**: load the existing workbook (or a newer copy) straight from the browser.
- **Share links**: each post has a link (`…/#post=ID`) that opens it directly.
- **Change history & notifications**: every save records who added, edited, deleted or restored which post. When you open the site you see what others changed since your last visit. While it's open, new changes pop up within about a minute, and you can turn on desktop alerts. Deleted posts can be restored from the history.

## 1. Put it on GitHub Pages (about 5 minutes)

1. On GitHub, create a new repository, for example `media-plan-calendar`. Make it **Private** if your plan supports private Pages; otherwise **Public**. Note that a public site can be read by anyone who has the URL.
2. Upload **all files in this folder**, keeping the folder structure: `index.html`, `css/`, `js/`, `data/`, `assets/`, `tools/`, `.nojekyll`.
   *Drag-and-drop works: on the repo page, choose **Add file → Upload files**.*
3. Go to **Settings → Pages**. Under *Build and deployment*, set **Source: Deploy from a branch**, **Branch: `main`**, **Folder: `/ (root)`**, then click **Save**.
4. After about a minute the site is live at `https://<your-user-or-org>.github.io/media-plan-calendar/`.

Or from a terminal:

```bash
cd media-plan-calendar
git init && git add . && git commit -m "Media plan calendar"
git branch -M main
git remote add origin https://github.com/<you>/media-plan-calendar.git
git push -u origin main
```

## 2. Let the team save changes (GitHub sync)

The site reads **`data/posts.json`** from the repository, so everyone sees the same plan.
Edits are saved in your browser right away. To publish them to the team:

1. Create a **fine-grained personal access token**: GitHub → Settings → Developer settings → *Fine-grained tokens* → **Generate new token**.
   - *Repository access*: **Only select repositories** → this repo
   - *Permissions → Repository → Contents*: **Read and write**
2. On the website, open **⋯ → GitHub sync settings**. Owner and repo are filled in automatically on GitHub Pages. Paste the token, click **Test connection**, then **Save**.
3. From now on, every **Save** goes straight to GitHub (`data/posts.json`). The top pill shows *Saving to GitHub…* and then *Synced with GitHub*. If a save fails (no internet, for example), the change is kept in the browser and you can retry from the pill.
   GitHub Pages republishes in about a minute. Edits by two people are merged post-by-post.

Add **your name** in the same dialog so it shows in the change history. If you leave it empty, your GitHub name is used.

The token is stored only in that browser (localStorage). It is never written into the repo. Each editor uses their own token.
People without a token can still view, filter and export everything.

## 3. Day-to-day use

| Task | How |
|---|---|
| Add a post | **＋ New post**, or click any day in the Calendar (shortcut: `n`) |
| Add many posts at once | **＋ Multiple**: one row per post, or paste rows copied from Excel (Date · Channel · Title · Status · Link) |
| Add the live post URL | *All posts* → **+ Add link** (also marks the post Published), or open the post and paste it into *Post link* |
| Move a post | Drag it to another day (in Planner view you can also drag it to another channel) |
| Multi-day event | Set an *End date* |
| Find posts with no link | Dashboard → *Published without link*, or Filters → *Missing link* |
| Monthly Excel for records | **Export Excel**, then pick the month range. Choose whether current filters apply |
| Back up | ⋯ → *Download backup (JSON)* |

Status colours follow the original sheet: **green = Published**, **red = Pending**, **no colour = Planned**.

## 4. Change history & notifications

- 🔔 The **bell** in the top bar shows how many changes others have saved since you last looked. Click it to see the full history: who, what, when, and which fields changed (for example *status: Planned → Published*).
- **On opening the site**: a notice lists the changes made since your last visit.
- **While the site is open**: it checks for new saves every minute and shows a pop-up such as *"Priya deleted “…”"*.
  Click **Turn on desktop alerts** in the history to also get Windows/Mac notifications when the tab is in the background.
- **Deleted by mistake?** Click **Restore** next to the deletion in the history, then **Save to GitHub**.
- The history is stored in `data/posts.json` (`activity`, last 300 entries). Every save is also a Git commit named after the person and the change.

## 5. Updating data from Excel (optional)

- **In the browser**: ⋯ → *Import Excel workbook…*. Only months that contain posts in the workbook are updated. Links and notes added on the website are kept for matching posts.
- **From the command line** (rebuilds `data/posts.json` from a workbook):

```bash
npm install
npm run import -- "Media_Plan_Calendar.xlsx"
```

The importer expects the form layout: month sheets named like `Nov_2026` / `Sept_2025`, a `MONDAY … SUNDAY` header row, `Week N` blocks, and channel labels in the column to the left of Monday.

## Project structure

```
index.html          app shell
css/styles.css      styles (light + dark)
js/model.js         channels, statuses, content-type & topic auto-tagging, date helpers
js/excel-io.js      Excel import (parse the form) + export (rebuild the form) – shared by browser and Node
js/app.js           dashboard, calendar, list, filters, editor, GitHub sync
data/posts.json     the shared data (one object per post)
assets/logo.png     logo used in the header and in exported sheets
tools/import-excel.js  CLI importer
```

Libraries load from jsDelivr: Chart.js 4 and ExcelJS 4. There is no build step.

### Post format (`data/posts.json`)

```json
{ "id": "p1abc", "date": "2026-11-02", "endDate": "", "month": "2026-11",
  "channel": "Social Media", "type": "Article", "title": "Built for Demanding Defense & Aerospace Applications",
  "topics": ["Defense & Aerospace"], "status": "published", "link": "https://www.linkedin.com/posts/…", "notes": "" }
```

To add or rename channels, edit the `channels` array at the top of `data/posts.json` (colours are assigned in that order).
