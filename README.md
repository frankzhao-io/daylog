# daylog

Personal low-friction **Monthly / Daily To-Do & Done Log** built for GitHub Pages + Google Apps Script + Google Sheets.

## Key Features

- **Hybrid Firebase + Google Sheets Architecture**: Sub-100ms primary storage via **Firebase Firestore + Google Sign-In** (zero-latency in-memory date & calendar switching) paired with automatic non-blocking **Google Sheets background backup** (`backupSnapshot`) and daily Gmail reminders (`Code.gs`).
- **Dedicated Events (`Events`)**: Separate calendar appointments/events (date, optional time, emoji) synced via Google Sheets and shown on Calendar cells & top day banner without cluttering your To-Do list.
- **Multi-Scope Planning (`今日` / `本週` / `本月` / `計畫`)**: Track daily tasks, flexible weekly goals, monthly goals, and multi-step projects with start/end dates and progress bars. Checking off any item logs it into today's Done List.
- **Unified Calendar View**: Simultaneously displays **Weekly Goals**, **Monthly Goals**, **Active Projects** (with date-span bars on day cells), scheduled recurring rules, and completion counts.
- **Flexible Recurring Rules**: Supports **Monthly** (with end-of-month clamping for days 29–31), **Weekly** (select weekdays), **Every N Days** (`interval`), and **Date Range Daily** (`start_date` ~ `end_date`).
- **Monthly Calendar & Done Timeline**: Full 7-column calendar grid plus a **`📜 紀錄總覽`** monthly timeline grouped by date with tag filtering, and 1-click **`跳過` (`skipTodo`)** for off-days on recurring tasks.
- **Anti-Guilt Carry-Over Banner**: Surfaces pending tasks from the past 7 days with 1-click **Bring all to today** or **Archive**.
- **Low-Friction Done List & Custom Tags**: Checking off a todo automatically logs it (and unchecking removes the duplicate auto-log); manual quick-logs support customizable 1-click preset tags (`#刷題`, `#練車`, `#寫程式`, `#運動`, `#帳務`, `#閱讀`, `#雜事`, plus `+ 自訂`).
- **Streak, Stats & Monthly Heatmap**: Displays consecutive active days (`streak`), 7-day / monthly completion totals, and an interactive clickable monthly activity heatmap.
- **Focus Pinning & Inline Edit**: Pin top priority todos (`★`) to the top and edit todo titles inline (`✎`).
- **PWA Support (`manifest.json`, `icon.svg`)**: Installable to mobile home screens for full-screen standalone usage.
- **Smart Daily Reminder (`sendDailyReminder`)**: Only sends a concise Gmail summary when today actually has pending items or carry-overs, with a direct link to your web app.
- **CORS-Safe & Optimistic UI**: Uses `text/plain` POST payloads to avoid Apps Script preflight issues, optional `API_TOKEN` auth, JSON backup export, and a built-in `localStorage` demo mode.

## 5-Minute Setup Guide

### 1. Google Sheets + Apps Script (`Code.gs`)
1. Create a new Google Sheet (e.g., `daylog-db`).
2. Open **Extensions → Apps Script**, replace the default code with [`Code.gs`](./Code.gs), and save.
3. *(Optional)* In **Project Settings → Script Properties**, add:
   - `API_TOKEN`: any personal secret string (recommended if hosting on public GitHub Pages)
   - `APP_URL`: your GitHub Pages URL (included in daily reminder emails)
4. Click **Deploy → New deployment**:
   - Type: **Web app**
   - Execute as: **Me**
   - Who has access: **Anyone**
5. Copy the generated **Web App URL** (`https://script.google.com/macros/s/.../exec`).

### 2. Daily Gmail Reminder Trigger (Optional)
1. In Apps Script, open **Triggers** (clock icon on the left) → **Add Trigger**.
2. Choose function: `sendDailyReminder`
3. Event source: **Time-driven** → **Day timer** → e.g. `8am to 9am`.

### 3. Frontend (`index.html`) on GitHub Pages
1. Push this repo to GitHub and enable **Settings → Pages → Deploy from a branch (`main` / `/ (root)`)**.
2. Open your GitHub Pages URL (or open `index.html` directly), click **⚙ 設定連線**, paste your **Web App URL** (and `API_TOKEN` if set), click **測試連線** → **儲存並同步**.
