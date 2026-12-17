# Update to v2 (you already have v1 running). About 10 minutes.

1. Apps Script > Code.gs: select all, paste the new Code.gs. Save.
2. File `admin` (HTML): select all, paste the new admin.html. Save.
3. Select function `setup` > Run. (Adds the new sheets: Accounts, Categories, Points, Requests, Chat. Old rows are kept. Old paid students still work on all courses.)
4. Deploy > Manage deployments > pencil > Version: **New version** > Deploy. (Do NOT make a new deployment, the URL must stay the same.)
5. Open admin (?page=admin). Settings tab: check the new fields (points per plan: 7-day 1, lifetime 3; 1 point Rs 9; 5 points Rs 40). Save.
6. Courses tab: **re-publish each of the 3 sessions** (same page names) with the same HTML. Pick Category "Class 12", fill "What is inside". This installs the new student screen.
7. Home tab: set heading, check categories, Save. The home page now updates itself from the dashboard.
8. Students tab > "My test code": use it to test your own pages (it never gets locked and ignores Paused).

What is new for you
- Payments: a student pays for one product. The pay screen shows what they buy, and the exact amount. Wrong amount or non-12-digit UTR is refused.
- Approve popup tells you to match amount + UTR in your bank statement.
- Same email = same code. Later purchases add to it. Works on 2 devices (the oldest one drops off when a 3rd signs in).
- Help points: 7-day gives 1, lifetime gives 3, Rs 9 buys 1, Rs 40 buys 5. Shown top-right near the CeK logo for paid students.
- Chat: student writes to you in the box. Reply in dashboard > Chats. Messages older than 24 hours are deleted. "Close and delete" removes a chat.
- @teacher: student types @teacher or taps "Ask a teacher". 1 point is held. Requests tab shows their phone number. You contact them yourself, then press Done (point stays used) or Cancel (point returned).
- Courses: Live / Paused / Coming soon in one click. Paused shows "updating soon" to students. Copy link and WhatsApp buttons per course.
- Nothing from chat or requests goes to GitHub. It only uses the Google Sheet and email alerts to you.
