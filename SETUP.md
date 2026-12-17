# CeK Lock Kit: setup (about 20 minutes, once)

## 1. New GitHub repo (do not reuse the old one)
1. GitHub > New repository > name it e.g. `cek-physics-12`, **Public**, add a README.
2. Settings > Pages > Deploy from a branch > `main` / `(root)` > Save.
3. Upload `qr.png` from this folder to the repo (Add file > Upload files).
4. Delete the old repo (the full decks are in its history).

## 2. GitHub token
Profile > Settings > Developer settings > Personal access tokens > Fine-grained > Generate.
- Name `cek-publisher`, Only select repositories = the new repo, Contents = Read and write. Copy the token.

## 3. Google Sheet + Apps Script (use the CeK-only Google account, 2-step verification ON)
1. New Google Sheet named `CeK Payments`. Extensions > Apps Script.
2. Replace the code in `Code.gs` with this folder's `Code.gs`.
3. Click + > HTML > name it exactly `admin` > paste this folder's `admin.html`.
4. Select function `setup` > Run > accept permissions (Advanced > Go to project).
5. Project Settings (gear) > Script properties > Add `ADMIN_PASS` = a long password only you know.

## 4. Deploy
Deploy > New deployment > Web app > Execute as **Me**, Who has access **Anyone** > Deploy. Copy the Web app URL.
(Any later code change: Deploy > Manage deployments > edit > New version.)

## 5. First login
Open `WEB-APP-URL?page=admin`, enter ADMIN_PASS. Settings tab:
UPI ID `jhakaasvikash11121@ybl`, name `VIKASH KUMAR`, WhatsApp `7519848303`, email `cekclasses.in@gmail.com`,
prices 49 / 99, site address `https://YOURNAME.github.io/REPO/`, repo `YOURNAME/REPO`, branch `main`, GitHub token. Save.

## 6. Publish each course
Courses tab > choose the deck HTML > tick free slides > name (session-1) > Preview > Publish.
Do this for the three sessions. The home page is rebuilt automatically. Wait 1-2 minutes, open your site.

## 7. Test before selling
Open a locked slide: no code = locked. Pay yourself 1 test row via the form, Approve, unlock, try a second browser (must refuse), Revoke.

## Daily use
Dashboard > Payments > match UTR and amount with your bank statement > Approve (student gets an email and can also tap Check status).
