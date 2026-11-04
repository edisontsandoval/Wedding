# Mary Lisa & Edison: wedding website

Wedding details and RSVP site for August 9, 2027 at Stonefields Estate, Carleton Place, Ontario.

## What's in this folder

| File | What it is |
| --- | --- |
| `index.html` | The whole website |
| `img/` | Florals, paper texture and the hero photo |
| `google-sheets-rsvp.gs` | The script that saves RSVPs into your Google Sheet. It is not used by the website itself; it's kept here as a backup copy. |
| `.nojekyll` | Tells GitHub Pages to serve the files as they are |

## 1. Set up the Google Sheet for RSVPs

1. Go to sheets.google.com and create a blank spreadsheet. Name it something like **Wedding RSVPs**.
2. In the sheet, open **Extensions > Apps Script**.
3. Delete the sample code, paste in everything from `google-sheets-rsvp.gs`, and click **Save**.
4. In the function menu at the top, choose **setup** and click **Run**. Google will ask you to allow access to your sheet. Approve it. (It may warn that the app isn't verified, because you wrote it yourself. Click **Advanced**, then **Go to project**.)
5. Back in the sheet you'll now have two tabs: **Guest List** and **RSVPs**.
6. In Apps Script, click **Deploy > New deployment**. Choose the type **Web app**, set **Execute as: Me** and **Who has access: Anyone**, then click **Deploy**.
7. Copy the **Web app URL** (it ends in `/exec`) and send it to Claude. It gets added to the website so replies land in your sheet.

### How replies work

- Anyone with the website link can reply. Guests type their name the way they normally write it, in any language. Nothing is checked or blocked.
- On the form, guests tick **My partner or a guest** (one name box) and/or **My children** (four name boxes, with a button to add up to eight).
- The **RSVPs** tab keeps one row per reply: everyone coming with that guest in "Coming with them" (children marked "(child)"), plus **Headcount**, **Adults** and **Children** columns for totals.
- Replying again with the same name updates that row instead of adding a new one.

### The Guest List tab (optional)

- Your own list of who's invited, one name per row in column A. The website never shows it.
- When a reply's name matches a name in column A exactly, the **On guest list** column on the RSVPs tab shows it, so you can spot who hasn't replied yet. Replies that don't match (a nickname, or a name written in Chinese or Russian) are still saved.
- Columns B to E from the earlier personal-link setup are no longer used. You can keep them as notes or delete them.

### If you change the script later

Use **Deploy > Manage deployments**, edit the existing deployment and choose **New version**. That keeps the same URL so the website doesn't need updating.

## 2. Put the site on GitHub Pages

1. Create a new repository on github.com, for example `wedding`.
2. Upload everything in this folder, including the `img` folder and `.nojekyll`.
3. In the repository, go to **Settings > Pages**. Under **Build and deployment**, choose **Deploy from a branch**, pick `main` and `/ (root)`, and save.
4. After a minute or two the site will be live at `https://<your-username>.github.io/wedding/`.

A custom domain can be added later under the same **Settings > Pages** screen.

Note: on a free GitHub account the repository has to be public for Pages to work. That's fine for this site, since the guest list stays in Google Sheets.
