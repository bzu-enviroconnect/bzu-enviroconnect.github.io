# BZU EnviroConnect: setup guide
Department of Environmental Sciences, BZU Multan

There are two parts:
- **index.html**: the website, hosted free on GitHub Pages.
- **Code.gs**: a small script inside a Google Sheet. It stores registrations and feeds the public directory.

Setup takes about 20 minutes.

---

## Current setup (December 2026)

- Live site: https://bzu-enviroconnect.github.io/
- Database: Google Sheet **"BZU EnviroConnect Database"** (tab **Alumni**) in the drdawood@bzu.edu.pk Google Drive
- Script: **"BZU EnviroConnect Backend"** (Sheet → Extensions → Apps Script), deployed as a web app with access set to *Anyone*
- Graduates tick every degree they hold (BS, MS/M.Phil., PhD), each with its own session. The Sheet has one column per degree.
- Optional photo: graduates may upload a photo, resized to about 300×300 px in the browser and stored in the **Photo** column. It appears publicly only if they also tick "Show my photo" (**Show Photo** = Yes) and the entry is approved. Admins can remove a photo from the admin panel.

## Part A: Google Sheet (the database)

1. Go to sheets.google.com and create a blank sheet named **"BZU EnviroConnect Database"**. Use the department's or your own Gmail account.
2. Open **Extensions → Apps Script**. Delete the sample code, paste all of **Code.gs**, and click **Save**.
   - Optional: put your email in `NOTIFY_EMAIL` to get an email for each new registration.
3. Choose **setup** in the function list at the top and click **Run**. Allow the permissions when asked (choose *Advanced → Go to project*). A tab named **Alumni** appears with headers and status colours. Reload the Sheet to see the **Alumni Admin** menu.
4. Click **Deploy → New deployment**, then the gear icon → **Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
   - Click **Deploy** and copy the **Web app URL** (it ends in `/exec`).

## Part B: the website on GitHub Pages

1. Open **index.html** in any text editor. In the `CONFIG` block near the bottom:
   - `SCRIPT_URL`: paste the Web app URL from step A4.
   - `PHD_FIRST_YEAR`: the first year of PhD admissions. It is set to 2015; change it if needed. BS sessions start at 2010-14 and MS/M.Phil. at 2015-17.
   - `CONTACT_EMAIL` / `WHATSAPP`: already set to drdawood@bzu.edu.pk and 0333-5475212.
2. On github.com, create a **public** repository, for example `bzu-enviroconnect.github.io` in the **bzu-enviroconnect** organisation, and upload **index.html**. The BZU and DES monograms are already built into the file, so nothing else is needed.
3. Go to **Settings → Pages**. Under Source, choose *Deploy from a branch* → `main` → `/ (root)` → **Save**.
4. After 1–2 minutes the site is live at
   `https://bzu-enviroconnect.github.io/`
   Share this link in WhatsApp groups and on LinkedIn.
5. Optional: put this address in `SITE_URL` in index.html. The **Scan to join** QR code is made automatically from the site's own address, and **Download QR (PNG)** saves a print-ready copy (880×880 px) with the alumni monogram in the centre.

## Checks that help you spot fake or duplicate registrations

- **Session order:** the form will not accept impossible combinations, such as a BS session that ends after the MS/M.Phil. session starts, or an MS that ends after PhD admission. The graduate is asked to re-select the session. The script checks this again.
- **Who can confirm you? (optional):** the graduate can name a classmate or teacher and their registered email. The admin panel shows a badge: *Vouched by approved member (same session)*, *(different session)*, or *Referee is not an approved member*.
- **Duplicate warning:** the admin panel flags entries that share an email or roll number with another entry.

## Voices of our Alumni (messages)

- Approved members can share a message on the website (section **Voices**) using their registered email plus one of their sessions. Messages are saved in the **Messages** tab of the Sheet as *waiting* (Status = No).
- In the admin panel, switch to **Messages** to **Publish**, **Hide**, or mark them as **Spam**. Only published messages appear on the website.
- A message written in the registration form stays private unless you click **Feature message publicly** on an approved registration.

## Notices, jobs, mentors and update requests (added Dec 2026)

- **Notice board (#notices):** post from the admin panel's **Notices** tab (title, category, text, optional link and an end date). Hide a notice there at any time. Stored in the **Notices** tab of the Sheet.
- **Jobs & internships (#jobs):** approved members post with their registered email + session; posts wait in **Jobs** until you publish, and disappear after their last date.
- **Mentors (#mentors):** approved alumni who tick "List me publicly as a mentor" (registration) or ask for it (update request). Students send requests that reach only the admin panel's **Mentor requests** tab; you connect them.
- **Update or remove my entry (#myentry):** approved members request changes; the admin panel's **Update requests** tab shows old → new and applies them with one click. Removal sets Approved = Removed and hides the person everywhere.
- **Directory extras:** newest members and most connected batches are worked out automatically from approved entries.
- After updating Code.gs, run **setup** once (adds the Mentor Listing column and the new tabs), then **Deploy → Manage deployments → Edit → New version**.

## Approving entries (admin only)

New registrations are **not emailed**. Every registration arrives as **provisional** and is not shown publicly until it is approved.

**On the website (recommended):**
1. Open **https://bzu-enviroconnect.github.io/#admin**. There is also an "Admin login" link in the footer.
2. Enter the admin password. You set it once from the Sheet with **Alumni Admin → Set website admin password**, and can change it the same way at any time.
3. The **Provisional** tab lists waiting registrations with full details, including email and phone. Click **Approve (make public)**, **Mark as spam**, or later **Remove from directory**.
4. **Sign out** when you finish, especially on a shared computer.

After 10 wrong password attempts the panel locks for 15 minutes.

**Correcting an entry:** click **Edit details** on any registration (provisional or approved), correct the misspelled name, session, organisation or other detail, and click **Save changes**. The status does not change. Old and new values are kept in the **Edits** tab of the Sheet. Email, phone and session order are checked again. The graduate's own choices (consent, directory, photo, mentor listing) cannot be changed here.

**In the Google Sheet (backup):** select row(s), then **Alumni Admin → Approve selected rows**.

Other notes:
- Email and phone are never shown on the website. The directory shows only name, session, position, organisation, city and LinkedIn, and only for approved people who ticked "Show me in the directory".
- To share the work, give a colleague edit access to the Sheet. Only people with edit access can approve entries.
- For CDC reports, filter the **Involvement** column to find mentors, speakers and sponsors.

## If you edit Code.gs later

Go to **Deploy → Manage deployments → Edit (pencil) → Version: New version → Deploy**. The URL stays the same.
