# Blikopener planner · The Enterprise (Howest)

A small web app for logging workshop and collaboration requests that come in by e-mail.

1. **Inbox**: reads a dedicated mailbox, or a folder in one. Claude reads each e-mail and fills in the fields of the Blikopener Excel. You check them and save.
2. **Aanvragen**: all leads from the Excel with their status. Click a lead to edit any of the 43 Excel fields.
3. **Planning**: a month calendar with requested dates (dashed) and agreed dates.
4. **One button to the Teams calendar**: *"Alles naar Teams-agenda"* creates an event for every confirmed request that isn't in the calendar yet. After that, changing the date in the app also updates the event.

You sign in with your **Howest Microsoft account** (Microsoft Entra ID / Microsoft 365). The app runs entirely in the browser and is hosted for free on **GitHub Pages**. There is no server and no database: **the Excel file is the database**.

```
 e-mail ──► dedicated mailbox ──► app (Inbox) ──Claude──► review ──► Excel "Leads registreren"
                                                                     + tab "Planning (app)"
                                     app (Planning) ──one button──► Teams/Outlook calendar
```

The app writes to the existing tab **"Leads registreren"**, filling the next empty row (rows 11–102, the same columns B–AQ). It also adds one tab, **"Planning (app)"**, which holds the status, requested dates, agreed date and time, location, the link to the calendar event and the source e-mail. Your official sheet keeps its layout and stays ready to copy into the Teams form.

---

## Try it right away (demo mode)

Without any setup, the app opens in **demo mode** with fictional example data and example e-mails.
Under *Instellingen → Zonder Microsoft-koppeling* you can also **import** the real Excel, process e-mails by pasting them in, and **export** the Excel again. In that mode everything stays in your own browser.

Run it locally:

```bash
npm install
```

```bash
npm run dev
```

---

## Setup for real use

### 1. Dedicated mailbox: `blikopener.leads@outlook.com`

Colleagues forward requests to **blikopener.leads@outlook.com**. The app uses this address by default.
Because it is a personal Outlook.com account, not a Howest account, it has its own sign-in. In the **Inbox**, click **Verbind blikopener.leads@outlook.com** once per browser and sign in with that account. After that, the app reads its Inbox. The Excel and the Teams calendar still go through your Howest account.

- Anyone on the team who processes e-mails needs the Outlook.com password, or just one person handles the intake.
- Want to use a folder instead of the Inbox? Create it in Outlook.com, e.g. `Aanvragen`, and enter it under *Instellingen → Map*.
- If Howest IT later provides a shared mailbox (e.g. `blikopener@howest.be`), just change the address under *Instellingen*. The app then reads it through your Howest account, with no separate sign-in.

> An Outlook.com mailbox stores contact details outside Howest's Microsoft 365. Check with Howest (GDPR) that this is acceptable.

### 2. Excel in Teams/SharePoint

Put `2026_BLIKOPENER_….xlsx` in the Files of your Teams channel, or in OneDrive. Then choose **Share → People in Howest with the link → Can edit → Copy link**.

### 3. Register the app in Microsoft Entra (once)

At <https://entra.microsoft.com> go to **App registrations → New registration**:

| Setting | Value |
|---|---|
| Name | Blikopener planner |
| Supported account types | **Accounts in any organizational directory and personal Microsoft accounts** (needed to read the Outlook.com mailbox; if you only use Howest mailboxes, "this organizational directory only" is enough) |
| Redirect URI | Platform **Single-page application (SPA)**: `https://oskarenterprise.github.io/Blikopener-planner/redirect.html` (also add `http://localhost:5173/redirect.html` for local testing) |

Then go to **API permissions → Add → Microsoft Graph → Delegated** and add:

| Permission | Used for |
|---|---|
| `User.Read` | signing in |
| `Mail.Read`, `Mail.Read.Shared` | reading the e-mails (Outlook.com mailbox, your own mailbox or a Howest shared mailbox) |
| `Files.ReadWrite.All` | reading and writing the Excel through the share link |
| `Calendars.ReadWrite`, `Calendars.ReadWrite.Shared` | calendar events (your own or the shared mailbox calendar) |
| `Group.ReadWrite.All` *(optional)* | only if you want events in the calendar of a Teams team itself |

> Howest may not let staff register apps or give consent themselves. If so, send this README to Howest IT. They can create the registration and grant **"Grant admin consent for Howest"**.

Copy the **Application (client) ID** and the **Directory (tenant) ID**.

### 4. Which calendar is "the Teams calendar"?

The calendar in Teams is the Outlook calendar. Under *Instellingen → Teams-agenda* you can choose:

- **Mijn agenda** (my calendar): the event goes into your own calendar, and colleagues you fill in are invited. It then appears in their Teams calendar too.
- **Gedeelde mailbox** (shared mailbox): the calendar of `blikopener@howest.be`, which the whole team can open.
- **Teams-team (M365-groep)**: the group calendar of the team. Enter the group ID; this needs `Group.ReadWrite.All`.

Tick *"Maak er een Teams-vergadering van"* if every event should get a Teams link.

### 5. AI (Claude)

Every user enters an Anthropic API key under *Instellingen*, from <https://platform.claude.com> → API keys. The key is stored **only in that browser**.
The app uses `claude-opus-5-5` with low effort, structured output (a fixed JSON schema built from your Excel dropdown lists) and automatic fallback if a request is declined.
Without a key, the app uses simple rules (e-mail, phone, VAT number, address, dates). That works, but you will need to check more by hand.

> E-mail content is sent to the Anthropic API to be processed. Check with Howest (GDPR/DPO) that this is allowed for this kind of contact details.

### 6. Who works at The Enterprise / Howest?

The app needs to tell the **requester** (the external person asking) apart from colleagues who forward or answer the mail. A person counts as a colleague when:

- their address is on one of the domains under *Instellingen → Wie werkt bij The Enterprise / Howest?* (default `howest.be`);
- they are the request mailbox or the signed-in user;
- their name already appears in the column *Contactpersoon binnen de hogeschool* of an earlier lead;
- or they are on the colleague list in that same settings block (one name or e-mail per line).

Names are compared loosely, so "Van de Casteele" and "Vandecasteele" match. A colleague is never filled in as the requester. They go to *Contactpersoon binnen de hogeschool*, and the phone number or address from a colleague's signature is not used for the requester. The app splits forwarded mails and reply chains into separate messages: the external sender of the oldest message is the requester.

The colleague list is stored in the browser. Set `VITE_TEAM_MEMBERS` (one per line) or `VITE_STAFF_DOMAINS` as an Actions variable to give everyone the same list. These end up in the public JavaScript, so add only names you are fine with being public, or leave it to each user's settings.

### 7. Put it on GitHub

1. GitHub account **OskarEnterprise**, repository **Blikopener-planner** (with a capital B; the Pages address follows that spelling).
2. Push this code to the `main` branch.
3. In the repository go to **Settings → Pages → Source: GitHub Actions**. Every push now publishes the app to **https://oskarenterprise.github.io/Blikopener-planner/**.
4. *(Optional)* Under **Settings → Secrets and variables → Actions → Variables**, set default values so colleagues don't have to fill anything in:
   `VITE_MS_CLIENT_ID`, `VITE_MS_TENANT_ID`, `VITE_MAILBOX` (default `blikopener.leads@outlook.com`), `VITE_MAIL_FOLDER` (e.g. `Inbox`), `VITE_EXCEL_URL`, `VITE_CALENDAR_TARGET` (`me` | `shared` | `group`), `VITE_CALENDAR_ID`.
   These values end up in the public JavaScript. None of them are secret: the client ID is public, and the Excel link only works for signed-in Howest accounts. **Never put an API key here.**

> **Never commit the Excel file.** It contains personal data. `.gitignore` already blocks `*.xlsx`.

---

## Daily use

1. Open the app and sign in with your Howest account.
2. **Inbox**: click an e-mail, or click **Plak e-mail** and paste the text into the large field on the right. Then click **Analyseer & vul in**; the fields appear in that same panel. Next, check the fields, and click **Opslaan in Excel**. You can also choose *"Aanvullen: Lead n"* to add the details to an existing lead.
   **Alles verwerken** handles every new e-mail in one go. You can still correct the results afterwards under *Aanvragen*.
3. Once a date is agreed: open the lead, enter the date and time, and set the status to *Bevestigd* (confirmed).
4. **Planning → Alles naar Teams-agenda**. Done.

**The Excel tab**

The whole "Leads registreren" sheet, inside the app. Every change is saved straight away.

- **Tabel**: one row per lead and every column B–AQ, under the same coloured headings as the Excel. Click a cell to fill it in. Each row grows downwards, so the full text of every cell stays visible.
- **Per lead**: one lead at a time, split into the coloured rubrics (Info bedrijf, Oorsprong, Contactpersoon, Vraag, Doelgroep, Doelstellingen, Advies, Externe doorverwijzing, Samenwerking, Interne doorverwijzing). Each rubric shows how many fields are still empty. **Volgende onvolledige →** jumps to the next lead that is not complete.
- **Orange** means no information yet. This applies in the app and in the downloaded Excel. As soon as a cell is filled in, it goes back to the normal style.
- **Periode**: *Werkjaar* (15 September – 14 September, as in `2026_BLIKOPENER_vanaf_15.9.26`) or *Kalenderjaar*, based on *Datum contact*. **Tussentijds Excel downloaden** gives a copy of the Blikopener Excel with only the leads of that period, renumbered from Lead 1, in the original layout.

When an e-mail is read, the app tries to answer every column: Claude gets the full list of columns with instructions per rubric. The follow-up questions (advies, doorverwijzing, samenwerking) start as "nee", and their details stay orange until they happen.

**Help with filling in (reasoning)**

Under each field the app explains why it holds what it holds, and it suggests better wording as you type:

- **↳** under a field: where the value came from (the e-mail, a signature, a rule, or Claude).
- **💡 suggestions**, with *Gebruik* (use) and **✕** (skip). Examples: a SMART version of *De concrete vraag*, Thema or Doelgroep derived from the text, a properly formatted VAT number.
- **SMART check** on *De concrete vraag*. It shows S, M, A, R and T as ✓ or as missing, with a hint for each missing letter.
- **⚠ checks**: an invalid VAT number (mod-97), e-mail address or postcode. A follow-up set to "ja" without its details also gets a warning.
- **✨ Verbeter met Claude** on the long text fields (only when a Claude API key is set): Claude rewrites the text, explains why, and lists what is still missing. Names, e-mail addresses, phone numbers and VAT numbers are never sent for this.

The rules are in `src/classify.js` (classification) and `src/suggest.js` (suggestions and SMART).

**Removing things**

- *Verwijder aanvraag* (in a lead): empties the whole row in the Excel and removes its Teams event.
- *Uit agenda*: removes only the Teams event.
- **✕** in a field empties that field, and **✕** on a requested date removes only that date. Click *Opslaan* afterwards.
- *Negeer* (on an e-mail): for mails that are not a request. They no longer count as new and *Alles verwerken* skips them.

Statuses: *Nieuw → In behandeling → Datum voorgesteld → Bevestigd → Afgerond* (or *Geannuleerd*, cancelled).

## Login (Enterprise HUB)

The planner asks for the same login as the Enterprise HUB (separate repository `OskarEnterprise.github.io`). Both sites run on `oskarenterprise.github.io`, so if you are signed in to one, you are signed in to the other. *Afmelden* signs you out of both. The HUB link in the header goes to `VITE_HUB_URL` (default `/`).

Only a PBKDF2 hash of the password is stored: in the HUB's `hub-config.json`, with a built-in copy in `src/gate.js`. To change the password, use the HUB's `wachtwoord.html` page and upload the new `hub-config.json`.

This is a soft barrier. A static GitHub Pages site cannot really protect data, which is why no personal data lives on the site itself: it stays in the Excel on OneDrive and in the mailbox, behind the Microsoft login.

## Limitations

- E-mails are processed when someone opens the app; there is no server running in the background. For fully automatic processing, a Power Automate flow could call the same steps later.
- Two people saving the same lead at the same moment: the last save wins.
- The Excel has room for leads up to row 102. Add rows in the Excel if you need more.

## Branding

The colours come from the official palette, *20230404_Howest_The-Enterprise_Kleurenpallet_RGB*:
black `#000000` · petrol `#19545E` · turquoise `#77C4CD` · pink `#F395C7` · yellow `#FFF200`.
The logo is in `public/logo.svg`, and all colours are at the top of `src/style.css`.

## Code structure

| File | Purpose |
|---|---|
| `src/columns.js` | how the Excel is laid out (columns B–AQ, dropdown lists) |
| `src/ai.js` | reads e-mails with Claude, plus the rule-based fallback |
| `src/classify.js`, `src/suggest.js` | reasoning per field, suggestions, SMART check |
| `src/gate.js` | the shared Enterprise HUB login |
| `src/people.js` | splits forwards/reply chains and tells requester and colleagues apart |
| `src/backends.js` | Excel online (Microsoft Graph) or local (import/export) |
| `src/mail.js`, `src/calendar.js` | Microsoft Graph for e-mail and the calendar |
| `src/auth.js`, `redirect.html` | sign-in with MSAL (Howest account + optional Outlook.com mailbox) |
| `src/main.js` | the screens |
