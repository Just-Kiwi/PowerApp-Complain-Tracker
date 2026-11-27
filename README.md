# Complaints Tracker: Setup Guide

Nov 21, 2026 · @Kiwi

This guide takes you from an empty SharePoint site to a working Complaints Tracker (solution ComplainLog), one numbered step at a time, in about half a day.

> **About this package.** This is a public copy of the solution. All environment variable values, Office Script IDs and Excel data-source IDs have been replaced with placeholders (`REPLACE_*`, `contoso.sharepoint.com/sites/Complaints`, zeroed GUIDs); you supply your own in steps 2, 3 and 5. It has not been import-tested outside the author's environment, so try it in a scratch environment first.

## At a glance

| Stage | What you do | Where |
| --- | --- | --- |
| 0 | Gather what you need and decide four things | Preparation (no system needed) |
| 1 | Put the starter workbook, the two scripts and the helper list on SharePoint; fill Config | SharePoint, Excel |
| 2 | Import the solution and fill the 11 variables | Power Apps |
| 3 | Find the workbook IDs and re-pick the two scripts | Power Automate |
| 4 | Check all flows turned on | Power Automate |
| 5 | Re-point the app's 5 Excel sources (one pass), publish, share | Power Apps Studio |
| 6 | Test the reminder | Power Automate |
| 7 | Smoke test (about 15 minutes) | The app |

## 0. Before you start

- **You need:** a Power Platform environment where you may import solutions; Power Automate and Power Apps licences; a SharePoint site you own; Excel for the web with Office Scripts switched on; an Outlook mailbox for the weekly reminder.
- **Three connections will be asked for:** Excel Online (Business), SharePoint and Office 365 Outlook. Use the account that will own the flows.
- **Decide first:** (1) the ID prefix (letters only, no hyphen, for example CFL); (2) the admins; (3) the account that owns the flows (a shared or service account is safer: if the owner's account is disabled, saves, uploads and the reminder stop); (4) the first owners, with their email addresses.
- **Files you should have:** ComplainLog.zip, the starter workbook with table IDs (ComplaintsTracker.xlsx), and the two Office Scripts (InsertAuditLogRow and InsertCustomerComplaintRow).

## 1. Prepare SharePoint and the workbook

1. **Site and library.** Use a SharePoint site you own. The document library's internal name is `Shared Documents` (with the space); in action dropdowns it shows as "Documents".
2. **Upload the starter workbook** to that library. Use the starter with table IDs, never a rebuilt workbook: the flows find the complaint table and Config by table ID, and the connector does not accept table names (a typed name fails with GetTable 404). Open an Excel action in a flow; if the Table dropdown fills in by itself with the right table name, the IDs match.
3. **Leave the workbook alone.** Do not rename or reorder any column or table; the scripts and flows write by position. The four date columns (Log in, Awareness, Target Resolution, Closure) are formatted d-mmm-yy: leave them, because a date column that changes type makes the app show errors or wrong dates (31-Dec-50 is the tell-tale).
4. **Upload the two Office Scripts** (.osts files) into the same library as the workbook (step 3 explains why).
5. **Create the helper list** `Attachment Queue` with one extra single-line-text column named exactly `ComplaintID`. Without that column the attachment form fields break and the App checker reports errors. The list holds attachments only for a few seconds during an upload.
6. **Fill Config** in Excel (the only table you edit by hand): `Recieved Closed By` with `Recieved Closed By Email` on the same row; `Admin Email`; `ID Prefix` (one value, no hyphen); and the dropdown lists `Channel`, `Fault`, `Category of Complain`, `Severity Level`, `Priority Level`, `Assigned To` and `Status` (keep Open first and include Closed). Save before opening the app, and leave no cells holding only a space.

**You should see:** a workbook in the library with five tables, the two scripts next to it, and the Attachment Queue list.

Each data table holds one empty row because Excel needs one. Delete it once the first real row exists.

## 2. Import the solution and fill the 11 variables

1. In Power Apps, open **Solutions > Import solution** and choose ComplainLog.zip.
2. Create or pick the three connections when asked.
3. Fill the variables. Each has a description on the import screen.

| Variable | What to enter |
| --- | --- |
| SiteUrl | Full address of the SharePoint site |
| LibraryName | Shared Documents |
| WorkbookSiteId | Graph site ID of the site holding the workbook (step 3) |
| WorkbookDriveId | Graph drive ID of the library holding the workbook (step 3) |
| WorkbookFileId | Drive item ID of the workbook (step 3) |
| AttachmentLibraryId | GUID of the document library (step 3) |
| AttachmentQueueSite | The site address, same value as SiteUrl (data-source type) |
| AttachmentQueueList | GUID of the Attachment Queue list (data-source type). Its display name must stay exactly Attachment Queue, because the app binds to that name |
| AppLink | Link to the published app (fill after step 5) |
| TestEmail | Your own email, for reminder tests |
| TestMode | No |

**Check every value after the import.** An import that is not overwritten leaves the flows pointing at the author's workbook. Keep Default and Current in step, and make sure AttachmentQueueList and AppLink are not left blank.

**You should see:** the solution with 1 app, 7 flows, 11 variables and 3 connection references.

## 3. Find the IDs and re-pick the two scripts

Find values only in the scratch flow `SETUP-Playground`, never in the real flows. It is off by default: turn it on when you need it.

1. In SETUP-Playground, use a **Get tables** action. Pick your site, library and workbook from the dropdowns, then open **... > Peek code**. Copy `source` into WorkbookSiteId, `drive` into WorkbookDriveId and `file` into WorkbookFileId. The site can appear as `groups/<guid>` or `sites/<host>,<guid>,<guid>`; both work.
2. For AttachmentLibraryId and AttachmentQueueList, peek a SharePoint action on the document library and on the Attachment Queue list.
3. **Re-pick the scripts.** The flows run the Office Scripts from the SharePoint library, with the script's site and library taken from WorkbookSiteId and WorkbookDriveId, so the scripts must sit in the workbook's library. In AuditLogger select InsertAuditLogRow. In Sharepoint-Spreadsheet, Add branch, select InsertCustomerComplaintRow. Each flow stores the script by a fixed item ID, so this must be repeated in every new copy. Then confirm every input is still mapped: 5 in AuditLogger and 28 in Sharepoint-Spreadsheet.
4. Do not rename, recreate or change the trigger inputs of any flow; the app calls the flows by name.

## 4. Check the flows turned on

Flows turn on by themselves at import once the variables are filled. A flow showing On does not prove its table lookups work: they fail at run time. Open and save an Excel action to test it.

| Symptom | Likely cause |
| --- | --- |
| GetTable NotFound on save | The table ID does not match (not the starter workbook) or a variable still points at another workbook |
| List not found | AttachmentLibraryId or AttachmentQueueList is wrong for this environment |
| 429 TooManyRequests | Repeated failed lookups: wait about 10 minutes, then fix the cause |
| Run script fails | Office Scripts is off, the script is not in the library, or it was not re-picked |

## 5. Re-point the app (one pass in Studio)

The five Excel sources are still tied to the author's workbook, and the Excel connector has no environment-variable option. **An app that is not re-pointed reads the old workbook while the flows write to the new one.**

1. Open the app in Power Apps Studio.
2. In the **Data** panel, remove and re-add CustomerComplaintTable, AuditLogTable, Config, ServerityTable and PriorityTable from your workbook (Excel Online (Business), your site, the workbook, tick the five tables). Formulas rebind by name automatically.
3. Attachment Queue comes through the two data-source variables, so it needs no manual step. The app should open without connector errors.
4. Run the **App checker**. Expect no errors. The accessibility warnings (about 184 labels and 80 tab orders) and delegation hints are known and acceptable.
5. **Publish**, paste the app link into AppLink, and share the app only with the people who should see complaints.

**You should see:** the app opens with no red banner, a greeting with your name, the bell in the corner, and a gallery showing the workbook's rows.

## 6. Reminder flow

OverdueReminder runs weekly on Monday at 08:30, time zone Singapore Standard Time. To test it, set TestMode to Yes, run **Test**, check the email goes only to TestEmail, then set TestMode back to No. Never use Save As on this flow: the copy can email real people. After the first real run, check the run history for who was emailed and who was skipped.

## 7. Smoke test (about 15 minutes)

1. The app loads, shows the greeting and the bell, and the gallery matches the workbook.
2. **Create** a complaint with a file. It appears in the gallery straight away, the row is at the top of the table, the attachment folder exists, and the audit log shows Create and Attachment Upload.
3. **Update** it, add and delete a file, then delete the complaint. The row and the folder are gone.
4. The Audit Log has no blank rows, and Analytics Total, Open and Overdue match the bell.
5. Dates look right: not 31-Dec-50 and not a number.

## 8. Loading your own data

1. Set TestMode to Yes first, so the weekly reminder cannot email real owners about newly overdue rows.
2. Take a backup copy of the workbook.
3. Paste **values only** into CustomerComplaintTable: 28 columns in the existing order, newest row at the top, unique IDs in the YY-CFL-0000 form, real dates, and truly empty blank cells.
4. Delete leftover rows (never clear the contents, which leaves blank typed cells).
5. Check the row count, the Closed count, that the newest complaint is at the top of the gallery, and that the next generated ID is the highest sequence plus one. Then set TestMode back to No.

## Known limits and open items

- The five Excel sources in the app are re-pointed by hand in one pass (step 5); this is the only manual app step. A later version could remove it by reading the data through flows.
- Each new copy re-picks the two scripts in the flows (step 3).
- It is not yet confirmed whether the app starts if a data-source variable is left blank at import, or whether blank workbook variables fall back to the author's values stored in the flows. Always fill every variable.
- Excel Online has no delegation: keep the complaint table to a few thousand rows.
- Accessibility labels and tab order are a known gap (Phase 4, not done).
- Changing a table column means updating the script, the flow mappings and the app together.
