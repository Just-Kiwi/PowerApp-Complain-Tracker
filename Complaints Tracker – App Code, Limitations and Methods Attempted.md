# Complaints Tracker – App Code, Limitations and Methods Attempted

Nov 26, 2026 · @Kiwi

The app is a Power Apps canvas app that reads Excel tables on SharePoint and writes only through Power Automate flows. It is complete and tested, with two known limitations that affect how fast the screen updates and how dates are read.

## Summary

- **Reads:** the app loads the complaint table into memory, cleans its dates in one named formula (`nfComplaints`), and shows copies of it in galleries.
- **Writes:** every Create, Update, Delete, attachment and audit entry is a flow call. The app never edits a row itself.
- **Limitation 1:** after an Update, the Home and Update galleries and the bell can show old values for about five seconds, until the bell is clicked or the screen revisited. The data in Excel is correct immediately.
- **Limitation 2:** the date cleanup formula depends on the type Excel gives each date column, so text dates and type changes in the workbook cause errors or blank dates.
- **Where the detail is:** section 4 has the key formulas, section 6 the limitations, and section 7 everything we tried and ruled out, so nobody repeats it.

## Architecture and standing rules

The app sits between the user and the Excel tables, with flows as the only write path.

| Layer | What it is |
| --- | --- |
| Sign-in | Entra ID; identity is `User().Email`, mapped to a display name through `Config` |
| App | Canvas app with six screens and named formulas in `App.Formulas` |
| Read cache | Collections: `colCustomerComplaintView`, `colConfig`, `colAuditLog`, `colUnresolvedComplaints`, `colOverdueComplaints`, `colExistingAttachments` and others |
| Write path | Seven Power Automate flows, run on the flow owner's connection |
| Data | Excel tables on SharePoint (`CustomerComplaintTable`, `AuditLogTable`, `Config`, severity and priority tables) |
| Files | SharePoint `Shared Documents/<ComplaintID>/`, plus the transient `Attachment Queue` list |

**Rules that govern every formula**

1. **The app is the only write path.** Excel is edited for `Config` only; all row changes go through the app.
2. **Collections are read caches only.** A write goes through a flow, then `Refresh`, then a fresh `ClearCollect`.
3. **Excel has no delegation.** The app sees only the first 500 rows. An Office Script inserts new rows at the top, so those 500 are always the newest.
4. **Never sort on a raw Excel column.** Sort on computed `SortKey*` columns.
5. **Text fields in flow payloads end in `& ""`**, so blanks are sent as empty text, not null.
6. **`;` chains actions; `,` only separates `If()` arguments.**
7. **Dates are read through `nfComplaints`, never directly.**
8. **Each screen keeps its own sort variables.** Sharing one set caused a bug (section 7).
9. **Colours come from four `clr*` named formulas.**

## Screens

| Screen | What it does | Reads from |
| --- | --- | --- |
| Home | Full complaint gallery (`TableData`) with search and click-to-sort headers; view only | `colCustomerComplaintView` |
| UpdateCreateRow | Create and Update in two containers; gallery `DatasetGallery_UpdateCreate` lists the user's own complaints first; rows the user cannot edit are dimmed; Submit buttons lock while a save runs (`varSaving`) | `colCustomerComplaintView`, `colConfig` |
| DeleteRow | Multi-select gallery; own rows only (admins all); a popup confirms the delete flow and its audit entry | `colCustomerComplaintView` |
| Analytics | Date filter, KPI strip (Total, Open, Overdue, Closed, Median days to close), Explorer with 10 dimensions and chart types | `colFilteredComplaints`, `colByDimension` |
| AuditLog | Searchable, sortable audit trail with a date filter | `colAuditLog` |
| About | Static information plus severity and priority tables | `ServerityTable`, `PriorityTable` |

Every screen has its own navigation bar and bell. The ID-generation formula is deliberately copied in seven places.

**Permissions.** `Config` decides four user types. A regular user (name in the list) can edit only rows where `Received By (Name) = varCurrentUserName`. An insider admin (name and `Admin Email`) can edit any row. An outsider admin (`Admin Email` only) can edit any row but picks names by hand. An unmatched user is view-only. Enforcement is in the app only; the Excel file and library are expected to be restricted on SharePoint so the app is the only write path.

## Key code

### `nfComplaints` (App > Formulas)

The Excel connector hands dates to the app as serial numbers or text. This named formula turns them into usable values once, so every screen reads clean dates.

The formula comes in four versions below. All use `Patch`, which checks its result against the type the connector reports for each date column (Date or Text). Start with Version 1, which is the default when both columns read as Date. If Studio shows red lines, switch to the version that matches the type named in the message. This is a known limitation: the version has to follow the data.

**Limitation: unreadable dates become blank.** A text date such as `14/7/2026`, an invalid date such as `30/2/2026`, and a cell holding only a space or a non-breaking space all become blank in the app. Rows with a blank closure or target date are not counted as overdue.

### The four versions

The connector decides each column's type from the cells whenever the table is added or refreshed. Text dates, or cells holding only a space or a non-breaking space, make it report Text. When the type and the formula disagree, Studio shows hundreds of errors such as "The type of this argument 'Closure Date' does not match the expected type 'Text'. Found type 'Date'." Use the version that matches the type the message names.

**Case**** 1: both columns read as Date.**

```
nfComplaints = ForAll(
    CustomerComplaintTable As r,
    Patch(r, {
        'Target Resolution Date': IfError(With({ raw: Trim(Substitute(Text(r.'Target Resolution Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), DateValue(raw))), Blank()),
        'Closure Date': IfError(With({ raw: Trim(Substitute(Text(r.'Closure Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), DateValue(raw))), Blank())
    }));
```

**Case**** 2: Closure Date reads as Text, Target Resolution Date as Date.**

```
nfComplaints = ForAll(
    CustomerComplaintTable As r,
    Patch(r, {
        'Target Resolution Date': IfError(With({ raw: Trim(Substitute(Text(r.'Target Resolution Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), DateValue(raw))), Blank()),
        'Closure Date': IfError(With({ raw: Trim(Substitute(Text(r.'Closure Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), Text(DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), "yyyy-mm-dd"), Text(DateValue(raw), "yyyy-mm-dd"))), Blank())
    }));
```

**Case**** 3: Target Resolution Date reads as Text, Closure Date as Date.**

```
nfComplaints = ForAll(
    CustomerComplaintTable As r,
    Patch(r, {
        'Target Resolution Date': IfError(With({ raw: Trim(Substitute(Text(r.'Target Resolution Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), Text(DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), "yyyy-mm-dd"), Text(DateValue(raw), "yyyy-mm-dd"))), Blank()),
        'Closure Date': IfError(With({ raw: Trim(Substitute(Text(r.'Closure Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), DateValue(raw))), Blank())
    }));
```

**Case**** 4: both columns read as Text.**

```
nfComplaints = ForAll(
    CustomerComplaintTable As r,
    Patch(r, {
        'Target Resolution Date': IfError(With({ raw: Trim(Substitute(Text(r.'Target Resolution Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), Text(DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), "yyyy-mm-dd"), Text(DateValue(raw), "yyyy-mm-dd"))), Blank()),
        'Closure Date': IfError(With({ raw: Trim(Substitute(Text(r.'Closure Date'), Char(160), "")) }, If(IsMatch(raw, "^\d{5}(\.\d+)?$"), Text(DateAdd(Date(1900, 1, 1), Int(Value(raw)) - 2, TimeUnit.Days), "yyyy-mm-dd"), Text(DateValue(raw), "yyyy-mm-dd"))), Blank())
    }));
```

With a Text column, the app's Display and SortKey columns still work because they wrap the value in `Text(...)` or `DateValue(Text(...))`. After switching, check that the Closure Date column on Home and the closure date picker on the Update screen still show dates. If a clean-up of the workbook later makes the column read as Date again, the message reverses (expected Date, found Text) and Case 1 applies. Re-check the formula after any large data clean-up.

### Keeping the date columns clean

The type problem disappears when both date columns hold only real dates or truly empty cells, formatted `d-mmm-yy`. Check each column in a scratch cell outside the table. The first pair counts every text cell, so it includes space-only cells. The second pair counts only cells with real text in them. Delete the scratch cells afterwards.

```
=SUMPRODUCT(--ISTEXT(CustomerComplaintTable[Closure Date]))
=SUMPRODUCT(--ISTEXT(CustomerComplaintTable[Target Resolution Date]))

=SUMPRODUCT(--ISTEXT(CustomerComplaintTable[Closure Date]),--(LEN(TRIM(SUBSTITUTE(CustomerComplaintTable[Closure Date],CHAR(160),"")))>0))
=SUMPRODUCT(--ISTEXT(CustomerComplaintTable[Target Resolution Date]),--(LEN(TRIM(SUBSTITUTE(CustomerComplaintTable[Target Resolution Date],CHAR(160),"")))>0))
```

Both counts in the first pair should be 0. A count above 0 can be real text dates, or cells holding only a space or a non-breaking space (these look blank). On the 26 November 2026 workbook there were 23 text dates and 118 space-only cells. Excel for the web has no Go To Special, so use this one-off Office Script. Run it on a copy first. It converts day/month/year text dates to real dates, clears space-only cells, and formats both columns `d-mmm-yy`. Any date it cannot read, such as `30/2/2026`, is listed in the output as NOT CHANGED and needs a correct date from the complaint's owner.

```
function main(workbook: ExcelScript.Workbook) {
  const table = workbook.getTable("CustomerComplaintTable");
  const columns = ["Target Resolution Date", "Closure Date"];
  const MONTHS: { [key: string]: number } = {
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12
  };

  const toSerial = (y: number, m: number, d: number): number | null => {
    if (y < 100) { y += 2000; }
    if (m < 1 || m > 12 || d < 1 || d > 31) { return null; }
    const dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) { return null; }
    return Math.round((dt.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
  };

  const parse = (s: string): number | null => {
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (m) { return toSerial(+m[1], +m[2], +m[3]); }
    m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
    if (m) { return toSerial(+m[3], +m[2], +m[1]); }
    m = s.match(/^(\d{1,2})[\s\-\/]([A-Za-z]{3,9})[\s\-\/,]*(\d{2,4})$/);
    if (m) {
      const mon = MONTHS[m[2].substring(0, 3).toLowerCase()];
      if (mon) { return toSerial(+m[3], mon, +m[1]); }
    }
    return null;
  };

  const ids = table.getColumnByName("ComplaintID").getRangeBetweenHeaderAndTotal().getValues();

  for (const name of columns) {
    const range = table.getColumnByName(name).getRangeBetweenHeaderAndTotal();
    const vals = range.getValues();
    let cleared = 0;
    let converted = 0;

    for (let i = 0; i < vals.length; i++) {
      const v = vals[i][0];
      if (typeof v === "string") {
        const t = v.replace(/\u00A0/g, " ").trim();
        if (t === "") {
          vals[i][0] = "";
          cleared++;
        } else {
          const serial = parse(t);
          if (serial !== null) {
            vals[i][0] = serial;
            converted++;
            console.log(name + " | " + ids[i][0] + ": '" + v + "' -> " + serial);
          } else {
            console.log("NOT CHANGED " + name + " | " + ids[i][0] + ": '" + v + "'");
          }
        }
      }
    }

    range.setValues(vals);
    range.setNumberFormat("d-mmm-yy");
    console.log(name + ": " + converted + " text dates converted, " + cleared + " empty-looking cells cleared");
  }
}
```

The app's own writes might put blank text back into these cells. This has not been tested. After a clean-up, update an open complaint in the app and run the first pair of counts again. If they rise, the column may read as Text again after normal use, so use the version that matches the type Studio names.

### The view collection

`colCustomerComplaintView` is `AddColumns(nfComplaints, ...)` with `Display*` text columns (dates formatted for display) and `SortKey*` columns (numbers or text safe to sort). Galleries read this collection and sort by `SortKey*`, never by a raw Excel column. It is rebuilt in Home and UpdateCreateRow `OnVisible`, after Create, Update and Delete.

### Create and Update submit pattern

Both buttons follow the same order:

1. `Set(varSaving, true)`, then build `varFormErrors` from the validation rules. If there are errors, show them and stop.
2. Call `'Sharepoint-Spreadsheet'.Run("Add" or "Update", {text_1: JSON({...28 fields...}, JSONFormat.Compact)})` inside `IfError`. On failure set `varSaveOK` to false and show "The complaint was NOT saved". Text fields end in `& ""`.
3. If saved: upload attachments, call `'AuditLogger'.Run(ID, action, User().Email, details)` (a failed audit write is only a warning), then `Refresh(CustomerComplaintTable)`.
4. Rebuild `colCustomerComplaintView`, `colUnresolvedComplaints` (`Status <> "Closed"`) and `colOverdueComplaints`.
5. `Set(varSaving, false)`.

Validation includes Quantity at least 1 (default 1 on Create) and a Closed By whenever Status is Closed.

### The bell

The badge counts `colUnresolvedComplaints` and turns red when `colOverdueComplaints` is not empty. Clicking the bell runs `Refresh(CustomerComplaintTable)` and rebuilds both collections from `nfComplaints`, which is why a click always shows current data.

### Audit Log screen

It copies the whole `AuditLogTable` into `colAuditLog` (adding a display timestamp), then `AuditGallery.Items` applies the date filters and search locally and sorts on `varAuditSortColumn` and `varAuditSortDescending`. Those two variables belong to this screen alone.

## Flows as the code sees them

| Flow | Called with | Returns |
| --- | --- | --- |
| `Sharepoint-Spreadsheet` | `.Run("Add" / "Update" / "Delete", {text_1: JSON(...)})` | `{"output": "Pass"}` once the row is written |
| `AuditLogger` | `.Run(ComplaintID, Action, User().Email, Details)` | Nothing the app reads |
| `AttachmentController` | Complaint ID and files | Upload result |
| `AttachmentViewer` | Complaint ID | JSON list of files (empty on failure) |
| `AttachmentDeleter` | Complaint ID and file name | Delete result |

The `Pass` response only says the flow finished. It does not say the app's copy of the data has caught up, which is the root of limitation 1.

**Add** runs the insert-at-top Office Script, with a fallback "Add a row" scope that runs only on Failed or TimedOut. **Update** is a single "Update a row" keyed on `ComplaintID`, which acts on the first row with that ID, so duplicate IDs make updates and deletes hit the wrong row. **Delete** removes the row, then the attachment folder inside a Try scope that is guarded by a not-blank `ComplaintID`.

**Known flow weak point.** In the Delete branch, the `Catch - Ignore Missing Folder` scope sits inside the Try scope and runs after the condition succeeds. It is not a true catch. Deleting a complaint with no attachment folder has not been tested to confirm it behaves; test it before relying on it.

## Known limitations

| # | Limitation | Cause | Effect | Workaround |
| --- | --- | --- | --- | --- |
| 1 | **Gallery and bell lag after an Update** | `Refresh(CustomerComplaintTable)` inside a button only queues the refresh. The app re-reads the table about 4.6 s after the button ends, after the collections were copied from old data, and nothing rebuilds them afterwards | Home and Update galleries and the bell show old values until the bell is clicked or the screen revisited. Excel is correct immediately. Create is not affected | Click the bell |
| 2 | **Dates depend on column types** | The connector decides each date column's type (Date or Text) from its cells whenever the table is added or refreshed. `nfComplaints` must return the type the connector reports for each date column, so the matching version has to be used | Hundreds of errors in Studio when a column flips and the wrong version is in use; text dates show blank; those rows miss overdue counts | Keep date columns real dates in `d-mmm-yy`; clear text dates and space-only cells before importing (see Keeping the date columns clean) |
| 3 | **No delegation on Excel** | Excel Online connector has none | Only the first 500 rows are visible; top-insert keeps them newest | None needed while under 500 active rows |
| 4 | **Name matching is exact** | `Received By (Name) = varCurrentUserName` | A trailing space in the data stops a non-admin owner from editing their own rows | Trim the data |
| 5 | **Permissions are app-level** | Canvas apps cannot enforce row security | Anyone with edit rights on the file could bypass the app | Restrict the file and library on SharePoint |
| 6 | **Redundant refresh code** | The same refresh and rebuild block was copied into many buttons | 18 `Refresh` calls and 11 copies of the view block; a new column must be added in each | Refactor into named formulas (section 9) |
| 7 | **Delete branch catch placement** | See flows section | Untested path for complaints without attachments | Test before relying on it |
| 8 | **Accessibility not completed** | The accessibility pass (labels and tab order) was deferred and not carried out before handover. | About 184 label and 80 tab-order warnings | Future phase |
| 9 | **Blank date pickers show 31-Dec-01 or 31-Dec-50** | Blank date rendering of the picker | Cosmetic | None |
| 10 | **Attachment folder and row delete are not atomic** | Two separate steps in the flow | A failure between them can leave an orphaned folder | Check the library occasionally |

## Methods attempted and ruled out

This is the record of what we tried, so nobody repeats it. Findings come from tests, the app checker and Monitor traces.

### Gallery and bell lag after Update (limitation 1)

| Method | What happened | Outcome |
| --- | --- | --- |
| 10-second Delay in the Update branch of the flow | The flow returned later, but the app's lag is after the flow, inside the app | No effect; removed |
| A second `Refresh` and a stale-data check inside the button | `Refresh` in a button does not complete before the next line | No effect |
| Audit log first, then refresh (the Create pattern) | Works for Create because a new row is added to the data; no old value exists to be stale | No effect for Update |
| Using the flow's "Respond to Power App" (`Pass`) | It confirms the flow finished, not that the app's copy updated | Cannot help |
| Timer control polling for the change | Would rebuild after the data arrives | Proposed, not built: no new controls allowed |
| Flow-side polling (Do until) | Would not reach the app's copy either | Considered, not built |
| Removing duplicate IDs (0198, 0199) | Duplicates hit the wrong row on update, but staleness continued | Ruled out as the cause; keep IDs unique anyway |
| Diagnostic banners inside the button | Showed the collection built from old data and the named formula updating later | Located the layer |
| Live Monitor trace | Showed no table read until about 4.6 s after the button ended | **Confirmed the cause** |
| Patching the collection locally with the saved values | 28 fields plus derived `Display*` and `SortKey*` columns to keep consistent | Rejected: fragile |
| Named formulas for the gallery only | Fixes the gallery but leaves the bell on a different pattern | Rejected: two sources of truth |
| Named formulas for galleries and bell | Would fix it by updating when data changes | **Proven design, deferred** (section 9) |

### Audit Log red banner "column 'Timestamp' does not exist"

| Method | Outcome |
| --- | --- |
| Filtering the date range locally instead of on the Excel table | Kept (cleaner) but did not remove the banner |
| Removing `Refresh(AuditLogTable)` from OnVisible | No effect |
| Replacing the gallery's `Items` with the plain collection | No effect |
| Checking the published version | Confirmed the version was current |
| Monitor trace on the published app | Showed the error came from the Home gallery, not Audit Log |
| **Cause found:** Audit Log set the shared `varSortColumn` to `"Timestamp"`, and the Home gallery sorted by it | Fixed with `varAuditSortColumn` and `varAuditSortDescending` |

### Data and connector issues

| Method | What happened | Outcome |
| --- | --- | --- |
| Re-adding the complaint table with an auto-generated ID | Added a 29th column; every Add failed | Reverted: use the existing `ComplaintID` column |
| Fallback scope after the Add script | It ran only on Succeeded, so it never ran on failure | Fixed to Failed and TimedOut |
| `DropColumns` / `AddColumns` to re-type dates | `app-ErrColExists-Name` | Rejected at the time. Retried on 26 Nov 2026, including a rename variant, with the same error ("A column named 'Target Resolution Date' already exists"). A version listing the other columns with ShowColumns removed the editor error but did not work in use, so the Patch versions remain |
| `IfError(..., false)` around date tests | Hid real failures and showed 0 overdue | Removed; test with `IsError` first |
| Typing table names in flow actions | `GetTable 404` | Use table IDs |
| Native Data Tables | Rendered in Studio, not at runtime | Replaced with Galleries |
| Reading data through flows instead of the connector (option B) | Removes the manual re-point but slower and size-limited | Deferred |

## Maintenance do and don't

**Do**

- Keep all date columns real dates formatted `d-mmm-yy`, and keep the 28 columns in their order.
- Add dropdown values in `Config`, save the file, and reload the app.
- Edit complaint rows only through the app, and keep every `ComplaintID` unique.
- Test in a new InPrivate window after publishing; check Version history shows Live on the latest version.
- Keep sort variables per screen.
- Re-run the App checker after every change; expect no `app-Err` items.

**Don't**

- Don't add, rename or reorder columns without updating the script, the flow mappings and the app together.
- Don't add an auto-generated key to the complaint table.
- Don't change a flow's trigger inputs or Save As the scheduled flow.
- Don't sort on a raw Excel column.
- Don't paste data that includes text dates or non-breaking spaces; clean it first.

## Future improvements

1. **Named formulas for the view and the bell** (fixes limitation 1 and removes the duplicated code). In `App.Formulas`, add `nfView = AddColumns(nfComplaints, ...)` using the same `Display*` and `SortKey*` columns as today, then `nfUnresolved = Filter(nfComplaints, Status <> "Closed")` and `nfOverdue = Filter(nfUnresolved, !IsBlank('Target Resolution Date') && 'Target Resolution Date' < Today())`. Point the Home, Update and Delete galleries at `nfView` and the bell at the other two. Then remove the `ClearCollect` blocks and extra `Refresh` calls from the buttons. A trace has shown these formulas would update as soon as the data arrives. Trade-offs: `nfOverdue` does not roll over at midnight until the data next changes, and named formulas do not show in the Variables view.
2. **Read data through flows** (option B) to remove the manual re-point of Excel tables, at the cost of slower reads and size limits.
3. **Fix the Delete branch catch** so a missing folder is a true catch.
4. **Row-level security on the server** by adding an owner check to the flows.
5. **Accessibility phase**: labels and tab order.
6. **Make the cleaning stricter**: reject text dates at Create and Update time, and trim names on write.
7. **Keep Excel as the data store.** This is a deliberate decision: the team can read and edit Excel directly, and it doubles as documentation. If the number of active complaints grows past about 500 rows, move old closed complaints to an archive sheet or workbook so the newest rows stay visible to the app.
