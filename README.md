# Tidrapport

A phone page for logging project, hours, kilometres and a comment, with an Excel file per month for billing. There is no sign-in, no server and no database.

## How it works

- Entries are saved on the phone that was used. They are never sent anywhere until the user exports.
- **Exportera månaden** makes `Tidrapport 2026-12.xlsx` and opens the iPhone's share menu. From there it can be saved to OneDrive or sent by email.
- Export as often as needed. Each file holds the whole month so far, so the newest file replaces the older one. Never add two files for the same month together.
- The app shows which months have changes that are not exported, and reminds at the top after seven days.

## Pages

**Meny** slides out with five pages:

- **Ny tid**: enter time, export one month, and see and change the latest entries.
- **Månadsöversikt**: a calendar, hours and km per project, and every entry day by day. Week numbers are on the left. In the calendar, green is 8 hours, yellow is more and red is a past weekday with less. Tap a day to see only that day or add time to it. Tap an entry to correct it.
- **Projekt**: all projects. Tap one to see and change its details.
- **Excel-filer**: export one or several months at once, restore from files, and see which files have been restored.
- **Användare**: your name, company, email, the email of the finance department (**Ekonomiavdelning**), phone number, address and company logo. They are written at the top of every diary sheet. Empty fields are left out.

If all entries for a day add up to more than 8 hours, the app says so. It can always be saved anyway. Public holidays are not known to the app, so they turn red in the calendar.

A comment can have at most 100 characters. Longer comments saved earlier are kept as they are.

**Rensa** empties the entry form. It never touches saved entries.

Exporting several months gives one file per month, shared together. The app shows when a month was last exported from this phone, but it can't check that the file was actually saved in OneDrive.

## Projects

- Each project holds the name, customer, internal project number, the customer's project number, order number and reference, whether the customer requires a diary (**Kräver dagbok**), the hourly rate (**Debitering per timme**) and a status. Only the name is required.
- With Kräver dagbok ticked, an entry can't be saved without a comment. Older entries without one are kept, and the export says how many there are.
- The hourly rate has no history. A month exported again gets the current rate, so add a new project if the price changes and old months must keep theirs.
- A project with the status Avslutat is hidden when entering time. Its old entries stay.
- Changing a name or a detail also applies to old entries, so the app asks for those months to be exported again.
- A project can only be deleted if it has no entries.

## The Excel file

1. `Tid`: the raw data. Columns: Datum, Projektnamn, Timmar, Km, Kommentar, Kund, Internt projektnummer, Kundens projektnummer, Kundens ordernummer, Kundens referens, Kräver dagbok, Debitering per timme. Older files have fewer columns, and call two of them Projekt and Projektnummer. Restore reads both.
2. `Fakturaunderlag`: the invoice basis, with one row per project that has hours or km that month. Debitering comes from the project. The km price is filled in as 7.5 on each row and can be changed there. Tidigare Faktura is left empty.
3. One diary per project marked Kräver dagbok, with your details and logo at the top, named after the project with `Dagbok` at the end. Excel allows 31 characters in a sheet name, so long names are cut.

- What is typed in the file, such as another km price, is lost when a new export replaces it. Do it last, or save the invoice file under another name.
- The file holds all customers and prices. To send a customer their diary, save only that sheet as a PDF.

## New phone or empty app

1. Open the app from its icon and tap **Meny**, then **Excel-filer**. Do this before entering new time.
2. Tap **Välj filer** and pick the exported files, several at once if needed.
3. Check the summary and tap **Återställ**.

- If two files are for the same month, the newest export is used. The app writes the export time inside each file, so renaming or copying it doesn't matter. If it can't tell which is newest, it asks for only one.
- Entries already on the phone are never changed. Months that may already be there are left alone.
- Not in the files, so not restored: entries made after the last export, projects without entries, project status, and the details and logo under Användare. Restored projects are set to Pågående.
- Rows without a valid date, project or hours are skipped, and the app says how many.

## Put it online

Upload the files to a public GitHub repository, then choose Settings, Pages, Deploy from a branch, `main` and `/ (root)`. The address is `https://USERNAME.github.io/tidrapport/`.

## Set up a phone

1. Open the address in Safari, tap Share and choose Add to Home Screen. Leave Open as Web App on if it is shown.
2. Open Tidrapport from the new icon and add the projects.
3. Save one entry, export the month, and open the file in Excel.

Several people can use the same address. Each phone has its own projects and entries.

## Important

- **The exported files are the only backup.** If the phone is lost, or the icon or the website data is deleted, everything not exported is gone. Export at least once a week.
- **Corrections** are best made in the app and exported again. Changes made in an exported file are lost when a newer file replaces it.
- **Keep the web address.** The entries belong to it, so a new address starts empty.

## Files

- `GUIDE.md`: how to make simple changes yourself, in Swedish
- `index.html`: the page and its styling
- `app.js`: saving, projects, list, user details and export
- `sheets.js`: what is on each sheet in the Excel file
- `excel.js`: writes and reads Excel files
- `icon.png`: the home screen icon
