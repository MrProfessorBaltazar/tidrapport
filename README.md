# Tidrapport

A phone page for logging project, hours, kilometres and a comment, with an Excel file per month for billing. There is no sign-in, no server and no database.

## How it works

- Entries are saved on the phone that was used. They are never sent anywhere until the user exports.
- **Exportera månaden** makes `Tidrapport 2026-12.xlsx` and opens the iPhone's share menu. From there it can be saved to OneDrive or sent by email.
- Export as often as needed. Each file holds the whole month so far, so the newest file replaces the older one. Never add two files for the same month together.
- The app shows which months have changes that are not exported, and reminds at the top after seven days.

## Put it online

Upload the files to a public GitHub repository, then choose Settings, Pages, Deploy from a branch, `main` and `/ (root)`. The address is `https://USERNAME.github.io/tidrapport/`.

## Set up a phone

1. Open the address in Safari, tap Share and choose Add to Home Screen. Leave Open as Web App on if it is shown.
2. Open Tidrapport from the new icon and add the projects.
3. Save one entry, export the month, and open the file in Excel.

Several people can use the same address. Each phone has its own projects and entries.

## Important

- **The exported files are the only backup.** If the phone is lost, or the icon or the website data is deleted, everything not exported is gone. Entries cannot be loaded back from an Excel file. Export at least once a week.
- **Corrections** are best made in the app and exported again. Changes made in an exported file are lost when a newer file replaces it.
- **Keep the web address.** The entries belong to it, so a new address starts empty.

## Files

- `index.html`: the page and its styling
- `app.js`: saving, projects, list and export
- `excel.js`: builds the Excel file
- `icon.png`: the home screen icon
