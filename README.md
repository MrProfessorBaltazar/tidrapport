# Tidrapport

A phone page where one person enters project, hours, kilometres and a comment. Each entry becomes a row in `Tidrapport.xlsx` on their OneDrive for Business. There is no server and no database.

## How it fits together

- **The page** is three small files (`index.html`, `app.js`, `config.js`) plus Microsoft's own sign-in library, `msal-browser.min.js` (version 5.31.0).
- **The Excel file** holds two tables. `Tid` gets the entries. `Projekt` is the list shown on the phone.
- **Signing in** uses the owner's normal Microsoft account. The page stores no password.

## Set up once

**1. Excel file.** Put `Tidrapport.xlsx` at the top level of the user's OneDrive. In the `Projekt` sheet, replace `Exempelprojekt` with the real projects, one per row.

**2. Web address.** Put the other files on any static web host, for example GitHub Pages, and note the exact address, such as `https://name.github.io/tidrapport/`. The files hold no time entries, so they can be public.

**3. Let the page sign in.** Someone with admin rights in the user's Microsoft 365 does this:

1. Open https://entra.microsoft.com, then App registrations, then New registration.
2. Name it `Tidrapport` and choose accounts in this organization only.
3. Under Redirect URI, choose Single-page application (SPA) and paste the exact address from step 2, including the last `/`.
4. Copy the Application (client) ID and Directory (tenant) ID into `config.js`, and upload that file again.
5. Under API permissions, add Microsoft Graph, Delegated, `Files.ReadWrite`. If the user is told that they need admin approval when signing in, choose Grant admin consent here.

`Files.ReadWrite` lets the page reach all files in the user's own OneDrive, not only this one. The page only ever uses the file named in `config.js`. Only let people you trust change the files on the web host.

**4. The phone.** Open the address in Safari, sign in and choose to stay signed in. Then tap Share and Add to Home Screen.

**5. Try it for real.** Save one entry, change it, then delete it. Do it once more with the Excel file open on the computer.

## Moving it to another person

Each person gets their own copy of the page, their own Excel file and their own sign-in setup. Nothing is shared between the copies. To set up a second person:

1. Copy all the files to a new web address, for example a second GitHub repository with its own GitHub Pages address.
2. Repeat steps 1 to 5 above in that person's Microsoft 365, starting from an empty `Tidrapport.xlsx`.
3. Change only `config.js` in the new copy: `clientId`, `tenantId` and, if needed, `excelFile`. No other file holds anything tied to an account.

The account must be a Microsoft 365 work or school account. Microsoft does not support adding table rows this way on a personal OneDrive.

## Daily use

- **New project:** add a row in the `Projekt` sheet. It shows up the next time the page is opened.
- **Finished project:** delete its row. Old entries stay.
- **Billing:** use the `Tid` sheet, or link to it from the billing file.
- **Sorting** the `Tid` table is fine.
- **Older entries:** the phone lists the 20 latest. Change older ones in Excel.
- **Do not** rename the tables, change the order of the columns, or delete the hidden `Id` column. The phone uses `Id` to find the right row. Rows typed by hand without an `Id` are left alone and not shown on the phone.

## If something goes wrong

- **"Excel-filen är låst"**: close the file on the computer and save again. The text is still in the form. This should be rare if AutoSave is on.
- **"Hittar inte Tidrapport.xlsx"**: the file was moved or renamed. Move it back or change `excelFile` in `config.js`.
- **Asked to sign in again**: Microsoft renews this kind of sign-in about once a day. Normally the screen only flickers. Sometimes a new sign-in is needed.
- **A mistake in the file**: in OneDrive, right-click the file and choose Version history.
