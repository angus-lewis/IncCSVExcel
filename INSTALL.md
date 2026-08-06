# Installing INC for Excel

INC for Excel adds a button to Excel that saves a sheet as an `.inc` file, and
opens `.inc` files back into Excel. See [BEHAVIOUR.md](BEHAVIOUR.md) for what the format
is and what the add-in does with your sheet.

Installing it means giving Excel one small file, called a *manifest*, which
tells Excel where the add-in lives. There is nothing to compile, no program to
install, and no administrator password needed. It takes about five minutes.

Excel calls this **sideloading** — installing an add-in directly rather than
through a store.

> **First, check you need to.** If someone in your organisation's IT team has
> deployed INC for Excel for you, it is already in Excel: open Excel and look for
> an **INC** group on the **Home** tab. If it is there, you are done — skip this
> page.

## What you need

- **Excel** — Microsoft 365, Office 2016 or later, or Excel in a web browser.
- **An internet connection.** Excel fetches the add-in's page each time you open
  it. Your spreadsheet data still never leaves your computer: the conversion runs
  inside Excel, and nothing is uploaded.

## Step 1 — Download the manifest

The file is here:

<https://angus-lewis.github.io/IncExcel/inc-for-excel.manifest.xml>

Click it and it should save straight to your computer.

**If instead you see a page of XML**, your browser has displayed the file rather
than saving it. Go back, **right-click the link and choose *Save Link As…*** (in
Safari, *Download Linked File*).

Save it wherever you like; your **Downloads** folder is fine. Two things to check
afterwards:

- the name still ends in **`.xml`** — some browsers add `.txt`, and Excel will not
  recognise the file if they have. Rename it back if so;
- you can find it again, because you are about to point Excel at it.

## Step 2 — Give the file to Excel

This part depends on which Excel you use. Pick **one**.

> **Only the Mac route has been tried by the author.** The add-in supports Excel
> in a browser, on Windows and on iPad, and the steps below are written from
> Microsoft's current documentation — but they have not been walked through on
> those platforms, and the add-in itself has not been exercised there. If a step
> does not match what you see, or the add-in misbehaves,
> [please say so](https://github.com/angus-lewis/IncExcel/issues).

- [Excel in a web browser](#excel-in-a-web-browser) — easiest, do this if you can
- [Excel on a Mac](#excel-on-a-mac) — copy the file into a folder
- [Excel on Windows](#excel-on-windows) — the fiddly one, sorry

### Excel in a web browser

1. Go to <https://office.com>, sign in, and open any Excel workbook (or create a
   new one).
2. On the **Home** tab, click **Add-ins**.
3. In the panel that opens, click **More Settings**. An **Office Add-ins** dialog
   appears.
4. Click **Upload My Add-in**, at the top right of that dialog.
5. Click **Browse**, choose the file you downloaded, and click **Upload**.

Go to [step 3](#step-3--check-it-worked).

One thing to know: the browser remembers the add-in in its own storage. If you
clear your browsing data, switch browser, or use a different computer, repeat
these five steps there.

### Excel on a Mac

1. Quit Excel completely — **Excel → Quit Excel**, or **⌘Q**. Closing the window
   is not enough. Excel only looks for new add-ins when it starts.
2. Open **Finder** and press **⇧⌘G** (*Go → Go to Folder*).
3. Paste this and press Return:

   ```
   ~/Library/Containers/com.microsoft.Excel/Data/Documents
   ```

4. Look for a folder called **`wef`** inside it.
   - If it is there, open it.
   - If it is not, create it: **File → New Folder**, and name it exactly `wef`
     (lower case). Then open it.
5. Copy the file you downloaded in step 1 into this `wef` folder. Copy it — don't
   make an alias or a shortcut.
6. Open Excel again, and open any workbook.

Go to [step 3](#step-3--check-it-worked).

### Excel on Windows

Excel on Windows will not install an add-in from a plain folder — it insists the
folder be *shared*, which is why this route has more steps than the others. If
Excel in a browser is an option for you, that route is much shorter. If your
organisation has an IT team, this is worth asking them to do centrally instead;
point them at [DEPLOY.md](DEPLOY.md).

**Share a folder to hold the file:**

1. In File Explorer, make a new folder for it — `C:\OfficeAddins` will do — and
   put the file from step 1 inside.
2. Right-click the folder and choose **Properties**.
3. Open the **Sharing** tab and click **Share…**.
4. Add yourself, give yourself **Read/Write** permission, and click **Share**.
5. The confirmation shows the folder's **network path**, something like
   `\\MYPC\OfficeAddins`. **Write it down** — you need it in a moment. Click
   **Done**, then **Close**.

**Tell Excel to trust that folder:**

6. Open Excel and any workbook.
7. **File → Options → Trust Center → Trust Center Settings… → Trusted Add-in
   Catalogs**.
8. Type the network path from step 5 into the **Catalog Url** box, and click
   **Add catalog**.
9. Tick **Show in Menu** next to the entry that appears, then **OK**, then **OK**
   again.
10. Close Excel completely and reopen it, so the change takes effect.

**Install it:**

11. On the **Home** tab, click **Add-ins**, then **Advanced**.
12. Choose **SHARED FOLDER** at the top of the dialog.
13. Select **INC for Excel** and click **Add**.

Go to [step 3](#step-3--check-it-worked).

## Step 3 — Check it worked

On Excel's **Home** tab, at the right-hand end of the ribbon, you should see an
**INC** group with a single button, **INC for Excel**. Click it and a panel opens
down the right-hand side of the window with **Export to INC**, **Preview
metadata** and **Import INC** in it.

The first time it loads, Excel may show a small "INC for Excel is ready!" notice.

That's the whole installation. The add-in stays installed — you do not repeat any
of this when you next open Excel.

For what the panel's controls do — in particular the **header row** box, which you
have to fill in before exporting — see [BEHAVIOUR.md](BEHAVIOUR.md). If you are on a
Mac, read [the note there about giving each export a new
filename](BEHAVIOUR.md#on-mac-give-the-file-a-name-that-does-not-exist-yet): Excel on
Mac cannot overwrite a file, and it fails without saying so.

## If the button isn't there

In rough order of likelihood:

- **Excel was already running.** Quit it completely and reopen — on a Mac with
  **⌘Q**, since the `wef` folder is only read at launch.
- **The file's name lost its `.xml`.** Check the downloaded file; if it is
  `inc-for-excel.manifest.xml.txt`, rename it and try again.
- **The panel opens but stays blank or grey.** That is the add-in's page failing to
  load: check your internet connection, and whether your network blocks
  `angus-lewis.github.io`.
- **On a Mac, the file is in the wrong place.** It must be inside `~/Library/Containers/com.microsoft.Excel/Data/Documents/wef`,
  not `~/Library/Containers/com.microsoft.Excel/Data/Documents`. Repeat step 2 and check the folder name is exactly `wef`.
- **In a browser, you are somewhere else.** A sideloaded add-in lives in the
  browser you installed it in — same browser, same computer, and it does not
  survive clearing your browsing data.
- **On Windows, the folder isn't shared.** A local path such as `C:\OfficeAddins`
  will not do; the **Catalog Url** must be the `\\MYPC\OfficeAddins` form.

## Removing it

- **In a browser:** the add-in disappears when you clear the browser's storage for
  Office.
- **On a Mac:** delete the file from the `wef` folder and restart Excel.
- **On Windows:** remove the catalog under *Trust Center → Trusted Add-in
  Catalogs* and delete the file from the shared folder.

If a removed add-in still shows up, Office is holding it in its cache; Microsoft's
[Clear the Office cache](https://learn.microsoft.com/office/dev/add-ins/testing/clear-cache)
covers clearing it on each platform.

## Updates

Improvements to the add-in itself arrive on their own — Excel loads the current
version from the web every time, so there is nothing to download and no version
for you to keep track of.

The one exception is a change to the ribbon button or the panel's name, which is
described in the manifest rather than the add-in's page. If that changes, you will
be told to download the file again and repeat step 2.
