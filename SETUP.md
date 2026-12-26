# Plumbline setup

Plumbline is a side panel for Excel on Mac and Windows. You need Excel 16.55 or later on Mac.

## 1. Put the panel online (once)
1. Sign in to github.com as AliShaba15 and create a new **public** repository called `plumbline`.
2. Choose **uploading an existing file** and drag in everything *inside* the `site` folder (the files, not the folder). Commit.
3. Open **Settings > Pages**. Under Branch choose `main` and `/ (root)`, then Save.
4. After a minute or two, https://alishaba15.github.io/plumbline/ should show the panel with a note to open it from Excel.

If you use another account or repository name, replace `https://alishaba15.github.io/plumbline` everywhere in `manifest.xml`, and `https://alishaba15.github.io` in the AppDomain line.

## 2. Add it to Excel on your Mac
1. Quit Excel. In Finder press Cmd+Shift+G and go to
   `~/Library/Containers/com.microsoft.Excel/Data/Documents`
2. Create a folder called `wef` if there isn't one, and copy `manifest.xml` into it.
3. Open Excel and a workbook. Choose **Home > Add-ins > Plumbline**. Its button is then on the **Formulas** tab.

## 3. Add it to Excel on Windows
1. Put `manifest.xml` in a folder, share that folder (Properties > Sharing) and note its network path.
2. In Excel: File > Options > Trust Center > Trust Center Settings > Trusted Add-in Catalogs. Add the path, tick **Show in Menu**, and restart Excel.
3. Home > Add-ins > Advanced > Shared Folder > Plumbline > Add.

On a work laptop, ask IT first.

## Keys
| Key | Action |
|---|---|
| Ctrl+Shift+Alt+T (Alt is Option on Mac) | Trace the selected cell |
| Ctrl+Shift+Alt+B | Back |
| Up, Down | Move through the parts |
| Right, Left | Open or close a part |
| Space | Show the cell in the sheet |
| Enter | Trace that cell |
| Backspace | Back |

## Limits
- OFFSET, INDIRECT, LET, LAMBDA, table references and links to other workbooks are shown but not calculated or followed.
- If Plumbline's own result differs from Excel's, it says so. Trust Excel.
- Compare reads .xlsx and .xlsm. It handles inserted and deleted rows; an inserted column shows up as many changes. It ignores formatting, charts, macros and named-range definitions.

## Privacy
Workbooks are read on your computer only. Plumbline has no server and sends no workbook data anywhere. It loads its own files from GitHub and Microsoft's Office library from Microsoft.
