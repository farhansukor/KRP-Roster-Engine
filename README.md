# Roster Generator

A web page that makes a year of shift rosters and fills in the monthly HR files. It runs entirely in the browser. Staff lists, holiday PDFs and HR templates are chosen on your own computer and are never uploaded.

## Publish it
1. Put these files in a GitHub repository.
2. Open **Settings > Pages**, choose **Deploy from a branch**, then `main` and `/ (root)`.

You can also use it without GitHub: double-click `index.html`.

**Never add staff lists or rosters to the repository.** `.gitignore` blocks Excel, PDF and archive files when you use Git, but not when you drag files into GitHub's upload page.

## Use it
1. **Files:** add the staff registry (Excel) and the public holiday calendar (PDF). HR's three Excel forms are built in, without any staff details. If the PDF is for a different year than the roster, the page asks which one to use.
2. Choose the sites (one or all), and the whole year or one month.
3. **Staff** and **Holidays:** check them and fix anything marked.
4. **Shifts:** choose any week and say which shift each site's anchor person works in it. Everyone with the same colour works that shift, and the other colour works the opposite. Or choose **Arrange manually** and set each person.
5. **Roster:** look through the months. Select a day to change it.
6. **Make Excel files** (bottom right): you get a ZIP laid out like this:

```
SiteName_Roster_2027/
  01 Jan/
    1) Jan Local Roster.xlsx
    2) Jan Foreign Roster.xlsx
    3) Jan Sundry Roster.xlsx
  02 Feb/
    4) Feb Local Roster.xlsx
```

Each site has its own folder. The numbers are the same at every site, so a number is skipped if a site has nobody of that type.

Nothing is remembered. Closing or refreshing the page removes your files, shift choices and changes, so make your Excel files before you leave. If you changed staff on the page, use **Save staff registry as Excel** first.

## Staff registry
Get a blank one from the Files tab. Each site has its own list, side by side on the first sheet, with the site name and its anchor person on top.

| Column | What to enter |
| --- | --- |
| Employee ID, Employee Name | As HR has them |
| Level | E (office holidays) or NE (plant holidays) |
| Worker Type | Local, Foreign or Sundry |
| Group | Office hours, Office day, Yellow, Orange or Day only |

Click **+ Add** at the bottom of a list to add a person. The second sheet explains the groups. To add a site, fill in the empty list on the right.

## Change the code
On GitHub, `.github/workflows/test.yml` runs the tests on every push and checks that `index.html` matches the source.

The terminal screens are in `src/fx.js` and the colours for both looks are at the top of `src/style.css`.

If HR changes its forms for good, run `node scripts/make-forms.mjs` with the three new files, then build again. It removes staff details first.

Edit the files in `src/`, not `index.html`. The rules are in `src/core.js`, and the registry layout is in `src/registry.js`. Then, with Node.js installed:

```
npm install
npm test
npm run build
```
