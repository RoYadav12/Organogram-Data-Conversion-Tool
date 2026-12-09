# Organogram Tool (all-in-one)

One tool, one upload: **raw Excel/CSV → departments mapped from job titles → people separated onto department sheets →
hierarchy level added → Final Excel** (plus a validation report and a department-mapping report).

## Put it on GitHub / Streamlit Cloud

1. Create a repository and upload **the whole contents of this folder, keeping the sub-folders** (`organogram/`, `departments/`, `samples/`, `tests/`).
   Easiest: on GitHub choose *Add file → Upload files* and drag the folder's contents in, or use GitHub Desktop.
2. On share.streamlit.io choose the repository and set **Main file path = `app.py`**.
3. Open the app. Click **Try the Vertiv sample** to check everything works.

The app also copes with a flat upload (all files in one folder) or differently-cased folder names, and shows a plain message if something is missing.

## Run on your own computer

1. Install Python 3.10+ from python.org (tick "Add Python to PATH") – one time only.
2. **Windows:** double-click `start_windows.bat`. **Mac/Linux:** run `./start_mac_linux.sh`.

## How to use it (Full pipeline page)

| Step | What you do | What happens |
|---|---|---|
| 1 | Upload the raw file | Header row and columns are detected; you can change the column mapping on screen. |
| 2 | Check **Department mapping** | Each person's department is worked out from the job title into one of 7 departments: Executive Management, Marketing, Operations, Sales, Finance, Human Resources, Information Technology. Rows marked *Please check* can be changed in the table (drop-down). |
| 3 | **Process Data** | People are split onto department sheets, ordered by hierarchy level, validated and exported. Download the **Final Excel**, the **Validation report** and the **Department mapping** workbook. |

Department mapping rules:

* **There is no "Generic" department.** Anything with no clear function (or a stated "Generic") goes to **Operations**.
  Operational responsibilities (supply chain, logistics, procurement, service, delivery, plant, facilities, project/programme management, quality, etc.) are recognised as Operations.
* **Board of Directors rows are never reclassified.**
* A department already written correctly in your file is **kept as written** (tick "Replace the department already in the file" to override it from the title).
* Titles that cannot be placed confidently are marked **Please check** instead of being guessed.
* Extra title rules of your own: edit `departments/custom_rules.csv` (keyword → department).
* Untick **Map departments from job titles** to get exactly the original separator result (no mapping).

**Combined titles are separated.** When one designation holds several titles joined by a dash (`SVP - Head of Wealth Mgmt Business Development`,
`Senior Vice President- National Accounts`, `Managing Director - Asia`) or by a comma (`Senior Vice President, Managing Director` | `Middle East & EMEA Service`
→ `Senior Vice President` | `Managing Director, Middle East & EMEA Service`), the first title stays in **Designation** (and `Head of Sales` becomes `Head` | `Sales`, likewise `Director of Marketing`, `VP of Finance`) (SVP/EVP/VP are written out) and the other titles are added to
**Department**, comma-separated (`Sales, Head of Wealth Mgmt Business Development`). Nothing is dropped, and a word like *Vice-President* or *Co-Founder* is never split.
This only changes the text of those two columns - department mapping, hierarchy levels and sheet placement are unaffected.
Switch it off in the sidebar (**Separate combined titles**).

Everything else (output layout, sheets, the 11 reference columns plus **HierarchyLevel**, validation, reference workbook, Review & edit tabs) works as before.

## Second page: Department Mapper only

Use the left-hand menu to open **Department Mapper only**: the original mapper that reads a workbook with Name / Designation / Department
columns and gives the same workbook back with the department column filled. Useful if you only want department mapping.

## Hierarchy Configuration (you control the seniority order)

Open **⚙️ Hierarchy Configuration** at the top of the app. Nothing about the order is fixed in the code.

| You want to | Do this |
|---|---|
| Add a title | Click the empty row at the bottom of the table and type a level number and a title |
| Edit a title or number | Click the cell and type |
| Delete a title | Select the row and press Delete |
| Re-order seniority | Change the level numbers (1 = most senior) |
| Cover other spellings | Put them in **Also matches**, separated by commas |
| Put two titles on one level | Tick **Allow several titles to share the same level number**, then give them the same number |
| Keep it for next time | **Save as my default** (loaded automatically on every start), or **Download configuration** and load that file later |

Starting point: Chief 1, President 2, Executive Vice President 3, Senior Vice President 4, Vice President 5, Director 6, Senior Manager 7, Manager 8.

How a title is matched:

* Abbreviations and spellings are understood: EVP, SVP, VP, V.P., Sr, Vice-President, CEO/CFO/CTO ("Chief ... Officer") and so on.
  Words like Global, Regional and Group are ignored.
* The longest title wins: "Senior Vice President" is never read as "Vice President" or "President".
* Several roles in one title ("President & CEO") use the most senior one.
* **Never guessed.** A title that is not in your hierarchy, or that has a rank word you have not defined
  (e.g. "Senior Director" when only "Director" exists, "Associate Vice President", "Managing Director"), gets a blank
  HierarchyLevel and a **Review** line in the validation report. "Executive Assistant to the CEO" and "Chief of Staff" are not treated as CEO.
* After processing, **Review & edit → 5 · Titles without a hierarchy level** lists those titles; type a level next to
  each and press **Add to Hierarchy Configuration**, then **Process Data** again.
* The configuration is checked live: empty titles, non-whole or zero/negative numbers, the same title twice (even spelled
  differently) and, unless you allow it, two titles on one level are rejected with a plain-English message, and Process Data stays disabled until fixed.

Sidebar → **Hierarchy levels**: switch the HierarchyLevel column or the ordering off to get exactly the original 11-column, source-order output.
A sheet taken from a reference workbook keeps the reference order. The hierarchy used is recorded on the **Hierarchy used** sheet of the validation report.

Saved settings live in `hierarchy_config.json` next to `app.py`. On a hosted app (e.g. Streamlit Cloud) that file is shared by everyone
and can reset when the app restarts, so also keep a downloaded copy.

## What the raw data cannot tell us (flagged, never invented)

* **ReportsToName** – filled only from a ReportsTo/Manager column in the source, the Board rule (directors → Chairman),
  an optional reference workbook, or your edits in the **Review & edit** tab. Otherwise blank + flagged.
* **PhotoUrl** – only from a source column / reference workbook / your edits.
* **Exact Executive Management membership** – suggested from titles, to be confirmed in the Review tab.
* Hand-made one-offs in a curated Final (e.g. one person moved between sheets) cannot be reproduced from raw data.

## Command line (optional)

```
python -m organogram.cli raw.xlsx -o Final.xlsx --map-departments [--replace-departments]
```

## Project layout

```
app.py                     entry point (menu: Full pipeline / Department Mapper only)
pipeline_page.py           the full pipeline screen
mapper_page.py             the stand-alone mapper screen
_bootstrap.py              makes imports work however the files were uploaded
departments/classifier.py  title -> one of the 7 departments
departments/stage.py       department mapping inside the pipeline
departments/excel_io.py    workbook reading/writing for the mapper page
departments/custom_rules.csv   your own keyword rules
organogram/hierarchy.py    hierarchy engine (matching, validation, save/load)
organogram/config.py       conventions & synonyms
organogram/ingest.py       read CSV/Excel, find header, map columns
organogram/cleaning.py     Designation split, N/A fill
organogram/structure.py    scope, sheet routing, executives, reporting lines, ordering
organogram/validation.py   all checks
organogram/export.py       Final workbook + validation report
organogram/reference.py    optional curated reference workbook
organogram/pipeline.py     ties the stages together
organogram/cli.py          command line
samples/                   Vertiv example files
tests/                     unit tests, UI smoke tests (python -m pytest tests -q)
```
