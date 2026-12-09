"""Department Mapper only - fills column C (Department) of an org chart workbook and keeps everything else as it was.

This is the original standalone mapper, kept as page 2 of the combined app. For the whole workflow use the Full pipeline page."""
import hashlib
from dataclasses import replace
from pathlib import Path

import pandas as pd
import streamlit as st

import _bootstrap  # noqa: F401  (makes the organogram/ and departments/ packages importable)
from departments.classifier import CHECK, DEPARTMENTS, approved, load_custom_rules
from departments.excel_io import build_output, has_drawings, inspect, map_rows, output_name

st.title("🗂️ Department Mapper")
st.write("Upload an org chart with **names in column A**, **designations in column B** and "
         "**Department in column C**. The tool fills in column C.")

uploaded = st.file_uploader("1. Upload your org chart", type=["xlsx", "xlsm", "csv"], key="mapper_upload")
if not uploaded:
    st.info("Your file is processed only for this session. The app does not save it or send it to any AI service.")
    st.stop()

data, filename = uploaded.getvalue(), uploaded.name
try:
    sheets = inspect(data, filename)
except ValueError as err:
    st.error(str(err))
    st.stop()

usable = [s.name for s in sheets if s.ok]
for s in sheets:
    if not s.ok:
        st.warning(f"Sheet **{s.name}** will be left as it is: {s.message}.")
if not usable:
    st.error("No sheet could be mapped. Each sheet needs a heading row with 'Designation' (or 'Job Title') "
             "in column B, and column C headed 'Department' or left empty.")
    st.stop()

selected = st.multiselect("Sheets to map", usable, default=usable) if len(usable) > 1 else usable
overwrite = st.checkbox("Replace departments that are already filled in", value=False)
if has_drawings(data, filename):
    st.warning("This workbook contains shapes, pictures or charts. Excel cell formatting is kept, but some of "
               "these objects may be lost. Check the downloaded copy and keep your original.")

custom_rules = load_custom_rules(Path(__file__).resolve().parent / "departments" / "custom_rules.csv")
ignored = [f"'{phrase}' → '{dept}'" for phrase, dept in custom_rules if not approved(dept)]
if ignored:
    st.warning("These lines in custom_rules.csv are ignored because the department is not one of the seven: "
               + "; ".join(ignored))
# results are tied to this exact file and these choices, so old results never show for a new upload
key = hashlib.md5(data + repr((filename, selected, overwrite, custom_rules)).encode()).hexdigest()

if st.button("2. Map Departments", type="primary", disabled=not selected):
    st.session_state["mapper_result"] = (key, map_rows(data, filename, selected, custom_rules, not overwrite))

result = st.session_state.get("mapper_result")
if not result or result[0] != key:
    st.stop()
rows = result[1]
if not rows:
    st.error("No designations were found.")
    st.stop()

st.subheader("3. Check the results")
to_check = sum(r.status == CHECK for r in rows)
# titles that state no function at all: they are placed in Operations (there is no "Generic" department)
defaulted = sum("so Operations was used" in r.reason for r in rows)
a, b, c = st.columns(3)
a.metric("Executives mapped", len(rows))
b.metric("Please check", to_check)
c.metric("Placed in Operations (no function stated)", defaulted)
st.caption("You can change any department in the table before downloading. "
           "Click the **Status** heading to group the rows marked 'Please check'.")

table = pd.DataFrame(
    [{"Sheet": r.sheet, "Row": r.row, "Executive Name": r.name, "Designation": r.title,
      "Department": r.department, "Status": r.status, "Why": r.reason} for r in rows])
edited = st.data_editor(
    table, key=f"mapper_editor_{key}", hide_index=True, width="stretch", height=480,
    disabled=["Sheet", "Row", "Executive Name", "Designation", "Status", "Why"],
    column_config={"Department": st.column_config.SelectboxColumn(options=DEPARTMENTS, required=True),
                   "Row": st.column_config.NumberColumn(width="small")})

final_rows = [r if new == r.department else replace(r, department=new, status="Edited by you",
                                                    reason="Changed in the app")
              for r, new in zip(rows, edited["Department"])]

with st.expander("Department summary"):
    summary = pd.Series([r.department for r in final_rows]).value_counts()
    st.dataframe(summary.rename_axis("Department").reset_index(name="Executives"), hide_index=True)

st.subheader("4. Download")
notes = st.checkbox("Also add a 'Mapping Notes' sheet explaining each choice", value=False)
mime = ("application/vnd.ms-excel.sheet.macroEnabled.12" if filename.lower().endswith(".xlsm")
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
try:
    output = build_output(data, filename, final_rows, notes)
except ValueError as err:
    st.error(str(err))
    st.stop()
st.download_button("⬇️ Download Excel", output,
                   file_name=output_name(filename), mime=mime, type="primary")
