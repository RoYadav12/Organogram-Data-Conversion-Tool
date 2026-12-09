"""
Organogram Tool - ONE app for the whole workflow.   Run:  streamlit run app.py

  Page 1  Full pipeline : upload raw data -> map departments (7 departments) -> apply the Hierarchy Configuration
                          -> separate into department sheets -> download the Final Excel + validation report
  Page 2  Department Mapper only : fills column C of an org chart workbook (the original standalone mapper)
"""
import streamlit as st

import _bootstrap  # noqa: F401  (makes the organogram/ and departments/ packages importable)

st.set_page_config(page_title="Organogram Tool", page_icon="🗂️", layout="wide")

page = st.navigation([
    st.Page("pipeline_page.py", title="Full pipeline", icon="🏢", default=True),
    st.Page("mapper_page.py", title="Department Mapper only", icon="🗂️"),
])
page.run()
