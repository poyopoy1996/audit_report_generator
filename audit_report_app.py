import streamlit as st
from audit_report_generator import render_audit_report_generator

st.set_page_config(page_title="IAD Audit Report Generator", page_icon="📝", layout="wide")
st.title("Internal Audit Report Generator")
render_audit_report_generator("templates/audit_report_template.docm")
