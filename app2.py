# updatapp.py
"""
Universal Data Analysis Dashboard (Final All-in-One)
Features:
 - Upload CSV/XLSX
 - Auto detect numeric / categorical / datetime
 - Filters (sidebar)
 - Exploration (descriptive, missing, duplicates)
 - Visualizations (hist, box, scatter, correlation)
 - Group & Pivot + charts
 - Time-series resampling
 - Outlier detection (IQR)
 - Optional KMeans clustering
 - Per-section auto 1-2 line summary
 - Per-section Word (.docx) and PDF (.pdf) download (includes chart + short summary + key table snippet)
 - Full export (CSV, Excel, Word)
"""
import io
import os
import tempfile
from datetime import datetime
from typing import List, Tuple

import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns
import streamlit as st

from docx import Document
from docx.shared import Inches
from PIL import Image

# Optional libs
try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    REPORTLAB_OK = True
except Exception:
    REPORTLAB_OK = False

try:
    from sklearn.cluster import KMeans
    SKLEARN_OK = True
except Exception:
    SKLEARN_OK = False

# Styles
sns.set_theme(style="whitegrid")

# Page
st.set_page_config(page_title="Universal Data Analysis (Pro)", layout="wide")
st.title("📊 Universal Data Analysis — Pro (All-in-One)")
st.caption("Upload any CSV/XLSX. Each analysis section has Word & PDF download buttons + a short 1–2 line summary inside the file.")

# ---------------------------
# Helpers
# ---------------------------
def drop_unnamed(df: pd.DataFrame) -> pd.DataFrame:
    return df.loc[:, ~df.columns.str.match(r"^Unnamed", na=False)]

@st.cache_data(show_spinner=False)
def read_any(uploaded_file) -> pd.DataFrame:
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    else:
        return pd.read_excel(uploaded_file)

def try_parse_datetimes(df: pd.DataFrame) -> pd.DataFrame:
    for col in df.columns:
        if df[col].dtype == "object":
            sample = df[col].dropna().astype(str).head(40)
            if sample.empty:
                continue
            looks_like_date = sample.str.contains(r"\d{4}|\d{1,2}/\d{1,2}/\d{2,4}|\d{1,2}-\d{1,2}-\d{2,4}", regex=True).mean() > 0.4
            if looks_like_date:
                try:
                    df[col] = pd.to_datetime(df[col], errors="coerce")
                except Exception:
                    pass
    return df

def split_types(df: pd.DataFrame) -> Tuple[List[str], List[str], List[str]]:
    numeric = df.select_dtypes(include=[np.number]).columns.tolist()
    datetime_cols = df.select_dtypes(include=["datetime64[ns]", "datetime64[ns, UTC]"]).columns.tolist()
    categorical = [c for c in df.columns if c not in numeric + datetime_cols]
    return numeric, categorical, datetime_cols

def fig_bytes(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", dpi=220)
    buf.seek(0)
    return buf.getvalue()

def df_to_excel_bytes(sheets: dict) -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="xlsxwriter") as writer:
        for name, frame in sheets.items():
            # ensure sheet name <=31 chars
            safe_name = str(name)[:31] if name else "Sheet"
            if isinstance(frame, pd.DataFrame):
                frame.to_excel(writer, index=False, sheet_name=safe_name)
            else:
                pd.DataFrame(frame).to_excel(writer, index=False, sheet_name=safe_name)
    bio.seek(0)
    return bio.getvalue()

# ---------------------------
# Report generation utilities
# ---------------------------
def generate_docx(title: str, lines: List[str], imgs: List[Tuple[bytes, str]] = None, tables: List[Tuple[str, pd.DataFrame]] = None) -> bytes:
    doc = Document()
    doc.add_heading(title, 0)
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    doc.add_paragraph("")  # spacer
    doc.add_heading("Summary", level=1)
    for ln in lines:
        doc.add_paragraph(ln)
    if imgs:
        doc.add_heading("Figures", level=1)
        for (img_bytes, cap) in imgs:
            try:
                stream = io.BytesIO(img_bytes)
                doc.add_picture(stream, width=Inches(6.0))
                doc.add_paragraph(cap).italic = True
            except Exception:
                # if picture fails, write caption
                doc.add_paragraph(f"[Figure could not be embedded] {cap}")
    if tables:
        doc.add_heading("Key Tables", level=1)
        for (name, df) in tables:
            doc.add_paragraph(f"--- {name} ---")
            # Add a short textual representation (not a formatted Word table for simplicity)
            doc.add_paragraph(df.head(10).to_string())
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.getvalue()

def generate_pdf(title: str, lines: List[str], imgs: List[Tuple[bytes, str]] = None, tables: List[Tuple[str, pd.DataFrame]] = None) -> bytes:
    if not REPORTLAB_OK:
        raise RuntimeError("reportlab is required to generate PDF. Install with `pip install reportlab`")
    bio = io.BytesIO()
    c = canvas.Canvas(bio, pagesize=A4)
    width, height = A4
    margin = 40
    y = height - margin
    c.setFont("Helvetica-Bold", 16)
    c.drawString(margin, y, title)
    y -= 26
    c.setFont("Helvetica", 9)
    c.drawString(margin, y, f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    y -= 20
    c.setFont("Helvetica-Bold", 12)
    c.drawString(margin, y, "Summary")
    y -= 18
    c.setFont("Helvetica", 10)
    for ln in lines:
        for seg in split_text_to_lines(ln, 90):
            if y < 120:
                c.showPage()
                y = height - margin
            c.drawString(margin, y, seg)
            y -= 14
    if imgs:
        for (img_bytes, cap) in imgs:
            if y < 240:
                c.showPage()
                y = height - margin
            # write image to a temp file and draw
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
            tmp.write(img_bytes)
            tmp.flush()
            tmp.close()
            img_w = width - 2 * margin
            try:
                c.drawImage(tmp.name, margin, y - 180, width=img_w, height=160)
            except Exception:
                pass
            y -= 170
            # caption
            if y < 120:
                c.showPage()
                y = height - margin
            c.drawString(margin, y, f"Figure: {cap}")
            y -= 20
            os.unlink(tmp.name)
    if tables:
        for (name, df) in tables:
            if y < 160:
                c.showPage()
                y = height - margin
            c.setFont("Helvetica-Bold", 12)
            c.drawString(margin, y, f"Table: {name}")
            y -= 16
            c.setFont("Helvetica", 9)
            text = df.head(10).to_string()
            for seg in split_text_to_lines(text, 90):
                if y < 120:
                    c.showPage()
                    y = height - margin
                c.drawString(margin, y, seg)
                y -= 12
    c.save()
    bio.seek(0)
    return bio.getvalue()

def split_text_to_lines(text: str, width_chars: int) -> List[str]:
    lines = []
    for paragraph in text.split("\n"):
        paragraph = paragraph.strip()
        if not paragraph:
            lines.append("")
            continue
        while len(paragraph) > width_chars:
            # break on last space within width
            idx = paragraph.rfind(" ", 0, width_chars)
            if idx == -1:
                idx = width_chars
            lines.append(paragraph[:idx])
            paragraph = paragraph[idx:].strip()
        if paragraph:
            lines.append(paragraph)
    return lines

# Short summary generators — produce 1-2 lines
def summary_missing(df: pd.DataFrame) -> List[str]:
    nulls = df.isna().sum()
    total_null = int(nulls.sum())
    cols_with_null = int((nulls > 0).sum())
    lines = [f"{cols_with_null} columns have missing values (total {total_null} missing)."]
    if cols_with_null > 0:
        top = nulls.sort_values(ascending=False).head(1)
        lines.append(f"Top: {top.index[0]} → {int(top.iloc[0])} missing.")
    return lines

def summary_numeric_overview(df: pd.DataFrame, numeric_cols: List[str]) -> List[str]:
    if not numeric_cols:
        return ["No numeric columns detected."]
    desc = df[numeric_cols].describe().T
    # pick column with highest mean
    top_mean_col = desc['mean'].idxmax()
    lines = [
        f"Checked {len(numeric_cols)} numeric columns. Highest mean: {top_mean_col} (~{desc.loc[top_mean_col,'mean']:.2f})."
    ]
    # skew hint
    med = df[top_mean_col].median()
    mean = df[top_mean_col].mean()
    if mean > med * 1.2:
        lines.append(f"{top_mean_col} distribution is right-skewed (mean > median).")
    else:
        lines.append(f"{top_mean_col} distribution roughly symmetric.")
    return lines

def summary_categorical_top(df: pd.DataFrame, col: str) -> List[str]:
    if col not in df.columns:
        return [f"No column {col}"]
    vc = df[col].value_counts(normalize=True)
    top = vc.index[0]
    pct = vc.iloc[0] * 100
    lines = [f"Top category in {col}: {top} ({pct:.1f}% of non-missing)."]
    if len(vc) > 5:
        lines.append(f"Top 5 categories cover ~{vc.head(5).sum()*100:.1f}% of values.")
    return lines

def summary_groupby_top(df: pd.DataFrame, group_cols: List[str], value_col: str) -> List[str]:
    if not group_cols or value_col not in df.columns:
        return ["Grouping not configured."]
    gb = df.groupby(group_cols)[value_col].sum().sort_values(ascending=False)
    top = gb.index[0]
    top_val = gb.iloc[0]
    total = gb.sum()
    pct = top_val / total * 100 if total != 0 else 0
    lines = [f"Top group: {top} with {top_val:,.0f} ({pct:.1f}% of grouped total)."]
    return lines

def summary_timeseries_trend(series: pd.Series) -> List[str]:
    if series.empty:
        return ["No data for time-series."]
    first = series.dropna().iloc[0]
    last = series.dropna().iloc[-1]
    trend = "increasing" if last > first else "decreasing" if last < first else "flat"
    lines = [f"Series trend appears {trend} (first={first:.2f}, last={last:.2f})."]
    return lines

def summary_outliers_iqr(series: pd.Series) -> List[str]:
    if series.dropna().empty:
        return ["No valid numeric data."]
    q1, q3 = series.quantile(0.25), series.quantile(0.75)
    iqr = q3 - q1
    lower, upper = q1 - 1.5*iqr, q3 + 1.5*iqr
    mask = (series < lower) | (series > upper)
    count = int(mask.sum())
    lines = [f"Detected {count} outliers using IQR bounds."]
    return lines

# ---------------------------
# UI: Sidebar & upload
# ---------------------------
with st.sidebar:
    st.header("⚙️ Settings")
    uploaded = st.file_uploader("Upload CSV or Excel (XLSX)", type=["csv", "xlsx"])
    st.markdown("---")
    st.write("Navigation")
    nav = st.radio("", ["Upload & Preview", "Filters", "Exploration", "Visualizations",
                        "Group & Pivot", "Time-Series", "Outliers", "ML (KMeans)", "Export"], index=0)

if uploaded is None:
    st.info("Please upload a CSV or Excel file to begin.")
    st.stop()

# read
raw = read_any(uploaded)
df = drop_unnamed(raw.copy())
df = try_parse_datetimes(df)
numeric_cols, categorical_cols, datetime_cols = split_types(df)

# session state for storing charts and insights
if "chart_store" not in st.session_state:
    st.session_state.chart_store = []  # list of (png_bytes, caption)
if "insights" not in st.session_state:
    st.session_state.insights = []

# top KPI row
col1, col2, col3, col4 = st.columns(4)
col1.metric("Rows", f"{df.shape[0]:,}")
col2.metric("Columns", f"{df.shape[1]:,}")
col3.metric("Numeric cols", len(numeric_cols))
col4.metric("Datetime cols", len(datetime_cols))

# ---------------------------
# Build filters in sidebar (always present so they affect all tabs)
# ---------------------------
with st.sidebar.expander("🔍 Filters (affects all tabs)", expanded=True):
    num_filters = {}
    for c in numeric_cols:
        ser = df[c].dropna()
        if ser.empty:
            continue
        lo, hi = float(ser.min()), float(ser.max())
        num_filters[c] = st.slider(f"{c}", min_value=lo, max_value=hi, value=(lo, hi))

    cat_filters = {}
    for c in categorical_cols:
        opts = sorted([x for x in df[c].dropna().unique()])
        cat_filters[c] = st.multiselect(f"{c}", options=opts)

    date_filters = {}
    for c in datetime_cols:
        ser = pd.to_datetime(df[c], errors="coerce").dropna()
        if ser.empty:
            continue
        mn, mx = ser.min().date(), ser.max().date()
        date_filters[c] = st.date_input(f"{c}", value=(mn, mx), min_value=mn, max_value=mx)

# apply filters
f = df.copy()
for c, (low, high) in num_filters.items():
    f = f[(f[c] >= low) & (f[c] <= high)]
for c, selected in cat_filters.items():
    if selected:
        f = f[f[c].isin(selected)]
for c, dr in date_filters.items():
    if isinstance(dr, tuple) and len(dr) == 2:
        start, end = pd.to_datetime(dr[0]), pd.to_datetime(dr[1]) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
        f[c] = pd.to_datetime(f[c], errors="coerce")
        f = f[(f[c] >= start) & (f[c] <= end)]

# ---------------------------
# NAV: Upload & Preview
# ---------------------------
if nav == "Upload & Preview":
    st.subheader("👀 Preview")
    st.write(f"Filtered rows: **{f.shape[0]:,}** (original {df.shape[0]:,})")
    st.dataframe(f.head(80), use_container_width=True)
    st.markdown("**Detected types:**")
    st.write(f"- Numeric: {numeric_cols}")
    st.write(f"- Categorical: {categorical_cols}")
    st.write(f"- Datetime: {datetime_cols}")

# ---------------------------
# NAV: Filters
# ---------------------------
if nav == "Filters":
    st.subheader("🔎 Filtered data & quick checks")
    st.write(f"After filters: {f.shape[0]:,} rows")
    st.dataframe(f.head(200), use_container_width=True)
    # Reset filters
if st.button("🔄 Reset filters (reload)"):
    st.rerun()



# ---------------------------
# NAV: Exploration
# ---------------------------
if nav == "Exploration":
    st.subheader("📌 Descriptive statistics & missing values")
    if numeric_cols:
        st.write("### Numeric descriptive stats")
        st.dataframe(f[numeric_cols].describe().T.round(4), use_container_width=True)
    else:
        st.info("No numeric columns.")

    st.write("### Missing values")
    nulls = f.isna().sum()
    st.dataframe(nulls[nulls > 0].to_frame("missing").reset_index().rename(columns={"index": "Column"}), use_container_width=True)
    # missing chart
    if nulls.sum() > 0:
        fig, ax = plt.subplots(figsize=(6, 3.5))
        nulls[nulls > 0].sort_values(ascending=False).plot(kind="bar", ax=ax)
        ax.set_title("Missing counts by column")
        st.pyplot(fig)
        png = fig_bytes(fig); plt.close(fig)
        st.session_state.chart_store.append((png, "Missing values per column"))
        st.session_state.insights.append("Missing values detected in data.")
    # duplicates
    dup = f.duplicated().sum()
    st.write(f"Duplicates: **{dup}** rows")
    # short summary & report buttons
    sum_lines = summary_missing(f)
    st.markdown("**Short summary:**")
    for ln in sum_lines:
        st.write("- " + ln)
    # per-section report
    col1, col2 = st.columns(2)
    with col1:
        docbytes = generate_docx("Missing Values Report", sum_lines, imgs=[(png, "Missing values chart")] if nulls.sum()>0 else None,
                                 tables=[("Missing counts", nulls[nulls>0].to_frame("missing"))] if nulls.sum()>0 else None)
        st.download_button("📥 Download Word (Missing)", data=docbytes, file_name="missing_report.docx",
                           mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    with col2:
        if REPORTLAB_OK:
            pdfbytes = generate_pdf("Missing Values Report", sum_lines, imgs=[(png, "Missing values chart")] if nulls.sum()>0 else None,
                                    tables=[("Missing counts", nulls[nulls>0].to_frame("missing"))] if nulls.sum()>0 else None)
            st.download_button("📥 Download PDF (Missing)", data=pdfbytes, file_name="missing_report.pdf", mime="application/pdf")
        else:
            st.info("PDF export needs reportlab. Install: pip install reportlab")

# ---------------------------
# NAV: Visualizations
# ---------------------------
if nav == "Visualizations":
    st.subheader("📊 Visualizations")
    tabs = st.tabs(["Histogram", "Box/Violin", "Scatter", "Correlation", "Categorical bars"])
    # Histogram
    with tabs[0]:
        if numeric_cols:
            col = st.selectbox("Select numeric for histogram", numeric_cols, key="hist_col")
            bins = st.slider("Bins", 5, 100, 30, key="hist_bins")
            fig, ax = plt.subplots()
            f[col].dropna().hist(bins=bins, ax=ax)
            ax.set_title(f"Distribution: {col}")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, f"Histogram: {col}"))
            slines = [f"Distribution of {col}. Count={int(f[col].dropna().shape[0])}."]
            st.markdown("**Short summary:**"); st.write(slines[0])
            # per-section reports
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Download Word (Histogram)",
                    data=generate_docx(f"Histogram: {col}", slines, imgs=[(png, f"Histogram of {col}")], tables=[(f"{col}_describe", f[[col]].describe().T.reset_index())]),
                    file_name=f"histogram_{col}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 Download PDF (Histogram)",
                        data=generate_pdf(f"Histogram: {col}", slines, imgs=[(png, f"Histogram of {col}")], tables=[(f"{col}_describe", f[[col]].describe().T.reset_index())]),
                        file_name=f"histogram_{col}.pdf",
                        mime="application/pdf")
                else:
                    st.info("PDF export needs reportlab.")
        else:
            st.info("No numeric columns found.")

    # Box/Violin
    with tabs[1]:
        if numeric_cols:
            col = st.selectbox("Numeric for box/violin", numeric_cols, key="bv_col")
            kind = st.radio("Type", ["Boxplot", "Violin"], horizontal=True, key="bv_kind")
            fig, ax = plt.subplots()
            if kind == "Boxplot":
                sns.boxplot(x=f[col], ax=ax)
            else:
                sns.violinplot(x=f[col], ax=ax)
            ax.set_title(f"{kind}: {col}")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, f"{kind} of {col}"))
            slines = summary_outliers_iqr(f[col])
            st.markdown("**Short summary:**")
            for ln in slines: st.write("- "+ln)
            # reports
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Word (Box/Violin)",
                                   data=generate_docx(f"{kind}: {col}", slines, imgs=[(png, f"{kind} of {col}")]),
                                   file_name=f"{kind.lower()}_{col}.docx",
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 PDF (Box/Violin)",
                                       data=generate_pdf(f"{kind}: {col}", slines, imgs=[(png, f"{kind} of {col}")]),
                                       file_name=f"{kind.lower()}_{col}.pdf",
                                       mime="application/pdf")
                else:
                    st.info("Install reportlab for PDF export.")
        else:
            st.info("No numeric columns.")

    # Scatter
    with tabs[2]:
        if len(numeric_cols) >= 2:
            x = st.selectbox("X", numeric_cols, key="sc_x")
            y = st.selectbox("Y", numeric_cols, index=1 if len(numeric_cols) > 1 else 0, key="sc_y")
            hue = st.selectbox("Color by (optional)", ["(none)"] + categorical_cols, key="sc_hue")
            add_reg = st.checkbox("Add regression line", value=True, key="sc_reg")
            fig, ax = plt.subplots()
            if hue == "(none)":
                if add_reg:
                    sns.regplot(data=f, x=x, y=y, scatter_kws={"alpha":0.6}, ax=ax)
                else:
                    sns.scatterplot(data=f, x=x, y=y, ax=ax)
            else:
                if add_reg:
                    sns.lmplot(data=f, x=x, y=y, hue=hue, ci=None)
                    fig = plt.gcf()
                else:
                    sns.scatterplot(data=f, x=x, y=y, hue=hue)
            ax.set_title(f"Scatter: {x} vs {y}")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, f"Scatter {x} vs {y}"))
            try:
                corr = f[[x, y]].corr().iloc[0, 1]
                slines = [f"Pearson correlation between {x} and {y}: {corr:.3f}"]
            except Exception:
                slines = ["Correlation could not be computed."]
            st.markdown("**Short summary:**")
            for ln in slines: st.write("- "+ln)
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Word (Scatter)",
                                   data=generate_docx(f"Scatter: {x} vs {y}", slines, imgs=[(png, f"Scatter {x} vs {y}")]),
                                   file_name=f"scatter_{x}_vs_{y}.docx",
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 PDF (Scatter)",
                                       data=generate_pdf(f"Scatter: {x} vs {y}", slines, imgs=[(png, f"Scatter {x} vs {y}")]),
                                       file_name=f"scatter_{x}_vs_{y}.pdf",
                                       mime="application/pdf")
                else:
                    st.info("Install reportlab for PDF export.")
        else:
            st.info("Need at least two numeric columns.")

    # Correlation
    with tabs[3]:
        if len(numeric_cols) >= 2:
            fig, ax = plt.subplots(figsize=(7,5))
            sns.heatmap(f[numeric_cols].corr(), annot=True, cmap="coolwarm", ax=ax)
            ax.set_title("Correlation heatmap")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, "Correlation heatmap"))
            # short summary: highest absolute correlation pair
            corrmat = f[numeric_cols].corr().abs()
            np.fill_diagonal(corrmat.values, 0)
            max_idx = np.unravel_index(np.nanargmax(corrmat.values), corrmat.shape)
            a, b = corrmat.columns[max_idx[0]], corrmat.columns[max_idx[1]]
            val = corrmat.iloc[max_idx]
            slines = [f"Strongest absolute correlation between {a} and {b}: {corrmat.loc[a,b]:.3f}"]
            st.markdown("**Short summary:**"); st.write("- " + slines[0])
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Word (Correlation)",
                                   data=generate_docx("Correlation heatmap", slines, imgs=[(png, "Correlation heatmap")]),
                                   file_name="correlation_report.docx",
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 PDF (Correlation)",
                                       data=generate_pdf("Correlation heatmap", slines, imgs=[(png, "Correlation heatmap")]),
                                       file_name="correlation_report.pdf",
                                       mime="application/pdf")
                else:
                    st.info("Install reportlab for PDF export.")
        else:
            st.info("Need at least two numeric columns.")

    # Categorical bars
    with tabs[4]:
        if categorical_cols:
            cat = st.selectbox("Categorical column", categorical_cols, key="cat_bar_col")
            topn = st.slider("Top N categories", 3, 50, 10, key="cat_topn")
            vc = f[cat].value_counts().head(topn)
            fig, ax = plt.subplots(figsize=(8,4))
            vc.plot(kind="bar", ax=ax)
            ax.set_title(f"Top {topn} categories in {cat}")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, f"Category distribution: {cat}"))
            slines = summary_categorical_top(f, cat)
            st.markdown("**Short summary:**"); st.write("- " + slines[0])
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Word (Category)",
                                   data=generate_docx(f"Category: {cat}", slines, imgs=[(png, f"Category: {cat}")], tables=[(f"{cat}_top", vc.reset_index().rename(columns={cat: 'count'}))]),
                                   file_name=f"category_{cat}.docx",
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 PDF (Category)",
                                       data=generate_pdf(f"Category: {cat}", slines, imgs=[(png, f"Category: {cat}")], tables=[(f"{cat}_top", vc.reset_index().rename(columns={cat: 'count'}))]),
                                       file_name=f"category_{cat}.pdf",
                                       mime="application/pdf")
                else:
                    st.info("Install reportlab for PDF export.")
        else:
            st.info("No categorical columns detected.")

# ---------------------------
# NAV: Group & Pivot
# ---------------------------
if nav == "Group & Pivot":
    st.subheader("🧮 Dynamic GroupBy & Pivot")
    group_cols = st.multiselect("Group by (1–3)", options=categorical_cols + datetime_cols)
    value_cols = st.multiselect("Values (numeric)", options=numeric_cols)
    agg = st.selectbox("Aggregation", ["sum", "mean", "count", "max", "min"])
    if group_cols and value_cols:
        grouped = f.groupby(group_cols)[value_cols].agg(agg).reset_index()
        st.dataframe(grouped.head(200), use_container_width=True)
        # automatic bar for first group and first value
        key = group_cols[0]; val = value_cols[0]
        fig, ax = plt.subplots(figsize=(8,4))
        grouped_sorted = grouped.sort_values(by=val, ascending=False).head(20)
        grouped_sorted.plot(kind="bar", x=key, y=val, ax=ax, legend=False)
        ax.set_title(f"{agg.title()} {val} by {key}")
        st.pyplot(fig)
        png = fig_bytes(fig); plt.close(fig)
        st.session_state.chart_store.append((png, f"GroupBy {key}"))
        slines = summary_groupby_top(f, group_cols, value_cols[0])
        st.markdown("**Short summary:**"); st.write("- " + slines[0])
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("📥 Word (GroupBy)", data=generate_docx(f"GroupBy: {group_cols} by {value_cols}", slines, imgs=[(png, f"GroupBy {key}")], tables=[("Grouped", grouped_sorted)]),
                               file_name="groupby_report.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        with c2:
            if REPORTLAB_OK:
                st.download_button("📥 PDF (GroupBy)", data=generate_pdf(f"GroupBy: {group_cols}", slines, imgs=[(png, f"GroupBy {key}")], tables=[("Grouped", grouped_sorted)]),
                                   file_name="groupby_report.pdf", mime="application/pdf")
            else:
                st.info("Install reportlab for PDF export.")
    else:
        st.info("Select at least one group column and one numeric value column.")

    # pivot
    st.markdown("---")
    st.subheader("📊 Pivot (Cross-tab)")
    rows = st.multiselect("Rows (index)", options=categorical_cols + datetime_cols, key="pv_rows")
    cols = st.selectbox("Columns", options=[None] + categorical_cols + datetime_cols, key="pv_cols")
    val = st.selectbox("Value (numeric)", options=[None] + numeric_cols, key="pv_val")
    aggfunc = st.selectbox("Aggregation", ["sum", "mean", "count", "max", "min"], key="pv_agg")
    if rows and val:
        pv = pd.pivot_table(f, index=rows, columns=cols if cols else None, values=val, aggfunc=aggfunc, fill_value=0)
        st.dataframe(pv.reset_index().head(200), use_container_width=True)
        st.session_state.insights.append(f"Pivot with rows={rows} and value={val} created.")

# ---------------------------
# NAV: Time-Series
# ---------------------------
if nav == "Time-Series":
    st.subheader("⏱️ Time Series / Trend")
    if datetime_cols:
        dcol = st.selectbox("Datetime column", datetime_cols)
        freq = st.selectbox("Resample frequency", ["D", "W", "M", "Q", "Y"])
        target = st.selectbox("Target (numeric or count)", ["(count)"] + numeric_cols)
        tmp = f.copy()
        tmp[dcol] = pd.to_datetime(tmp[dcol], errors="coerce")
        tmp = tmp.dropna(subset=[dcol])
        if tmp.empty:
            st.info("No valid datetimes after filtering.")
        else:
            tmp.set_index(dcol, inplace=True)
            if target == "(count)":
                series = tmp.resample(freq).size()
            else:
                series = tmp[target].resample(freq).sum()
            fig, ax = plt.subplots(figsize=(9,4))
            series.plot(marker="o", ax=ax)
            ax.set_title(f"{'Count' if target=='(count)' else target} over time ({freq})")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, f"Time series {dcol}"))
            slines = summary_timeseries_trend(series)
            st.markdown("**Short summary:**"); st.write("- " + slines[0])
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Word (Time series)",
                                   data=generate_docx(f"Time series: {dcol}", slines, imgs=[(png, f"Time series {dcol}")], tables=[("Series head", series.reset_index().head(20))]),
                                   file_name="timeseries_report.docx",
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 PDF (Time series)",
                                       data=generate_pdf(f"Time series: {dcol}", slines, imgs=[(png, f"Time series {dcol}")], tables=[("Series head", series.reset_index().head(20))]),
                                       file_name="timeseries_report.pdf",
                                       mime="application/pdf")
                else:
                    st.info("Install reportlab for PDF export.")
    else:
        st.info("No datetime columns detected.")

# ---------------------------
# NAV: Outliers
# ---------------------------
if nav == "Outliers":
    st.subheader("🚨 Outlier detection (IQR)")
    if numeric_cols:
        ncol = st.selectbox("Numeric column", numeric_cols, key="out_col")
        ser = f[ncol].dropna()
        if ser.empty:
            st.info("No numeric data here.")
        else:
            q1, q3 = ser.quantile(0.25), ser.quantile(0.75)
            iqr = q3 - q1
            lower, upper = q1 - 1.5*iqr, q3 + 1.5*iqr
            mask = (ser < lower) | (ser > upper)
            out_df = f.loc[mask.index[mask]]
            st.write(f"IQR bounds: {lower:.4g} — {upper:.4g}")
            st.write(f"Detected outliers: {int(mask.sum())}")
            if not out_df.empty:
                st.dataframe(out_df.head(100), use_container_width=True)
            fig, ax = plt.subplots()
            sns.boxplot(x=ser, ax=ax)
            ax.set_title(f"Boxplot: {ncol}")
            st.pyplot(fig)
            png = fig_bytes(fig); plt.close(fig)
            st.session_state.chart_store.append((png, f"Outliers {ncol}"))
            slines = summary_outliers_iqr(ser)
            st.markdown("**Short summary:**"); st.write("- " + slines[0])
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("📥 Word (Outliers)", data=generate_docx(f"Outliers: {ncol}", slines, imgs=[(png, f"Boxplot {ncol}")], tables=[("Outliers", out_df.head(20))]),
                                   file_name=f"outliers_{ncol}.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with c2:
                if REPORTLAB_OK:
                    st.download_button("📥 PDF (Outliers)", data=generate_pdf(f"Outliers: {ncol}", slines, imgs=[(png, f"Boxplot {ncol}")], tables=[("Outliers", out_df.head(20))]),
                                       file_name=f"outliers_{ncol}.pdf", mime="application/pdf")
                else:
                    st.info("Install reportlab for PDF export.")
    else:
        st.info("No numeric columns.")

# ---------------------------
# NAV: ML (KMeans)
# ---------------------------
if nav == "ML (KMeans)":
    st.subheader("🤖 K-Means clustering (optional)")
    if not SKLEARN_OK:
        st.info("scikit-learn not installed. Install with `pip install scikit-learn`")
    elif len(numeric_cols) < 2:
        st.info("At least 2 numeric columns required.")
    else:
        use_cols = st.multiselect("Numeric features for clustering", numeric_cols, default=numeric_cols[:3])
        k = st.slider("k clusters", 2, 10, 3)
        if use_cols:
            X = f[use_cols].dropna()
            if X.empty:
                st.info("No data after dropping NAs for selected features.")
            else:
                km = KMeans(n_clusters=k, n_init="auto", random_state=42).fit(X)
                labels = km.labels_
                Xc = X.copy()
                Xc["Cluster"] = labels
                st.write("Cluster counts:")
                st.write(pd.Series(labels).value_counts().sort_index())
                # 2D plot using first two features
                if len(use_cols) >= 2:
                    fig = plt.figure(figsize=(7,4))
                    for cl in sorted(Xc["Cluster"].unique()):
                        part = Xc[Xc["Cluster"] == cl]
                        plt.scatter(part[use_cols[0]], part[use_cols[1]], label=f"Cluster {cl}", alpha=0.7)
                    plt.xlabel(use_cols[0]); plt.ylabel(use_cols[1]); plt.legend()
                    st.pyplot(fig)
                    png = fig_bytes(fig); plt.close(fig)
                    st.session_state.chart_store.append((png, "KMeans clusters"))
                    slines = [f"KMeans with k={k} on features {use_cols}.", f"Inertia: {km.inertia_:.3g}"]
                    st.markdown("**Short summary:**")
                    for ln in slines: st.write("- " + ln)
                    c1, c2 = st.columns(2)
                    with c1:
                        st.download_button("📥 Word (KMeans)", data=generate_docx("KMeans Clustering", slines, imgs=[(png, "KMeans plot")], tables=[("Cluster sample", Xc.head(20))]),
                                           file_name="kmeans_report.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                    with c2:
                        if REPORTLAB_OK:
                            st.download_button("📥 PDF (KMeans)", data=generate_pdf("KMeans Clustering", slines, imgs=[(png, "KMeans plot")], tables=[("Cluster sample", Xc.head(20))]),
                                               file_name="kmeans_report.pdf", mime="application/pdf")
                        else:
                            st.info("Install reportlab for PDF export.")
                else:
                    st.info("Select at least two numeric features for visualization.")
# ---------------------------
# NAV: Export / Full Report
# ---------------------------
if nav == "Export":
    st.subheader("⬇️ Export full results")
    st.write(f"Filtered rows: {f.shape[0]:,}")
    st.download_button("📥 Download filtered data (CSV)", data=f.to_csv(index=False).encode("utf-8"),
                       file_name="filtered_data.csv", mime="text/csv")
    # Excel with base summaries
    sheets = {"Data": f.reset_index(drop=True)}
    if numeric_cols:
        sheets["Numeric_describe"] = f[numeric_cols].describe().T.reset_index()
    sheets["Missing_counts"] = f.isna().sum().reset_index().rename(columns={"index":"Column",0:"Missing"})
    excel_bytes = df_to_excel_bytes(sheets)
    st.download_button("📥 Download Excel report (.xlsx)", data=excel_bytes, file_name="data_report.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    # Full Word / PDF including recent charts & insights
    st.markdown("---")
    st.write("Full document contains recent insights and figures captured during this session.")
    add_tables = st.checkbox("Include key tables (describe & top missing)", value=True)
    c1, c2 = st.columns(2)
    with c1:
        if st.button("📥 Download Full Word Report"):
            lines = st.session_state.insights[-30:] if st.session_state.insights else ["No insights captured."]
            imgs = st.session_state.chart_store[-10:] if st.session_state.chart_store else []
            tables = []
            if add_tables and numeric_cols:
                tables.append(("Numeric_describe", f[numeric_cols].describe().T.reset_index()))
            nulls = f.isna().sum()
            if add_tables and nulls.sum()>0:
                tables.append(("Missing_counts", nulls[nulls>0].to_frame("missing").reset_index().rename(columns={"index":"Column"})))
            out = generate_docx("Full Analysis Report", lines, imgs=imgs, tables=tables)
            st.download_button("Start Word Download (click) — then save", data=out, file_name="full_analysis.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    with c2:
        if REPORTLAB_OK:
            if st.button("📥 Download Full PDF Report"):
                lines = st.session_state.insights[-30:] if st.session_state.insights else ["No insights captured."]
                imgs = st.session_state.chart_store[-10:] if st.session_state.chart_store else []
                tables = []
                if add_tables and numeric_cols:
                    tables.append(("Numeric_describe", f[numeric_cols].describe().T.reset_index()))
                nulls = f.isna().sum()
                if add_tables and nulls.sum()>0:
                    tables.append(("Missing_counts", nulls[nulls>0].to_frame("missing").reset_index().rename(columns={"index":"Column"})))
                pdfb = generate_pdf("Full Analysis Report", lines, imgs=imgs, tables=tables)
                st.download_button("Start PDF Download (click) — then save", data=pdfb, file_name="full_analysis.pdf", mime="application/pdf")
        else:
            st.info("PDF export requires reportlab (pip install reportlab).")

st.caption("Tip: Use the nav on the left; each analysis section has Word & PDF buttons which include a 1-2 line short summary inside the generated file.")
