from __future__ import annotations

import os
import re
import hashlib
from pathlib import Path
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PROJECT_KEYWORDS = {
    "PORF": ["porf", "planning order", "planning obligation", "section 106", "s106"],
    "HARP": ["harp", "housing allocation", "residential plan", "housing register"],
    "CASE": ["case", "casework", "case management", "case file", "case ref"],
    "CCM": ["ccm", "care coordination", "case coordination", "care management"],
    "Lifeline": ["lifeline", "life line", "lifeline ops", "lifeline operations"],
    "SMHS": ["smhs", "mental health", "specialist mental", "smhs team"],
    "Governance": [
        "governance", "board", "committee", "policy", "procedure",
        "minutes", "agenda", "terms of reference", "tor", "annual report",
        "compliance", "audit report", "risk register",
    ],
    "Training": [
        "training", "learn", "course", "workshop", "development",
        "induction", "cpd", "e-learning", "elearning", "qualification",
    ],
}

FOLDER_MAP = {
    "PORF":     "01 PORF",
    "HARP":     "02 HARP",
    "CASE":     "03 CASE",
    "CCM":      "04 CCM",
    "Lifeline": "05 Lifeline Operations",
    "SMHS":     "06 SMHS",
    "Governance": "07 Governance",
    "Training": "08 Training",
    "Reference": "09 Reference Library",
    "Needs Review": "98 Needs Review",
    "Archive":  "99 Archive",
}

CATEGORY_BY_EXT = {
    ".pdf": "Document",
    ".docx": "Document", ".doc": "Document", ".odt": "Document", ".rtf": "Document",
    ".xlsx": "Spreadsheet", ".xls": "Spreadsheet", ".ods": "Spreadsheet",
    ".csv": "Data", ".tsv": "Data", ".json": "Data", ".xml": "Data",
    ".pptx": "Presentation", ".ppt": "Presentation", ".odp": "Presentation",
    ".jpg": "Image", ".jpeg": "Image", ".png": "Image", ".gif": "Image",
    ".tiff": "Image", ".tif": "Image", ".bmp": "Image", ".webp": "Image",
    ".mp4": "Video", ".mov": "Video", ".avi": "Video", ".mkv": "Video",
    ".mp3": "Audio", ".wav": "Audio", ".m4a": "Audio", ".aac": "Audio",
    ".zip": "Archive", ".tar": "Archive", ".gz": "Archive", ".7z": "Archive",
    ".rar": "Archive", ".dmg": "Archive",
    ".txt": "Text", ".md": "Text", ".log": "Text",
    ".py": "Code", ".js": "Code", ".ts": "Code", ".html": "Code",
    ".css": "Code", ".sh": "Code", ".rb": "Code", ".java": "Code",
    ".eml": "Email", ".msg": "Email",
}

# Patterns that flag an archive candidate (matched against lowercase filename)
ARCHIVE_PATTERNS = [
    re.compile(r"^~\$"),             # Word / Excel temp files
    re.compile(r"^\.ds_store$"),     # macOS folder metadata
    re.compile(r"\.tmp$"),           # Generic temp
    re.compile(r"\.bak$"),           # Backup files
    re.compile(r"autosave"),         # Autosave files
    re.compile(r" copy(\s+\d+)?$"),  # " copy" / " copy 2"
    re.compile(r"\bold\b"),          # Contains word "old"
    re.compile(r"\bbackup\b"),       # Contains word "backup"
    re.compile(r"\bdraft\b"),        # Contains word "draft"
    re.compile(r"_v\d+"),            # Versioned files like _v1, _v2
    re.compile(r"\barchive\b"),      # Already labelled archive
    re.compile(r"~$"),               # Trailing tilde (gedit backup)
]

CONFIDENCE_THRESHOLD = 0.45

# ---------------------------------------------------------------------------
# Core logic
# ---------------------------------------------------------------------------

def compute_md5(filepath: str, chunk: int = 65536) -> str | None:
    h = hashlib.md5()
    try:
        with open(filepath, "rb") as fh:
            data = fh.read(chunk)
            while data:
                h.update(data)
                data = fh.read(chunk)
        return h.hexdigest()
    except (OSError, PermissionError):
        return None


def classify_project(name: str, full_path: str) -> tuple[str, float]:
    combined = (name + " " + full_path).lower()
    scores: dict[str, int] = {}
    for project, keywords in PROJECT_KEYWORDS.items():
        score = sum(1 for kw in keywords if kw in combined)
        if score:
            scores[project] = score

    if not scores:
        return "Needs Review", 0.2

    best = max(scores, key=scores.get)
    # Confidence scaled: 1 keyword → 0.55, 2 → 0.70, 3+ → capped at 0.92
    confidence = min(0.40 + scores[best] * 0.17, 0.92)
    return best, round(confidence, 2)


def get_category(ext: str) -> str:
    return CATEGORY_BY_EXT.get(ext.lower(), "Other")


def is_archive_candidate(name: str) -> bool:
    lower = name.lower()
    return any(p.search(lower) for p in ARCHIVE_PATTERNS)


def scan_folder(root_path: str) -> pd.DataFrame:
    progress_bar = st.progress(0)
    status_text = st.empty()

    all_files: list[str] = []
    for dirpath, _, filenames in os.walk(root_path):
        for fname in filenames:
            all_files.append(os.path.join(dirpath, fname))

    total = len(all_files)
    if total == 0:
        progress_bar.empty()
        status_text.empty()
        return pd.DataFrame()

    hash_registry: dict[str, str] = {}
    records: list[dict] = []

    for idx, filepath in enumerate(all_files):
        name = os.path.basename(filepath)
        try:
            stat = os.stat(filepath)
            size_bytes = stat.st_size
            modified = datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
            ext = Path(filepath).suffix.lower()
            file_hash = compute_md5(filepath)
            archive = is_archive_candidate(name)
            project, confidence = classify_project(name, filepath)

            # Duplicate detection
            is_dup = False
            if file_hash:
                if file_hash in hash_registry:
                    is_dup = True
                    # Back-flag the original row
                    for r in records:
                        if r["File Hash"] == file_hash and r["Duplicate Candidate"] == "No":
                            r["Duplicate Candidate"] = "Yes"
                            break
                else:
                    hash_registry[file_hash] = filepath

            # Override project / folder for archive / low-confidence
            if archive:
                project = "Archive"
                confidence = 1.0
            elif confidence < CONFIDENCE_THRESHOLD:
                project = "Needs Review"

            suggested_folder = FOLDER_MAP.get(project, FOLDER_MAP["Needs Review"])

            records.append({
                "File Name":         name,
                "Full Path":         filepath,
                "File Type":         ext if ext else "(none)",
                "Date Modified":     modified,
                "File Size (bytes)": size_bytes,
                "File Hash":         file_hash or "unreadable",
                "Suggested Project": project,
                "Suggested Category": get_category(ext),
                "Confidence Rating": confidence,
                "Duplicate Candidate": "Yes" if is_dup else "No",
                "Archive Candidate":   "Yes" if archive else "No",
                "Suggested Folder":    suggested_folder,
                "Approved to Move":    "No",
            })

        except (OSError, PermissionError):
            records.append({
                "File Name":         name,
                "Full Path":         filepath,
                "File Type":         "error",
                "Date Modified":     "error",
                "File Size (bytes)": 0,
                "File Hash":         "unreadable",
                "Suggested Project": "Needs Review",
                "Suggested Category": "Other",
                "Confidence Rating": 0.0,
                "Duplicate Candidate": "No",
                "Archive Candidate":   "No",
                "Suggested Folder":    FOLDER_MAP["Needs Review"],
                "Approved to Move":    "No",
            })

        progress_bar.progress((idx + 1) / total)
        status_text.text(f"Scanning ({idx + 1}/{total}): {name}")

    progress_bar.empty()
    status_text.empty()
    return pd.DataFrame(records)


def save_excel(df: pd.DataFrame) -> Path:
    desktop = Path.home() / "Desktop"
    output_path = desktop / "file_manager_audit.xlsx"

    # Never overwrite – append timestamp if file already exists
    if output_path.exists():
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = desktop / f"file_manager_audit_{ts}.xlsx"

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="File Audit")
        wb = writer.book
        ws = writer.sheets["File Audit"]

        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        archive_fill = PatternFill(start_color="FFE0B2", end_color="FFE0B2", fill_type="solid")
        dup_fill     = PatternFill(start_color="FCE4EC", end_color="FCE4EC", fill_type="solid")
        review_fill  = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")

        col_count = len(df.columns)

        # Style header row
        for col_idx in range(1, col_count + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        # Column widths
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 60)

        archive_col  = df.columns.get_loc("Archive Candidate") + 1
        dup_col      = df.columns.get_loc("Duplicate Candidate") + 1
        project_col  = df.columns.get_loc("Suggested Project") + 1

        for row_idx in range(2, len(df) + 2):
            archive_val = ws.cell(row=row_idx, column=archive_col).value
            dup_val     = ws.cell(row=row_idx, column=dup_col).value
            project_val = ws.cell(row=row_idx, column=project_col).value

            if archive_val == "Yes":
                fill = archive_fill
            elif dup_val == "Yes":
                fill = dup_fill
            elif project_val == "Needs Review":
                fill = review_fill
            else:
                continue

            for col_idx in range(1, col_count + 1):
                ws.cell(row=row_idx, column=col_idx).fill = fill

    return output_path


# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------

def main() -> None:
    st.set_page_config(
        page_title="Mac File Manager Audit",
        page_icon="folder",
        layout="wide",
    )

    st.title("Mac File Manager Audit")
    st.caption(
        "Read-only analysis. This app never moves, renames, deletes, "
        "or overwrites any file."
    )

    # ── Sidebar ──────────────────────────────────────────────────────────────
    with st.sidebar:
        st.header("Scan Settings")
        folder_path = st.text_input(
            "Folder to scan",
            value=str(Path.home()),
            help="Paste the full macOS path, e.g. /Users/yourname/Documents",
        )
        scan_btn = st.button("Scan Folder", type="primary", use_container_width=True)

        st.divider()
        st.markdown(
            "**Colour key (Excel)**\n"
            "- Orange = archive candidate\n"
            "- Pink = duplicate\n"
            "- Yellow = needs review"
        )
        st.markdown(
            "**Safety guarantees**\n"
            "- No files are moved\n"
            "- No files are deleted\n"
            "- No files are renamed\n"
            "- Excel is never overwritten"
        )

    # ── Scan ─────────────────────────────────────────────────────────────────
    if scan_btn:
        if not os.path.isdir(folder_path):
            st.error(f"'{folder_path}' is not a valid directory.")
        else:
            with st.spinner("Scanning – this may take a moment for large folders…"):
                df = scan_folder(folder_path)
            if df.empty:
                st.warning("No files found in that folder.")
            else:
                st.session_state["audit_df"] = df
                st.session_state["scanned_path"] = folder_path
                st.success(f"Scan complete — {len(df):,} files analysed.")

    # ── Results ───────────────────────────────────────────────────────────────
    if "audit_df" in st.session_state:
        df: pd.DataFrame = st.session_state["audit_df"]

        # Summary metrics
        st.header("Summary")
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Total Files",        f"{len(df):,}")
        c2.metric("Duplicates",         f"{(df['Duplicate Candidate'] == 'Yes').sum():,}")
        c3.metric("Archive Candidates", f"{(df['Archive Candidate'] == 'Yes').sum():,}")
        c4.metric("Needs Review",       f"{(df['Suggested Project'] == 'Needs Review').sum():,}")
        total_mb = df["File Size (bytes)"].sum() / 1_048_576
        c5.metric("Total Size",         f"{total_mb:,.1f} MB")

        # Project breakdown chart
        st.header("Project Breakdown")
        project_counts = (
            df["Suggested Project"]
            .value_counts()
            .rename_axis("Project")
            .reset_index(name="Files")
        )
        st.bar_chart(project_counts.set_index("Project"))

        # Filters
        st.header("Filter")
        f1, f2, f3, f4 = st.columns(4)
        with f1:
            proj_filter = st.multiselect(
                "Project",
                options=sorted(df["Suggested Project"].unique()),
            )
        with f2:
            arch_filter = st.selectbox("Archive Candidate", ["All", "Yes", "No"])
        with f3:
            dup_filter  = st.selectbox("Duplicate Candidate", ["All", "Yes", "No"])
        with f4:
            type_filter = st.multiselect(
                "File Type",
                options=sorted(df["File Type"].unique()),
            )

        view = df.copy()
        if proj_filter:
            view = view[view["Suggested Project"].isin(proj_filter)]
        if arch_filter != "All":
            view = view[view["Archive Candidate"] == arch_filter]
        if dup_filter != "All":
            view = view[view["Duplicate Candidate"] == dup_filter]
        if type_filter:
            view = view[view["File Type"].isin(type_filter)]

        st.subheader(f"Results — {len(view):,} files")
        st.dataframe(view, use_container_width=True, hide_index=True)

        # Export
        st.header("Export")
        if st.button("Save Excel Audit to Desktop", type="primary"):
            try:
                saved_path = save_excel(df)
                st.success(f"Saved: {saved_path}")
            except Exception as exc:
                st.error(f"Export failed: {exc}")


if __name__ == "__main__":
    main()
