from __future__ import annotations

import os
import re
import plistlib
import hashlib
import subprocess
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
# Applications scanner
# ---------------------------------------------------------------------------

APP_CATEGORIES = {
    "productivity": ["word", "excel", "powerpoint", "pages", "numbers", "keynote",
                     "notion", "obsidian", "evernote", "bear", "craft", "devonthink",
                     "onenote", "todoist", "things", "omnifocus", "reminders"],
    "communication": ["mail", "outlook", "spark", "airmail", "slack", "teams",
                      "zoom", "facetime", "messages", "telegram", "whatsapp",
                      "discord", "skype"],
    "browser": ["safari", "chrome", "firefox", "edge", "arc", "brave", "opera"],
    "developer": ["xcode", "terminal", "iterm", "vscode", "code", "sublime",
                  "pycharm", "intellij", "vim", "emacs", "github", "sourcetree",
                  "tower", "sequel", "tableplus", "postico", "insomnia", "postman"],
    "media": ["vlc", "infuse", "plex", "iina", "quicktime", "itunes", "music",
              "spotify", "podcast", "garageband", "logic", "audacity", "handbrake",
              "ffmpeg"],
    "creative": ["photoshop", "illustrator", "affinity", "figma", "sketch",
                 "canva", "pixelmator", "acorn", "gimp", "inkscape", "lightroom",
                 "capture", "luminar", "screenflow", "final cut", "davinci",
                 "resolve", "premiere"],
    "utility": ["alfred", "raycast", "bartender", "cleanmymac", "istatmenus",
                "bettertouchtool", "popclip", "hazel", "keyboard maestro",
                "1password", "bitwarden", "lastpass", "appcleaner", "onyx",
                "amphetamine", "magnet", "rectangle", "moom", "dropzone"],
    "cloud & backup": ["dropbox", "onedrive", "google drive", "icloud", "backblaze",
                       "carbon copy", "superduper", "time machine", "arq"],
    "system": ["finder", "system preferences", "system settings", "activity monitor",
               "disk utility", "console", "keychain", "migration assistant",
               "boot camp", "virtualization", "parallels", "vmware", "utm"],
}

def mdls_value(app_path: str, attribute: str) -> str:
    try:
        result = subprocess.run(
            ["mdls", "-name", attribute, "-raw", app_path],
            capture_output=True, text=True, timeout=5
        )
        val = result.stdout.strip()
        return "" if val in ("(null)", "") else val
    except Exception:
        return ""


def get_last_used(app_path: Path, bundle_id: str) -> str:
    """
    Try multiple sources to find when an app was last used.
    macOS updates these locations on every launch.
    """
    candidates: list[float] = []

    # 1. Spotlight metadata on the bundle
    raw = mdls_value(str(app_path), "kMDItemLastUsedDate")
    if raw:
        try:
            dt = datetime.strptime(raw.split("+")[0].strip(), "%Y-%m-%d %H:%M:%S")
            candidates.append(dt.timestamp())
        except ValueError:
            pass

    home = Path.home()

    # 2. App sandbox container (updated on every launch)
    if bundle_id:
        container = home / "Library" / "Containers" / bundle_id
        if container.exists():
            try:
                candidates.append(container.stat().st_mtime)
            except OSError:
                pass

        # 3. Preferences plist (written to on quit)
        prefs = home / "Library" / "Preferences" / f"{bundle_id}.plist"
        if prefs.exists():
            try:
                candidates.append(prefs.stat().st_mtime)
            except OSError:
                pass

        # 4. Application support folder
        app_support = home / "Library" / "Application Support" / bundle_id
        if app_support.exists():
            try:
                candidates.append(app_support.stat().st_mtime)
            except OSError:
                pass

    # 5. App name fallback in Application Support
    app_name = app_path.stem
    app_support_named = home / "Library" / "Application Support" / app_name
    if app_support_named.exists():
        try:
            candidates.append(app_support_named.stat().st_mtime)
        except OSError:
            pass

    if not candidates:
        return "Never recorded"

    latest = max(candidates)
    return datetime.fromtimestamp(latest).strftime("%Y-%m-%d %H:%M:%S")


def read_info_plist(app_path: str) -> dict:
    plist_path = Path(app_path) / "Contents" / "Info.plist"
    try:
        with open(plist_path, "rb") as f:
            return plistlib.load(f)
    except Exception:
        return {}


def guess_category(name: str) -> str:
    lower = name.lower()
    for category, keywords in APP_CATEGORIES.items():
        if any(kw in lower for kw in keywords):
            return category.title()
    return "Other"


def scan_applications() -> pd.DataFrame:
    search_dirs = [
        Path("/Applications"),
        Path.home() / "Applications",
    ]

    app_paths: list[Path] = []
    for d in search_dirs:
        if d.exists():
            app_paths.extend(d.glob("*.app"))
            app_paths.extend(d.glob("*/*.app"))

    app_paths = sorted(set(app_paths), key=lambda p: p.name.lower())

    progress_bar = st.progress(0)
    status_text = st.empty()
    total = len(app_paths)
    records: list[dict] = []

    for idx, app_path in enumerate(app_paths):
        name = app_path.stem
        status_text.text(f"Scanning ({idx + 1}/{total}): {name}")
        progress_bar.progress((idx + 1) / total)

        plist = read_info_plist(str(app_path))

        version = (
            plist.get("CFBundleShortVersionString")
            or plist.get("CFBundleVersion")
            or mdls_value(str(app_path), "kMDItemVersion")
            or "Unknown"
        )

        description = (
            plist.get("CFBundleGetInfoString")
            or plist.get("NSHumanReadableCopyright")
            or mdls_value(str(app_path), "kMDItemDescription")
            or ""
        )
        if not description:
            description = plist.get("CFBundleIdentifier", "")

        bundle_id = plist.get("CFBundleIdentifier", "")
        last_used = get_last_used(app_path, bundle_id)

        try:
            size_bytes = sum(
                f.stat().st_size
                for f in app_path.rglob("*")
                if f.is_file()
            )
            size_mb = round(size_bytes / 1_048_576, 1)
        except (OSError, PermissionError):
            size_mb = 0.0

        records.append({
            "App Name":      name,
            "Version":       version,
            "Category":      guess_category(name),
            "Description":   description,
            "Last Used":     last_used,
            "Size (MB)":     size_mb,
            "Path":          str(app_path),
        })

    progress_bar.empty()
    status_text.empty()
    return pd.DataFrame(records)


def save_apps_excel(df: pd.DataFrame) -> Path:
    desktop = Path.home() / "Desktop"
    output_path = desktop / "applications_audit.xlsx"
    if output_path.exists():
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = desktop / f"applications_audit_{ts}.xlsx"

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Applications")
        ws = writer.sheets["Applications"]

        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        never_fill  = PatternFill(start_color="F3E5F5", end_color="F3E5F5", fill_type="solid")

        col_count = len(df.columns)
        for col_idx in range(1, col_count + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 2, 60)

        last_used_col = df.columns.get_loc("Last Used") + 1
        for row_idx in range(2, len(df) + 2):
            if ws.cell(row=row_idx, column=last_used_col).value == "Never recorded":
                for col_idx in range(1, col_count + 1):
                    ws.cell(row=row_idx, column=col_idx).fill = never_fill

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
        apps_btn = st.button("Scan Applications", type="secondary", use_container_width=True)

        st.divider()
        st.markdown(
            "**Colour key (Excel)**\n"
            "- Orange = archive candidate\n"
            "- Pink = duplicate\n"
            "- Yellow = needs review\n"
            "- Purple = never used app"
        )
        st.markdown(
            "**Safety guarantees**\n"
            "- No files are moved\n"
            "- No files are deleted\n"
            "- No files are renamed\n"
            "- Excel is never overwritten"
        )

    # ── Scans ────────────────────────────────────────────────────────────────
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

    if apps_btn:
        with st.spinner("Scanning Applications…"):
            apps_df = scan_applications()
        if apps_df.empty:
            st.warning("No applications found.")
        else:
            st.session_state["apps_df"] = apps_df
            st.success(f"Found {len(apps_df):,} applications.")

    # ── Tabs ─────────────────────────────────────────────────────────────────
    tab_files, tab_apps = st.tabs(["File Audit", "Applications"])

    # ── Tab 1: File Audit ────────────────────────────────────────────────────
    with tab_files:
        if "audit_df" not in st.session_state:
            st.info("Enter a folder path in the sidebar and click **Scan Folder** to begin.")
        else:
            df: pd.DataFrame = st.session_state["audit_df"]

            st.subheader("Summary")
            c1, c2, c3, c4, c5 = st.columns(5)
            c1.metric("Total Files",        f"{len(df):,}")
            c2.metric("Duplicates",         f"{(df['Duplicate Candidate'] == 'Yes').sum():,}")
            c3.metric("Archive Candidates", f"{(df['Archive Candidate'] == 'Yes').sum():,}")
            c4.metric("Needs Review",       f"{(df['Suggested Project'] == 'Needs Review').sum():,}")
            total_mb = df["File Size (bytes)"].sum() / 1_048_576
            c5.metric("Total Size",         f"{total_mb:,.1f} MB")

            st.subheader("Project Breakdown")
            project_counts = (
                df["Suggested Project"]
                .value_counts()
                .rename_axis("Project")
                .reset_index(name="Files")
            )
            st.bar_chart(project_counts.set_index("Project"))

            st.subheader("Filter")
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

            st.caption(f"{len(view):,} files shown")
            st.dataframe(view, use_container_width=True, hide_index=True)

            if st.button("Save File Audit to Desktop", type="primary"):
                try:
                    saved_path = save_excel(df)
                    st.success(f"Saved: {saved_path}")
                except Exception as exc:
                    st.error(f"Export failed: {exc}")

    # ── Tab 2: Applications ───────────────────────────────────────────────────
    with tab_apps:
        if "apps_df" not in st.session_state:
            st.info("Click **Scan Applications** in the sidebar to begin.")
        else:
            adf: pd.DataFrame = st.session_state["apps_df"]

            never_count = (adf["Last Used"] == "Never recorded").sum()
            a1, a2, a3, a4 = st.columns(4)
            a1.metric("Total Apps",    f"{len(adf):,}")
            a2.metric("Never Used",    f"{never_count:,}")
            a3.metric("Total Size",    f"{adf['Size (MB)'].sum():,.0f} MB")
            a4.metric("Categories",    f"{adf['Category'].nunique():,}")

            st.subheader("By Category")
            cat_counts = (
                adf["Category"]
                .value_counts()
                .rename_axis("Category")
                .reset_index(name="Apps")
            )
            st.bar_chart(cat_counts.set_index("Category"))

            st.subheader("Filter")
            af1, af2 = st.columns(2)
            with af1:
                cat_filter = st.multiselect(
                    "Category",
                    options=sorted(adf["Category"].unique()),
                )
            with af2:
                used_filter = st.selectbox(
                    "Last Used",
                    ["All", "Never recorded", "Used at least once"],
                )

            aview = adf.copy()
            if cat_filter:
                aview = aview[aview["Category"].isin(cat_filter)]
            if used_filter == "Never recorded":
                aview = aview[aview["Last Used"] == "Never recorded"]
            elif used_filter == "Used at least once":
                aview = aview[aview["Last Used"] != "Never recorded"]

            aview_sorted = aview.sort_values(
                "Last Used",
                ascending=False,
                key=lambda s: s.replace("Never recorded", "0000"),
            )

            st.caption(f"{len(aview_sorted):,} apps shown")
            st.dataframe(aview_sorted, use_container_width=True, hide_index=True)

            if st.button("Save Applications Audit to Desktop", type="primary"):
                try:
                    saved_path = save_apps_excel(adf)
                    st.success(f"Saved: {saved_path}")
                except Exception as exc:
                    st.error(f"Export failed: {exc}")


if __name__ == "__main__":
    main()
