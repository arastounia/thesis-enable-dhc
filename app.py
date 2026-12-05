from __future__ import annotations

import base64
import json
import re
import shutil
import sys
import time
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

from cba_module import build_cba_results, export_cba_results_excel
from solver_module import export_solver_results_excel
from report_module import export_all_report_figures
from milp_module import export_milp_results_excel
from milp_reports import generate_all_plots
from technology_library import update_workbook, resolve_source_path


# =========================================================
# File / module configuration and project workspace
# =========================================================
def app_root() -> Path:
    """Return the folder beside the executable in frozen mode, not _internal."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).parent


def resource_path(relative_path: str) -> Path:
    """Return bundled read-only assets in frozen mode, and local files in development."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS) / relative_path
    return Path(__file__).parent / relative_path


PROJECTS_ROOT = app_root() / "Projects"
PROJECT_SUBFOLDERS = [
    "inputs",
    "checked_inputs",
    "solver_results",
    "cba_results",
    "milp_results",
    "report_figures",
    "reports",
    "exports",
]


def safe_project_name(value: str) -> str:
    text = str(value or "").strip()
    text = re.sub(r"[^0-9a-zA-Z_\- ]+", "", text)
    text = re.sub(r"\s+", "_", text)
    return text.strip("_") or "Untitled_Project"


def get_project_dir(project_name: str) -> Path:
    return PROJECTS_ROOT / safe_project_name(project_name)


def ensure_project(project_name: str) -> Path:
    project_dir = get_project_dir(project_name)
    project_dir.mkdir(parents=True, exist_ok=True)
    for folder in PROJECT_SUBFOLDERS:
        (project_dir / folder).mkdir(parents=True, exist_ok=True)

    meta_path = project_dir / "project_metadata.json"
    if meta_path.exists():
        try:
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
        except Exception:
            meta = {}
    else:
        meta = {"created_at": datetime.now().isoformat(timespec="seconds")}
    meta["project_name"] = project_dir.name
    meta["last_opened_at"] = datetime.now().isoformat(timespec="seconds")
    meta_path.write_text(json.dumps(meta, indent=2), encoding="utf-8")
    return project_dir


def get_active_project_dir() -> Optional[Path]:
    current = st.session_state.get("current_project_dir")
    if current:
        return ensure_project(Path(current).name)
    return None


def project_output_path(project_dir: Optional[Path], subfolder: str, filename: str) -> Path:
    if project_dir is None:
        base = app_root() / "Projects" / "Default"
        project_dir = ensure_project(base.name)
    out_dir = project_dir / subfolder
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir / filename


def project_folder(project_dir: Optional[Path], subfolder: str) -> Path:
    if project_dir is None:
        project_dir = ensure_project("Default")
    out_dir = project_dir / subfolder
    out_dir.mkdir(parents=True, exist_ok=True)
    return out_dir


def save_uploaded_input(uploaded_file, project_dir: Optional[Path]) -> Path:
    project_dir = project_dir or ensure_project("Default")
    input_dir = project_dir / "inputs"
    input_dir.mkdir(parents=True, exist_ok=True)

    original = Path(uploaded_file.name)
    stem = safe_project_name(original.stem)
    suffix = original.suffix.lower()
    if suffix not in {".xlsx", ".xlsm", ".xltx", ".xltm"}:
        suffix = ".xlsx"

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = input_dir / f"{timestamp}_{stem}{suffix}"
    with open(out_path, "wb") as f:
        f.write(uploaded_file.getbuffer())
    return out_path


def render_project_sidebar() -> Optional[Path]:
    st.sidebar.markdown("---")
    st.sidebar.markdown("### Project Workspace")
    project_name = st.sidebar.text_input(
        "Project name",
        value=st.session_state.get("current_project_name") or "Kapfenberg",
        key="workspace_project_name_input",
    )
    if st.sidebar.button("Create Project", use_container_width=True):
        project_dir = ensure_project(project_name)
        st.session_state.current_project_name = project_dir.name
        st.session_state.current_project_dir = str(project_dir)
        st.sidebar.success(f"Project created: {project_dir.name}")

    current = st.session_state.get("current_project_dir")
    if current:
        project_dir = ensure_project(Path(current).name)
        st.sidebar.info(f"Active project: {project_dir.name}")
        return project_dir

    st.sidebar.warning("Create a project before uploading inputs.")
    return None


def get_export_paths() -> tuple[Path, Path, Path, Path]:
    project_dir = get_active_project_dir() or ensure_project("Default")
    export_dir = project_folder(project_dir, "exports")
    return (
        export_dir,
        export_dir / "export_manifest.json",
        export_dir / "dhc_tool_report.html",
        export_dir / "dhc_tool_export_package.zip",
    )


CHECKED_INPUT_FILE = app_root() / "Input_case_library_checked.xlsx"
EXPORT_DIR = app_root() / "export_package"
EXPORT_MANIFEST = app_root() / "export_manifest.json"
EXPORT_HTML_REPORT = app_root() / "dhc_tool_report.html"
EXPORT_ZIP_FILE = app_root() / "dhc_tool_export_package.zip"

LOGO_AEE = resource_path("aee_logo.png")
LOGO_FH = resource_path("fh_upper_austria_logo.jpg")
LOGO_ENABLE = resource_path("enable_dhc_logo.png")
TECHNOLOGY_SOURCE_FILE = resource_path("technology_data_for_el_and_dh - 0016.xlsx")


# =========================================================
# Page config
# =========================================================
st.set_page_config(
    page_title="AEE INTEC DHC Tool",
    layout="wide",
    page_icon=str(LOGO_AEE) if LOGO_AEE.exists() else "⚙️",
)


# =========================================================
# Custom CSS
# =========================================================
st.markdown(
    """
<style>
.main { background-color: #f7f9fc; }
.block-container { padding-top: 1.6rem; padding-bottom: 2rem; }

.hero-box {
    background: linear-gradient(135deg, #0B1F3A, #123C69);
    padding: 30px;
    border-radius: 24px;
    color: white;
    margin-bottom: 24px;
}
.hero-title { font-size: 36px; font-weight: 800; margin-bottom: 7px; }
.hero-subtitle { font-size: 18px; color: #d9e6f2; line-height: 1.5; }

.card {
    background-color: white;
    padding: 22px;
    border-radius: 20px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e6eaf0;
    margin-bottom: 18px;
}
.card-title { font-size: 20px; font-weight: 800; color: #0B1F3A; margin-bottom: 6px; }
.card-text { color: #5d6d7e; font-size: 14px; line-height: 1.65; }

.workflow-card {
    background-color: white;
    padding: 22px;
    border-radius: 20px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e6eaf0;
    height: 100%;
}
.workflow-icon {
    width: 46px;
    height: 46px;
    border-radius: 50%;
    background: #edf4fb;
    color: #0B1F3A;
    display: flex;
    align-items: center;
    justify-content: center;
    font-size: 24px;
    margin-bottom: 10px;
}
.workflow-arrow {
    display: flex;
    align-items: center;
    justify-content: center;
    color: #0B1F3A;
    font-size: 34px;
    font-weight: 800;
    height: 100%;
    min-height: 120px;
}
.kpi-summary-card {
    background-color: white;
    padding: 18px;
    border-radius: 20px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e6eaf0;
    height: 100%;
}
.kpi-scenario-title { font-size: 18px; font-weight: 800; color: #0B1F3A; margin-bottom: 14px; }
.kpi-row {
    display: flex;
    justify-content: space-between;
    gap: 12px;
    border-top: 1px solid #eef2f7;
    padding: 9px 0;
    font-size: 14px;
}
.kpi-label { color: #5d6d7e; }
.kpi-value { color: #0B1F3A; font-weight: 800; text-align: right; }
.ring-card {
    background-color: white;
    padding: 18px;
    border-radius: 20px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e6eaf0;
    text-align: center;
    height: 100%;
}
.ring {
    width: 120px;
    height: 120px;
    border-radius: 50%;
    margin: 8px auto 12px auto;
    display: flex;
    align-items: center;
    justify-content: center;
}
.ring-inner {
    width: 82px;
    height: 82px;
    border-radius: 50%;
    background: white;
    display: flex;
    align-items: center;
    justify-content: center;
    font-weight: 800;
    color: #0B1F3A;
}
.ring-title { font-size: 15px; color: #0B1F3A; font-weight: 800; }
.ring-caption { font-size: 12px; color: #64748b; margin-top: 4px; }

.milp-build-card {
    background-color: white;
    padding: 18px;
    border-radius: 20px;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e6eaf0;
    height: 100%;
    margin-bottom: 14px;
}
.milp-year-title {
    font-size: 20px;
    font-weight: 900;
    color: #0B1F3A;
    margin-bottom: 12px;
    border-bottom: 1px solid #eef2f7;
    padding-bottom: 8px;
}
.milp-unit-item {
    border-left: 5px solid #0B1F3A;
    background: #f8fafc;
    padding: 12px;
    border-radius: 14px;
    margin-bottom: 10px;
}
.milp-unit-name { font-size: 15px; font-weight: 850; color: #0B1F3A; margin-bottom: 5px; }
.milp-unit-meta { color: #5d6d7e; font-size: 13px; line-height: 1.55; }
.milp-pill {
    display: inline-block;
    background: #edf4fb;
    color: #0B1F3A;
    border-radius: 999px;
    padding: 3px 9px;
    margin-right: 5px;
    font-size: 12px;
    font-weight: 800;
}

.workflow-title { font-size: 18px; font-weight: 800; color: #0B1F3A; margin-bottom: 8px; }
.workflow-text { color: #5d6d7e; font-size: 14px; line-height: 1.6; }

.status-box {
    background: #ffffff;
    border: 1px solid #e6eaf0;
    border-radius: 18px;
    padding: 18px;
    margin-bottom: 18px;
    box-shadow: 0 4px 12px rgba(0,0,0,0.06);
}
.status-ready { color: #1f7a4d; font-weight: 800; }
.status-not { color: #9a3412; font-weight: 800; }
.status-muted { color: #64748b; font-size: 13px; }

.about-header {
    background: linear-gradient(135deg, #0B1F3A, #123C69);
    padding: 35px;
    border-radius: 24px;
    color: white;
    text-align: center;
    margin-bottom: 30px;
}
.about-title { font-size: 34px; font-weight: 800; margin-bottom: 10px; }
.about-subtitle { font-size: 18px; color: #d9e6f2; }
.section-title { font-size: 26px; font-weight: 800; color: #0B1F3A; margin-top: 35px; margin-bottom: 20px; }
.profile-card {
    background-color: white;
    padding: 25px;
    border-radius: 22px;
    text-align: center;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    border: 1px solid #e6eaf0;
    height: 100%;
}
.profile-name { font-size: 20px; font-weight: 800; color: #0B1F3A; margin-top: 14px; margin-bottom: 6px; }
.profile-role { font-size: 14px; color: #5d6d7e; line-height: 1.5; }
.logo-strip {
    display: flex;
    align-items: center;
    justify-content: center;
    gap: 30px;
    flex-wrap: wrap;
    background: white;
    border-radius: 22px;
    padding: 20px;
    border: 1px solid #e6eaf0;
    box-shadow: 0 4px 14px rgba(0,0,0,0.08);
    margin-bottom: 22px;
}
.logo-strip img { max-height: 74px; max-width: 220px; object-fit: contain; }

.footer { text-align: center; color: gray; font-size: 13px; margin-top: 40px; }

/* Startup splash screen shown once per Streamlit session */
.startup-splash {
    position: fixed;
    inset: 0;
    z-index: 999999;
    background: linear-gradient(135deg, #0B1F3A, #123C69);
    display: flex;
    align-items: center;
    justify-content: center;
    animation: splashFadeOut 0.8s ease-in-out 2.4s forwards;
}
.startup-splash-content {
    text-align: center;
    color: white;
    animation: splashZoomIn 0.7s ease-out forwards;
}
.startup-splash-logo {
    width: 220px;
    max-width: 70vw;
    margin-bottom: 18px;
    filter: drop-shadow(0 10px 24px rgba(0,0,0,0.28));
}
.startup-splash-slogan {
    font-size: 30px;
    font-weight: 900;
    letter-spacing: 3px;
    margin-top: 8px;
}
.startup-splash-subtitle {
    font-size: 14px;
    letter-spacing: 1px;
    color: #d9e6f2;
    margin-top: 8px;
}
@keyframes splashZoomIn {
    from { opacity: 0; transform: scale(0.94); }
    to { opacity: 1; transform: scale(1); }
}
@keyframes splashFadeOut {
    to { opacity: 0; visibility: hidden; pointer-events: none; }
}


/* Streamlit toolbar cleanup: keep the three-dot menu, hide status/runner/deploy controls */
[data-testid="stStatusWidget"],
[data-testid="stDeployButton"] {
    display: none !important;
    visibility: hidden !important;
}

/* Hide common Stop / running-app toolbar controls while preserving the three-dot menu */
button[title="Stop"],
button[aria-label="Stop"],
button[title="Rerun"],
button[aria-label="Rerun"],
button[title="Running"],
button[aria-label="Running"] {
    display: none !important;
    visibility: hidden !important;
}

/* Some Streamlit versions render the Stop control as a generic header button. */
[data-testid="stToolbar"] [data-testid="stAppToolbar"],
[data-testid="stToolbar"] [data-testid="stActionButton"] {
    display: none !important;
    visibility: hidden !important;
}

/* Keep the three-dot menu visible */
[data-testid="stMainMenu"],
[data-testid="stMainMenu"] button,
#MainMenu,
#MainMenu button {
    display: flex !important;
    visibility: visible !important;
    opacity: 1 !important;
}

</style>
""",
    unsafe_allow_html=True,
)


# =========================================================
# Helper functions
# =========================================================
def image_to_base64(path: Path) -> Optional[str]:
    if not path.exists():
        return None
    suffix = path.suffix.lower().replace(".", "")
    mime = "jpeg" if suffix in {"jpg", "jpeg"} else suffix
    try:
        encoded = base64.b64encode(path.read_bytes()).decode("utf-8")
        return f"data:image/{mime};base64,{encoded}"
    except Exception:
        return None


def render_startup_splash_once(duration_seconds: float = 3.0):
    """Display the AEE startup splash only once per Streamlit browser session."""
    if st.session_state.get("startup_splash_shown", False):
        return

    st.session_state.startup_splash_shown = True
    logo_src = image_to_base64(LOGO_AEE)

    logo_html = (
        f'<img class="startup-splash-logo" src="{logo_src}" alt="AEE INTEC logo">'
        if logo_src
        else '<div style="font-size:44px;font-weight:900;margin-bottom:18px;">AEE INTEC</div>'
    )

    splash = st.empty()
    with splash.container():
        st.markdown(
            f"""
            <div class="startup-splash">
                <div class="startup-splash-content">
                    {logo_html}
                    <div class="startup-splash-slogan">IDEA TO ACTION</div>
                    <div class="startup-splash-subtitle">DHC Techno-Economic Analysis Tool</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    time.sleep(duration_seconds)
    splash.empty()


def show_processing(message: str = "Processing..."):
    placeholder = st.empty()
    with placeholder.container():
        st.markdown("---")
        c1, c2, c3 = st.columns([2, 1.4, 2])
        with c2:
            if LOGO_AEE.exists():
                st.image(str(LOGO_AEE), width=170)
            st.markdown(
                f"""
                <div style='text-align:center; margin-top:12px;'>
                    <h3 style='margin-bottom:5px; color:#0B1F3A;'>IDEA TO ACTION</h3>
                    <p style='color:gray; font-size:16px;'>{message}</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.progress(55)
        st.markdown("---")
    return placeholder



def display_excel_result(
    file_path: Path,
    title: str,
    download_label: str,
    preferred_sheet: Optional[str] = None,
):
    st.markdown("---")
    st.subheader(title)

    if not file_path.exists():
        st.warning("Output file not found.")
        return

    try:
        xls = pd.ExcelFile(file_path)
    except Exception as exc:
        st.warning(f"Could not open Excel file: {exc}")
        return

    sheet_names = list(xls.sheet_names)
    if not sheet_names:
        st.warning("Excel workbook contains no readable sheets.")
        return

    default_index = 0
    if preferred_sheet and preferred_sheet in sheet_names:
        default_index = sheet_names.index(preferred_sheet)

    if len(sheet_names) == 1:
        sheet_name = sheet_names[0]
    else:
        sheet_name = st.selectbox(
            "Select sheet",
            sheet_names,
            index=default_index,
            key=f"{title}_sheet_select",
        )

    try:
        df = pd.read_excel(file_path, sheet_name=sheet_name)
        st.markdown(f"### Sheet: {sheet_name}")
        st.dataframe(df, use_container_width=True)
    except Exception as exc:
        st.warning(f"Could not preview sheet '{sheet_name}': {exc}")

    with open(file_path, "rb") as f:
        st.download_button(
            label=download_label,
            data=f,
            file_name=file_path.name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )



def display_report_outputs():
    st.markdown("---")
    st.subheader("Report Results")

    try:
        project_dir = get_active_project_dir()
        report_root = project_folder(project_dir, "report_figures")
        st.success(f"Created: {report_root.resolve()}")

        section = st.selectbox(
            "Select report section",
            ["Default Path", "Alternative Path", "LCOH Analysis"],
            key="report_section_select",
        )

        if section in {"Default Path", "Alternative Path"}:
            path_type = "default" if section == "Default Path" else "alternative"
            figure_type = st.selectbox(
                "Select figure type",
                ["kpi_comparison", "scenario_profiles"],
                key="report_figure_type_select",
            )

            figure_dir = report_root / path_type / f"{path_type}_{figure_type}"
            png_files = sorted(figure_dir.glob("*.png")) if figure_dir.exists() else []

            if png_files:
                st.markdown(f"### Generated Figures: {section} / {figure_type}")
                for png in png_files:
                    st.markdown(f"#### {png.name}")
                    st.image(str(png), use_container_width=True)
            else:
                st.info(f"No PNG figures found in: {figure_dir}")

            data_file = report_root / path_type / f"{path_type}_period_report_data.xlsx"
            if data_file.exists():
                display_excel_result(
                    file_path=data_file,
                    title=f"{section} Report Data",
                    download_label=f"Download {section} Report Data Excel",
                )
            else:
                st.info(f"Report data Excel file not found: {data_file}")

        else:
            lcoh_root = report_root / "lcoh_analysis"
            full_compare = lcoh_root / "full_scenario_lcoh_comparison.png"

            st.markdown("### Full Scenario LCOH Comparison")
            if full_compare.exists():
                st.image(str(full_compare), use_container_width=True)
            else:
                st.info("Full-scenario LCOH comparison figure was not generated.")

            scenario_dirs = sorted(
                [p for p in lcoh_root.iterdir() if p.is_dir()]
                if lcoh_root.exists()
                else []
            )
            if scenario_dirs:
                selected_name = st.selectbox(
                    "Select scenario for unit-level LCOH analysis",
                    [p.name for p in scenario_dirs],
                    key="report_lcoh_scenario_select",
                )
                selected_dir = next(p for p in scenario_dirs if p.name == selected_name)
                scenario_pngs = sorted(selected_dir.glob("*.png"))
                for png in scenario_pngs:
                    st.markdown(f"#### {png.name}")
                    st.image(str(png), use_container_width=True)

            data_file = lcoh_root / "lcoh_analysis_report_data.xlsx"
            if data_file.exists():
                display_excel_result(
                    file_path=data_file,
                    title="LCOH Report Data",
                    download_label="Download LCOH Report Data Excel",
                )
            else:
                st.info("LCOH report data Excel file was not generated.")

    except Exception as e:
        st.error(f"Could not display report results: {e}")


def safe_clear_previous_outputs():
    # Only remove old transient files next to the executable/source, never inside _internal.
    for file_path in app_root().glob("Input_case_library_checked*.xlsx"):
        try:
            file_path.unlink()
        except Exception:
            pass

    for file_path in [app_root() / "solver_results.xlsx", app_root() / "solver_results.json"]:
        if file_path.exists():
            try:
                file_path.unlink()
            except Exception:
                pass


def get_analysis_input() -> Path:
    return Path(st.session_state.uploaded_temp_path)


def file_ready(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, list):
        return any(Path(v).exists() for v in value)
    return Path(value).exists()


def status_label(is_ready: bool) -> str:
    return "Ready" if is_ready else "Not run"


def render_status_panel(location: str = "main"):
    uploaded = st.session_state.uploaded_temp_path is not None
    statuses = {
        "Input File": uploaded,
        "Technology Check": file_ready(st.session_state.tech_library_file),
        "KPI Results": file_ready(st.session_state.solver_excel_file),
        "Report": st.session_state.report_results is not None,
        "CBA": st.session_state.cba_results is not None,
        "MILP/EED": file_ready(st.session_state.milp_excel_file),
        "MILP Figures": file_ready(st.session_state.milp_figure_files),
        "Export Center": file_ready(st.session_state.export_zip_file),
    }

    if location == "sidebar":
        st.sidebar.markdown("---")
        st.sidebar.markdown("### System Status")
        if uploaded:
            st.sidebar.caption(f"Current file: {Path(st.session_state.uploaded_temp_path).name}")
        else:
            st.sidebar.caption("No input workbook uploaded yet.")
        for label, ready in statuses.items():
            icon = "✅" if ready else "⚪"
            st.sidebar.write(f"{icon} {label}: **{status_label(ready)}**")
    else:
        st.markdown('<div class="status-box">', unsafe_allow_html=True)
        st.markdown("### System Status")
        cols = st.columns(4)
        for i, (label, ready) in enumerate(statuses.items()):
            with cols[i % 4]:
                st.metric(label, status_label(ready))
        if uploaded:
            st.caption(f"Current uploaded analysis input: {Path(st.session_state.uploaded_temp_path).name}")
        else:
            st.caption("Upload an Excel workbook in the sidebar to activate workflow modules.")
        st.markdown("</div>", unsafe_allow_html=True)


def render_workflow_diagram():
    st.markdown("### Workflow Architecture")
    st.markdown(
        '<div class="card-text" style="margin-bottom:14px;">The workflow connects input preparation, scenario evaluation, optimization, and reporting in one consistent planning environment.</div>',
        unsafe_allow_html=True,
    )

    items = [
        ("📘", "Input Workbook", "Upload the project Excel workbook once in the sidebar."),
        ("🧩", "Smart Input", "Fill missing values and prepare a checked workbook."),
        ("📊", "Scenario Analysis", "Run strategic KPIs, report figures, and CBA ranking."),
        ("🚀", "Optimization", "Generate EED-compliant pathways using MILP."),
        ("📦", "Export Center", "Package outputs, manifest, and print-ready HTML report."),
    ]

    cols = st.columns([1, 0.18, 1, 0.18, 1, 0.18, 1, 0.18, 1])
    for i, (icon, title, text) in enumerate(items):
        with cols[i * 2]:
            st.markdown(
                f"""
                <div class="workflow-card">
                    <div class="workflow-icon">{icon}</div>
                    <div class="workflow-title">{title}</div>
                    <div class="workflow-text">{text}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
        if i < len(items) - 1:
            with cols[i * 2 + 1]:
                st.markdown('<div class="workflow-arrow">→</div>', unsafe_allow_html=True)


def _normalize_col_name(value: Any) -> str:
    return "".join(ch.lower() for ch in str(value) if ch.isalnum())


def _find_column(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    normalized = {_normalize_col_name(col): col for col in df.columns}
    for candidate in candidates:
        key = _normalize_col_name(candidate)
        if key in normalized:
            return normalized[key]
    for candidate in candidates:
        key = _normalize_col_name(candidate)
        for norm_col, original_col in normalized.items():
            if key and key in norm_col:
                return original_col
    return None


def _format_kpi_value(value: Any, decimals: int = 2) -> str:
    try:
        if pd.isna(value):
            return "—"
        number = float(value)
        if abs(number) >= 1000:
            return f"{number:,.0f}"
        if abs(number) >= 100:
            return f"{number:,.1f}"
        return f"{number:,.{decimals}f}"
    except Exception:
        return str(value)


def _as_percent(value: Any) -> Optional[float]:
    try:
        if pd.isna(value):
            return None
        number = float(value)
        if number <= 1.0:
            number *= 100.0
        return max(0.0, min(100.0, number))
    except Exception:
        return None



def load_latest_kpi_rows(excel_file: Path) -> tuple[Optional[pd.DataFrame], Optional[str]]:
    """Return the latest valid period for each scenario and EED path."""
    if not excel_file.exists():
        return None, "KPI Excel file not found."

    try:
        df = pd.read_excel(excel_file, sheet_name="all_period_results")
    except Exception as exc:
        return None, f"Could not read all_period_results: {exc}"

    if df.empty:
        return None, "all_period_results is empty."

    scenario_col = _find_column(df, ["scenario_id"])
    path_col = _find_column(df, ["path_type"])
    year_col = _find_column(df, ["effective_year"])
    period_col = _find_column(df, ["period_name"])

    missing = []
    if scenario_col is None:
        missing.append("scenario_id")
    if path_col is None:
        missing.append("path_type")
    if year_col is None:
        missing.append("effective_year")
    if missing:
        return None, "Missing required KPI columns: " + ", ".join(missing)

    work = df.dropna(how="all").copy()
    work["_period_sort"] = pd.to_numeric(work[year_col], errors="coerce")
    work = work.sort_values("_period_sort", na_position="last")

    latest = (
        work.groupby([scenario_col, path_col], dropna=False, group_keys=False)
        .tail(1)
        .copy()
    )

    latest["Scenario"] = (
        latest[scenario_col].astype(str)
        + "_"
        + latest[path_col].astype(str)
    )
    if period_col is not None:
        latest["Latest Period"] = (
            latest[period_col].astype(str)
            + " ("
            + latest[year_col].astype(str)
            + ")"
        )
    else:
        latest["Latest Period"] = latest[year_col]

    latest = latest.drop(columns=["_period_sort"], errors="ignore")
    latest.attrs["source_sheet"] = "all_period_results"
    return latest.reset_index(drop=True), None


def render_kpi_summary_dashboard(excel_file: Path):
    latest_df, error = load_latest_kpi_rows(excel_file)
    if error:
        st.info(error)
        return
    if latest_df is None or latest_df.empty:
        st.info("No KPI summary data available yet.")
        return

    st.markdown("---")
    st.markdown("## Strategic KPI Summary Dashboard")
    st.caption("Latest valid planning period for each scenario and EED path.")

    kpi_specs = [
        ("⚡", "Primary Energy Savings", "Primary_energy_savings_GWh_per_year", "GWh/year"),
        ("🌱", "Renewable Energy Generation", "Renewable_energy_generation_GWh_per_year", "GWh/year"),
        ("🏭", "GHG Emissions", "GHG_emissions_tCO2eq_per_year", "tCO₂eq/year"),
        ("💰", "Sustainable Energy Investments", "Investments_in_sustainable_energy_millionEUR", "million EUR"),
    ]

    scenario_names = [str(v) for v in latest_df["Scenario"].fillna("Unnamed Scenario").tolist()]
    selected_scenarios = st.multiselect(
        "Select scenarios to display",
        scenario_names,
        default=scenario_names[: min(4, len(scenario_names))],
        key="kpi_summary_scenario_filter",
    )

    display_df = latest_df[latest_df["Scenario"].astype(str).isin(selected_scenarios)].copy()
    if display_df.empty:
        st.warning("Select at least one scenario to display the KPI dashboard.")
        return

    for start in range(0, len(display_df), 3):
        cols = st.columns(3)
        for col, (_, row) in zip(cols, display_df.iloc[start:start + 3].iterrows()):
            with col:
                period_value = row.get("Latest Period", "Latest")
                rows_html = ""
                for icon, label, col_name, unit in kpi_specs:
                    actual_col = _find_column(display_df, [col_name])
                    value = row.get(actual_col, None) if actual_col else None
                    rows_html += f"""
                    <div class="kpi-row">
                        <div class="kpi-label">{icon} {label}</div>
                        <div class="kpi-value">{_format_kpi_value(value)}<br><span style='font-size:11px;color:#64748b;'>{unit}</span></div>
                    </div>
                    """
                st.markdown(
                    f"""
                    <div class="kpi-summary-card">
                        <div class="kpi-scenario-title">{row.get('Scenario', 'Scenario')}</div>
                        <div class="status-muted">Latest period: {period_value}</div>
                        {rows_html}
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

    source_sheet = latest_df.attrs.get("source_sheet")
    if source_sheet:
        st.caption(f"Dashboard source sheet: {source_sheet}")



def render_eed_compliance_visualizer(excel_file: Path):
    latest_df, error = load_latest_kpi_rows(excel_file)
    if error or latest_df is None or latest_df.empty:
        return

    share_specs = [
        ("Renewable Share", ["renewable_energy_share", "renewable_share"]),
        ("Waste Heat Share", ["waste_heat_share"]),
        ("HECHP Share", ["hechp_share"]),
        ("RES + WH + HECHP", ["combined_low_carbon_share"]),
    ]

    available = []
    for label, candidates in share_specs:
        col = _find_column(latest_df, candidates)
        if col is not None:
            available.append((label, col))

    st.markdown("---")
    st.markdown("## EED Compliance Visualizer")
    st.caption("Latest valid EED period for the selected scenario/path.")

    scenario_names = [str(v) for v in latest_df["Scenario"].fillna("Unnamed Scenario").tolist()]
    if not scenario_names:
        st.info("No scenario/path rows are available.")
        return

    selected = st.selectbox(
        "Select scenario/path for EED visualization",
        scenario_names,
        key="eed_visualizer_scenario",
    )
    row = latest_df[latest_df["Scenario"].astype(str) == selected].iloc[0]

    if available:
        cols = st.columns(min(4, len(available)))
        for col_container, (label, col_name) in zip(cols, available):
            pct = _as_percent(row.get(col_name))
            pct_display = "—" if pct is None else f"{pct:.1f}%"
            pct_for_css = 0 if pct is None else pct
            with col_container:
                st.markdown(
                    f"""
                    <div class="ring-card">
                        <div class="ring-title">{label}</div>
                        <div class="ring" style="background: conic-gradient(#0B1F3A {pct_for_css}%, #e6eaf0 0);">
                            <div class="ring-inner">{pct_display}</div>
                        </div>
                        <div class="ring-caption">Latest period share</div>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

    default_col = _find_column(latest_df, ["default_edhc_qualifies"])
    alt_col = _find_column(latest_df, ["alternative_edhc_qualifies"])
    overall_col = _find_column(latest_df, ["overall_edhc_ok"])
    planning_col = _find_column(latest_df, ["planning_requires_plan"])
    route_col = _find_column(latest_df, ["default_edhc_matched_route"])
    intensity_col = _find_column(latest_df, ["alternative_edhc_ghg_intensity"])
    threshold_col = _find_column(latest_df, ["alternative_edhc_threshold"])

    st.markdown("### Compliance Status")
    c1, c2, c3, c4 = st.columns(4)
    default_ok = row.get(default_col) if default_col else None
    alt_ok = row.get(alt_col) if alt_col else None
    overall_ok = row.get(overall_col) if overall_col else None
    plan = row.get(planning_col) if planning_col else None

    c1.metric("Default path", "Qualifies" if default_ok is True else ("Does not qualify" if default_ok is False else "—"))
    c2.metric("Alternative path", "Qualifies" if alt_ok is True else ("Does not qualify" if alt_ok is False else "—"))
    c3.metric("Overall EEDHC", "Compliant" if overall_ok is True else ("Not compliant" if overall_ok is False else "—"))
    c4.metric("Planning", "Required" if plan is True else ("Not required" if plan is False else "—"))

    details = []
    if route_col and pd.notna(row.get(route_col)):
        details.append({"Indicator": "Matched default route", "Value": row.get(route_col)})
    if intensity_col and pd.notna(row.get(intensity_col)):
        details.append({"Indicator": "Alternative GHG intensity", "Value": row.get(intensity_col)})
    if threshold_col and pd.notna(row.get(threshold_col)):
        details.append({"Indicator": "Alternative threshold", "Value": row.get(threshold_col)})
    if details:
        st.dataframe(pd.DataFrame(details), use_container_width=True, hide_index=True)



def _read_excel_sheet_safe(excel_file: Path, sheet_name: str) -> pd.DataFrame:
    try:
        return pd.read_excel(excel_file, sheet_name=sheet_name)
    except Exception:
        return pd.DataFrame()


def load_solver_period_results(excel_file: Path) -> pd.DataFrame:
    return _read_excel_sheet_safe(excel_file, "all_period_results").dropna(how="all")


def load_solver_lcoh_results(excel_file: Path) -> pd.DataFrame:
    return _read_excel_sheet_safe(excel_file, "lcoh_analysis").dropna(how="all")


def render_market_assumptions_dashboard(input_file: Path):
    """Show market/economic assumptions only when they can be found in the workbook."""
    if not input_file.exists():
        return

    labels = {
        "Natural Gas Price": ["natural gas price", "gas price", "natural_gas_price"],
        "Electricity Price": ["electricity price", "electricity_price", "power price"],
        "Biomass Price": ["biomass price", "biomass_price"],
        "Heating Oil Price": ["heating oil price", "oil price", "heating_oil_price"],
        "Waste Heat Price": ["waste heat price", "waste_heat_price"],
        "CO₂ Price": ["co2 price", "co₂ price", "carbon price", "emission price", "co2_price"],
        "Discount Rate": ["discount rate", "discount_rate"],
    }

    try:
        xls = pd.ExcelFile(input_file)
    except Exception:
        return

    found: List[Dict[str, Any]] = []
    seen = set()

    for sheet in xls.sheet_names:
        try:
            raw = pd.read_excel(input_file, sheet_name=sheet, header=None)
        except Exception:
            continue
        if raw.empty:
            continue

        max_rows = min(len(raw), 500)
        max_cols = min(raw.shape[1], 30)
        for r in range(max_rows):
            for c in range(max_cols):
                cell = raw.iat[r, c]
                if not isinstance(cell, str):
                    continue
                norm = _normalize_col_name(cell)
                for display_label, aliases in labels.items():
                    if display_label in seen:
                        continue
                    alias_match = any(
                        _normalize_col_name(alias) == norm
                        or (_normalize_col_name(alias) and _normalize_col_name(alias) in norm)
                        for alias in aliases
                    )
                    if not alias_match:
                        continue

                    value = None
                    unit = ""
                    for offset in range(1, min(4, max_cols - c)):
                        candidate = raw.iat[r, c + offset]
                        try:
                            if pd.notna(candidate) and not isinstance(candidate, str):
                                value = float(candidate)
                                if c + offset + 1 < max_cols:
                                    unit_candidate = raw.iat[r, c + offset + 1]
                                    if isinstance(unit_candidate, str):
                                        unit = unit_candidate
                                break
                        except Exception:
                            pass
                    if value is not None:
                        found.append(
                            {
                                "Parameter": display_label,
                                "Value": value,
                                "Unit": unit,
                                "Source Sheet": sheet,
                            }
                        )
                        seen.add(display_label)

    if not found:
        return

    st.markdown("---")
    st.markdown("## Market & Economic Assumptions")
    st.caption("Values are read from the uploaded workbook; no assumptions are invented by the app.")
    assumptions_df = pd.DataFrame(found)
    st.dataframe(assumptions_df, use_container_width=True, hide_index=True)


def render_technology_economics_dashboard(input_file: Path):
    if not input_file.exists():
        return

    try:
        xls = pd.ExcelFile(input_file)
    except Exception:
        return

    target_sheets = [
        s for s in ["Baseline_generation_mix", "Scenario_definitions"]
        if s in xls.sheet_names
    ]
    frames = []
    for sheet in target_sheets:
        df = _read_excel_sheet_safe(input_file, sheet)
        if df.empty:
            continue

        unit_col = _find_column(df, ["unit_id", "unit_name", "name"])
        cap_col = _find_column(df, ["capacity_mw"])
        capex_col = _find_column(df, ["capex_millioneur"])
        fixed_col = _find_column(df, ["fixed_cost_euro_per_mw"])
        variable_col = _find_column(df, ["variable_cost_euro_per_mwh"])
        eff_col = _find_column(df, ["efficiency"])
        emission_col = _find_column(df, ["emission_factor_g_per_kwh"])
        type_col = _find_column(df, ["system_type", "source_type", "fuel", "technology"])

        if unit_col is None:
            continue

        out = pd.DataFrame({
            "Unit": df[unit_col].astype(str),
            "Source": sheet,
        })
        if type_col:
            out["Technology / Type"] = df[type_col]
        if cap_col:
            out["Capacity (MW)"] = pd.to_numeric(df[cap_col], errors="coerce")
        if capex_col:
            out["CAPEX (M€)"] = pd.to_numeric(df[capex_col], errors="coerce")
        if fixed_col:
            out["Fixed O&M (€/MW)"] = pd.to_numeric(df[fixed_col], errors="coerce")
        if variable_col:
            out["Variable O&M (€/MWh)"] = pd.to_numeric(df[variable_col], errors="coerce")
        if eff_col:
            out["Efficiency"] = pd.to_numeric(df[eff_col], errors="coerce")
        if emission_col:
            out["Emission Factor (g/kWh)"] = pd.to_numeric(df[emission_col], errors="coerce")

        useful = [c for c in out.columns if c not in {"Unit", "Source", "Technology / Type"}]
        if useful:
            frames.append(out)

    if not frames:
        return

    tech = pd.concat(frames, ignore_index=True).dropna(how="all", subset=[c for c in frames[0].columns if c not in {"Unit", "Source"}])
    if tech.empty:
        return

    st.markdown("---")
    st.markdown("## Technology Economics")
    st.caption("Technology parameters read from the current uploaded workbook.")
    st.dataframe(tech, use_container_width=True, hide_index=True)

    if "CAPEX (M€)" in tech.columns:
        chart_df = tech[["Unit", "CAPEX (M€)"]].dropna().set_index("Unit")
        if not chart_df.empty:
            st.markdown("### CAPEX by Unit")
            st.bar_chart(chart_df, use_container_width=True)

    if "Emission Factor (g/kWh)" in tech.columns:
        chart_df = tech[["Unit", "Emission Factor (g/kWh)"]].dropna().set_index("Unit")
        if not chart_df.empty:
            st.markdown("### Emission Factor by Unit")
            st.bar_chart(chart_df, use_container_width=True)


def _latest_solver_rows_by_scenario_path(period_df: pd.DataFrame) -> pd.DataFrame:
    if period_df.empty:
        return pd.DataFrame()
    scenario_col = _find_column(period_df, ["scenario_id"])
    path_col = _find_column(period_df, ["path_type"])
    year_col = _find_column(period_df, ["effective_year"])
    if scenario_col is None or path_col is None or year_col is None:
        return pd.DataFrame()
    work = period_df.copy()
    work["_year_sort"] = pd.to_numeric(work[year_col], errors="coerce")
    return (
        work.sort_values("_year_sort", na_position="last")
        .groupby([scenario_col, path_col], group_keys=False, dropna=False)
        .tail(1)
        .drop(columns=["_year_sort"], errors="ignore")
        .reset_index(drop=True)
    )


def _final_cba_lookup(cba_results: Optional[Dict[str, Any]]) -> Dict[tuple[str, str], Dict[str, Any]]:
    lookup: Dict[tuple[str, str], Dict[str, Any]] = {}
    if not cba_results:
        return lookup
    rankings = cba_results.get("rankings", {})
    for path_type, path_payload in rankings.items():
        final = path_payload.get("final_period_ranking", {})
        for row in final.get("scenario_results", []) or []:
            lookup[(str(row.get("scenario_id")), str(path_type))] = row
    return lookup


def render_scenario_comparison_dashboard(
    solver_excel: Path,
    cba_results: Optional[Dict[str, Any]] = None,
):
    period_df = load_solver_period_results(solver_excel)
    latest = _latest_solver_rows_by_scenario_path(period_df)
    if latest.empty:
        return

    lcoh_df = load_solver_lcoh_results(solver_excel)
    lcoh_lookup = {}
    if not lcoh_df.empty:
        scenario_col_l = _find_column(lcoh_df, ["scenario_id"])
        case_col = _find_column(lcoh_df, ["case_type"])
        lcoh_col = _find_column(lcoh_df, ["lcoh_eur_per_mwh_th"])
        if scenario_col_l and case_col and lcoh_col:
            full = lcoh_df[lcoh_df[case_col].astype(str) == "full_scenario"]
            lcoh_lookup = dict(zip(full[scenario_col_l].astype(str), pd.to_numeric(full[lcoh_col], errors="coerce")))

    scenario_col = _find_column(latest, ["scenario_id"])
    path_col = _find_column(latest, ["path_type"])
    year_col = _find_column(latest, ["effective_year"])
    period_col = _find_column(latest, ["period_name"])

    cba_lookup = _final_cba_lookup(cba_results)

    specs = [
        ("Primary Energy Savings (GWh/year)", ["primary_energy_savings_gwh_per_year"]),
        ("Renewable Generation (GWh/year)", ["renewable_energy_generation_gwh_per_year"]),
        ("GHG Emissions (tCO₂eq/year)", ["ghg_emissions_tco2eq_per_year"]),
        ("Investment (M€)", ["investments_in_sustainable_energy_millioneur"]),
    ]

    rows = []
    for _, row in latest.iterrows():
        sid = str(row.get(scenario_col))
        path = str(row.get(path_col))
        item = {
            "Scenario": sid,
            "Path": path,
            "Effective Year": row.get(year_col),
            "Period": row.get(period_col) if period_col else "",
        }
        for label, candidates in specs:
            col = _find_column(latest, candidates)
            item[label] = row.get(col) if col else None

        overall_col = _find_column(latest, ["overall_edhc_ok"])
        item["EED Compliant"] = row.get(overall_col) if overall_col else None
        item["LCOH (€/MWhth)"] = lcoh_lookup.get(sid)

        cba_row = cba_lookup.get((sid, path))
        item["TOPSIS Rank"] = cba_row.get("topsis_rank") if cba_row else None
        item["TOPSIS Score"] = cba_row.get("topsis_score") if cba_row else None
        item["Cumulative Rank"] = cba_row.get("cumulative_topsis_rank") if cba_row else None
        rows.append(item)

    comparison = pd.DataFrame(rows)
    if comparison.empty:
        return

    st.markdown("---")
    st.markdown("## Scenario Comparison Dashboard")
    st.caption("Latest valid period for each scenario/path, with LCOH and CBA results when available.")

    path_options = sorted(comparison["Path"].dropna().astype(str).unique().tolist())
    selected_paths = st.multiselect(
        "Select paths",
        path_options,
        default=path_options,
        key="scenario_compare_paths",
    )
    filtered = comparison[comparison["Path"].astype(str).isin(selected_paths)].copy()
    st.dataframe(filtered, use_container_width=True, hide_index=True)

    metric_options = [
        c for c in [
            "Primary Energy Savings (GWh/year)",
            "Renewable Generation (GWh/year)",
            "GHG Emissions (tCO₂eq/year)",
            "Investment (M€)",
            "LCOH (€/MWhth)",
            "TOPSIS Score",
        ]
        if c in filtered.columns and pd.to_numeric(filtered[c], errors="coerce").notna().any()
    ]
    if metric_options:
        metric = st.selectbox(
            "Compare metric",
            metric_options,
            key="scenario_comparison_metric",
        )
        chart = filtered.copy()
        chart["Scenario / Path"] = chart["Scenario"].astype(str) + " / " + chart["Path"].astype(str)
        chart[metric] = pd.to_numeric(chart[metric], errors="coerce")
        chart = chart.dropna(subset=[metric]).set_index("Scenario / Path")[[metric]]
        if not chart.empty:
            st.bar_chart(chart, use_container_width=True)


def render_eed_timeline_and_gap(solver_excel: Path):
    df = load_solver_period_results(solver_excel)
    if df.empty:
        return

    scenario_col = _find_column(df, ["scenario_id"])
    path_col = _find_column(df, ["path_type"])
    year_col = _find_column(df, ["effective_year"])
    if scenario_col is None or path_col is None or year_col is None:
        return

    st.markdown("---")
    st.markdown("## EED Compliance Timeline & Gap")

    scenario_options = sorted(df[scenario_col].dropna().astype(str).unique().tolist())
    if not scenario_options:
        return
    scenario = st.selectbox("Select scenario", scenario_options, key="eed_timeline_scenario")

    path_options = sorted(
        df[df[scenario_col].astype(str) == scenario][path_col]
        .dropna().astype(str).unique().tolist()
    )
    if not path_options:
        return
    path = st.selectbox("Select EED path", path_options, key="eed_timeline_path")

    sub = df[
        (df[scenario_col].astype(str) == scenario)
        & (df[path_col].astype(str) == path)
    ].copy()
    sub["_year"] = pd.to_numeric(sub[year_col], errors="coerce")
    sub = sub.sort_values("_year")

    cols = {
        "Renewable Share": _find_column(sub, ["renewable_energy_share"]),
        "Waste Heat Share": _find_column(sub, ["waste_heat_share"]),
        "HECHP Share": _find_column(sub, ["hechp_share"]),
        "Combined Low Carbon Share": _find_column(sub, ["combined_low_carbon_share"]),
        "Default Qualifies": _find_column(sub, ["default_edhc_qualifies"]),
        "Alternative Qualifies": _find_column(sub, ["alternative_edhc_qualifies"]),
        "Overall EEDHC": _find_column(sub, ["overall_edhc_ok"]),
        "GHG Intensity": _find_column(sub, ["alternative_edhc_ghg_intensity"]),
        "GHG Threshold": _find_column(sub, ["alternative_edhc_threshold"]),
    }

    table = pd.DataFrame({"Effective Year": sub[year_col]})
    period_col = _find_column(sub, ["period_name"])
    if period_col:
        table["Period"] = sub[period_col].values

    for label, col in cols.items():
        if col:
            table[label] = sub[col].values

    if cols["GHG Intensity"] and cols["GHG Threshold"]:
        intensity = pd.to_numeric(sub[cols["GHG Intensity"]], errors="coerce")
        threshold = pd.to_numeric(sub[cols["GHG Threshold"]], errors="coerce")
        table["Alternative Gap (gCO₂/kWh)"] = intensity - threshold

    st.dataframe(table, use_container_width=True, hide_index=True)

    share_columns = [
        c for c in ["Renewable Share", "Waste Heat Share", "HECHP Share", "Combined Low Carbon Share"]
        if c in table.columns
    ]
    if share_columns:
        share_chart = table[["Effective Year"] + share_columns].copy()
        for c in share_columns:
            vals = pd.to_numeric(share_chart[c], errors="coerce")
            if vals.dropna().abs().max() <= 1.0:
                vals = vals * 100.0
            share_chart[c] = vals
        share_chart = share_chart.set_index("Effective Year")
        st.markdown("### EED Share Timeline (%)")
        st.line_chart(share_chart, use_container_width=True)

    ghg_cols = [c for c in ["GHG Intensity", "GHG Threshold"] if c in table.columns]
    if ghg_cols:
        ghg_chart = table[["Effective Year"] + ghg_cols].copy()
        for c in ghg_cols:
            ghg_chart[c] = pd.to_numeric(ghg_chart[c], errors="coerce")
        ghg_chart = ghg_chart.set_index("Effective Year")
        st.markdown("### Alternative Path GHG Intensity vs Threshold")
        st.line_chart(ghg_chart, use_container_width=True)


def render_lcoh_cost_breakdown(solver_excel: Path):
    df = load_solver_lcoh_results(solver_excel)
    if df.empty:
        return

    scenario_col = _find_column(df, ["scenario_id"])
    case_col = _find_column(df, ["case_type"])
    lcoh_col = _find_column(df, ["lcoh_eur_per_mwh_th"])
    if scenario_col is None or case_col is None or lcoh_col is None:
        return

    full = df[df[case_col].astype(str) == "full_scenario"].copy()
    if full.empty:
        return

    st.markdown("---")
    st.markdown("## LCOH Cost & Carbon Breakdown")

    scenarios = sorted(full[scenario_col].dropna().astype(str).unique().tolist())
    scenario = st.selectbox("Select scenario for LCOH breakdown", scenarios, key="lcoh_breakdown_scenario")
    row = full[full[scenario_col].astype(str) == scenario].iloc[0]

    crf_col = _find_column(full, ["lcoh_crf"])
    emission_cost_col = _find_column(full, ["pv_emission_cost_millioneur"])

    c1, c2, c3 = st.columns(3)
    c1.metric("LCOH", f"{_format_kpi_value(row.get(lcoh_col))} €/MWhth")

    emission_cost = pd.to_numeric(pd.Series([row.get(emission_cost_col)]) if emission_cost_col else pd.Series([None]), errors="coerce").iloc[0]
    c2.metric("PV Emission Cost", "—" if pd.isna(emission_cost) else f"{emission_cost:,.2f} M€")

    component_candidates = [
        ("PV CAPEX", ["pv_capex_millioneur"]),
        ("PV OPEX", ["pv_opex_millioneur"]),
        ("PV Emission Cost", ["pv_emission_cost_millioneur"]),
        ("PV Other Costs", ["pv_other_investment_lcoh_millioneur"]),
    ]
    gross_cost = 0.0
    breakdown_rows = []
    for label, candidates in component_candidates:
        col = _find_column(full, candidates)
        if not col:
            continue
        val = pd.to_numeric(pd.Series([row.get(col)]), errors="coerce").iloc[0]
        if pd.notna(val):
            breakdown_rows.append({"Component": label, "PV Cost (M€)": float(val)})
            if float(val) > 0:
                gross_cost += float(val)

    emission_share = None
    if pd.notna(emission_cost) and gross_cost > 0:
        emission_share = float(emission_cost) / gross_cost * 100.0
    c3.metric("Emission Cost Share", "—" if emission_share is None else f"{emission_share:.1f}%")

    residual_col = _find_column(full, ["pv_residual_value_millioneur"])
    if residual_col:
        residual = pd.to_numeric(pd.Series([row.get(residual_col)]), errors="coerce").iloc[0]
        if pd.notna(residual):
            breakdown_rows.append({"Component": "PV Residual Value", "PV Cost (M€)": -abs(float(residual))})

    if breakdown_rows:
        breakdown = pd.DataFrame(breakdown_rows).set_index("Component")
        st.markdown("### Present-Value Cost Components")
        st.bar_chart(breakdown, use_container_width=True)

    if crf_col and emission_cost_col:
        crf = pd.to_numeric(pd.Series([row.get(crf_col)]), errors="coerce").iloc[0]
        if pd.notna(crf) and pd.notna(emission_cost):
            st.caption(
                f"Annualized equivalent of PV emission cost using the solver CRF: "
                f"{float(emission_cost) * float(crf):,.3f} M€/year."
            )

    effect_col = _find_column(df, ["lcoh_effect_pct_relative_to_without_unit"])
    excluded_col = _find_column(df, ["excluded_unit_id"])
    if effect_col and excluded_col:
        impacts = df[
            (df[scenario_col].astype(str) == scenario)
            & (df[case_col].astype(str) == "exclude_unit")
        ][[excluded_col, effect_col]].copy()
        impacts[effect_col] = pd.to_numeric(impacts[effect_col], errors="coerce")
        impacts = impacts.dropna(subset=[effect_col]).sort_values(effect_col)
        if not impacts.empty:
            impacts = impacts.rename(
                columns={
                    excluded_col: "Excluded Unit",
                    effect_col: "LCOH Effect (%)",
                }
            )
            st.markdown("### Technology Impact on LCOH")
            st.caption("Effect of adding each excluded unit back into the full scenario, as calculated by the CBA/LCOH backend.")
            st.dataframe(impacts, use_container_width=True, hide_index=True)
            st.bar_chart(impacts.set_index("Excluded Unit"), use_container_width=True)


def flatten_cba_results(rows: List[Dict[str, Any]]) -> pd.DataFrame:
    flattened = []
    for row in rows or []:
        raw = row.get("raw_kpis", {}) or {}
        flattened.append({
            "TOPSIS Rank": row.get("topsis_rank"),
            "Scenario": row.get("scenario_id"),
            "Path": row.get("path_type"),
            "Period": row.get("period_name"),
            "Effective Year": row.get("effective_year"),
            "TOPSIS Score": row.get("topsis_score"),
            "Cumulative Rank": row.get("cumulative_topsis_rank"),
            "Cumulative TOPSIS Score": row.get("cumulative_topsis_score"),
            "Primary Energy Savings (GWh/year)": raw.get("primary_energy_savings_gwh_per_year"),
            "Renewable Generation (GWh/year)": raw.get("renewable_energy_generation_gwh_per_year"),
            "GHG Emissions (tCO₂eq/year)": raw.get("ghg_emissions_tco2eq_per_year"),
            "Investment (M€)": raw.get("investments_in_sustainable_energy_millioneur"),
            "Distance to Ideal": row.get("distance_to_ideal"),
            "Distance to Negative Ideal": row.get("distance_to_negative_ideal"),
        })
    return pd.DataFrame(flattened)


def render_cba_period_summary(summary: Dict[str, Any]):
    if not summary:
        return
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total scenarios", summary.get("n_total_scenarios", "—"))
    c2.metric("Eligible", summary.get("n_eligible_scenarios", "—"))
    c3.metric("EED-ineligible", len(summary.get("ineligible_scenarios", []) or []))
    c4.metric("Outside lifetime", len(summary.get("outside_lifetime_scenarios", []) or []))

    ineligible = summary.get("ineligible_scenarios", []) or []
    outside = summary.get("outside_lifetime_scenarios", []) or []
    if ineligible:
        st.caption("EED-ineligible: " + ", ".join(map(str, ineligible)))
    if outside:
        st.caption("Outside scenario lifetime: " + ", ".join(map(str, outside)))


def render_cba_configuration(cba_results: Dict[str, Any]):
    summary = cba_results.get("cba_summary", {}) or {}
    weights = summary.get("weights_used", {}) or {}
    if not weights:
        return

    labels = {
        "primary_energy_savings_gwh_per_year": "Primary Energy Savings",
        "renewable_energy_generation_gwh_per_year": "Renewable Generation",
        "ghg_emissions_tco2eq_per_year": "GHG Emissions",
        "investments_in_sustainable_energy_millioneur": "Investment",
    }
    with st.expander("TOPSIS Configuration", expanded=False):
        rows = [
            {"KPI": labels.get(k, k), "Normalized Weight": v, "Weight (%)": float(v) * 100.0}
            for k, v in weights.items()
        ]
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)
        st.caption(
            f"Ranking method: {summary.get('ranking_method', 'TOPSIS')} · "
            f"Normalization: {summary.get('normalization_method', '—')} · "
            "Higher TOPSIS score is better."
        )


def render_top_ranked_cba_profile(cba_results: Optional[Dict[str, Any]]):
    if not cba_results:
        return
    rankings = cba_results.get("rankings", {}) or {}
    if not rankings:
        return

    st.markdown("---")
    st.markdown("## Top-Ranked Scenario Profile")

    path_type = st.selectbox(
        "Select path for winner profile",
        list(rankings.keys()),
        key="winner_profile_path",
    )
    final = rankings[path_type].get("final_period_ranking", {}) or {}
    rows = final.get("scenario_results", []) or []
    if not rows:
        st.info("No eligible scenarios are available in the final period for this path.")
        return

    ranked = sorted(
        rows,
        key=lambda r: (
            r.get("topsis_rank") is None,
            r.get("topsis_rank") if r.get("topsis_rank") is not None else 10**9,
        ),
    )
    winner = ranked[0]
    runner = ranked[1] if len(ranked) > 1 else None

    c1, c2, c3 = st.columns(3)
    c1.metric("Winner", str(winner.get("scenario_id", "—")))
    c2.metric("TOPSIS Score", _format_kpi_value(winner.get("topsis_score"), 3))
    c3.metric("Cumulative Rank", winner.get("cumulative_topsis_rank", "—"))

    raw = winner.get("raw_kpis", {}) or {}
    weights = winner.get("weights", {}) or {}
    rows_out = []
    labels = {
        "primary_energy_savings_gwh_per_year": "Primary Energy Savings",
        "renewable_energy_generation_gwh_per_year": "Renewable Generation",
        "ghg_emissions_tco2eq_per_year": "GHG Emissions",
        "investments_in_sustainable_energy_millioneur": "Investment",
    }
    runner_raw = (runner.get("raw_kpis", {}) or {}) if runner else {}
    for key, label in labels.items():
        rows_out.append({
            "KPI": label,
            "Winner Value": raw.get(key),
            "Runner-up Value": runner_raw.get(key) if runner else None,
            "Weight (%)": float(weights.get(key, 0.0)) * 100.0 if key in weights else None,
        })
    st.dataframe(pd.DataFrame(rows_out), use_container_width=True, hide_index=True)
    st.caption(
        "TOPSIS uses all weighted normalized KPIs jointly; this table shows the winner's inputs "
        "without claiming that any single KPI alone caused the ranking."
    )



def load_milp_results_rows(excel_file: Path) -> tuple[Optional[pd.DataFrame], Optional[str]]:
    """
    Load MILP result rows from all usable sheets in the MILP Excel workbook.

    The function is intentionally flexible because different MILP exporters may
    name the main output sheet differently. It keeps sheets that contain at least
    one of the expected MILP planning columns and adds a Scenario Sheet column.
    """
    if not excel_file.exists():
        return None, "MILP Excel file not found."

    expected_columns = [
        "target_year",
        "unit_name",
        "system_type",
        "unit_kind",
        "capacity_added_for_cost_mw",
        "new_investment_millioneur",
        "cumulative_investment_millioneur",
        "build",
        "active",
        "path_type",
    ]
    excluded_sheet_keywords = ["summary", "readme", "metadata", "manifest"]

    try:
        workbook = pd.ExcelFile(excel_file)
    except Exception as exc:
        return None, f"Could not open MILP workbook: {exc}"

    frames: List[pd.DataFrame] = []
    for sheet in workbook.sheet_names:
        sheet_lower = str(sheet).strip().lower()
        if any(key in sheet_lower for key in excluded_sheet_keywords):
            continue
        try:
            df = pd.read_excel(excel_file, sheet_name=sheet)
        except Exception:
            continue
        if df.empty:
            continue
        df = df.dropna(how="all").copy()
        if df.empty:
            continue

        found_any = any(_find_column(df, [col]) is not None for col in expected_columns)
        if not found_any:
            continue

        df["Scenario Sheet"] = str(sheet)
        frames.append(df)

    if not frames:
        return None, "No usable MILP result sheets were found in the workbook."

    combined = pd.concat(frames, ignore_index=True)
    return combined, None


def prepare_milp_buildout_table(milp_df: pd.DataFrame) -> tuple[Optional[pd.DataFrame], Optional[str]]:
    """Return only rows where the MILP selected a new build or investment."""
    if milp_df is None or milp_df.empty:
        return None, "No MILP rows available."

    target_col = _find_column(milp_df, ["target_year", "effective_year", "assessment_year", "year", "period"])
    unit_col = _find_column(milp_df, ["unit_name", "name", "technology", "unit_id"])
    type_col = _find_column(milp_df, ["system_type", "unit_kind", "source_type", "technology_type"])
    kind_col = _find_column(milp_df, ["unit_kind", "system_type", "source_type"])
    cap_col = _find_column(milp_df, ["capacity_added_for_cost_mw", "added_capacity_mw", "capacity_added_mw", "new_capacity_mw", "capacity_mw"])
    current_capacity_col = _find_column(milp_df, ["capacity_mw", "current_capacity_mw", "installed_capacity_mw", "active_capacity_mw"])
    energy_injected_col = _find_column(milp_df, ["annual_energy_injected_mwh", "energy_injected_mwh", "injected_energy_mwh", "annual_heat_injected_mwh"])
    investment_col = _find_column(milp_df, ["new_investment_millioneur", "investment_millioneur", "capex_millioneur", "new_investment_million_eur"])
    cumulative_col = _find_column(milp_df, ["cumulative_investment_millioneur", "cumulative_investment_million_eur"])
    build_col = _find_column(milp_df, ["build", "is_built", "selected", "new_build"])
    path_col = _find_column(milp_df, ["path_type", "path", "compliance_path"])
    active_col = _find_column(milp_df, ["active"])

    missing = []
    if target_col is None:
        missing.append("target_year")
    if unit_col is None:
        missing.append("unit_name")
    if cap_col is None and investment_col is None and build_col is None:
        missing.append("capacity_added_for_cost_mw / new_investment_millioneur / build")
    if missing:
        return None, "Missing required MILP build-out columns: " + ", ".join(missing)

    df = milp_df.copy()
    if cap_col is not None:
        df["_capacity_added_mw"] = pd.to_numeric(df[cap_col], errors="coerce").fillna(0.0)
    else:
        df["_capacity_added_mw"] = 0.0

    if investment_col is not None:
        df["_new_investment_millioneur"] = pd.to_numeric(df[investment_col], errors="coerce").fillna(0.0)
    else:
        df["_new_investment_millioneur"] = 0.0

    if build_col is not None:
        df["_build_flag"] = pd.to_numeric(df[build_col], errors="coerce").fillna(0.0)
    else:
        df["_build_flag"] = 0.0

    if current_capacity_col is not None:
        df["_current_capacity_mw"] = pd.to_numeric(df[current_capacity_col], errors="coerce")
    else:
        df["_current_capacity_mw"] = pd.NA

    if energy_injected_col is not None:
        df["_annual_energy_injected_mwh"] = pd.to_numeric(df[energy_injected_col], errors="coerce")
    else:
        df["_annual_energy_injected_mwh"] = pd.NA

    build_df = df[
        (df["_build_flag"] > 0)
        | (df["_capacity_added_mw"].abs() > 1e-9)
        | (df["_new_investment_millioneur"].abs() > 1e-9)
    ].copy()

    if build_df.empty:
        return None, "No selected new-build rows found. Expected build = 1, positive added capacity, or positive new investment."

    build_df["Target Year"] = build_df[target_col]
    build_df["Unit Name"] = build_df[unit_col].astype(str)
    build_df["Unit Type"] = build_df[type_col].astype(str) if type_col is not None else "Unknown"
    build_df["Unit Kind"] = build_df[kind_col].astype(str) if kind_col is not None else build_df["Unit Type"]
    build_df["Added Capacity (MW)"] = build_df["_capacity_added_mw"]
    build_df["Current Capacity (MW)"] = build_df["_current_capacity_mw"]
    build_df["Annual Energy Injected (MWh/year)"] = build_df["_annual_energy_injected_mwh"]
    build_df["New Investment (million EUR)"] = build_df["_new_investment_millioneur"]
    build_df["Cumulative Investment (million EUR)"] = pd.to_numeric(build_df[cumulative_col], errors="coerce") if cumulative_col is not None else None
    build_df["Path Type"] = build_df[path_col].astype(str) if path_col is not None else "all"
    build_df["Active"] = build_df[active_col] if active_col is not None else None

    build_df["_year_sort"] = pd.to_numeric(build_df["Target Year"], errors="coerce")
    build_df = build_df.sort_values(["Path Type", "_year_sort", "Unit Name"], na_position="last")

    return build_df, None



def _sheet_name_by_keywords(workbook: pd.ExcelFile, keywords: List[str]) -> Optional[str]:
    """Return the first sheet whose name contains one of the requested keywords."""
    for sheet in workbook.sheet_names:
        sheet_lower = str(sheet).strip().lower()
        if any(keyword.lower() in sheet_lower for keyword in keywords):
            return sheet
    return None


def _latest_rows_by_path(df: pd.DataFrame) -> pd.DataFrame:
    """Return the latest available row for each MILP/EED path type."""
    if df is None or df.empty:
        return pd.DataFrame()

    work = df.dropna(how="all").copy()
    if work.empty:
        return pd.DataFrame()

    path_col = _find_column(work, ["path_type", "path", "compliance_path", "approach", "route"])
    period_col = _find_column(work, ["target_year", "effective_year", "assessment_year", "year", "period"])

    if path_col is None:
        work["_path_group"] = "all"
        path_col = "_path_group"

    if period_col is not None:
        work["_period_sort"] = pd.to_numeric(work[period_col], errors="coerce")
    else:
        work["_period_sort"] = range(len(work))

    latest_rows = []
    for _, group in work.groupby(path_col, dropna=False):
        group = group.copy()
        if group["_period_sort"].notna().any():
            latest = group.sort_values("_period_sort").iloc[-1]
        else:
            latest = group.iloc[-1]
        latest_rows.append(latest)

    latest_df = pd.DataFrame(latest_rows).drop(columns=["_path_group", "_period_sort"], errors="ignore")
    latest_df["Path Type"] = latest_df[path_col].fillna("all").astype(str)
    if period_col is not None:
        latest_df["Latest Period"] = latest_df[period_col]
    else:
        latest_df["Latest Period"] = "Latest available row"
    return latest_df


def load_latest_summary_kpis(excel_file: Path) -> tuple[Optional[pd.DataFrame], Optional[str]]:
    """Read the summary sheet and keep the latest KPI row for each path type."""
    if not excel_file.exists():
        return None, "MILP Excel file not found."

    try:
        workbook = pd.ExcelFile(excel_file)
    except Exception as exc:
        return None, f"Could not open MILP workbook for summary KPI extraction: {exc}"

    summary_sheet = _sheet_name_by_keywords(workbook, ["summary"])
    if summary_sheet is None:
        return None, "No summary sheet found for latest-period KPI extraction."

    try:
        summary_df = pd.read_excel(excel_file, sheet_name=summary_sheet)
    except Exception as exc:
        return None, f"Could not read summary sheet: {exc}"

    latest_df = _latest_rows_by_path(summary_df)
    if latest_df.empty:
        return None, "Summary sheet is empty."

    return latest_df, None


def load_latest_lcoh_values(excel_file: Path) -> tuple[Optional[pd.DataFrame], Optional[str]]:
    """Find an LCOH sheet/column and keep the latest LCOH row for each path type."""
    if not excel_file.exists():
        return None, "MILP Excel file not found."

    try:
        workbook = pd.ExcelFile(excel_file)
    except Exception as exc:
        return None, f"Could not open MILP workbook for LCOH extraction: {exc}"

    lcoh_candidates = [
        "lcoh",
        "lcoh_eur_per_mwh",
        "lcoh_euro_per_mwh",
        "lcoh_eur_mwh",
        "levelized_cost_of_heat",
        "levelised_cost_of_heat",
    ]

    preferred_sheets = [sheet for sheet in workbook.sheet_names if "lcoh" in str(sheet).lower()]
    search_sheets = preferred_sheets + [sheet for sheet in workbook.sheet_names if sheet not in preferred_sheets]

    for sheet in search_sheets:
        try:
            df = pd.read_excel(excel_file, sheet_name=sheet)
        except Exception:
            continue
        if df.empty:
            continue

        lcoh_col = _find_column(df, lcoh_candidates)
        if lcoh_col is None:
            continue

        latest_df = _latest_rows_by_path(df)
        if latest_df.empty:
            continue

        latest_df["LCOH"] = pd.to_numeric(latest_df[lcoh_col], errors="coerce")
        latest_df.attrs["source_sheet"] = str(sheet)
        latest_df.attrs["source_column"] = str(lcoh_col)
        return latest_df, None

    return None, "No LCOH sheet/column found. Expected a sheet or column containing LCOH."


def _value_for_path(latest_df: Optional[pd.DataFrame], path: str, candidates: List[str]) -> Optional[Any]:
    """Return a value from the latest-row table for the requested path and candidate columns."""
    if latest_df is None or latest_df.empty:
        return None

    path_text = str(path).lower()
    path_rows = latest_df[latest_df["Path Type"].astype(str).str.lower() == path_text]
    if path_rows.empty and path_text != "all":
        path_rows = latest_df[latest_df["Path Type"].astype(str).str.lower().str.contains(path_text, na=False)]
    if path_rows.empty:
        return None

    col = _find_column(latest_df, candidates)
    if col is None:
        return None
    return path_rows.iloc[0].get(col)


def _latest_period_for_path(latest_df: Optional[pd.DataFrame], path: str) -> str:
    """Return the latest period label for a requested path."""
    if latest_df is None or latest_df.empty or "Path Type" not in latest_df.columns:
        return "latest"

    path_text = str(path).lower()
    path_rows = latest_df[latest_df["Path Type"].astype(str).str.lower() == path_text]
    if path_rows.empty and path_text != "all":
        path_rows = latest_df[latest_df["Path Type"].astype(str).str.lower().str.contains(path_text, na=False)]
    if path_rows.empty:
        return "latest"
    return str(path_rows.iloc[0].get("Latest Period", "latest"))


def _render_path_value_lines(
    latest_df: Optional[pd.DataFrame],
    selected_paths: List[str],
    candidates: List[str],
    unit: str,
    decimals: int = 2,
) -> str:
    """Build compact HTML lines with one latest-period value per selected path."""
    lines = []
    for path in selected_paths:
        value = _value_for_path(latest_df, path, candidates)
        if value is None:
            lines.append(f"<div><b>{path}</b>: —</div>")
        else:
            period = _latest_period_for_path(latest_df, path)
            lines.append(f"<div><b>{path}</b>: {_format_kpi_value(value, decimals)} {unit}<br><span style='font-size:11px;color:#64748b;'>latest period: {period}</span></div>")
    return "".join(lines) if lines else "—"


def render_milp_latest_kpi_snapshot(excel_file: Path, selected_paths: List[str]):
    """Render LCOH and latest-period summary KPIs for the selected MILP paths."""
    lcoh_df, _ = load_latest_lcoh_values(excel_file)
    summary_df, _ = load_latest_summary_kpis(excel_file)

    lcoh_html = _render_path_value_lines(lcoh_df, selected_paths, ["LCOH"], "€/MWh", decimals=2)
    pes_html = _render_path_value_lines(
        summary_df,
        selected_paths,
        ["primary_energy_savings_gwh_per_year", "primary_energy_savings", "primary_energy_savings_gwh"],
        "GWh/year",
        decimals=2,
    )
    res_html = _render_path_value_lines(
        summary_df,
        selected_paths,
        ["renewable_energy_generation_gwh_per_year", "renewable_generation_gwh_per_year", "renewable_energy_generation_gwh"],
        "GWh/year",
        decimals=2,
    )
    ghg_html = _render_path_value_lines(
        summary_df,
        selected_paths,
        ["ghg_emissions_tco2eq_per_year", "ghg_emissions", "ghg_emissions_tco2eq"],
        "tCO₂eq/year",
        decimals=2,
    )

    c1, c2 = st.columns(2)
    with c1:
        st.markdown(
            f"""
            <div class="kpi-summary-card">
                <div class="kpi-scenario-title">LCOH</div>
                <div class="status-muted">Read from the LCOH sheet/column, latest period per path.</div>
                <div class="kpi-row"><div class="kpi-label">Levelized Cost of Heat</div><div class="kpi-value">{lcoh_html}</div></div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""
            <div class="kpi-summary-card">
                <div class="kpi-scenario-title">Latest Summary KPIs</div>
                <div class="status-muted">Read from summary sheet, latest period per path.</div>
                <div class="kpi-row"><div class="kpi-label">Primary Energy Savings</div><div class="kpi-value">{pes_html}</div></div>
                <div class="kpi-row"><div class="kpi-label">Renewable Energy Generation</div><div class="kpi-value">{res_html}</div></div>
                <div class="kpi-row"><div class="kpi-label">GHG Emissions</div><div class="kpi-value">{ghg_html}</div></div>
            </div>
            """,
            unsafe_allow_html=True,
        )

def render_milp_buildout_dashboard(excel_file: Path):
    """Render a graphical dashboard for selected MILP capacity and investment decisions."""
    milp_df, error = load_milp_results_rows(excel_file)
    if error:
        st.info(error)
        return

    build_df, build_error = prepare_milp_buildout_table(milp_df)
    st.markdown("---")
    st.markdown("## MILP Build-Out Dashboard")
    st.caption("Graphical view of which units are added in each period, with capacity, investment, and unit type.")

    if build_error:
        st.info(build_error)
        return
    if build_df is None or build_df.empty:
        st.info("No MILP build-out data available.")
        return

    path_options = sorted([str(v) for v in build_df["Path Type"].dropna().unique().tolist()])
    selected_paths = st.multiselect(
        "Select MILP path type",
        path_options,
        default=path_options,
        key="milp_buildout_path_filter",
    )
    filtered = build_df[build_df["Path Type"].astype(str).isin(selected_paths)].copy()

    type_options = sorted([str(v) for v in filtered["Unit Type"].dropna().unique().tolist()])
    selected_types = st.multiselect(
        "Select unit type",
        type_options,
        default=type_options,
        key="milp_buildout_type_filter",
    )
    filtered = filtered[filtered["Unit Type"].astype(str).isin(selected_types)].copy()

    if filtered.empty:
        st.warning("No build-out rows match the selected filters.")
        return

    total_capacity = filtered["Added Capacity (MW)"].sum()
    total_investment = filtered["New Investment (million EUR)"].sum()

    k1, k2 = st.columns(2)
    k1.metric("Added Capacity", f"{total_capacity:,.2f} MW")
    k2.metric("New Investment", f"{total_investment:,.2f} M€")

    render_milp_latest_kpi_snapshot(excel_file, selected_paths)

    st.markdown("### Build-Out Timeline")
    years = filtered.sort_values("_year_sort")["Target Year"].dropna().unique().tolist()
    for start in range(0, len(years), 3):
        cols = st.columns(3)
        for col, year in zip(cols, years[start:start + 3]):
            period_rows = filtered[filtered["Target Year"] == year]
            items_html = ""
            for _, row in period_rows.iterrows():
                items_html += f"""
                <div class="milp-unit-item">
                    <div class="milp-unit-name">{row.get('Unit Name', 'Unit')}</div>
                    <div class="milp-unit-meta">
                        <span class="milp-pill">{row.get('Unit Type', 'Unknown')}</span>
                        <span class="milp-pill">{row.get('Path Type', '')}</span><br>
                        Added capacity: <b>{_format_kpi_value(row.get('Added Capacity (MW)'))} MW</b><br>
                        Current capacity: <b>{_format_kpi_value(row.get('Current Capacity (MW)'))} MW</b><br>
                        Energy injected: <b>{_format_kpi_value(row.get('Annual Energy Injected (MWh/year)'))} MWh/year</b><br>
                        New investment: <b>{_format_kpi_value(row.get('New Investment (million EUR)'))} M€</b>
                    </div>
                </div>
                """
            with col:
                st.markdown(
                    f"""
                    <div class="milp-build-card">
                        <div class="milp-year-title">{year}</div>
                        {items_html}
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

    st.markdown("### Added Capacity by Period and Unit Type")
    capacity_pivot = filtered.pivot_table(
        index="Target Year",
        columns="Unit Type",
        values="Added Capacity (MW)",
        aggfunc="sum",
        fill_value=0,
    ).sort_index()
    st.bar_chart(capacity_pivot, use_container_width=True)

    st.markdown("### New Investment by Period")
    investment_pivot = filtered.pivot_table(
        index="Target Year",
        columns="Unit Type",
        values="New Investment (million EUR)",
        aggfunc="sum",
        fill_value=0,
    ).sort_index()
    st.bar_chart(investment_pivot, use_container_width=True)

    st.markdown("### Unit-Level Bubble Timeline")
    try:
        import plotly.express as px

        plot_df = filtered.copy()
        plot_df["Bubble Size"] = plot_df["Added Capacity (MW)"].abs()
        if plot_df["Bubble Size"].max() <= 0:
            plot_df["Bubble Size"] = plot_df["New Investment (million EUR)"].abs()
        if plot_df["Bubble Size"].max() <= 0:
            plot_df["Bubble Size"] = 1.0

        fig = px.scatter(
            plot_df,
            x="Target Year",
            y="Unit Name",
            size="Bubble Size",
            color="Unit Type",
            hover_data={
                "Path Type": True,
                "Added Capacity (MW)": ":.2f",
                "Current Capacity (MW)": ":.2f",
                "Annual Energy Injected (MWh/year)": ":.2f",
                "New Investment (million EUR)": ":.2f",
                "Unit Kind": True,
                "Bubble Size": False,
            },
            size_max=42,
            title="MILP-selected unit additions by period",
        )
        fig.update_layout(height=max(420, 32 * filtered["Unit Name"].nunique()))
        st.plotly_chart(fig, use_container_width=True)
    except Exception:
        st.info("Install plotly to enable the interactive bubble timeline. The bar charts and timeline cards are still available.")

    st.markdown("### Build-Out Decision Table")
    display_cols = [
        "Path Type",
        "Target Year",
        "Unit Name",
        "Unit Type",
        "Unit Kind",
        "Added Capacity (MW)",
        "Current Capacity (MW)",
        "Annual Energy Injected (MWh/year)",
        "New Investment (million EUR)",
        "Cumulative Investment (million EUR)",
        "Scenario Sheet",
    ]
    display_cols = [c for c in display_cols if c in filtered.columns]
    st.dataframe(filtered[display_cols], use_container_width=True)


def collect_export_files() -> List[Path]:
    candidates: List[Path] = []
    project_dir = get_active_project_dir()

    if st.session_state.uploaded_temp_path:
        candidates.append(Path(st.session_state.uploaded_temp_path))
    if st.session_state.tech_library_file:
        candidates.append(Path(st.session_state.tech_library_file))
    if st.session_state.solver_excel_file:
        candidates.append(Path(st.session_state.solver_excel_file))
    if st.session_state.get("cba_excel_file"):
        candidates.append(Path(st.session_state.cba_excel_file))
    if st.session_state.milp_excel_file:
        candidates.append(Path(st.session_state.milp_excel_file))

    if project_dir is not None:
        solver_json = project_output_path(project_dir, "solver_results", "solver_results.json")
        if solver_json.exists():
            candidates.append(solver_json)

        report_root = project_folder(project_dir, "report_figures")
        if report_root.exists():
            candidates.extend(report_root.rglob("*.png"))
            candidates.extend(report_root.rglob("*.xlsx"))

        cba_root = project_folder(project_dir, "cba_results")
        if cba_root.exists():
            candidates.extend(cba_root.rglob("*.xlsx"))
            candidates.extend(cba_root.rglob("*.json"))

        milp_root = project_folder(project_dir, "milp_results")
        if milp_root.exists():
            candidates.extend(milp_root.rglob("*.png"))
            candidates.extend(milp_root.rglob("*.xlsx"))
    else:
        # Fallback for non-project debug runs.
        for file_path in [app_root() / "solver_results.json", app_root() / "milp_results.xlsx"]:
            candidates.append(file_path)

    if st.session_state.milp_figure_files:
        candidates.extend(Path(f) for f in st.session_state.milp_figure_files)

    unique: Dict[str, Path] = {}
    for file_path in candidates:
        if file_path.exists() and file_path.is_file():
            unique[str(file_path.resolve())] = file_path
    return list(unique.values())


def build_export_manifest(files: List[Path]) -> Dict[str, Any]:
    return {
        "tool": "AEE INTEC DHC Techno-Economic Analysis Tool",
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "input_file": Path(st.session_state.uploaded_temp_path).name if st.session_state.uploaded_temp_path else None,
        "workflow_status": {
            "technology_check": file_ready(st.session_state.tech_library_file),
            "kpi_results": file_ready(st.session_state.solver_excel_file),
            "report_results": st.session_state.report_results is not None,
            "cba_results": st.session_state.cba_results is not None,
            "milp_results": file_ready(st.session_state.milp_excel_file),
            "milp_figures": file_ready(st.session_state.milp_figure_files),
        },
        "files": [
            {
                "name": file_path.name,
                "relative_path": str(file_path),
                "size_bytes": file_path.stat().st_size,
                "suffix": file_path.suffix,
            }
            for file_path in files
        ],
    }


def create_html_report(manifest: Dict[str, Any], files: List[Path], output_html: Optional[Path] = None) -> Path:
    aee_logo = image_to_base64(LOGO_AEE)
    fh_logo = image_to_base64(LOGO_FH)
    enable_logo = image_to_base64(LOGO_ENABLE)

    logo_html = "".join(
        f'<img src="{logo}" style="max-height:70px; max-width:210px; object-fit:contain; margin:8px 18px;">'
        for logo in [aee_logo, fh_logo, enable_logo]
        if logo
    )

    rows = "\n".join(
        f"<tr><td>{item['name']}</td><td>{item['suffix']}</td><td>{item['size_bytes']:,}</td><td>{item['relative_path']}</td></tr>"
        for item in manifest["files"]
    )

    status_rows = "\n".join(
        f"<tr><td>{key.replace('_', ' ').title()}</td><td>{'Ready' if value else 'Not run'}</td></tr>"
        for key, value in manifest["workflow_status"].items()
    )

    figure_html_parts = []
    for fig in [f for f in files if f.suffix.lower() in {".png", ".jpg", ".jpeg"}][:12]:
        src = image_to_base64(fig)
        if src:
            figure_html_parts.append(
                f"<div class='figure-card'><h4>{fig.name}</h4><img src='{src}'></div>"
            )
    figures_html = "\n".join(figure_html_parts)

    html = f"""
<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<title>DHC Tool Export Report</title>
<style>
body {{ font-family: Arial, sans-serif; margin: 36px; color: #1f2937; }}
.header {{ background: #0B1F3A; color: white; padding: 28px; border-radius: 18px; }}
.logos {{ text-align: center; margin-bottom: 22px; }}
h1 {{ margin: 0 0 8px 0; }}
h2 {{ color: #0B1F3A; border-bottom: 2px solid #e5e7eb; padding-bottom: 8px; margin-top: 30px; }}
table {{ width: 100%; border-collapse: collapse; margin-top: 12px; }}
th, td {{ border: 1px solid #e5e7eb; padding: 10px; text-align: left; font-size: 13px; }}
th {{ background: #f3f4f6; }}
.figure-grid {{ display: grid; grid-template-columns: repeat(2, 1fr); gap: 18px; }}
.figure-card {{ border: 1px solid #e5e7eb; border-radius: 14px; padding: 12px; page-break-inside: avoid; }}
.figure-card img {{ width: 100%; max-height: 420px; object-fit: contain; }}
.note {{ color: #6b7280; font-size: 13px; }}
@media print {{ body {{ margin: 18mm; }} .no-print {{ display: none; }} }}

</style>
</head>
<body>
<div class="logos">{logo_html}</div>
<div class="header">
<h1>AEE INTEC DHC Techno-Economic Analysis Tool</h1>
<p>Export Report | Generated at {manifest['generated_at']}</p>
<p>Developed for strategic investment planning and evaluation within the ENABLE DHC project framework.</p>
</div>

<h2>Workflow Status</h2>
<table><tr><th>Module</th><th>Status</th></tr>{status_rows}</table>

<h2>Exported Files</h2>
<table><tr><th>File</th><th>Type</th><th>Size bytes</th><th>Path</th></tr>{rows}</table>

<h2>Figure Preview</h2>
<div class="figure-grid">{figures_html}</div>

<p class="note">This report is prepared for print or browser-based Save as PDF. Use the exported ZIP package for full supporting files.</p>
</body>
</html>
"""
    if output_html is None:
        output_html = get_export_paths()[2]
    output_html.parent.mkdir(parents=True, exist_ok=True)
    output_html.write_text(html, encoding="utf-8")
    return output_html


def create_export_package() -> Dict[str, Any]:
    export_dir, manifest_path, html_path, zip_path = get_export_paths()
    export_dir.mkdir(parents=True, exist_ok=True)

    files = collect_export_files()
    manifest = build_export_manifest(files)

    manifest_path.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    html_report = create_html_report(manifest, files, output_html=html_path)

    export_files = files + [manifest_path, html_report]

    if zip_path.exists():
        zip_path.unlink()

    project_dir = get_active_project_dir()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for file_path in export_files:
            if file_path.exists():
                if project_dir is not None:
                    try:
                        arcname = str(file_path.relative_to(project_dir))
                    except Exception:
                        arcname = file_path.name
                else:
                    arcname = file_path.name
                zf.write(file_path, arcname=arcname)

    st.session_state.export_manifest_file = str(manifest_path)
    st.session_state.export_html_report = str(html_path)
    st.session_state.export_zip_file = str(zip_path)
    return manifest


def render_export_downloads():
    st.markdown("### Centralized Downloads")
    c1, c2, c3 = st.columns(3)

    zip_path = Path(st.session_state.export_zip_file) if st.session_state.get("export_zip_file") else get_export_paths()[3]
    manifest_path = Path(st.session_state.export_manifest_file) if st.session_state.get("export_manifest_file") else get_export_paths()[1]
    html_path = Path(st.session_state.export_html_report) if st.session_state.get("export_html_report") else get_export_paths()[2]

    with c1:
        if zip_path.exists():
            with open(zip_path, "rb") as f:
                st.download_button(
                    "Download ZIP Package",
                    f,
                    file_name=zip_path.name,
                    mime="application/zip",
                    use_container_width=True,
                )
        else:
            st.info("ZIP package not created yet.")

    with c2:
        if manifest_path.exists():
            with open(manifest_path, "rb") as f:
                st.download_button(
                    "Download export_manifest.json",
                    f,
                    file_name=manifest_path.name,
                    mime="application/json",
                    use_container_width=True,
                )
        else:
            st.info("Manifest not created yet.")

    with c3:
        if html_path.exists():
            with open(html_path, "rb") as f:
                st.download_button(
                    "Download HTML Report",
                    f,
                    file_name=html_path.name,
                    mime="text/html",
                    use_container_width=True,
                )
        else:
            st.info("HTML report not created yet.")


def render_about_page():
    st.markdown(
        f"""
        <div class="logo-strip">
            {f'<img src="{image_to_base64(LOGO_AEE)}">' if image_to_base64(LOGO_AEE) else ''}
            {f'<img src="{image_to_base64(LOGO_FH)}">' if image_to_base64(LOGO_FH) else ''}
            {f'<img src="{image_to_base64(LOGO_ENABLE)}">' if image_to_base64(LOGO_ENABLE) else ''}
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="about-header">
            <div class="about-title">About This Tool</div>
            <div class="about-subtitle">Developed at AEE INTEC – Cities and Networks Department</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        """
        <div class="card">
            <div class="card-text">
            This tool was developed within the framework of the ENABLE DHC project to support
            strategic investment planning, techno-economic assessment, KPI evaluation, EED compliance
            analysis, reporting, and optimization of district heating and cooling systems.
            <br><br>
            The platform integrates scenario analysis, cost-benefit assessment, multi-period MILP
            optimization, and structured export/reporting workflows for early-stage energy transition planning.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="section-title">Department Head</div>', unsafe_allow_html=True)
    _, col, _ = st.columns([1, 2, 1])
    with col:
        st.markdown('<div class="profile-card">', unsafe_allow_html=True)
        img = resource_path("ingo_leusbrock.jpg")
        if img.exists():
            st.image(str(img), width=220)
        st.markdown(
            '<div class="profile-name">DI Dr. Ingo Leusbrock</div><div class="profile-role">Head of Department – Cities and Networks</div>',
            unsafe_allow_html=True,
        )
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-title">Scientific Supervisors</div>', unsafe_allow_html=True)
    sup1, sup2 = st.columns(2)
    with sup1:
        st.markdown('<div class="profile-card">', unsafe_allow_html=True)
        img = resource_path("stefan_retschitzegger.jpg")
        if img.exists():
            st.image(str(img), width=220)
        st.markdown(
            '<div class="profile-name">DI Dr.-Techn. Stefan Retschitzegger</div><div class="profile-role">Scientific Supervisor</div>',
            unsafe_allow_html=True,
        )
        st.markdown('</div>', unsafe_allow_html=True)
    with sup2:
        st.markdown('<div class="profile-card">', unsafe_allow_html=True)
        img = resource_path("hakan_tol.jpg")
        if img.exists():
            st.image(str(img), width=220)
        st.markdown(
            '<div class="profile-name">Dr. Hakan Ibrahim Tol</div><div class="profile-role">Scientific Supervisor</div>',
            unsafe_allow_html=True,
        )
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-title">Academic Thesis Affiliation</div>', unsafe_allow_html=True)
    thesis_col1, thesis_col2 = st.columns([1, 2])
    with thesis_col1:
        if LOGO_FH.exists():
            st.image(str(LOGO_FH), width=260)
    with thesis_col2:
        st.markdown('<div class="profile-card">', unsafe_allow_html=True)
        img = resource_path("wilhelm_suessenbacher.jpg")
        if img.exists():
            st.image(str(img), width=220)
        st.markdown(
            '<div class="profile-name">FH-Prof. Dipl.-Ing. Dr. Wilhelm Süßenbacher</div><div class="profile-role">MSc Thesis Supervisor<br>University of Applied Sciences Upper Austria</div>',
            unsafe_allow_html=True,
        )
        st.markdown('</div>', unsafe_allow_html=True)

    st.markdown('<div class="section-title">Tool Developer</div>', unsafe_allow_html=True)
    _, dev, _ = st.columns([1, 2, 1])
    with dev:
        st.markdown('<div class="profile-card">', unsafe_allow_html=True)
        img = resource_path("mehrdad_arastounia.jpg")
        if img.exists():
            st.image(str(img), width=230)
        st.markdown(
            '<div class="profile-name">M.Sc. Mehrdad Arastounia</div><div class="profile-role">Tool Developer</div>',
            unsafe_allow_html=True,
        )
        st.markdown('</div>', unsafe_allow_html=True)

    st.info("Developed for research and strategic planning purposes within the ENABLE DHC project framework.")


# =========================================================
# Session state
# =========================================================
for key in [
    "cba_results",
    "cba_excel_file",
    "solver_excel_file",
    "report_results",
    "tech_library_file",
    "uploaded_temp_path",
    "milp_excel_file",
    "milp_figure_files",
    "export_manifest_file",
    "export_html_report",
    "export_zip_file",
    "current_project_name",
    "current_project_dir",
]:
    if key not in st.session_state:
        st.session_state[key] = None


render_startup_splash_once(duration_seconds=3.0)


# =========================================================
# Sidebar navigation and upload
# =========================================================
if LOGO_AEE.exists():
    st.sidebar.image(str(LOGO_AEE), width=150)

project_dir = render_project_sidebar()

page = st.sidebar.radio(
    "Navigation",
    [
        "Overview",
        "Smart Input",
        "Scenario Analysis",
        "Optimization Pathways",
        "Export Center",
        "About",
    ],
)

st.sidebar.markdown("---")
st.sidebar.markdown("### Input Workbook")
uploaded_file = st.sidebar.file_uploader("Upload Input Excel File", type=["xlsx", "xlsm", "xltx", "xltm"])

if uploaded_file is not None:
    saved_input = save_uploaded_input(uploaded_file, project_dir)
    st.session_state.uploaded_temp_path = str(saved_input)
    st.sidebar.success(f"Input saved to project: {saved_input.name}")

render_status_panel(location="sidebar")


# =========================================================
# Overview page
# =========================================================
if page == "Overview":
    logo_col, text_col = st.columns([1, 5])
    with logo_col:
        if LOGO_AEE.exists():
            st.image(str(LOGO_AEE), width=145)
    with text_col:
        st.markdown(
            """
            <div class="hero-box">
                <div class="hero-title">AEE INTEC DHC Techno-Economic Analysis Tool</div>
                <div class="hero-subtitle">
                    Strategic investment planning, scenario evaluation, EED compliance assessment,
                    and export-ready reporting for district heating and cooling transition pathways.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown(
        """
        <div class="card">
            <div class="card-title">Purpose of the Tool</div>
            <div class="card-text">
            This platform supports early-stage DHC planning by connecting smart input preparation,
            techno-economic scenario analysis, MILP/EED optimization, and centralized export/reporting.
            It is designed for transparent comparison of modernization pathways and decision-support
            communication within the ENABLE DHC project framework.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    render_status_panel(location="main")
    render_workflow_diagram()



# =========================================================
# Smart Input page
# =========================================================
elif page == "Smart Input":
    st.markdown('<div class="hero-box"><div class="hero-title">Smart Input</div><div class="hero-subtitle">Data Preparation & Smart Input Assistance</div></div>', unsafe_allow_html=True)

    if st.session_state.uploaded_temp_path is None:
        st.warning("Please upload an input Excel file in the sidebar first.")
    else:
        st.markdown('<div class="card">', unsafe_allow_html=True)
        st.markdown('<div class="card-title">Technology Library Check</div>', unsafe_allow_html=True)
        st.markdown(
            '<div class="card-text">Fill missing technology parameters from the technology library, including lifetime, CAPEX, fixed O&amp;M, variable O&amp;M, efficiency, and emission factors. Existing user-entered values are preserved; only empty destination cells are filled.</div>',
            unsafe_allow_html=True,
        )
        st.markdown('</div>', unsafe_allow_html=True)

        if st.button("Run Technology Check", use_container_width=True):
            loading = show_processing("Running Technology Library Check...")
            try:
                analysis_input = get_analysis_input()
                source_path = TECHNOLOGY_SOURCE_FILE if TECHNOLOGY_SOURCE_FILE.exists() else resolve_source_path(analysis_input, None)
                output_file = project_output_path(project_dir, "checked_inputs", "Input_case_library_checked.xlsx")
                output_path = update_workbook(
                    input_path=analysis_input,
                    source_path=source_path,
                    output_path=output_file,
                )
                st.session_state.tech_library_file = str(output_path)
                st.success("Technology Library Check completed successfully.")
                st.info(
                    "Download the checked workbook, review and save it in Excel, then upload the saved workbook again as the input file before running the Scenario Analysis or Optimization modules."
                )
            except Exception as e:
                st.session_state.tech_library_file = None
                st.error(f"Technology Library error: {e}")
            finally:
                loading.empty()

        if st.session_state.tech_library_file is not None:
            display_excel_result(Path(st.session_state.tech_library_file), "Technology Library Check Results", "Download Technology Library Check Excel")


# =========================================================
# Scenario Analysis page
# =========================================================
elif page == "Scenario Analysis":
    st.markdown(
        '<div class="hero-box"><div class="hero-title">Techno-Economic Scenario Analysis</div>'
        '<div class="hero-subtitle">KPI calculation, EED compliance, LCOH, report figures, and TOPSIS scenario ranking.</div></div>',
        unsafe_allow_html=True,
    )

    if st.session_state.uploaded_temp_path is None:
        st.warning("Please upload an input Excel file in the sidebar first.")
    else:
        current_input = get_analysis_input()

        # Input-side presentation: these appear even before running the solver when data exist.
        render_market_assumptions_dashboard(current_input)
        render_technology_economics_dashboard(current_input)

        col1, col2, col3 = st.columns(3)
        with col1:
            st.markdown(
                '<div class="workflow-card"><div class="workflow-title">📊 KPI Engine</div>'
                '<div class="workflow-text">Calculate scenario KPIs, EED compliance, and LCOH.</div></div>',
                unsafe_allow_html=True,
            )
            kpi_btn = st.button("Calculate KPIs", use_container_width=True)

        with col2:
            st.markdown(
                '<div class="workflow-card"><div class="workflow-title">📄 Report Engine</div>'
                '<div class="workflow-text">Generate KPI trends, scenario profiles, LCOH figures, and source tables.</div></div>',
                unsafe_allow_html=True,
            )
            report_btn = st.button("Generate Report Figures", use_container_width=True)

        with col3:
            st.markdown(
                '<div class="workflow-card"><div class="workflow-title">🏆 CBA Engine</div>'
                '<div class="workflow-text">Rank EED-eligible scenarios with TOPSIS using energy savings, renewables, GHG emissions, investment, and workbook KPI weights.</div></div>',
                unsafe_allow_html=True,
            )
            cba_btn = st.button("Run CBA", use_container_width=True)

        if kpi_btn:
            loading = show_processing("Calculating KPIs...")
            try:
                analysis_input = get_analysis_input()
                output_file = project_output_path(project_dir, "solver_results", "solver_results.xlsx")
                st.session_state.solver_excel_file = export_solver_results_excel(
                    analysis_input,
                    output_excel_path=output_file,
                )
                st.success(f"KPI calculation completed successfully using: {analysis_input.name}")
            except Exception as e:
                st.session_state.solver_excel_file = None
                st.error(f"KPI calculation error: {e}")
            finally:
                loading.empty()

        if report_btn:
            loading = show_processing("Generating report figures...")
            try:
                if st.session_state.solver_excel_file is None or not Path(st.session_state.solver_excel_file).exists():
                    st.session_state.report_results = None
                    st.warning("Please calculate KPIs first. Report generation needs solver_results.xlsx.")
                else:
                    analysis_input = Path(st.session_state.solver_excel_file)
                    output_dir = project_folder(project_dir, "report_figures")
                    st.session_state.report_results = export_all_report_figures(
                        solver_results_excel=analysis_input,
                        output_dir=output_dir,
                    )
                    st.success(f"Report generated successfully using: {analysis_input.name}")
            except Exception as e:
                st.session_state.report_results = None
                st.error(f"Report generation error: {e}")
            finally:
                loading.empty()

        if cba_btn:
            loading = show_processing("Running cost-benefit analysis...")
            try:
                analysis_input = get_analysis_input()
                cba_excel_output = project_output_path(project_dir, "cba_results", "cba_results.xlsx")
                st.session_state.cba_results = build_cba_results(analysis_input)
                st.session_state.cba_excel_file = export_cba_results_excel(
                    filepath=analysis_input,
                    output_excel_path=cba_excel_output,
                )
                st.success(f"CBA calculation completed successfully using: {analysis_input.name}")
            except Exception as e:
                st.session_state.cba_results = None
                st.session_state.cba_excel_file = None
                st.error(f"CBA error: {e}")
            finally:
                loading.empty()

        if st.session_state.solver_excel_file is not None:
            solver_file = Path(st.session_state.solver_excel_file)
            if solver_file.exists():
                render_kpi_summary_dashboard(solver_file)
                render_eed_compliance_visualizer(solver_file)
                render_scenario_comparison_dashboard(
                    solver_file,
                    st.session_state.cba_results,
                )
                render_eed_timeline_and_gap(solver_file)
                render_lcoh_cost_breakdown(solver_file)
                display_excel_result(
                    solver_file,
                    "KPI Results",
                    "Download KPI Excel File",
                    preferred_sheet="all_period_results",
                )

        if st.session_state.report_results is not None:
            display_report_outputs()

        if st.session_state.cba_results is not None:
            st.markdown("---")
            st.subheader("CBA Results")
            try:
                cba_results = st.session_state.cba_results
                render_cba_configuration(cba_results)

                rankings = cba_results.get("rankings", {})
                if rankings:
                    path_type = st.selectbox(
                        "Select CBA path",
                        list(rankings.keys()),
                        key="cba_path_select",
                    )
                    path_results = rankings[path_type]

                    final = path_results.get("final_period_ranking", {}) or {}
                    final_summary = final.get("summary", {}) or {}
                    final_year = final_summary.get("effective_year")
                    title = "### Final Available Period Ranking"
                    if final_year is not None:
                        title += f" — {final_year}"
                    title += f" ({path_type})"
                    st.markdown(title)
                    render_cba_period_summary(final_summary)

                    final_df = flatten_cba_results(final.get("scenario_results", []) or [])
                    if not final_df.empty:
                        st.dataframe(final_df, use_container_width=True, hide_index=True)
                    else:
                        st.info("No eligible scenarios are available for the final period.")

                    period_rankings = path_results.get("period_rankings", {}) or {}
                    st.markdown("### Period Rankings")
                    if period_rankings:
                        period_keys = list(period_rankings.keys())
                        labels = []
                        for key in period_keys:
                            payload = period_rankings[key]
                            summary = payload.get("summary", {}) or {}
                            year = summary.get("effective_year")
                            period_name = summary.get("period_name", key)
                            labels.append(f"{period_name} — {year}" if year is not None else str(period_name))
                        label_to_key = dict(zip(labels, period_keys))
                        selected_label = st.selectbox(
                            "Select period",
                            labels,
                            key="cba_period_select",
                        )
                        period_data = period_rankings[label_to_key[selected_label]]
                        render_cba_period_summary(period_data.get("summary", {}) or {})
                        period_df = flatten_cba_results(period_data.get("scenario_results", []) or [])
                        if not period_df.empty:
                            st.dataframe(period_df, use_container_width=True, hide_index=True)
                        else:
                            st.info("No eligible scenarios are available for this period.")
                    else:
                        st.info("No CBA periods are available for this path.")
                else:
                    st.warning("No CBA rankings found.")
            except Exception as e:
                st.error(f"Could not display CBA results: {e}")

            render_top_ranked_cba_profile(st.session_state.cba_results)

            if st.session_state.get("cba_excel_file") and Path(st.session_state.cba_excel_file).exists():
                display_excel_result(
                    Path(st.session_state.cba_excel_file),
                    "CBA Results Excel",
                    "Download CBA Results Excel",
                    preferred_sheet="all_rankings",
                )


# =========================================================
# Optimization Pathways page
# =========================================================
elif page == "Optimization Pathways":
    st.markdown('<div class="hero-box"><div class="hero-title">Optimization Pathways</div><div class="hero-subtitle">Generate optimized EED-compliant DHC transition pathways using multi-period MILP optimization.</div></div>', unsafe_allow_html=True)

    if st.session_state.uploaded_temp_path is None:
        st.warning("Please upload an input Excel file in the sidebar first.")
    else:
        col1, col2 = st.columns(2)
        with col1:
            st.markdown('<div class="workflow-card"><div class="workflow-title">🧮 MILP/EED Optimization</div><div class="workflow-text">Optimize EED-compliant DHC pathways using multi-period MILP.</div></div>', unsafe_allow_html=True)
            milp_btn = st.button("Run MILP Optimization", use_container_width=True)
        with col2:
            st.markdown('<div class="workflow-card"><div class="workflow-title">📈 MILP Figures</div><div class="workflow-text">Generate capacity mix and KPI trend figures from MILP results.</div></div>', unsafe_allow_html=True)
            milp_fig_btn = st.button("Generate MILP Figures", use_container_width=True)

        if milp_btn:
            loading = show_processing("Running MILP/EED optimization...")
            try:
                analysis_input = get_analysis_input()
                output_file = project_output_path(project_dir, "milp_results", "milp_results.xlsx")
                st.session_state.milp_excel_file = export_milp_results_excel(filepath=analysis_input, output_excel_path=output_file)
                st.success(f"MILP/EED optimization completed successfully using: {analysis_input.name}")
            except Exception as e:
                st.session_state.milp_excel_file = None
                st.error(f"MILP/EED optimization error: {e}")
            finally:
                loading.empty()

        if milp_fig_btn:
            loading = show_processing("Generating MILP figures...")
            try:
                milp_excel = Path(st.session_state.milp_excel_file) if st.session_state.milp_excel_file else project_output_path(project_dir, "milp_results", "milp_results.xlsx")
                if not milp_excel.exists():
                    st.warning("MILP results Excel file not found. Please run MILP Optimization first.")
                    st.session_state.milp_figure_files = None
                else:
                    output_folder = project_folder(project_dir, "milp_results") / "milp_figures"
                    saved_files = generate_all_plots(excel_path=milp_excel, output_folder=output_folder)
                    st.session_state.milp_figure_files = [str(f) for f in saved_files]
                    st.success("MILP figures generated successfully.")
            except Exception as e:
                st.session_state.milp_figure_files = None
                st.error(f"MILP figure generation error: {e}")
            finally:
                loading.empty()

        if st.session_state.milp_excel_file is not None:
            render_milp_buildout_dashboard(Path(st.session_state.milp_excel_file))
            display_excel_result(Path(st.session_state.milp_excel_file), "MILP/EED Optimization Results", "Download MILP Results Excel")

        if st.session_state.milp_figure_files is not None:
            st.markdown("---")
            st.subheader("MILP Figures")
            for fig_path in st.session_state.milp_figure_files:
                fig = Path(fig_path)
                if fig.exists():
                    st.markdown(f"#### {fig.name}")
                    st.image(str(fig), use_container_width=True)
                else:
                    st.warning(f"Figure not found: {fig}")


# =========================================================
# Export Center page
# =========================================================
elif page == "Export Center":
    st.markdown('<div class="hero-box"><div class="hero-title">Export Center</div><div class="hero-subtitle">Centralized output packaging, export manifest, and print-ready HTML reporting.</div></div>', unsafe_allow_html=True)

    render_status_panel(location="main")

    st.markdown(
        """
        <div class="card">
            <div class="card-title">Export Package</div>
            <div class="card-text">
            Create a complete ZIP package containing available Excel outputs, generated figures,
            export_manifest.json, and a print-ready HTML report. The HTML report can be opened in a browser
            and saved as PDF using Print / Save as PDF.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    files = collect_export_files()
    st.markdown("### Available Files for Export")
    if files:
        st.dataframe(
            pd.DataFrame(
                [{"file": f.name, "path": str(f), "type": f.suffix, "size_kb": round(f.stat().st_size / 1024, 1)} for f in files]
            ),
            use_container_width=True,
        )
    else:
        st.info("No generated output files found yet. Run workflow modules first, or export will only include manifest/report if possible.")

    if st.button("Create Export Package", use_container_width=True):
        loading = show_processing("Creating export package...")
        try:
            create_export_package()
            st.success(f"Export package created successfully in: {get_export_paths()[0]}")
        except Exception as e:
            st.error(f"Export package error: {e}")
        finally:
            loading.empty()

    render_export_downloads()

    st.markdown("---")
    st.markdown("### HTML Report Preview")
    html_path = Path(st.session_state.export_html_report) if st.session_state.get("export_html_report") else get_export_paths()[2]
    if html_path.exists():
        html = html_path.read_text(encoding="utf-8")
        components.html(html, height=900, scrolling=True)
    else:
        st.info("Create the export package first to preview the HTML report.")


# =========================================================
# About page
# =========================================================
elif page == "About":
    render_about_page()


# =========================================================
# Footer
# =========================================================
st.markdown(
    """
<div class="footer">
© 2026 AEE INTEC | ENABLE DHC Project | DHC Techno-Economic Analysis Tool
</div>
""",
    unsafe_allow_html=True,
)
