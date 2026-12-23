"""Combined Canvas instructor/admin rubric exporter and comments tool.

Run with:
    python -m streamlit run canvas_tools_combined.py
"""
from __future__ import annotations

import io
import hashlib
import re
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable

import pandas as pd
import plotly.express as px
import requests
import streamlit as st
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


# -----------------------------------------------------------------------------
# Page configuration and branding
# -----------------------------------------------------------------------------
st.set_page_config(page_title="Canvas Tools", layout="wide")

APP_DIR = Path(__file__).resolve().parent
LOGO_PATH = APP_DIR / "COED.PNG"
INSTRUCTIONS_PATH = APP_DIR / "Canvas_Rubric_Instructions.pdf"

if LOGO_PATH.exists():
    st.image(str(LOGO_PATH), width=300)

st.title("Canvas Tools")
st.markdown(
    "<h5 style='color: gray;'>This Program is hosted by The University of Colorado Colorado Springs</h5>",
    unsafe_allow_html=True,
)


# -----------------------------------------------------------------------------
# General helpers
# -----------------------------------------------------------------------------
def normalize_api_base(value: str) -> str:
    value = value.strip().rstrip("/")
    return value if value.endswith("/api/v1") else f"{value}/api/v1"


def build_session(token: str) -> requests.Session:
    retry = Retry(
        total=5,
        connect=5,
        read=5,
        status=5,
        backoff_factor=1.0,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset({"GET"}),
        respect_retry_after_header=True,
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    session = requests.Session()
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update(
        {
            "Authorization": f"Bearer {token.strip()}",
            "Accept": "application/json+canvas-string-ids",
        }
    )
    return session


def canvas_get(
    session: requests.Session,
    url: str,
    params: list[tuple[str, Any]] | dict[str, Any] | None = None,
    timeout: int = 90,
) -> requests.Response:
    response = session.get(url, params=params, timeout=timeout)
    if not response.ok:
        raise RuntimeError(
            f"Canvas API request failed ({response.status_code}) for "
            f"{response.url}: {response.text[:500]}"
        )
    return response


def paginated_get(
    session: requests.Session,
    url: str,
    params: list[tuple[str, Any]] | dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    output: list[dict[str, Any]] = []
    next_url: str | None = url
    next_params = params

    while next_url:
        response = canvas_get(session, next_url, params=next_params)
        payload = response.json()
        if not isinstance(payload, list):
            raise RuntimeError(f"Expected a JSON list from {response.url}.")
        output.extend(payload)
        next_url = response.links.get("next", {}).get("url")
        next_params = None

    return output


def safe_excel_bytes(sheets: dict[str, pd.DataFrame]) -> bytes | None:
    """Return XLSX bytes when XlsxWriter is installed; otherwise return None."""
    try:
        import xlsxwriter  # noqa: F401
    except ImportError:
        return None

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=sheet_name[:31])
    return buffer.getvalue()


def term_year_from_course(course: dict[str, Any]) -> tuple[str, str]:
    term = course.get("term") or {}
    term_name = term.get("name")

    if term_name:
        lowered = term_name.lower()
        season = next(
            (
                candidate
                for candidate in ("Spring", "Summer", "Fall", "Winter")
                if candidate.lower() in lowered
            ),
            term_name,
        )
        years = re.findall(r"\b(20\d{2})\b", term_name)
        if years:
            year = int(years[-1])
            academic_year = (
                f"{year}-{year + 1}" if season == "Fall" else f"{year - 1}-{year}"
            )
            return season, academic_year

    start_at = course.get("start_at")
    if start_at:
        try:
            start_date = datetime.fromisoformat(start_at.replace("Z", "+00:00"))
            month = start_date.month
            year = start_date.year
            season = "Spring" if month <= 4 else "Summer" if month <= 7 else "Fall"
            academic_year = (
                f"{year}-{year + 1}" if season == "Fall" else f"{year - 1}-{year}"
            )
            return season, academic_year
        except ValueError:
            pass

    return "Unknown", "Unknown"


def read_token_csv(uploaded_file: Any) -> list[dict[str, Any]]:
    frame = pd.read_csv(uploaded_file)
    required = {"Token", "URL"}
    missing = required.difference(frame.columns)
    if missing:
        raise ValueError(
            "CSV is missing required column(s): " + ", ".join(sorted(missing))
        )

    frame = (
        frame.dropna(subset=["Token", "URL"])
        .drop_duplicates(subset=["Token", "URL"])
        .reset_index(drop=True)
    )
    return frame.to_dict("records")


# -----------------------------------------------------------------------------
# Shared Canvas rubric extraction
# -----------------------------------------------------------------------------
def get_assignments(
    session: requests.Session,
    api_base: str,
    course_id: str,
) -> list[dict[str, Any]]:
    return paginated_get(
        session,
        f"{api_base}/courses/{course_id}/assignments",
        params=[("include[]", "rubric"), ("per_page", 100)],
    )


def get_submissions(
    session: requests.Session,
    api_base: str,
    course_id: str,
    assignment_id: str,
) -> list[dict[str, Any]]:
    return paginated_get(
        session,
        f"{api_base}/courses/{course_id}/assignments/{assignment_id}/submissions",
        params=[
            ("include[]", "rubric_assessment"),
            ("student_ids[]", "all"),
            ("per_page", 100),
        ],
    )


def instructor_text(course: dict[str, Any]) -> tuple[str, str]:
    teachers = course.get("teachers") or []
    names = sorted(
        {
            str(
                teacher.get("display_name")
                or teacher.get("name")
                or teacher.get("short_name")
            )
            for teacher in teachers
            if teacher.get("display_name")
            or teacher.get("name")
            or teacher.get("short_name")
        }
    )
    ids = sorted(
        {str(teacher.get("id")) for teacher in teachers if teacher.get("id") is not None}
    )
    return ", ".join(names), ", ".join(ids)


def extract_rubric_rows(
    session: requests.Session,
    api_base: str,
    courses: Iterable[dict[str, Any]],
    institution: str,
    status: Any,
    progress: Any,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    courses = list(courses)
    rows: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []

    diagnostics = {
        "Courses processed": 0,
        "Assignments found": 0,
        "Assignments with rubrics": 0,
        "Submissions found": 0,
        "Submissions with rubric assessments": 0,
        "Rows produced": 0,
    }

    for index, course in enumerate(courses, start=1):
        course_id = str(course.get("id"))
        course_name = course.get("name") or course.get("course_code") or course_id

        status.markdown(
            f"**Processing course {index:,} of {len(courses):,}:** {course_name}"
        )
        progress.progress(
            index / max(len(courses), 1),
            text=f"{index:,}/{len(courses):,} courses processed",
        )

        try:
            diagnostics["Courses processed"] += 1
            instructors, instructor_ids = instructor_text(course)
            term = course.get("term") or {}
            season, academic_year = term_year_from_course(course)

            assignments = get_assignments(session, api_base, course_id)
            diagnostics["Assignments found"] += len(assignments)

            status.markdown(
                f"**Processing course {index:,} of {len(courses):,}:** "
                f"{course_name} — {len(assignments):,} assignments"
            )

            for assignment in assignments:
                rubric = assignment.get("rubric") or []
                if not rubric:
                    continue

                diagnostics["Assignments with rubrics"] += 1
                assignment_id = str(assignment.get("id"))
                submissions = get_submissions(
                    session,
                    api_base,
                    course_id,
                    assignment_id,
                )
                diagnostics["Submissions found"] += len(submissions)

                for submission in submissions:
                    assessment = submission.get("rubric_assessment") or {}
                    if not assessment:
                        continue

                    diagnostics["Submissions with rubric assessments"] += 1

                    for setting in rubric:
                        rubric_item_id = str(setting.get("id"))
                        awarded = assessment.get(rubric_item_id, {}) or {}

                        rows.append(
                            {
                                "Institution": institution,
                                "Term ID": str(
                                    term.get("id")
                                    or course.get("enrollment_term_id")
                                    or ""
                                ),
                                "Term Code": term.get("sis_term_id"),
                                "Term": term.get("name") or season,
                                "Year": academic_year,
                                "Course ID": course_id,
                                "Course Code": course.get("course_code"),
                                "Course": course.get("name"),
                                "Instructor ID": instructor_ids,
                                "Instructor": instructors,
                                "Assignment ID": assignment_id,
                                "Assignment": assignment.get("name"),
                                "Rubric Item ID": rubric_item_id,
                                "Rubric Item": setting.get("description"),
                                "Score": awarded.get("points"),
                                "Points Possible": setting.get("points"),
                                "Student ID": submission.get("user_id"),
                            }
                        )

                time.sleep(0.01)

        except Exception as exc:
            errors.append(
                {
                    "Course ID": course_id,
                    "Course": course_name,
                    "Stage": "rubric extraction",
                    "Error": str(exc),
                }
            )

    diagnostics["Rows produced"] = len(rows)
    diagnostic_frame = pd.DataFrame(
        [{"Metric": key, "Value": value} for key, value in diagnostics.items()]
    )

    return pd.DataFrame(rows), pd.DataFrame(errors), diagnostic_frame


def get_instructor_courses(
    session: requests.Session,
    api_base: str,
) -> list[dict[str, Any]]:
    return paginated_get(
        session,
        f"{api_base}/courses",
        params=[
            ("enrollment_type", "teacher"),
            ("state[]", "available"),
            ("state[]", "completed"),
            ("include[]", "term"),
            ("include[]", "teachers"),
            ("per_page", 100),
        ],
    )


def get_terms(
    session: requests.Session,
    api_base: str,
    root_account_id: str,
) -> list[dict[str, Any]]:
    terms: list[dict[str, Any]] = []
    next_url: str | None = f"{api_base}/accounts/{root_account_id}/terms"
    params: list[tuple[str, Any]] | None = [
        ("workflow_state[]", "all"),
        ("include[]", "course_count"),
        ("per_page", 100),
    ]

    while next_url:
        response = canvas_get(session, next_url, params=params)
        terms.extend(response.json().get("enrollment_terms", []))
        next_url = response.links.get("next", {}).get("url")
        params = None

    return terms


def get_manageable_accounts(
    session: requests.Session,
    api_base: str,
) -> list[dict[str, Any]]:
    """Return Canvas accounts/subaccounts available to the current admin token."""
    return paginated_get(
        session,
        f"{api_base}/accounts",
        params={"per_page": 100},
    )


def detect_root_account_id(accounts: Iterable[dict[str, Any]]) -> str | None:
    """Return the unique Canvas root_account_id exposed by the admin account list."""
    root_ids = {
        str(account.get("root_account_id"))
        for account in accounts
        if account.get("root_account_id") is not None
    }

    if len(root_ids) == 1:
        return next(iter(root_ids))

    return None


def get_account_scope(
    session: requests.Session,
    api_base: str,
    selected_account: dict[str, Any],
    include_subaccounts: bool,
) -> list[dict[str, Any]]:
    accounts = [selected_account]

    if include_subaccounts:
        accounts.extend(
            paginated_get(
                session,
                f"{api_base}/accounts/{selected_account['id']}/sub_accounts",
                params={"recursive": "true", "per_page": 100},
            )
        )

    return accounts


def combine_account_scopes(
    session: requests.Session,
    api_base: str,
    manageable_by_id: dict[str, dict[str, Any]],
    selected_account_ids: Iterable[str],
    include_subaccounts: bool,
) -> list[dict[str, Any]]:
    accounts: list[dict[str, Any]] = []
    seen_account_ids: set[str] = set()

    for account_id in selected_account_ids:
        selected_account = manageable_by_id[account_id]
        account_scope = get_account_scope(
            session,
            api_base,
            selected_account,
            include_subaccounts,
        )

        for account in account_scope:
            current_account_id = str(account.get("id"))
            if current_account_id not in seen_account_ids:
                seen_account_ids.add(current_account_id)
                accounts.append(account)

    return accounts


def get_admin_courses(
    session: requests.Session,
    api_base: str,
    accounts: Iterable[dict[str, Any]],
    selected_term_ids: Iterable[str],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    courses: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    seen_ids: set[str] = set()

    for term_id in selected_term_ids:
        for account in accounts:
            try:
                account_courses = paginated_get(
                    session,
                    f"{api_base}/accounts/{account['id']}/courses",
                    params=[
                        ("enrollment_term_id", term_id),
                        ("include[]", "term"),
                        ("include[]", "teachers"),
                        ("per_page", 100),
                    ],
                )

                for course in account_courses:
                    course_id = str(course.get("id"))
                    if course_id not in seen_ids:
                        seen_ids.add(course_id)
                        courses.append(course)

            except Exception as exc:
                errors.append(
                    {
                        "Term ID": term_id,
                        "Account ID": account.get("id"),
                        "Account": account.get("name"),
                        "Stage": "course listing",
                        "Error": str(exc),
                    }
                )

    return courses, errors


# -----------------------------------------------------------------------------
# Shared rubric results interface
# -----------------------------------------------------------------------------
def show_rubric_results(session_key: str, prefix: str) -> None:
    if session_key not in st.session_state:
        return

    df = st.session_state[session_key].copy()
    errors = st.session_state.get(f"{session_key}_errors", pd.DataFrame())
    diagnostics = st.session_state.get(f"{session_key}_diagnostics", pd.DataFrame())

    if df.empty:
        st.warning("No rubric-assessment rows were returned.")

        if not diagnostics.empty:
            with st.expander("Extraction diagnostics", expanded=True):
                st.dataframe(diagnostics, use_container_width=True)

        if not errors.empty:
            with st.expander(f"Extraction errors ({len(errors):,})", expanded=True):
                st.dataframe(errors, use_container_width=True)

        return

    filtered = df.copy()
    filter_specs = [
        ("Institution", "Institution"),
        ("Year", "Academic year"),
        ("Term", "Term"),
        ("Course", "Course"),
        ("Assignment", "Assignment"),
        ("Instructor", "Instructor"),
    ]

    filter_columns = st.columns(3)
    for index, (column, label) in enumerate(filter_specs):
        if column not in filtered.columns:
            continue

        values = sorted(filtered[column].dropna().astype(str).unique())
        with filter_columns[index % 3]:
            selected = st.multiselect(label, values, key=f"{prefix}_{column}")

        if selected:
            filtered = filtered[filtered[column].astype(str).isin(selected)]

    group_cols = [
        "Institution",
        "Year",
        "Term",
        "Term Code",
        "Course",
        "Instructor",
        "Assignment",
        "Rubric Item",
        "Points Possible",
    ]
    group_cols = [column for column in group_cols if column in filtered.columns]

    aggregated = (
        filtered.groupby(group_cols, dropna=False)
        .agg(
            Avg_Score=("Score", "mean"),
            Max_Score=("Score", "max"),
            Min_Score=("Score", "min"),
            Count=("Student ID", "nunique"),
        )
        .reset_index()
    )

    data_tab, average_tab, frequency_tab = st.tabs(
        ["Data", "Average Scores", "Score Frequency"]
    )

    with data_tab:
        st.dataframe(filtered, use_container_width=True, height=500)
        st.download_button(
            "Download filtered CSV",
            filtered.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"{prefix}_rubric_data.csv",
            mime="text/csv",
            key=f"{prefix}_csv_download",
        )

        excel = safe_excel_bytes(
            {
                "Rubric Data": filtered,
                "Errors": errors,
                "Diagnostics": diagnostics,
            }
        )
        if excel is not None:
            st.download_button(
                "Download Excel",
                excel,
                file_name=f"{prefix}_rubric_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"{prefix}_excel_download",
            )
        else:
            st.caption("Excel download disabled. Install XlsxWriter to enable it.")

    with average_tab:
        st.download_button(
            "Download aggregated CSV",
            aggregated.to_csv(index=False).encode("utf-8-sig"),
            file_name=f"{prefix}_aggregated_rubric_data.csv",
            mime="text/csv",
            key=f"{prefix}_agg_download",
        )

        group_options = [
            column
            for column in ["Institution", "Rubric Item", "Course", "Instructor"]
            if column in aggregated.columns
        ]

        if group_options and not aggregated.empty:
            group_by = st.selectbox(
                "Group by",
                group_options,
                key=f"{prefix}_group_by",
            )
            chart_df = (
                aggregated.groupby(group_by, dropna=False)["Avg_Score"]
                .mean()
                .sort_values()
                .reset_index()
            )
            figure = px.bar(
                chart_df,
                x=group_by,
                y="Avg_Score",
                text="Avg_Score",
                title=f"Average Scores by {group_by}",
            )
            figure.update_traces(texttemplate="%{text:.2f}", textposition="outside")
            figure.update_layout(xaxis_tickangle=45, height=500)
            st.plotly_chart(figure, use_container_width=True)

    with frequency_tab:
        frequency = (
            filtered.dropna(subset=["Score"])
            .groupby(["Rubric Item", "Score"], dropna=False)
            .agg(Count=("Student ID", "nunique"))
            .reset_index()
        )

        if frequency.empty:
            st.info("No scored rubric rows match the filters.")
        elif frequency["Rubric Item"].nunique() > 12:
            st.warning(
                "More than 12 rubric items are selected. Filter further to display facets."
            )
        else:
            totals = frequency.groupby("Rubric Item")["Count"].transform("sum")
            frequency["Percentage"] = (frequency["Count"] / totals * 100).round(1)
            frequency["Label"] = frequency.apply(
                lambda row: f"{row['Count']} ({row['Percentage']}%)",
                axis=1,
            )
            figure = px.bar(
                frequency,
                x="Score",
                y="Count",
                facet_col="Rubric Item",
                facet_col_wrap=3,
                text="Label",
                height=650,
            )
            figure.update_xaxes(matches=None)
            figure.update_layout(showlegend=False)
            st.plotly_chart(figure, use_container_width=True)

    if not diagnostics.empty:
        with st.expander("Extraction diagnostics"):
            st.dataframe(diagnostics, use_container_width=True)

    if not errors.empty:
        with st.expander(f"Extraction errors ({len(errors):,})"):
            st.dataframe(errors, use_container_width=True)


# -----------------------------------------------------------------------------
# Sidebar instructions and login
# -----------------------------------------------------------------------------
with st.sidebar:
    if INSTRUCTIONS_PATH.exists():
        st.download_button(
            "Download Canvas Rubric Instructions",
            INSTRUCTIONS_PATH.read_bytes(),
            file_name=INSTRUCTIONS_PATH.name,
            mime="application/pdf",
        )

    st.title("Login")
    username = st.text_input("Username", key="app_username")
    password = st.text_input("Password", type="password", key="app_password")

    if "logged_in" not in st.session_state:
        st.session_state.logged_in = False

    if st.button("Login"):
        valid_username = st.secrets.get("username", "")
        valid_password = st.secrets.get("password", "")
        st.session_state.logged_in = (
            username == valid_username and password == valid_password
        )
        if not st.session_state.logged_in:
            st.error("Invalid username or password.")

if not st.session_state.logged_in:
    st.warning("Please log in to access the app.")
    st.stop()


instructor_tab, admin_tab, comments_tab = st.tabs(
    ["Instructor Rubric Pull", "Admin Rubric Pull", "Comments Exporter"]
)


# -----------------------------------------------------------------------------
# Instructor tab
# -----------------------------------------------------------------------------
with instructor_tab:
    st.subheader("Instructor-level rubric pull")

    token_file = st.file_uploader(
        "Upload CSV with Token, URL, Institution",
        type=["csv"],
        key="instructor_token_file",
    )

    tokens_list: list[dict[str, Any]] = []
    if token_file is not None:
        try:
            tokens_list = read_token_csv(token_file)
            st.success(f"{len(tokens_list)} token(s) loaded.")
        except Exception as exc:
            st.error(f"Could not read tokens: {exc}")

    if st.button("Fetch instructor rubric data", type="primary"):
        if not tokens_list:
            st.warning("Upload a token CSV first.")
        else:
            all_frames: list[pd.DataFrame] = []
            all_errors: list[pd.DataFrame] = []
            all_diagnostics: list[pd.DataFrame] = []

            token_progress = st.progress(0.0)
            status = st.empty()
            course_progress = st.progress(0.0)

            for index, record in enumerate(tokens_list, start=1):
                institution = str(record.get("Institution") or "Unknown")
                status.text(f"Token {index}/{len(tokens_list)} — {institution}")

                try:
                    session = build_session(str(record["Token"]))
                    api_base = normalize_api_base(str(record["URL"]))
                    courses = get_instructor_courses(session, api_base)
                    frame, error_frame, diagnostic_frame = extract_rubric_rows(
                        session,
                        api_base,
                        courses,
                        institution,
                        status,
                        course_progress,
                    )
                    diagnostic_frame.insert(0, "Institution", institution)
                    all_frames.append(frame)
                    all_errors.append(error_frame)
                    all_diagnostics.append(diagnostic_frame)

                except Exception as exc:
                    all_errors.append(
                        pd.DataFrame(
                            [
                                {
                                    "Institution": institution,
                                    "Stage": "token",
                                    "Error": str(exc),
                                }
                            ]
                        )
                    )

                token_progress.progress(index / len(tokens_list))

            status.empty()
            token_progress.empty()
            course_progress.empty()

            result = (
                pd.concat(all_frames, ignore_index=True)
                if all_frames
                else pd.DataFrame()
            )
            errors = (
                pd.concat(all_errors, ignore_index=True)
                if all_errors
                else pd.DataFrame()
            )
            diagnostics = (
                pd.concat(all_diagnostics, ignore_index=True)
                if all_diagnostics
                else pd.DataFrame()
            )

            st.session_state.instructor_rubric_df = result
            st.session_state.instructor_rubric_df_errors = errors
            st.session_state.instructor_rubric_df_diagnostics = diagnostics
            st.success(f"Retrieved {len(result):,} rubric rows.")

    show_rubric_results("instructor_rubric_df", "instructor")


# -----------------------------------------------------------------------------
# Admin tab
# -----------------------------------------------------------------------------
with admin_tab:
    st.subheader("Admin-level multi-term rubric pull")
    st.caption(
        "Upload the same Token / URL / Institution CSV used by the instructor tab. "
        "The admin token determines which account scopes are available."
    )

    admin_token_file = st.file_uploader(
        "Upload CSV with Token, URL, Institution",
        type=["csv"],
        key="admin_token_file",
    )

    admin_canvas_url = ""
    admin_token = ""
    institution = "Canvas Institution"

    if admin_token_file is not None:
        try:
            admin_tokens = read_token_csv(admin_token_file)

            if not admin_tokens:
                st.warning("The uploaded CSV does not contain any usable token rows.")
            else:
                selected_admin_index = st.selectbox(
                    "Select admin credential row",
                    range(len(admin_tokens)),
                    format_func=lambda index: (
                        str(
                            admin_tokens[index].get("Institution")
                            or "Canvas Institution"
                        )
                        + " — "
                        + str(admin_tokens[index].get("URL") or "")
                    ),
                    key="selected_admin_token_row",
                )

                admin_record = admin_tokens[selected_admin_index]
                admin_canvas_url = str(admin_record.get("URL") or "").strip()
                admin_token = str(admin_record.get("Token") or "").strip()
                institution = str(
                    admin_record.get("Institution")
                    or "Canvas Institution"
                ).strip()
                st.success(f"Admin credentials loaded for {institution}.")

        except Exception as exc:
            st.error(f"Could not read admin token CSV: {exc}")

    st.text_input(
        "Institution label",
        value=institution,
        disabled=True,
        key="admin_institution_display",
    )
    include_subaccounts = st.checkbox(
        "Include descendant subaccounts",
        value=True,
    )

    if admin_canvas_url and admin_token:
        try:
            admin_api_base = normalize_api_base(admin_canvas_url)
            admin_session = build_session(admin_token)

            manageable = get_manageable_accounts(admin_session, admin_api_base)
            if not manageable:
                st.warning(
                    "Canvas authenticated successfully, but no administrative account "
                    "scopes were returned for this token."
                )
                st.stop()

            manageable_by_id = {str(account["id"]): account for account in manageable}
            account_ids = sorted(
                manageable_by_id,
                key=lambda account_id: (
                    manageable_by_id[account_id].get("name") or "",
                    account_id,
                ),
            )

            root_account_id = detect_root_account_id(manageable)
            if root_account_id is None:
                st.warning(
                    "Canvas returned administrative accounts, but the app could not "
                    "determine one unique root account ID from them."
                )
                root_account_id = st.text_input(
                    "Root account ID for terms",
                    value="",
                    key="root_account_id_fallback",
                ).strip()
            else:
                st.success(f"Canvas root account detected automatically: {root_account_id}")

            selected_account_ids = st.multiselect(
                "Account scopes",
                account_ids,
                format_func=lambda account_id: (
                    f"{manageable_by_id[account_id].get('name')} [{account_id}]"
                ),
                help=(
                    "Select the college, school, department, or other Canvas account "
                    "scope you want to analyze. Descendants can be included automatically."
                ),
            )

            if not root_account_id:
                st.info("Enter a root account ID above to load enrollment terms.")
                st.stop()

            terms = sorted(
                get_terms(admin_session, admin_api_base, root_account_id),
                key=lambda term: (
                    term.get("start_at") or "",
                    term.get("name") or "",
                ),
                reverse=True,
            )
            term_by_id = {str(term["id"]): term for term in terms}

            selected_term_ids = st.multiselect(
                "Select one or more terms",
                list(term_by_id),
                format_func=lambda term_id: (
                    f"{term_by_id[term_id].get('name')} "
                    f"[{term_by_id[term_id].get('sis_term_id') or term_id}]"
                ),
            )

            if st.button("Pull admin multi-term rubric data", type="primary"):
                if not selected_term_ids:
                    st.warning("Select at least one term.")
                elif not selected_account_ids:
                    st.warning("Select at least one account scope.")
                else:
                    status = st.empty()
                    status.markdown(
                        "**Building the selected current and archive account scopes...**"
                    )
                    course_progress = st.progress(
                        0.0,
                        text="Finding courses...",
                    )

                    accounts = combine_account_scopes(
                        admin_session,
                        admin_api_base,
                        manageable_by_id,
                        selected_account_ids,
                        include_subaccounts,
                    )

                    status.markdown(
                        f"**Enumerating courses across {len(accounts):,} accounts...**"
                    )
                    courses, listing_errors = get_admin_courses(
                        admin_session,
                        admin_api_base,
                        accounts,
                        selected_term_ids,
                    )

                    st.info(
                        f"Found {len(courses):,} courses across "
                        f"{len(selected_term_ids)} term(s), "
                        f"{len(selected_account_ids)} selected account scope(s), and "
                        f"{len(accounts)} total accounts after descendants were included."
                    )

                    if courses:
                        course_inventory = pd.DataFrame(
                            {
                                "Course ID": [course.get("id") for course in courses],
                                "Course": [course.get("name") for course in courses],
                                "Term ID": [
                                    (course.get("term") or {}).get("id")
                                    or course.get("enrollment_term_id")
                                    for course in courses
                                ],
                                "Term": [
                                    (course.get("term") or {}).get("name")
                                    for course in courses
                                ],
                                "Course State": [
                                    course.get("workflow_state") for course in courses
                                ],
                                "Account ID": [
                                    course.get("account_id") for course in courses
                                ],
                            }
                        )

                        with st.expander("Courses found before rubric extraction"):
                            st.dataframe(course_inventory, use_container_width=True)

                    result, extraction_errors, diagnostics = extract_rubric_rows(
                        admin_session,
                        admin_api_base,
                        courses,
                        institution,
                        status,
                        course_progress,
                    )

                    status.empty()
                    course_progress.empty()

                    errors = pd.concat(
                        [pd.DataFrame(listing_errors), extraction_errors],
                        ignore_index=True,
                    )

                    st.session_state.admin_rubric_df = result
                    st.session_state.admin_rubric_df_errors = errors
                    st.session_state.admin_rubric_df_diagnostics = diagnostics
                    st.success(f"Retrieved {len(result):,} rubric rows.")

        except Exception as exc:
            st.error(f"Admin setup failed: {exc}")
    else:
        st.info("Upload an admin credential CSV to continue.")

    show_rubric_results("admin_rubric_df", "admin")


# -----------------------------------------------------------------------------
# Comments extraction helpers
# -----------------------------------------------------------------------------
COMMENT_COLUMNS = [
    "Institution", "Year", "Term", "Course ID", "Course Code", "Course",
    "Instructor ID", "Instructor", "Assignment ID", "Assignment",
    "student_id", "author_id", "role", "comment_id", "created_at",
    "has_attachment", "has_media", "raw_comment", "cleaned_comment",
]


def extract_comment_rows(session, api_base, courses, institution, status, progress):
    """Read each assignment once; distinguish empty assignments from failed requests."""
    courses = list({str(c["id"]): c for c in courses}.values())
    rows, inventory, errors = [], [], []
    stats = {
        "Courses selected": len(courses),
        "Courses processed": 0,
        "Course assignment listings failed": 0,
        "Assignments found": 0,
        "Assignments checked": 0,
        "Assignments with comments": 0,
        "Assignments without comments": 0,
        "Assignment checks failed": 0,
        "Courses with comments": 0,
        "Comments extracted": 0,
    }

    def record_error(context, stage, exc):
        errors.append({**context, "Stage": stage, "Error": str(exc)})

    for index, course in enumerate(courses, 1):
        course_id = str(course["id"])
        season, academic_year = term_year_from_course(course)
        teacher_names, teacher_ids = instructor_text(course)
        context = {
            "Institution": institution,
            "Year": academic_year,
            "Term": (course.get("term") or {}).get("name") or season,
            "Course ID": course_id,
            "Course Code": course.get("course_code"),
            "Course": course.get("name"),
            "Instructor ID": teacher_ids,
            "Instructor": teacher_names,
        }
        course_label = context["Course"] or course_id
        status.markdown(f"**Course {index:,}/{len(courses):,}:** {course_label}")
        course_start = len(rows)

        try:
            assignments = paginated_get(
                session, f"{api_base}/courses/{course_id}/assignments",
                params={"per_page": 100},
            )
        except Exception as exc:
            stats["Course assignment listings failed"] += 1
            record_error(context, "assignment listing", exc)
            progress.progress(index / max(len(courses), 1))
            continue

        stats["Courses processed"] += 1
        assignments = list({str(a["id"]): a for a in assignments}.values())
        stats["Assignments found"] += len(assignments)
        student_ids, student_names = set(), set()
        instructor_ids = set(teacher_ids.split(", ")) - {""}

        # Load rosters once per course, not once per assignment.
        if assignments:
            for enrollment_type in ("StudentEnrollment", "TeacherEnrollment", "TaEnrollment"):
                try:
                    enrollments = paginated_get(
                        session, f"{api_base}/courses/{course_id}/enrollments",
                        params=[("type[]", enrollment_type), ("per_page", 100)],
                    )
                    for enrollment in enrollments:
                        user = enrollment.get("user") or {}
                        user_id = user.get("id") or enrollment.get("user_id")
                        if enrollment_type == "StudentEnrollment":
                            if user_id is not None:
                                student_ids.add(str(user_id))
                            name = user.get("name")
                            if name:
                                student_names.add(name)
                                student_names.update(name.split())
                        elif user_id is not None:
                            instructor_ids.add(str(user_id))
                except Exception as exc:
                    record_error(context, f"{enrollment_type} roster", exc)

        # Preserve the existing name-cleaning behavior, but match whole words
        # and compile once per course. This is not guaranteed de-identification.
        name_pattern = (
            re.compile(
                r"(?<!\w)(?:" + "|".join(
                    re.escape(name) for name in sorted(student_names, key=lambda x: (-len(x), x))
                ) + r")(?!\w)", re.IGNORECASE,
            ) if student_names else None
        )

        for assignment_index, assignment in enumerate(assignments, 1):
            assignment_id = str(assignment["id"])
            assignment_context = {
                **context,
                "Assignment ID": assignment_id,
                "Assignment": assignment.get("name"),
            }
            status.markdown(
                f"**Course {index:,}/{len(courses):,}:** {course_label} — "
                f"assignment {assignment_index:,}/{len(assignments):,}"
            )
            assignment_rows = []
            try:
                submissions = paginated_get(
                    session,
                    f"{api_base}/courses/{course_id}/assignments/{assignment_id}/submissions",
                    params=[
                        ("include[]", "submission_comments"),
                        ("student_ids[]", "all"),
                        ("per_page", 100),
                    ],
                )
                for submission in submissions:
                    student_id = submission.get("user_id")
                    for comment in submission.get("submission_comments") or []:
                        raw = comment.get("comment") or ""
                        has_attachment = bool(comment.get("attachments"))
                        has_media = bool(comment.get("media_comment"))
                        # Keep attachment/media-only comments as records too.
                        if not raw.strip() and not has_attachment and not has_media:
                            continue
                        author_id = comment.get("author_id")
                        author_key = str(author_id) if author_id is not None else None
                        if author_key in instructor_ids:
                            role = "Instructor"
                        elif author_key in student_ids or (
                            author_id is not None and str(student_id) == author_key
                        ):
                            role = "Student"
                        else:
                            role = "Unknown"
                        assignment_rows.append({
                            **assignment_context,
                            "student_id": student_id,
                            "author_id": author_id,
                            "role": role,
                            "comment_id": comment.get("id"),
                            "created_at": comment.get("created_at"),
                            "has_attachment": has_attachment,
                            "has_media": has_media,
                            "raw_comment": raw,
                            "cleaned_comment": name_pattern.sub("STUDENT", raw) if name_pattern else raw,
                        })
                rows.extend(assignment_rows)
                stats["Assignments checked"] += 1
                if assignment_rows:
                    stats["Assignments with comments"] += 1
                    result = "Comments found"
                else:
                    stats["Assignments without comments"] += 1
                    result = "No comments found"
                count = len(assignment_rows)
            except Exception as exc:
                stats["Assignment checks failed"] += 1
                record_error(assignment_context, "submission comments", exc)
                result, count = "Check failed", None

            inventory.append({**assignment_context, "Status": result, "Comments": count})
            progress.progress(
                ((index - 1) + assignment_index / max(len(assignments), 1)) / max(len(courses), 1)
            )

        if len(rows) > course_start:
            stats["Courses with comments"] += 1
        progress.progress(index / max(len(courses), 1))

    stats["Comments extracted"] = len(rows)
    return (
        pd.DataFrame(rows, columns=COMMENT_COLUMNS),
        pd.DataFrame(inventory),
        pd.DataFrame(errors),
        pd.DataFrame(list(stats.items()), columns=["Metric", "Count"]),
    )


def comments_excel_bytes(sheets):
    """Write untrusted comment text as literal spreadsheet strings."""
    try:
        import xlsxwriter  # noqa: F401
    except ImportError:
        return None
    buffer = io.BytesIO()
    with pd.ExcelWriter(
        buffer, engine="xlsxwriter",
        engine_kwargs={"options": {"strings_to_formulas": False, "strings_to_urls": False}},
    ) as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    return buffer.getvalue()


# -----------------------------------------------------------------------------
# Comments tab
# -----------------------------------------------------------------------------
with comments_tab:
    st.subheader("Comments exporter")

    comments_token_file = st.file_uploader(
        "Upload CSV with Token, URL, Institution",
        type=["csv"],
        key="comments_token_file",
    )

    if comments_token_file is not None:
        try:
            comments_tokens = read_token_csv(comments_token_file)

            if not comments_tokens:
                st.warning("The uploaded CSV does not contain any usable token rows.")
            else:
                selected_index = st.selectbox(
                    "Institution",
                    range(len(comments_tokens)),
                    key="comments_institution",
                    format_func=lambda index: comments_tokens[index].get(
                        "Institution",
                        "Unknown",
                    ),
                )

                record = comments_tokens[selected_index]
                comments_session = build_session(str(record["Token"]))
                comments_api_base = normalize_api_base(str(record["URL"]))
                institution_label = str(record.get("Institution") or "Unknown")

                credential_key = (
                    hashlib.sha256(str(record["Token"]).encode()).hexdigest(),
                    comments_api_base,
                )
                # Keep course discovery in this user's session, not a shared cache.
                cache = st.session_state.get("comments_discovery")
                if cache is None or cache["credential"] != credential_key:
                    cache = {"credential": credential_key, "data": {}}
                    st.session_state.comments_discovery = cache
                if st.button("Refresh courses and terms", key="comments_refresh"):
                    cache["data"].clear()
                    st.session_state.pop("comments_result", None)

                def discover(key, loader):
                    if key not in cache["data"]:
                        cache["data"][key] = loader()
                    return cache["data"][key]

                access_mode = st.radio(
                    "Access level",
                    ["Instructor", "Administrator"],
                    key="comments_access_mode",
                    horizontal=True,
                )

                courses = []
                listing_errors = []

                if access_mode == "Instructor":

                    courses = discover(
                        ("instructor_courses",),
                        lambda: get_instructor_courses(comments_session, comments_api_base),
                    )

                else:

                    manageable = discover(
                        ("manageable_accounts",),
                        lambda: get_manageable_accounts(comments_session, comments_api_base),
                    )

                    if not manageable:
                        st.warning("No administrative accounts were found.")

                    else:

                        manageable_by_id = {
                            str(account["id"]): account
                            for account in manageable
                        }

                        root_account_id = detect_root_account_id(manageable)

                        if root_account_id is None:
                            root_account_id = st.text_input(
                                "Root account ID",
                                key="comments_root_account_id",
                            ).strip()

                        selected_account_ids = st.multiselect(
                            "Account scopes",
                            sorted(
                                manageable_by_id,
                                key=lambda x: manageable_by_id[x].get("name", "")
                            ),
                            format_func=lambda x: manageable_by_id[x].get("name", x),
                            key="comments_accounts",
                        )

                        include_subaccounts = st.checkbox(
                            "Include descendant subaccounts",
                            value=True,
                            key="comments_subaccounts",
                        )

                        if root_account_id:

                            terms = sorted(
                                discover(
                                    ("terms", root_account_id),
                                    lambda: get_terms(
                                        comments_session, comments_api_base, root_account_id
                                    ),
                                ),
                                key=lambda term: term.get("start_at") or "",
                                reverse=True,
                            )

                            term_by_id = {
                                str(term["id"]): term
                                for term in terms
                            }

                            selected_term_ids = st.multiselect(
                                "Select terms",
                                list(term_by_id),
                                format_func=lambda x: term_by_id[x].get("name", x),
                                key="comments_terms",
                            )

                            if selected_account_ids and selected_term_ids:

                                scope_key = (
                                    "admin_courses", root_account_id,
                                    tuple(sorted(selected_account_ids)),
                                    include_subaccounts, tuple(sorted(selected_term_ids)),
                                )

                                def load_admin_scope():
                                    accounts = combine_account_scopes(
                                        comments_session, comments_api_base, manageable_by_id,
                                        selected_account_ids, include_subaccounts,
                                    )
                                    return get_admin_courses(
                                        comments_session, comments_api_base, accounts, selected_term_ids,
                                    )

                                courses, listing_errors = discover(scope_key, load_admin_scope)

                                if listing_errors:
                                    with st.expander("Course listing errors"):
                                        st.dataframe(pd.DataFrame(listing_errors))

                                st.success(f"Found {len(courses):,} courses.")

                course_by_id = {str(course["id"]): course for course in courses}

                if not course_by_id:
                    st.info("No courses found. Check your access level and selections.")
                    st.session_state.pop("comments_result", None)
                else:
                    scope = st.radio(
                        "Extraction scope",
                        ["One course", "All courses in selected scope"],
                        key="comments_scope",
                        horizontal=True,
                    )

                    def course_label(course_id):
                        course = course_by_id[course_id]
                        term = (course.get("term") or {}).get("name") or ""
                        return f"{course.get('course_code') or course.get('name') or course_id} — {term} [{course_id}]"

                    if scope == "One course":
                        selected_course_id = st.selectbox(
                            "Course",
                            sorted(course_by_id, key=course_label),
                            format_func=course_label,
                            key="comments_course",
                        )
                        selected_courses = [course_by_id[selected_course_id]]
                    else:
                        selected_courses = list(course_by_id.values())

                    # Bind results to the selected account/term/course and credential.
                    # Never show a previous extraction after the scope/token changes.
                    result_key = (
                        hashlib.sha256(str(record["Token"]).encode()).hexdigest(),
                        comments_api_base, institution_label, access_mode, scope,
                        tuple(sorted(str(c["id"]) for c in selected_courses)),
                    )
                    saved = st.session_state.get("comments_result")
                    if saved and saved["key"] != result_key:
                        st.session_state.pop("comments_result", None)

                    st.caption(
                        f"{len(selected_courses):,} course(s) selected. "
                        "All assignments will be checked; only comments found will be exported."
                    )
                    if st.button("Pull comments", key="comments_pull"):
                        st.session_state.pop("comments_result", None)
                        status = st.empty()
                        progress = st.progress(0)
                        comments, inventory, errors, diagnostics = extract_comment_rows(
                            comments_session, comments_api_base, selected_courses,
                            institution_label, status, progress,
                        )
                        status.empty()
                        progress.empty()
                        errors = pd.concat(
                            [pd.DataFrame(listing_errors), errors], ignore_index=True
                        )
                        st.session_state.comments_result = {
                            "key": result_key,
                            "comments": comments,
                            "inventory": inventory,
                            "errors": errors,
                            "diagnostics": diagnostics,
                        }
                        # Reset the result filters for a new extraction.
                        st.session_state.pop("comments_result_course", None)
                        st.session_state.pop("comments_result_assignment", None)

                    saved = st.session_state.get("comments_result")
                    if saved and saved["key"] == result_key:
                        comments = saved["comments"]
                        errors = saved["errors"]
                        diagnostics = saved["diagnostics"]
                        inventory = saved["inventory"]
                        counts = diagnostics.set_index("Metric")["Count"]
                        col1, col2, col3, col4 = st.columns(4)
                        col1.metric("Assignments checked", int(counts["Assignments checked"]))
                        col2.metric("With comments", int(counts["Assignments with comments"]))
                        col3.metric("Without comments", int(counts["Assignments without comments"]))
                        col4.metric("Comments extracted", len(comments))

                        if not errors.empty:
                            st.warning(
                                f"{len(errors):,} extraction or roster errors occurred. "
                                "Failed checks are not counted as assignments without comments."
                            )
                            with st.expander("Extraction errors"):
                                st.dataframe(errors, use_container_width=True)

                        with st.expander("Extraction diagnostics"):
                            st.dataframe(diagnostics, use_container_width=True)
                            st.dataframe(inventory, use_container_width=True)

                        if comments.empty:
                            st.info("No comments were retrieved from the selected courses.")
                        else:
                            st.success(f"Retrieved {len(comments):,} comments.")
                            # The filter choices are derived from extracted comments,
                            # so empty assignments and courses are never offered here.
                            result_course_ids = sorted(
                                comments["Course ID"].unique(), key=course_label
                            )
                            chosen_course = st.selectbox(
                                "Filter extracted comments by course",
                                ["All"] + result_course_ids,
                                format_func=lambda x: "All courses with comments" if x == "All" else course_label(x),
                                key="comments_result_course",
                            )
                            filtered = comments
                            if chosen_course != "All":
                                filtered = filtered[filtered["Course ID"] == chosen_course]

                            assignment_choices = {
                                (row["Course ID"], row["Assignment ID"]):
                                    f"{row['Course Code'] or row['Course']} — {row['Assignment']} [{row['Assignment ID']}]"
                                for _, row in filtered.drop_duplicates(
                                    ["Course ID", "Assignment ID"]
                                ).iterrows()
                            }
                            if (
                                st.session_state.get("comments_result_assignment") is not None
                                and st.session_state["comments_result_assignment"] not in assignment_choices
                            ):
                                st.session_state.pop("comments_result_assignment", None)
                            chosen_assignment = st.selectbox(
                                "Filter extracted comments by assignment",
                                [None] + sorted(assignment_choices, key=assignment_choices.get),
                                format_func=lambda x: "All assignments with comments" if x is None else assignment_choices[x],
                                key="comments_result_assignment",
                            )
                            if chosen_assignment is not None:
                                cid, aid = chosen_assignment
                                filtered = filtered[
                                    (filtered["Course ID"] == cid) &
                                    (filtered["Assignment ID"] == aid)
                                ]

                            st.caption(f"Showing {len(filtered):,} comments. Raw and cleaned text may contain identifying information.")
                            st.dataframe(filtered, use_container_width=True)

                            # Protect CSV cells from spreadsheet formula execution.
                            csv_frame = filtered.copy()
                            for column in csv_frame.select_dtypes(include=["object", "string"]).columns:
                                csv_frame[column] = csv_frame[column].map(
                                    lambda value: "'" + value if isinstance(value, str)
                                    and value.lstrip().startswith(("=", "+", "-", "@")) else value
                                )
                            st.download_button(
                                "Download comments CSV",
                                csv_frame.to_csv(index=False).encode("utf-8-sig"),
                                file_name="canvas_comments.csv",
                                mime="text/csv",
                                key="comments_csv",
                            )
                            st.caption("Downloads reflect the current comment filters. Diagnostics cover the entire extraction.")

                        sheets = {
                            "Comments": filtered if not comments.empty else comments,
                            "Diagnostics": diagnostics,
                            "Assignment Inventory": inventory,
                            "Errors": errors,
                        }
                        comments_excel = comments_excel_bytes(sheets)
                        if comments_excel is not None:
                            st.download_button(
                                "Download comments Excel",
                                comments_excel,
                                file_name="canvas_comments.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key="comments_xlsx",
                            )
                        else:
                            st.caption("Install XlsxWriter to enable Excel download.")

        except Exception as exc:
            st.session_state.pop("comments_result", None)
            st.error(f"Comments setup failed: {exc}")
    else:
        st.session_state.pop("comments_result", None)
        st.session_state.pop("comments_discovery", None)
