"""ClassIQ AI academic analytics engine.

Calculates transparent academic indicators from existing workbook data.
This module reads DataFrames only and never modifies the source workbook.
"""

import pandas as pd


PRESENT_STATUSES = {"PRESENT"}
ABSENT_STATUSES = {"ABSENT"}
LOW_MARKS_THRESHOLD = 40.0
LOW_ATTENDANCE_THRESHOLD = 75.0


def _normalise_id(value):
    if pd.isna(value):
        return ""
    return str(value).strip().upper()


def _number_series(series):
    return pd.to_numeric(series, errors="coerce")


def _prepare_marks(marks_df):
    """Return valid, non-test-only marks with a safe percentage column."""
    if marks_df is None or marks_df.empty:
        return pd.DataFrame()

    df = marks_df.copy()

    if "Student_ID" not in df.columns:
        return pd.DataFrame()

    df["Student_ID"] = df["Student_ID"].map(_normalise_id)
    df = df[df["Student_ID"] != ""].copy()

    if "Remarks" in df.columns:
        test_only = (
            df["Remarks"].fillna("").astype(str)
            .str.contains(r"\bTEST ONLY\b", case=False, regex=True)
        )
        df = df.loc[~test_only].copy()

    if "Percentage" in df.columns:
        percentage = _number_series(df["Percentage"])
    elif {"Obtained_Marks", "Total_Marks"}.issubset(df.columns):
        obtained = _number_series(df["Obtained_Marks"])
        total = _number_series(df["Total_Marks"]).replace(0, float("nan"))
        percentage = obtained.div(total).mul(100)
    else:
        return pd.DataFrame()

    df["__percentage"] = percentage
    df = df[
        df["__percentage"].notna()
        & df["__percentage"].between(0, 100)
    ].copy()

    return df


def _attendance_summary(attendance_df):
    """Calculate attendance only when present/absent records are available."""
    result = {
        "rate": None,
        "valid_records": 0,
        "present_records": 0,
        "absent_records": 0,
        "status_counts": {},
    }

    if (
        attendance_df is None
        or attendance_df.empty
        or "Status" not in attendance_df.columns
    ):
        return result

    statuses = (
        attendance_df["Status"].fillna("")
        .astype(str).str.strip().str.upper()
    )

    result["status_counts"] = {
        str(key): int(value)
        for key, value in statuses.value_counts().items()
    }

    present = statuses.isin(PRESENT_STATUSES)
    absent = statuses.isin(ABSENT_STATUSES)
    valid_count = int((present | absent).sum())

    result["present_records"] = int(present.sum())
    result["absent_records"] = int(absent.sum())
    result["valid_records"] = valid_count

    # A PRESENT-only dataset cannot establish the true attendance rate.
    if valid_count > 0 and int(absent.sum()) > 0:
        result["rate"] = round(
            int(present.sum()) / valid_count * 100, 2
        )

    return result


def analyze_class(
    students_df,
    attendance_df,
    marks_df,
    low_marks_threshold=LOW_MARKS_THRESHOLD,
    low_attendance_threshold=LOW_ATTENDANCE_THRESHOLD,
):
    """Return class metrics, cautious risk indicators and data-quality notes."""

    students = (
        students_df.copy()
        if students_df is not None
        else pd.DataFrame()
    )

    if students.empty or "Student_ID" not in students.columns:
        students = pd.DataFrame(columns=["Student_ID", "Name", "Active"])

    students["Student_ID"] = students["Student_ID"].map(_normalise_id)
    students = students[students["Student_ID"] != ""].copy()

    if "Active" in students.columns:
        active_mask = (
            students["Active"].fillna("").astype(str)
            .str.strip().str.upper().isin({"YES", "TRUE", "1", "ACTIVE"})
        )
        active_students = students.loc[active_mask].copy()
    else:
        active_students = students.copy()

    active_ids = set(active_students["Student_ID"])
    clean_marks = _prepare_marks(marks_df)
    attendance = (
        attendance_df.copy()
        if attendance_df is not None
        else pd.DataFrame()
    )

    if not clean_marks.empty:
        clean_marks = clean_marks[
            clean_marks["Student_ID"].isin(active_ids)
        ].copy()

    # Filter inactive students before calculating class attendance.
    if not attendance.empty and "Student_ID" in attendance.columns:
        attendance["Student_ID"] = attendance["Student_ID"].map(_normalise_id)
        attendance = attendance[
            attendance["Student_ID"].isin(active_ids)
        ].copy()
    else:
        attendance = pd.DataFrame()

    attendance_info = _attendance_summary(attendance)

    # Class attendance is not scored when the data cannot establish a rate.
    components = {}
    if attendance_info["rate"] is not None:
        components["attendance"] = attendance_info["rate"]

    if not clean_marks.empty:
        components["academic_performance"] = round(
            float(clean_marks["__percentage"].mean()), 2
        )

    health_index = (
        round(sum(components.values()) / len(components), 2)
        if components else None
    )

    if len(components) == 2:
        health_status = "Calculated"
    elif len(components) == 1:
        health_status = "Provisional - limited indicators"
    else:
        health_status = "Unavailable - insufficient valid data"

    marks_by_student = {}
    if not clean_marks.empty:
        for student_id, group in clean_marks.groupby("Student_ID"):
            marks_by_student[student_id] = group

    attendance_by_student = {}
    if (
        not attendance.empty
        and "Status" in attendance.columns
    ):
        for student_id, group in attendance.groupby("Student_ID"):
            statuses = (
                group["Status"].fillna("")
                .astype(str).str.strip().str.upper()
            )
            valid = statuses.isin(PRESENT_STATUSES | ABSENT_STATUSES)
            present = statuses.isin(PRESENT_STATUSES)
            absent = statuses.isin(ABSENT_STATUSES)

            # Student-level rate is meaningful only if absences are represented.
            if bool(absent.any()) and int(valid.sum()) > 0:
                attendance_by_student[student_id] = round(
                    int(present.sum()) / int(valid.sum()) * 100, 2
                )

    risk_students = []
    trends = []

    for _, student in active_students.iterrows():
        student_id = student["Student_ID"]
        raw_name = student.get("Name", "")
        name = "" if pd.isna(raw_name) else str(raw_name).strip()
        reasons = []

        student_attendance = attendance_by_student.get(student_id)
        if (
            student_attendance is not None
            and student_attendance < low_attendance_threshold
        ):
            reasons.append({
                "type": "Low attendance",
                "value": student_attendance,
                "threshold": low_attendance_threshold,
            })

        group = marks_by_student.get(student_id)
        if group is not None and not group.empty:
            low_count = int(
                (group["__percentage"] < low_marks_threshold).sum()
            )
            if low_count >= 2:
                reasons.append({
                    "type": "Repeated low assessment scores",
                    "count": low_count,
                    "threshold": low_marks_threshold,
                    "note": "Assessment dates are not used to infer recency.",
                })

            if (
                "Assessment_Date" in group.columns
                and len(group) >= 2
            ):
                dated = group.copy()
                dated["__date"] = pd.to_datetime(
                    dated["Assessment_Date"], errors="coerce"
                )
                dated = dated.dropna(subset=["__date"]).sort_values("__date")

                if len(dated) >= 2:
                    first = float(dated.iloc[0]["__percentage"])
                    last = float(dated.iloc[-1]["__percentage"])
                    change = round(last - first, 2)

                    if change > 0:
                        direction = "Improving"
                    elif change < 0:
                        direction = "Declining"
                    else:
                        direction = "Stable"

                    trends.append({
                        "student_id": student_id,
                        "name": name,
                        "direction": direction,
                        "change_percentage_points": change,
                        "dated_assessments": len(dated),
                    })

        if reasons:
            risk_students.append({
                "student_id": student_id,
                "name": name,
                "reasons": reasons,
            })

    total_students = len(active_students)
    valid_mark_records = len(clean_marks)
    valid_attendance_records = attendance_info["valid_records"]

    quality_notes = []
    if attendance_info["rate"] is None:
        quality_notes.append(
            "Attendance rate unavailable: both PRESENT and ABSENT "
            "records are needed."
        )

    original_marks = (
        marks_df if marks_df is not None else pd.DataFrame()
    )
    if (
        not original_marks.empty
        and "Assessment_Date" in original_marks.columns
        and original_marks["Assessment_Date"].isna().any()
    ):
        quality_notes.append(
            "Some assessment dates are missing; recent trends may be unavailable."
        )

    if total_students == 0:
        quality_notes.append("No active student records were available.")
    if valid_mark_records == 0:
        quality_notes.append("No valid academic percentages were available.")

    return {
        "active_students": total_students,
        "valid_assessment_records": valid_mark_records,
        "attendance_records": len(attendance),
        "valid_present_absent_records": valid_attendance_records,
        "class_average_percentage": components.get("academic_performance"),
        "attendance_rate_percentage": attendance_info["rate"],
        "class_health_index": health_index,
        "health_status": health_status,
        "health_components": components,
        "risk_students": risk_students,
        "performance_trends": trends,
        "quality_notes": quality_notes,
        "thresholds": {
            "low_marks_percentage": low_marks_threshold,
            "low_attendance_percentage": low_attendance_threshold,
        },
    }
