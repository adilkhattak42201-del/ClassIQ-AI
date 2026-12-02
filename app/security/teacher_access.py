def is_admin(current_user):
    return bool(current_user and current_user.get("role") == "admin")


def filter_students_for_user(students, current_user):
    """Return all students for Admin and assigned classes for Teachers."""
    if is_admin(current_user):
        return students.copy()

    if not current_user or current_user.get("role") != "teacher":
        return students.iloc[0:0].copy()

    assigned = current_user.get("assigned_classes", [])
    if not isinstance(assigned, (list, tuple)):
        return students.iloc[0:0].copy()

    assigned_keys = set()
    for item in assigned:
        if not isinstance(item, dict):
            continue
        key = tuple(
            str(item.get(column, "")).strip().casefold()
            for column in ("Course", "Batch", "Section")
        )
        if all(key):
            assigned_keys.add(key)

    if not assigned_keys:
        return students.iloc[0:0].copy()

    required = {"Course", "Batch", "Section"}
    if not required.issubset(students.columns):
        return students.iloc[0:0].copy()

    mask = students.apply(
        lambda row: (
            str(row["Course"]).strip().casefold(),
            str(row["Batch"]).strip().casefold(),
            str(row["Section"]).strip().casefold()
        ) in assigned_keys,
        axis=1
    )
    return students.loc[mask].copy()
