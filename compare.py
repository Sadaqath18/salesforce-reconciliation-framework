import pandas as pd
import os
import json
import re

# =========================
# CREATE REPORTS FOLDER
# =========================

os.makedirs("reports", exist_ok=True)

# =========================
# LOAD CONFIG
# =========================

with open("config.json") as config_file:
    config = json.load(config_file)

SOURCE_KEY_FIELD = config["default"]["source_key_field"]

TARGET_KEY_FIELD = config["default"]["target_key_field"]

ignored_fields = set(config["default"]["ignored_fields"])

# =========================
# NORMALIZATION
# =========================


def normalize_value(value):

    if pd.isnull(value):
        return ""

    value = str(value).strip().lower()

    # Normalize booleans

    if value == "true":
        return "true"

    if value == "false":
        return "false"

    # Remove trailing .0 from numeric IDs

    if value.endswith(".0"):

        value = value[:-2]

    # Remove trailing commas

    value = value.rstrip(",")

    # Normalize multi-select picklists

    if ";" in value:

        split_values = [item.strip() for item in value.split(";")]

        split_values.sort()

        value = ";".join(split_values)

    # Normalize ONLY actual date strings

    date_pattern = r"^\d{4}-\d{2}-\d{2}"

    if re.match(date_pattern, value):

        try:

            parsed_date = pd.to_datetime(value)

            value = parsed_date.strftime("%Y-%m-%d")

        except:
            pass

    return value


# =========================
# TRANSFORMATION LOGIC
# =========================


def apply_transformations(value):

    if pd.isnull(value):
        return ""

    value = str(value).strip()

    # Remove .invalid suffix from emails

    if value.endswith(".invalid"):

        value = value.replace(".invalid", "")

    return value


# =========================
# CLEAN EXCEL CHARACTERS
# =========================


def clean_excel_value(value):

    if pd.isnull(value):
        return value

    value = str(value)

    value = re.sub(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]", "", value)

    return value


# =========================
# PROCESS FILES
# =========================

source_folder = "source"

target_folder = "target"

mapping_folder = "mappings"

summary_data = []

source_files = [file for file in os.listdir(source_folder) if file.endswith(".csv")]

for file_name in source_files:

    print("\n")
    print("=" * 60)
    print(f"PROCESSING: {file_name}")
    print("=" * 60)

    source_path = os.path.join(source_folder, file_name)

    target_path = os.path.join(target_folder, file_name)

    mapping_path = os.path.join(
        mapping_folder, file_name.replace(".csv", "_Mapping.xlsx")
    )

    # =========================
    # FILE VALIDATION
    # =========================

    if not os.path.exists(target_path):

        print("Target file missing")

        continue

    if not os.path.exists(mapping_path):

        print("Mapping file missing")

        continue

    # =========================
    # LOAD DATA
    # =========================

    source_df = pd.read_csv(
        source_path, low_memory=False, encoding="utf-8", on_bad_lines="skip"
    )

    target_df = pd.read_csv(
        target_path, low_memory=False, encoding="utf-8", on_bad_lines="skip"
    )
    original_source_rows = len(source_df)

    original_target_rows = len(target_df)
    mapping_df = pd.read_excel(mapping_path)

    # =========================
    # CLEAN COLUMN NAMES
    # =========================

    source_df.columns = source_df.columns.str.strip()

    target_df.columns = target_df.columns.str.strip()

    # =========================
    # VALIDATE KEY FIELD
    # =========================

    if SOURCE_KEY_FIELD not in source_df.columns:

        print(f"{SOURCE_KEY_FIELD} missing in source")

        continue

    if TARGET_KEY_FIELD not in target_df.columns:

        print(f"{TARGET_KEY_FIELD} missing in target")

        continue

    # =========================
    # NORMALIZE KEY FIELD
    # =========================
    source_df[SOURCE_KEY_FIELD] = (
        source_df[SOURCE_KEY_FIELD]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .str.replace(".0", "", regex=False)
    )

    target_df[TARGET_KEY_FIELD] = (
        target_df[TARGET_KEY_FIELD]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .str.replace(".0", "", regex=False)
    )

    # =========================
    # VALID RECONCILIATION ROWS
    # =========================

    valid_source_df = source_df[source_df[SOURCE_KEY_FIELD] != ""].copy()

    valid_target_df = target_df[target_df[TARGET_KEY_FIELD] != ""].copy()

    # =========================
    # ROW COUNTS
    # =========================

    print("\n===== ROW COUNTS =====")

    print(f"Total Source Rows: " f"{original_source_rows}")

    print(f"Valid Source Rows: " f"{len(valid_source_df)}")

    print(
        f"Blank Source Key Rows Removed: "
        f"{original_source_rows - len(valid_source_df)}"
    )

    print(f"Total Target Rows: " f"{original_target_rows}")

    print(f"Valid Target Rows: " f"{len(valid_target_df)}")

    print(
        f"Blank Target Key Rows Removed: "
        f"{original_target_rows - len(valid_target_df)}"
    )
    # =========================
    # DUPLICATES
    # =========================

    source_duplicates = valid_source_df[
        valid_source_df.duplicated(subset=[SOURCE_KEY_FIELD], keep=False)
    ]

    target_duplicates = valid_target_df[
        valid_target_df.duplicated(subset=[TARGET_KEY_FIELD], keep=False)
    ]

    # =========================
    # NULL PROFILING
    # =========================

    null_profile_data = []

    # =========================
    # MISSING / EXTRA RECORDS
    # =========================

    missing_in_target = source_df[
        ~source_df[SOURCE_KEY_FIELD].isin(target_df[TARGET_KEY_FIELD])
    ]

    extra_in_target = target_df[
        ~target_df[TARGET_KEY_FIELD].isin(source_df[SOURCE_KEY_FIELD])
    ]

    print("\n===== MISSING IN TARGET =====")

    print(len(missing_in_target))

    print("\n===== EXTRA IN TARGET =====")

    print(len(extra_in_target))

    # =========================
    # FIELD VALUE COMPARISON
    # =========================
    total_comparisons = 0
    matched_comparisons = 0
    mismatch_data = []
    match_rows = []

    print("\n===== FIELD MISMATCHES =====")
    # =========================
    # MERGE SOURCE + TARGET
    # =========================

    merged_df = valid_source_df.merge(
        valid_target_df,
        left_on=SOURCE_KEY_FIELD,
        right_on=TARGET_KEY_FIELD,
        suffixes=("_source", "_target"),
    )

    for _, row in merged_df.iterrows():

        # =========================
        # BUILD MATCH TAB ROWS
        # =========================

        source_match_row = {"Org": "Source"}

        target_match_row = {"Org": "Target"}

        # Add ALL target columns

        for target_column in target_df.columns:

            source_column_name = f"{target_column}_source"

            target_column_name = f"{target_column}_target"

            # Source value

            if source_column_name in row.index:

                source_match_row[target_column] = row[source_column_name]

            elif target_column in row.index:

                source_match_row[target_column] = row[target_column]

            else:

                source_match_row[target_column] = ""

            # Target value

            if target_column_name in row.index:

                target_match_row[target_column] = row[target_column_name]

            elif target_column in row.index:

                target_match_row[target_column] = row[target_column]

            else:

                target_match_row[target_column] = ""

        match_rows.append(source_match_row)

        match_rows.append(target_match_row)

        # =========================
        # COMPARE MAPPED FIELDS
        # =========================

        for _, mapping_row in mapping_df.iterrows():

            source_field = str(mapping_row["FC Field API Name"]).strip()

            target_field = str(mapping_row["NPC Field API Name"]).strip()

            transformation_logic = str(mapping_row.get("Transformation Logic", ""))

            # Ignore fields

            if source_field in ignored_fields or target_field in ignored_fields:

                continue

            # Actual comparison columns

            comparison_source_col = f"{source_field}_source"

            comparison_target_col = f"{target_field}_target"

            # Validate columns exist

            if comparison_source_col not in row.index:

                continue

            if comparison_target_col not in row.index:

                continue
            total_comparisons += 1
            source_value = apply_transformations(
                normalize_value(row[comparison_source_col])
            )

            target_value = apply_transformations(
                normalize_value(row[comparison_target_col])
            )

            # Match

            if source_value == target_value:

                matched_comparisons += 1

            else:

                print(
                    f"{row.get(f'{SOURCE_KEY_FIELD}_source', '')} | "
                    f"{source_field}: "
                    f"{source_value} "
                    f"!= "
                    f"{target_value}"
                )

                mismatch_data.append(
                    {
                        "Key": row.get(
                            f"{SOURCE_KEY_FIELD}_source", row.get(SOURCE_KEY_FIELD, "")
                        ),
                        "Source Field": source_field,
                        "Target Field": target_field,
                        "Source Value": source_value,
                        "Target Value": target_value,
                        "Transformation Logic": transformation_logic,
                    }
                )

    # =========================
    # MATCH PERCENTAGE
    # =========================

    if total_comparisons > 0:

        match_percentage = round((matched_comparisons / total_comparisons) * 100, 2)

    else:

        match_percentage = 0

    print(f"\nMatch Percentage: " f"{match_percentage}%")

    # =========================
    # GENERATE REPORT
    # =========================

    report_path = os.path.join("reports", file_name.replace(".csv", "_Report.xlsx"))

    mismatch_df = pd.DataFrame(mismatch_data).apply(
        lambda column: column.map(clean_excel_value)
    )

    null_profile_df = pd.DataFrame(null_profile_data).apply(
        lambda column: column.map(clean_excel_value)
    )

    match_df = pd.DataFrame(match_rows).apply(
        lambda column: column.map(clean_excel_value)
    )

    # =========================
    # CLEAN EXCEL ILLEGAL CHARACTERS
    # =========================

    missing_in_target = missing_in_target.apply(
        lambda column: column.map(clean_excel_value)
    )

    extra_in_target = extra_in_target.apply(
        lambda column: column.map(clean_excel_value)
    )

    source_duplicates = source_duplicates.apply(
        lambda column: column.map(clean_excel_value)
    )

    target_duplicates = target_duplicates.apply(
        lambda column: column.map(clean_excel_value)
    )

    null_profile_df = null_profile_df.apply(
        lambda column: column.map(clean_excel_value)
    )

    mismatch_df = mismatch_df.apply(lambda column: column.map(clean_excel_value))

    match_df = match_df.apply(lambda column: column.map(clean_excel_value))

    with pd.ExcelWriter(report_path, engine="openpyxl") as writer:

        missing_in_target.to_excel(writer, sheet_name="Missing_In_Target", index=False)

        extra_in_target.to_excel(writer, sheet_name="Extra_In_Target", index=False)

        mismatch_df.to_excel(writer, sheet_name="Field_Mismatches", index=False)

        null_profile_df.to_excel(writer, sheet_name="Null_Profile", index=False)

        source_duplicates.to_excel(writer, sheet_name="Source_Duplicates", index=False)

        target_duplicates.to_excel(writer, sheet_name="Target_Duplicates", index=False)

        match_df.to_excel(writer, sheet_name="Match", index=False)
    print(f"\nExcel report generated:" f" {report_path}")

    # =========================
    # SUMMARY
    # =========================

    summary_data.append(
        {
            "Object": file_name,
            "Actual Source Rows": original_source_rows,
            "Actual Target Rows": original_target_rows,
            "Valid Source Rows": len(source_df),
            "Valid Target Rows": len(target_df),
            "Missing Records": len(missing_in_target),
            "Extra Records": len(extra_in_target),
            "Mismatch Count": len(mismatch_data),
            "Match Percentage": match_percentage,
        }
    )

# =========================
# FINAL SUMMARY
# =========================

summary_df = pd.DataFrame(summary_data)

summary_path = os.path.join("reports", "Reconciliation_Summary.xlsx")
summary_df.to_excel(summary_path, index=False)

print("\n")
print("=" * 60)
print("ALL OBJECTS PROCESSED")
print("=" * 60)
print(f"Summary report generated: {summary_path}")
