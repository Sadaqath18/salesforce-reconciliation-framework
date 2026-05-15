import pandas as pd
import os
import json
import re
import time
import logging
from openpyxl.styles import Font
from openpyxl.styles import PatternFill
from difflib import get_close_matches

# =========================
# CREATE REPORTS FOLDER
# =========================

os.makedirs("reports", exist_ok=True)

# =========================
# LOGGING CONFIGURATION
# =========================

logging.basicConfig(
    level=logging.INFO,
    format=("%(asctime)s | " "%(levelname)s | " "%(message)s"),
    handlers=[
        logging.FileHandler("reports/reconciliation.log"),
        logging.StreamHandler(),
    ],
)
# =========================
# LOAD CONFIG
# =========================

with open("config.json") as config_file:
    config = json.load(config_file)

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
def apply_transformations(
    value,
    transformation_logic="",
):

    if pd.isnull(value):

        return ""

    value = str(value).strip()

    transformation_logic = str(transformation_logic).strip().lower()

    # =========================
    # REMOVE .INVALID
    # =========================

    if transformation_logic == "remove_invalid":

        if value.endswith(".invalid"):

            value = value.replace(
                ".invalid",
                "",
            )

    # =========================
    # UPPERCASE
    # =========================

    elif transformation_logic == "uppercase":

        value = value.upper()

    # =========================
    # LOWERCASE
    # =========================

    elif transformation_logic == "lowercase":

        value = value.lower()

    # =========================
    # DIGITS ONLY
    # =========================

    elif transformation_logic == "digits_only":

        value = re.sub(
            r"\D",
            "",
            value,
        )

    # =========================
    # TRIM
    # =========================

    elif transformation_logic == "trim":

        value = value.strip()

    return value


# =========================
# CLEAN EXCEL VALUES
# =========================


def clean_excel_value(value):

    if pd.isnull(value):

        return ""

    value = str(value)

    # Remove illegal Excel characters

    illegal_characters = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")

    value = illegal_characters.sub(
        "",
        value,
    )

    # Prevent Excel formula injection

    if value.startswith(
        (
            "=",
            "+",
            "-",
            "@",
        )
    ):

        value = "'" + value

    return value


# =========================
# VALIDATE FILES
# =========================


def validate_files(source_path, target_path):
    if not os.path.exists(source_path):

        logging.error(f"Source file missing: " f"{source_path}")

        return False

    if not os.path.exists(target_path):

        logging.error(f"Target file missing: " f"{target_path}")

        return False

    return True


# =========================
# LOAD DATA
# =========================


def load_data(
    source_path,
    target_path,
    mapping_path,
):

    try:
        source_df = pd.read_csv(
            source_path,
            low_memory=False,
            encoding="utf-8",
            on_bad_lines="skip",
        )

    except UnicodeDecodeError:

        source_df = pd.read_csv(
            source_path,
            low_memory=False,
            encoding="latin1",
            on_bad_lines="skip",
        )

    try:

        target_df = pd.read_csv(
            target_path,
            low_memory=False,
            encoding="utf-8",
            on_bad_lines="skip",
        )

    except UnicodeDecodeError:

        target_df = pd.read_csv(
            target_path,
            low_memory=False,
            encoding="latin1",
            on_bad_lines="skip",
        )

    mapping_df = None

    if mapping_path and os.path.exists(mapping_path):

        try:

            mapping_df = pd.read_excel(mapping_path)

        except Exception as error:

            logging.error(f"Failed to read mapping file: " f"{mapping_path}")

            logging.error(str(error))

            return (
                source_df,
                target_df,
                None,
            )

    return (
        source_df,
        target_df,
        mapping_df,
    )


# =========================
# PREPARE DATAFRAMES
# =========================


def prepare_dataframes(
    source_df,
    target_df,
    source_key_field,
    target_key_field,
):

    # Normalize source key

    source_df[source_key_field] = (
        source_df[source_key_field]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .str.replace(
            ".0",
            "",
            regex=False,
        )
    )

    # Normalize target key

    target_df[target_key_field] = (
        target_df[target_key_field]
        .fillna("")
        .astype(str)
        .str.strip()
        .str.lower()
        .str.replace(
            ".0",
            "",
            regex=False,
        )
    )

    # Valid reconciliation rows

    valid_source_df = source_df[source_df[source_key_field] != ""].copy()

    valid_target_df = target_df[target_df[target_key_field] != ""].copy()

    return (
        source_df,
        target_df,
        valid_source_df,
        valid_target_df,
    )


# =========================
# RECONCILIATION ANALYSIS
# =========================


def analyze_reconciliation(
    source_df,
    target_df,
    valid_source_df,
    valid_target_df,
    source_key_field,
    target_key_field,
):

    # Source duplicates

    source_duplicates = valid_source_df[
        valid_source_df.duplicated(
            subset=[source_key_field],
            keep=False,
        )
    ]

    # Target duplicates

    target_duplicates = valid_target_df[
        valid_target_df.duplicated(
            subset=[target_key_field],
            keep=False,
        )
    ]

    # Missing in target

    missing_in_target = source_df[
        ~source_df[source_key_field].isin(target_df[target_key_field])
    ]

    # Extra in target

    extra_in_target = target_df[
        ~target_df[target_key_field].isin(source_df[source_key_field])
    ]

    return (
        source_duplicates,
        target_duplicates,
        missing_in_target,
        extra_in_target,
    )


# =========================
# FIELD COMPARISON ENGINE
# =========================
def compare_records(
    valid_source_df,
    valid_target_df,
    mapping_df,
    source_key_field,
    target_key_field,
    ignored_fields,
):

    total_comparisons = 0

    matched_comparisons = 0

    mismatch_data = []

    match_rows = []
    mismatch_rows = []
    prepared_mappings = []

    for _, mapping_row in mapping_df.iterrows():

        source_field = normalize_value(mapping_row["FC Field API Name"])

        target_field = normalize_value(mapping_row["NPC Field API Name"])

        if not source_field:

            continue

        if not target_field:

            continue

        if source_field in ignored_fields or target_field in ignored_fields:

            continue

        prepared_mappings.append(
            {
                "source_field": source_field,
                "target_field": target_field,
                "transformation_logic": str(
                    mapping_row.get(
                        "Transformation Logic",
                        "",
                    )
                ),
            }
        )

    try:

        merged_df = valid_source_df.merge(
            valid_target_df,
            left_on=source_key_field,
            right_on=target_key_field,
            suffixes=("_source", "_target"),
            validate="one_to_one",
        )

    except Exception as error:

        logging.error("Merge validation failed")

        logging.error(str(error))

        return (
            [],
            [],
            [],
            0,
            0,
            0,
        )
    merged_columns = merged_df.columns

    for row in merged_df.itertuples(
        index=False,
        name=None,
    ):

        row = dict(
            zip(
                merged_columns,
                row,
            )
        )

        # =========================
        # MATCH TAB ROWS
        # =========================

        source_match_row = {"Org": "Source"}

        target_match_row = {"Org": "Target"}

        source_mismatch_row = {"Org": "Source"}

        target_mismatch_row = {"Org": "Target"}

        has_mismatch = False

        for column in valid_target_df.columns:

            source_column_name = f"{column}_source"

            target_column_name = f"{column}_target"

            # Source values

            if source_column_name in row:

                source_match_row[column] = row[source_column_name]

            elif column in row:

                source_match_row[column] = row[column]

            else:

                source_match_row[column] = ""

            # Target values

            if target_column_name in row:

                target_match_row[column] = row[target_column_name]

            elif column in row:

                target_match_row[column] = row[column]

            else:

                target_match_row[column] = ""

        match_rows.append(source_match_row)

        match_rows.append(target_match_row)

        # =========================
        # FIELD COMPARISON
        # =========================

        for mapping in prepared_mappings:

            source_field = mapping["source_field"]

            target_field = mapping["target_field"]

            transformation_logic = mapping["transformation_logic"]

            if str(transformation_logic).strip().lower() == "nan":

                transformation_logic = ""

            comparison_source_col = f"{source_field}_source"

            comparison_target_col = f"{target_field}_target"

            # Validate columns

            if comparison_source_col not in row:

                continue

            if comparison_target_col not in row:

                continue

            total_comparisons += 1

            source_value = apply_transformations(
                normalize_value(row[comparison_source_col]),
                transformation_logic,
            )

            target_value = apply_transformations(
                normalize_value(row[comparison_target_col]),
                transformation_logic,
            )

            if source_value == target_value:

                matched_comparisons += 1

            else:

                mismatch_type = "Value Difference"

                # Case-only difference

                if str(source_value).lower() == str(target_value).lower():

                    mismatch_type = "Case Difference"

                # Format-only difference

                elif (
                    re.sub(
                        r"\W",
                        "",
                        str(source_value),
                    ).lower()
                    == re.sub(
                        r"\W",
                        "",
                        str(target_value),
                    ).lower()
                ):

                    mismatch_type = "Format Difference"

                # Missing values

                elif source_value == "" and target_value != "":

                    mismatch_type = "Missing In Source"

                elif target_value == "" and source_value != "":

                    mismatch_type = "Missing In Target"

                has_mismatch = True

                source_mismatch_row[source_field] = source_value

                target_mismatch_row[target_field] = target_value

                source_mismatch_row[source_key_field] = row.get(
                    f"{source_key_field}_source",
                    "",
                )

                target_mismatch_row[target_key_field] = row.get(
                    f"{target_key_field}_target",
                    "",
                )

                mismatch_data.append(
                    {
                        "Source Key": row.get(
                            f"{source_key_field}_source",
                            row.get(
                                source_key_field,
                                "",
                            ),
                        ),
                        "Target Key": row.get(
                            f"{target_key_field}_target",
                            row.get(
                                target_key_field,
                                "",
                            ),
                        ),
                        "Source Field": source_field,
                        "Target Field": target_field,
                        "Source Value": source_value,
                        "Target Value": target_value,
                        "Transformation Logic": transformation_logic,
                        "Mismatch Type": mismatch_type,
                    }
                )

        if has_mismatch:

            mismatch_rows.append(source_mismatch_row)
            mismatch_rows.append(target_mismatch_row)

    if total_comparisons > 0:

        match_percentage = round(
            (matched_comparisons / total_comparisons) * 100,
            2,
        )

    else:

        match_percentage = 0

    return (
        mismatch_data,
        mismatch_rows,
        match_rows,
        match_percentage,
        total_comparisons,
        matched_comparisons,
    )


# =========================
# VALIDATE MAPPING
# =========================


def validate_mapping(
    mapping_df,
    source_df,
    target_df,
):

    required_columns = [
        "FC Field API Name",
        "NPC Field API Name",
    ]

    # Validate mapping columns exist

    for column in required_columns:

        if column not in mapping_df.columns:

            logging.error(f"Missing mapping column: " f"{column}")

            return False

    # Validate mapping rows

    for _, mapping_row in mapping_df.iterrows():

        source_field = normalize_value(mapping_row["FC Field API Name"])

        target_field = normalize_value(mapping_row["NPC Field API Name"])

        if not source_field:
            continue

        if not target_field:
            continue

        # Validate source field exists

        if source_field not in source_df.columns:

            logging.warning(f"Source field missing: " f"{source_field}")

        # Validate target field exists

        if target_field not in target_df.columns:

            logging.warning(f"Target field missing: " f"{target_field}")

    # =========================
    # DUPLICATE MAPPING CHECK
    # =========================

    duplicate_source_fields = (
        mapping_df["FC Field API Name"].dropna().str.strip().str.lower().duplicated()
    )

    if duplicate_source_fields.any():

        logging.warning("Duplicate source field " "mappings detected")

    duplicate_target_fields = (
        mapping_df["NPC Field API Name"].dropna().str.strip().str.lower().duplicated()
    )

    if duplicate_target_fields.any():

        logging.warning("Duplicate target field " "mappings detected")

    return True


# =========================
# GENERATE MAPPING TEMPLATE
# =========================
def generate_mapping_template(
    source_df,
    target_df,
    output_path,
):

    mapping_rows = []

    source_columns = set(source_df.columns)

    target_columns = set(target_df.columns)

    # Exact + fuzzy matches

    for source_column in sorted(source_columns):

        suggested_target = ""

        # Exact match

        if source_column in target_columns:

            suggested_target = source_column

        else:

            fuzzy_matches = get_close_matches(
                source_column,
                target_columns,
                n=1,
                cutoff=0.6,
            )

            if fuzzy_matches:

                suggested_target = fuzzy_matches[0]

        mapping_rows.append(
            {
                "FC Field API Name": source_column,
                "NPC Field API Name": suggested_target,
                "Transformation Logic": "",
            }
        )

    mapping_template_df = pd.DataFrame(mapping_rows)

    mapping_template_df.to_excel(
        output_path,
        index=False,
    )

    logging.info(f"Generated mapping template: " f"{output_path}")


# =========================
# VALIDATE CONFIG
# =========================


def validate_config(config):

    if "objects" not in config:

        logging.error("Missing 'objects' " "section in config")

        return False

    if not isinstance(
        config["objects"],
        list,
    ):

        logging.error("'objects' must be a list")

        return False

    required_object_keys = [
        "object_name",
        "source",
        "target",
        "mapping_file",
        "ignored_fields",
    ]

    required_source_keys = [
        "file",
        "key_field",
    ]

    required_target_keys = [
        "file",
        "key_field",
    ]

    for object_config in config["objects"]:

        # Object keys

        for key in required_object_keys:

            if key not in object_config:

                logging.error(f"Missing config key: " f"{key}")

                return False

        # Source keys

        for key in required_source_keys:

            if key not in object_config["source"]:

                logging.error(f"Missing source config key: " f"{key}")

                return False

        # Target keys

        for key in required_target_keys:

            if key not in object_config["target"]:

                logging.error(f"Missing target config key: " f"{key}")

                return False

    return True


# =========================
# PROCESS FILES
# =========================

source_folder = "source"

target_folder = "target"

mapping_folder = "mappings"

summary_data = []
if not validate_config(config):

    raise Exception("Invalid config")

for object_config in config["objects"]:
    start_time = time.time()
    object_name = object_config["object_name"]

    print("\n")
    print("=" * 60)
    logging.info(f"PROCESSING: " f"{object_name}")
    print("=" * 60)

    source_config = object_config["source"]

    target_config = object_config["target"]

    source_file = source_config["file"]

    target_file = target_config["file"]

    SOURCE_KEY_FIELD = source_config["key_field"].strip().lower()

    TARGET_KEY_FIELD = target_config["key_field"].strip().lower()

    mapping_file = object_config["mapping_file"]

    default_ignored_fields = [
        field.strip().lower() for field in config.get("default_ignored_fields", [])
    ]

    object_ignored_fields = [
        field.strip().lower() for field in object_config["ignored_fields"]
    ]

    ignored_fields = list(set(default_ignored_fields + object_ignored_fields))

    mapping_path = os.path.join(mapping_folder, mapping_file)
    source_path = os.path.join(source_folder, source_file)
    target_path = os.path.join(target_folder, target_file)
    if not os.path.exists(mapping_path):

        logging.warning(f"Mapping file missing. " f"Generating template...")

        source_df, target_df, _ = load_data(
            source_path,
            target_path,
            mapping_path=None,
        )

        generate_mapping_template(
            source_df,
            target_df,
            mapping_path,
        )
        continue

    # =========================
    # FILE VALIDATION
    # =========================

    if not validate_files(source_path, target_path):

        continue

    # =========================
    # LOAD DATA
    # =========================

    source_df, target_df, mapping_df = load_data(source_path, target_path, mapping_path)
    source_df.columns = source_df.columns.str.strip().str.lower()

    target_df.columns = target_df.columns.str.strip().str.lower()
    if mapping_df is None:

        logging.error(f"Invalid or unreadable " f"mapping file: " f"{mapping_path}")

        continue
    # =========================
    # VALIDATE KEY FIELD
    # =========================

    if SOURCE_KEY_FIELD not in source_df.columns:

        logging.error(f"{SOURCE_KEY_FIELD} missing in source")

        continue

    if TARGET_KEY_FIELD not in target_df.columns:

        logging.error(f"{TARGET_KEY_FIELD} missing in target")

        continue
    original_source_rows = len(source_df)
    original_target_rows = len(target_df)
    (
        source_df,
        target_df,
        valid_source_df,
        valid_target_df,
    ) = prepare_dataframes(
        source_df,
        target_df,
        SOURCE_KEY_FIELD,
        TARGET_KEY_FIELD,
    )
    if not validate_mapping(
        mapping_df,
        source_df,
        target_df,
    ):

        continue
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

    (
        source_duplicates,
        target_duplicates,
        missing_in_target,
        extra_in_target,
    ) = analyze_reconciliation(
        source_df,
        target_df,
        valid_source_df,
        valid_target_df,
        SOURCE_KEY_FIELD,
        TARGET_KEY_FIELD,
    )

    # =========================
    # NULL PROFILING
    # =========================

    null_profile_data = []

    (
        mismatch_data,
        mismatch_rows,
        match_rows,
        match_percentage,
        total_comparisons,
        matched_comparisons,
    ) = compare_records(
        valid_source_df,
        valid_target_df,
        mapping_df,
        SOURCE_KEY_FIELD,
        TARGET_KEY_FIELD,
        ignored_fields,
    )

    logging.info(f"Match Percentage: " f"{match_percentage}%")
    logging.info(f"Total Comparisons: {total_comparisons}")
    logging.info(f"Matched Comparisons: {matched_comparisons}")
    logging.info(f"Mismatched Comparisons: {total_comparisons - matched_comparisons}")

    # =========================
    # GENERATE REPORT
    # =========================

    report_path = os.path.join("reports", f"{object_name}_Report.xlsx")

    mismatch_df = pd.DataFrame(mismatch_data)
    mismatch_record_df = pd.DataFrame(mismatch_rows)

    # =========================
    # REMOVE EMPTY COLUMNS
    # =========================

    mismatch_record_df = mismatch_record_df.replace(
        "",
        pd.NA,
    ).dropna(
        axis=1,
        how="all",
    )

    mismatch_record_df = mismatch_record_df.fillna("").apply(
        lambda column: column.map(clean_excel_value)
    )

    # =========================
    # SORT MISMATCHES
    # =========================

    if not mismatch_df.empty:

        mismatch_df = mismatch_df.sort_values(
            by=[
                "Source Key",
                "Source Field",
            ]
        )

    mismatch_df = mismatch_df.apply(lambda column: column.map(clean_excel_value))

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

    with pd.ExcelWriter(
        report_path,
        engine="openpyxl",
    ) as writer:

        missing_in_target.to_excel(
            writer,
            sheet_name="Missing_In_Target",
            index=False,
        )

        extra_in_target.to_excel(writer, sheet_name="Extra_In_Target", index=False)

        source_duplicates.to_excel(writer, sheet_name="Source_Duplicates", index=False)

        target_duplicates.to_excel(writer, sheet_name="Target_Duplicates", index=False)

        mismatch_df.to_excel(writer, sheet_name="Mismatches", index=False)

        mismatch_record_df.to_excel(writer, sheet_name="Mismatch_Records", index=False)

        null_profile_df.to_excel(writer, sheet_name="Null_Profile", index=False)

        match_df.to_excel(writer, sheet_name="Matches", index=False)

        # =========================
        # EXCEL FORMATTING
        # =========================

        for sheet_name in writer.sheets:

            worksheet = writer.sheets[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            header_fill = PatternFill(
                start_color="1F4E78",
                end_color="1F4E78",
                fill_type="solid",
            )

            header_font = Font(
                bold=True,
                color="FFFFFF",
            )

        for column_cells in worksheet.columns:
            try:
                column_letter = column_cells[0].column_letter

                column_length = max(
                    len(str(cell.value)) if cell.value else 0 for cell in column_cells
                )

                adjusted_width = min(
                    column_length + 5,
                    50,
                )

                worksheet.column_dimensions[column_letter].width = adjusted_width

            except Exception:
                continue

# =========================
# AFTER EXCEL WRITER CLOSES
# =========================

logging.info(f"Excel report generated: " f"{report_path}")

end_time = time.time()

processing_time = round(
    end_time - start_time,
    2,
)

logging.info(f"Processing Time: " f"{processing_time} seconds")

# =========================s
# SUMMARY
# =========================
summary_data.append(
    {
        "Object": object_name,
        "Actual Source Rows": original_source_rows,
        "Actual Target Rows": original_target_rows,
        "Valid Source Rows": len(valid_source_df),
        "Valid Target Rows": len(valid_target_df),
        "Missing Records": len(missing_in_target),
        "Extra Records": len(extra_in_target),
        "Mismatch Count": len(mismatch_data),
        "Match Percentage": match_percentage,
        "Processing Time (Seconds)": processing_time,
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
logging.info(f"Summary report generated: " f"{summary_path}")

# Feature	Value:
# transformation engine	very high
# fuzzy mapping suggestions	very high
# better reporting	high
# CLI object selection	high
# mapping auto-generation enhancement	high
# database/API support	higher real-world value
