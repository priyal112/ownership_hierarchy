"""

Step 1:
Read CSV and Excel files dynamically

This function does not depend on:
- A particular file name
- A particular Excel sheet name
- A particular number of sheets
- Fixed column names
"""

import pandas as pd
from pathlib import Path
from itertools import combinations

def load_source_file(file_path):

    #Convert the input path into a Path object
    file_path = Path(file_path)

    # Check whether the file exists
    if not file_path.exists():
        raise FileNotFoundError(
            f"Source file not found: {file_path}"
        )

    # Identify the file extension
    file_extension = file_path.suffix.lower()

    # Read CSV files
    if file_extension == ".csv":

        # Use the file name as the table name
        table_name = file_path.stem

        data = pd.read_csv(file_path)

        return {table_name: data}

    # Read Excel files
    elif file_extension in [".xlsx", ".xls"]:

        # Read every sheet without assuming sheet names
        excel_data = pd.read_excel(
            file_path,
            sheet_name=None
        )

        # Return all sheets as separate DataFrames
        return excel_data

    # Reject unsupported file types
    else:
        raise ValueError(
            "Unsupported file format. "
            "Please provide a CSV or Excel file."
        )


# =====================================================
# STEP 2: DYNAMIC TABLE PROFILING
# =====================================================

def profile_source_tables(source_tables):
    """
    Inspect every discovered table dynamically

    For each table, identify:
    - Number of rows and columns
    - Column names
    - Data types
    - Missing values
    - Unique values
    - Sample records

    No fixed table or column names are used
    """

    print("\nDYNAMIC SOURCE PROFILING")
    print("========================")

    # Loop through every discovered table
    for table_name, dataframe in source_tables.items():

        print("\n" + "=" * 60)
        print(f"TABLE NAME: {table_name}")
        print("=" * 60)

        # Get total rows and columns
        total_rows, total_columns = dataframe.shape

        print(f"Total Rows: {total_rows}")
        print(f"Total Columns: {total_columns}")

        # Inspect every column
        print("\nCOLUMN ANALYSIS")
        print("-" * 60)

        for column in dataframe.columns:

            # Get the column data
            column_data = dataframe[column]

            # Detect the data type
            data_type = str(column_data.dtype)

            # Count missing values
            missing_count = column_data.isna().sum()

            # Count distinct non-null values
            unique_count = column_data.nunique()

            # Display sample values
            sample_values = (
                column_data.dropna()
                .astype(str)
                .unique()[:5]
                .tolist()
            )

            print(f"\nColumn: {column}")
            print(f"Data Type: {data_type}")
            print(f"Missing Values: {missing_count}")
            print(f"Unique Values: {unique_count}")
            print(f"Sample Values: {sample_values}")

        # Display sample records
        print("\nSAMPLE RECORDS")
        print("-" * 60)

        print(dataframe.head(5).to_string(index=False))



# =====================================================
# STEP 3: DYNAMIC OWNERSHIP FIELD DETECTION
# =====================================================

def detect_ownership_fields(source_tables):
    """
    Detect possible ownership-related columns.

    Improvements:
    - Match more specific patterns first.
    - Distinguish IDs from names.
    - Avoid classifying Ownership_Percentage as Owner ID.
    - Return suggestions for user validation.
    """

    # Define possible business meanings.
    # Specific patterns are checked before general patterns.

    field_patterns = {

        "OWNERSHIP_PERCENTAGE": [
            "ownership_percentage",
            "ownership_percent",
            "share_percentage",
            "shareholding_percentage",
            "equity_percent",
            "investment_ratio"
        ],

        "OWNED_ENTITY_ID": [
            "owned_entity_id",
            "owned_entity_code",
            "subsidiary_id",
            "child_entity_id",
            "investee_id"
        ],

        "OWNED_ENTITY_NAME": [
            "owned_entity_name",
            "subsidiary_name",
            "child_entity_name",
            "investee_name"
        ],

        "OWNER_ID": [
            "owner_id",
            "owner_entity_id",
            "owner_code",
            "shareholder_id",
            "investor_id",
            "parent_entity_id"
        ],

        "OWNER_NAME": [
            "owner_name",
            "owner_entity_name",
            "shareholder_name",
            "investor_name"
        ],

        "ENTITY_ID": [
            "entity_id",
            "company_id",
            "party_id",
            "organization_id"
        ],

        "ENTITY_NAME": [
            "entity_name",
            "company_name",
            "party_name",
            "organization_name"
        ]
    }

    detected_fields = []

    print("\nDYNAMIC OWNERSHIP FIELD DETECTION")
    print("================================")

    # Inspect every discovered table.
    for table_name, dataframe in source_tables.items():

        for column in dataframe.columns:

            # Normalize the column name.
            normalized_column = (
                str(column)
                .strip()
                .lower()
                .replace(" ", "_")
                .replace("-", "_")
            )

            # Check patterns in the defined order.
            for business_field, patterns in field_patterns.items():

                matched_pattern = None

                # Look for an exact pattern match.
                for pattern in patterns:

                    if normalized_column == pattern:
                        matched_pattern = pattern
                        break

                # If exact match was not found,
                # check whether a known pattern appears
                # as a complete underscore-separated part.
                if matched_pattern is None:

                    column_parts = normalized_column.split("_")

                    for pattern in patterns:

                        pattern_parts = pattern.split("_")

                        for start in range(
                            len(column_parts) - len(pattern_parts) + 1
                        ):

                            if column_parts[
                                start:start + len(pattern_parts)
                            ] == pattern_parts:

                                matched_pattern = pattern
                                break

                        if matched_pattern:
                            break

                # Save the first matching suggestion.
                if matched_pattern:

                    detected_fields.append({

                        "table": table_name,

                        "source_column": column,

                        "suggested_meaning": business_field,

                        "matched_pattern": matched_pattern,

                        "status": "Needs user confirmation"

                    })

                    break

    # Display detected suggestions.
    for field in detected_fields:

        print("\nTable:", field["table"])
        print("Column:", field["source_column"])
        print("Suggested Meaning:",
              field["suggested_meaning"])
        print("Matched Pattern:",
              field["matched_pattern"])
        print("Status:", field["status"])

    return detected_fields



# =====================================================
# STEP 4: VALIDATE DETECTED OWNERSHIP FIELDS
# =====================================================

def validate_ownership_fields(source_tables, detected_fields):
    """
    Validate detected ownership fields using actual data.

    Checks:
    1. Missing values
    2. Duplicate values in entity ID columns
    3. Numeric ownership percentages
    4. Ownership percentages between 0 and 100
    5. Whether Owner IDs exist in an entity master
    6. Whether Owned Entity IDs exist in an entity master

    This function does not modify the source data.
    """

    print("\nOWNERSHIP FIELD VALIDATION")
    print("==========================")

    # Store validation results
    validation_results = []

    # -------------------------------------------------
    # CHECK 1: Identify possible Entity ID columns
    # -------------------------------------------------

    entity_id_columns = []

    for field in detected_fields:

        if field["suggested_meaning"] == "ENTITY_ID":

            table_name = field["table"]
            column_name = field["source_column"]

            dataframe = source_tables[table_name]

            # Collect non-null entity IDs
            entity_ids = set(
                dataframe[column_name]
                .dropna()
                .astype(str)
                .str.strip()
            )

            entity_id_columns.append({
                "table": table_name,
                "column": column_name,
                "values": entity_ids
            })

    # -------------------------------------------------
    # CHECK 2: Validate each detected field
    # -------------------------------------------------

    for field in detected_fields:

        table_name = field["table"]
        column_name = field["source_column"]
        business_meaning = field["suggested_meaning"]

        dataframe = source_tables[table_name]
        column_data = dataframe[column_name]

        # Count missing values.
        missing_count = int(column_data.isna().sum())

        # Create a validation result.
        result = {
            "table": table_name,
            "column": column_name,
            "meaning": business_meaning,
            "missing_values": missing_count,
            "status": "REVIEW"
        }

        # -------------------------------------------------
        # Validate Entity ID
        # -------------------------------------------------

        if business_meaning == "ENTITY_ID":

            non_null_values = column_data.dropna()

            duplicate_count = int(
                non_null_values.duplicated().sum()
            )

            result["duplicate_values"] = duplicate_count

            if duplicate_count == 0 and missing_count == 0:
                result["status"] = "VALID"
            else:
                result["status"] = "REVIEW"

        # -------------------------------------------------
        # Validate Ownership Percentage
        # -------------------------------------------------

        elif business_meaning == "OWNERSHIP_PERCENTAGE":

            numeric_values = pd.to_numeric(
                column_data,
                errors="coerce"
            )

            invalid_numeric = int(
                (column_data.notna() & numeric_values.isna()).sum()
            )

            out_of_range = int(
                (
                    numeric_values.notna()
                    & (
                        (numeric_values < 0)
                        | (numeric_values > 100)
                    )
                ).sum()
            )

            result["invalid_numeric_values"] = invalid_numeric
            result["out_of_range_values"] = out_of_range

            if (
                missing_count == 0
                and invalid_numeric == 0
                and out_of_range == 0
            ):
                result["status"] = "VALID"
            else:
                result["status"] = "REVIEW"

        # -------------------------------------------------
        # Validate Owner and Owned Entity IDs
        # -------------------------------------------------

        elif business_meaning in [
            "OWNER_ID",
            "OWNED_ENTITY_ID"
        ]:

            # Check IDs against the available entity master
            source_values = set(
                column_data.dropna().astype(str).str.strip()
            )

            if entity_id_columns:

                known_entity_ids = set()

                for entity_info in entity_id_columns:
                    known_entity_ids.update(
                        entity_info["values"]
                    )

                unmatched_values = source_values - known_entity_ids

                result["unmatched_entity_ids"] = len(
                    unmatched_values
                )

                if missing_count == 0 and not unmatched_values:
                    result["status"] = "VALID"
                else:
                    result["status"] = "REVIEW"

            else:

                result["status"] = "REVIEW"
                result["note"] = (
                    "No Entity ID reference found. "
                    "User must confirm the mapping."
                )

        validation_results.append(result)

    # -------------------------------------------------
    # DISPLAY VALIDATION RESULTS
    # -------------------------------------------------

    for result in validation_results:

        print("\nTable:", result["table"])
        print("Column:", result["column"])
        print("Meaning:", result["meaning"])
        print("Missing Values:", result["missing_values"])
        print("Status:", result["status"])

        if "duplicate_values" in result:
            print(
                "Duplicate Values:",
                result["duplicate_values"]
            )

        if "invalid_numeric_values" in result:
            print(
                "Invalid Numeric Values:",
                result["invalid_numeric_values"]
            )

        if "out_of_range_values" in result:
            print(
                "Out-of-Range Values:",
                result["out_of_range_values"]
            )

        if "unmatched_entity_ids" in result:
            print(
                "Unmatched Entity IDs:",
                result["unmatched_entity_ids"]
            )

        if "note" in result:
            print("Note:", result["note"])

    return validation_results



# -------------------------------------------------
# Step 5 : Detect common columns between tables
# -------------------------------------------------


def detect_common_columns(source_tables):

    print("\nDYNAMIC RELATIONSHIP KEY DETECTION")
    print("=================================")

    column_locations = {}

    # Collect each column name and the tables where it appears
    for table_name, dataframe in source_tables.items():
        for column in dataframe.columns:

            normalized_column = (
                str(column)
                .strip()
                .lower()
                .replace(" ", "_")
                .replace("-", "_")
            )

            if normalized_column not in column_locations:
                column_locations[normalized_column] = []

            column_locations[normalized_column].append({
                "table": table_name,
                "column": column
            })

    common_columns = []

    # A possible common key must appear in at least two tables
    for normalized_column, locations in column_locations.items():

        unique_tables = set(
            item["table"] for item in locations
        )

        if len(unique_tables) >= 2:

            result = {
                "column": normalized_column,
                "tables": list(unique_tables),
                "locations": locations,
                "status": "Needs validation"
            }

            common_columns.append(result)

            print("\nPossible Common Column:", normalized_column)
            print("Found In Tables:", ", ".join(unique_tables))
            print("Status: Needs validation")

    if not common_columns:
        print("\nNo common column names found across tables.")

    return common_columns


# =====================================================
# Step 6 — Validate possible join keys
# =====================================================


def validate_common_columns(source_tables, common_columns):
    """
    Compare every possible pair of tables containing
    the same column name.

    This function only validates possible join keys
    It does not join or modify source tables
    """

    print("\nCOMMON COLUMN VALIDATION")
    print("========================")

    join_key_results = []

    for common_column in common_columns:

        column_name = common_column["column"]
        locations = common_column["locations"]

        # Compare every possible pair of tables.
        for first_location, second_location in combinations(
            locations, 2
        ):

            first_table = first_location["table"]
            second_table = second_location["table"]

            first_column = first_location["column"]
            second_column = second_location["column"]

            first_data = source_tables[first_table][first_column]
            second_data = source_tables[second_table][second_column]

            first_values = first_data.dropna().astype(str).str.strip()
            second_values = second_data.dropna().astype(str).str.strip()

            first_set = set(first_values)
            second_set = set(second_values)

            first_duplicates = int(first_values.duplicated().sum())
            second_duplicates = int(second_values.duplicated().sum())

            first_missing = int(first_data.isna().sum())
            second_missing = int(second_data.isna().sum())

            matching_values = len(first_set.intersection(second_set))

            # Determine the possible relationship type.
            if first_missing > 0 or second_missing > 0:
                status = "REVIEW - Missing values"

            elif matching_values == 0:
                status = "REVIEW - No matching values"

            elif first_duplicates == 0 and second_duplicates == 0:
                status = "POSSIBLE ONE-TO-ONE"

            elif first_duplicates == 0 and second_duplicates > 0:
                status = "POSSIBLE ONE-TO-MANY"

            elif first_duplicates > 0 and second_duplicates == 0:
                status = "POSSIBLE MANY-TO-ONE"

            else:
                status = "REVIEW - Duplicates in both tables"

            result = {
                "column": column_name,
                "first_table": first_table,
                "second_table": second_table,
                "first_duplicates": first_duplicates,
                "second_duplicates": second_duplicates,
                "matching_values": matching_values,
                "first_missing": first_missing,
                "second_missing": second_missing,
                "status": status
            }

            join_key_results.append(result)

            print("\nCommon Column:", column_name)
            print("Tables:", first_table, "<->", second_table)
            print("Duplicates:", first_duplicates, "/", second_duplicates)
            print("Matching Values:", matching_values)
            print("Missing Values:", first_missing, "/", second_missing)
            print("Status:", status)

    return join_key_results





# =====================================================
# TESTING STEPS 
# =====================================================

if __name__ == "__main__":

    source_path = input(
        "Enter CSV or Excel file path: "
    ).strip().strip('"')

    try:

        # Load source file.
        source_tables = load_source_file(source_path)

        print("\nSTEP 1: SOURCE FILE LOADED")

        # Profile all source tables.
        profile_source_tables(source_tables)

        # Detect possible ownership fields.
        detected_fields = detect_ownership_fields(
            source_tables
        )

        # STEP 4: Validate detected ownership fields.
        validation_results = validate_ownership_fields(
            source_tables,
            detected_fields
        )

        common_columns = detect_common_columns(source_tables)

        join_key_results = validate_common_columns(
            source_tables,
            common_columns
        )

        print("\nTOTAL FIELD SUGGESTIONS:",
              len(detected_fields))

    except Exception as error:

        print(f"Error: {error}")