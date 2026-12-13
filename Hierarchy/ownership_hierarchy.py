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
import json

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
        ],

        "RELATIONSHIP_ID": [
            "relationship_id"
        ],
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
# Step 7 — Build dynamic table relationship suggestions
# =====================================================

def suggest_table_relationships(join_key_results):
    """
    Generate possible table relationship suggestions
    from the common-column validation results

    Suggestions are not automatically approved
    """

    print("\nDYNAMIC TABLE RELATIONSHIP SUGGESTIONS")
    print("======================================")

    relationship_suggestions = []

    for result in join_key_results:

        column_name = result["column"]

        # Only consider columns that look like identifiers
        identifier_words = [
            "id",
            "code",
            "key",
            "number"
        ]

        column_parts = column_name.lower().split("_")

        is_identifier = any(
            word in column_parts
            for word in identifier_words
        )

        if not is_identifier:
            continue

        # Ignore columns with no matching values
        if result["matching_values"] == 0:
            continue

        first_table = result["first_table"]
        second_table = result["second_table"]

        # Determine the review status
        if (
            result["first_duplicates"] == 0
            and result["second_duplicates"] == 0
            and result["first_missing"] == 0
            and result["second_missing"] == 0
        ):
            status = "Suggested - Needs user confirmation"

        else:
            status = "Review - Possible relationship"

        suggestion = {
            "left_table": first_table,
            "left_column": column_name,
            "right_table": second_table,
            "right_column": column_name,
            "matching_values": result["matching_values"],
            "status": status
        }

        relationship_suggestions.append(suggestion)

        print("\nSuggested Relationship:")
        print(
            first_table + "." + column_name
            + "  --->  "
            + second_table + "." + column_name
        )
        print("Matching Values:", result["matching_values"])
        print("Status:", status)

    if not relationship_suggestions:
        print("\nNo possible table relationships found.")

    return relationship_suggestions


# =====================================================
# Step 8 — Semantic Relationship Discovery 
# =====================================================


def discover_semantic_relationships(source_tables, detected_fields):
    """
    Discover possible relationships using business meanings
    detected in Step 3, even when source column names differ

    This function only suggests relationships
    It does not join or modify source data
    """

    print("\nSEMANTIC RELATIONSHIP DISCOVERY")
    print("================================")

    semantic_results = []

    # These fields can reference an entity master
    entity_reference_fields = [
        "OWNER_ID",
        "OWNED_ENTITY_ID"
    ]

    # These fields can be compared with the same meaning
    comparable_fields = [
        "OWNER_ID",
        "OWNED_ENTITY_ID",
        "ENTITY_ID"
    ]

    # Compare every pair of detected fields
    for i in range(len(detected_fields)):

        first = detected_fields[i]

        for j in range(i + 1, len(detected_fields)):

            second = detected_fields[j]

            # A table should not be compared with itself
            if first["table"] == second["table"]:
                continue

            first_meaning = first["suggested_meaning"]
            second_meaning = second["suggested_meaning"]

            relationship_type = None

            # Same business meaning.
            if (
                first_meaning == second_meaning
                and first_meaning in comparable_fields
            ):
                relationship_type = "SAME BUSINESS MEANING"

            # Owner/owned ID references Entity ID.
            elif (
                first_meaning in entity_reference_fields
                and second_meaning == "ENTITY_ID"
            ):
                relationship_type = "ENTITY MASTER REFERENCE"

            elif (
                second_meaning in entity_reference_fields
                and first_meaning == "ENTITY_ID"
            ):
                relationship_type = "ENTITY MASTER REFERENCE"

            # Skip unrelated field meanings
            if relationship_type is None:
                continue

            first_table = first["table"]
            second_table = second["table"]

            first_column = first["source_column"]
            second_column = second["source_column"]

            first_data = source_tables[first_table][first_column]
            second_data = source_tables[second_table][second_column]

            # Convert values to strings for comparison
            first_values = set(
                first_data.dropna().astype(str).str.strip()
            )

            second_values = set(
                second_data.dropna().astype(str).str.strip()
            )

            matching_values = first_values.intersection(
                second_values
            )

            if len(matching_values) == 0:
                continue

            result = {
                "first_table": first_table,
                "first_column": first_column,
                "first_meaning": first_meaning,
                "second_table": second_table,
                "second_column": second_column,
                "second_meaning": second_meaning,
                "relationship_type": relationship_type,
                "matching_values": len(matching_values),
                "status": "Needs user confirmation"
            }

            semantic_results.append(result)

            print("\nPossible Semantic Relationship:")
            print(
                first_table + "." + str(first_column)
                + " [" + first_meaning + "]"
            )
            print(
                "  <--> "
                + second_table + "." + str(second_column)
                + " [" + second_meaning + "]"
            )
            print("Relationship Type:", relationship_type)
            print("Matching Values:", len(matching_values))
            print("Status:", result["status"])

    if not semantic_results:
        print("\nNo semantic relationships discovered.")

    return semantic_results

# =====================================================
# Step 9 — Relationship Review Dataset
# =====================================================



def build_relationship_review(source_tables, semantic_results):
    """
    Build a structured review dataset for discovered
    semantic relationships.
    """

    print("\nRELATIONSHIP REVIEW DATASET")
    print("===========================")

    review_records = []

    for relationship in semantic_results:

        first_table = relationship["first_table"]
        second_table = relationship["second_table"]

        first_column = relationship["first_column"]
        second_column = relationship["second_column"]

        first_data = source_tables[first_table][first_column]
        second_data = source_tables[second_table][second_column]

        # Remove missing values and normalize values for comparison
        first_values = first_data.dropna().astype(str).str.strip()
        second_values = second_data.dropna().astype(str).str.strip()

        first_set = set(first_values)
        second_set = set(second_values)

        matching_values = first_set.intersection(second_set)

        unmatched_first = first_set - second_set
        unmatched_second = second_set - first_set

        first_duplicates = int(first_values.duplicated().sum())
        second_duplicates = int(second_values.duplicated().sum())

        first_missing = int(first_data.isna().sum())
        second_missing = int(second_data.isna().sum())

        # Determine cardinality using matching values only
        matched_first = first_values[
            first_values.isin(matching_values)
        ]

        matched_second = second_values[
            second_values.isin(matching_values)
        ]

        first_matched_duplicates = int(
            matched_first.duplicated().sum()
        )

        second_matched_duplicates = int(
            matched_second.duplicated().sum()
        )

        if first_matched_duplicates == 0 and second_matched_duplicates == 0:
            cardinality = "Possible one-to-one"

        elif first_matched_duplicates == 0:
            cardinality = "Possible one-to-many"

        elif second_matched_duplicates == 0:
            cardinality = "Possible many-to-one"

        else:
            cardinality = "Possible many-to-many"

        
        # Determine review status separately from cardinality.

        if len(matching_values) == 0:

            review_status = "REVIEW - No matching values"

        elif first_missing > 0 or second_missing > 0:

            review_status = "REVIEW - Missing values"

        elif (
            relationship["relationship_type"] == "ENTITY MASTER REFERENCE"
            and len(unmatched_second) > 0
        ):

            review_status = "REVIEW - Unmatched entity references"

        else:

            review_status = "NEEDS USER CONFIRMATION"

        # IMPORTANT: Create one review record
        record = {
            "source_table": first_table,
            "source_column": first_column,
            "target_table": second_table,
            "target_column": second_column,
            "relationship_type": relationship["relationship_type"],
            "matching_values": len(matching_values),
            "source_missing": first_missing,
            "target_missing": second_missing,
            "source_duplicates": first_duplicates,
            "target_duplicates": second_duplicates,
            "unmatched_source_values": len(unmatched_first),
            "unmatched_target_values": len(unmatched_second),
            "possible_cardinality": cardinality,
            "review_status": review_status,
            "user_decision": "PENDING"
        }

        # IMPORTANT: Save the record in the list
        review_records.append(record)

    # Display all review records
    for index, record in enumerate(review_records, start=1):

        print("\nReview Record:", index)

        print(
            "Source:",
            record["source_table"],
            ".",
            record["source_column"],
            sep=""
        )

        print(
            "Target:",
            record["target_table"],
            ".",
            record["target_column"],
            sep=""
        )

        print("Relationship Type:", record["relationship_type"])
        print("Matching Values:", record["matching_values"])

        print("Source Missing:", record["source_missing"])
        print("Target Missing:", record["target_missing"])

        print("Source Duplicates:", record["source_duplicates"])
        print("Target Duplicates:", record["target_duplicates"])

        print("Unmatched Source Values:", record["unmatched_source_values"])
        print("Unmatched Target Values:", record["unmatched_target_values"])

        print("Possible Cardinality:", record["possible_cardinality"])
        print("Review Status:", record["review_status"])
        print("User Decision:", record["user_decision"])

    return review_records

# =====================================================
# Step 10 — Detect Duplicate Ownership Relationships
# =====================================================


def detect_duplicate_ownership_relationships(source_tables, detected_fields):
    """
    Detect duplicate owner-to-owned entity pairs.

    Multiple owners for one entity are valid.
    The same owner-to-owned pair appearing more than once
    is flagged for review.
    """

    print("\nDUPLICATE OWNERSHIP VALIDATION")
    print("==============================")

    duplicate_results = []

    # Group detected ownership columns by source table
    table_columns = {}

    for field in detected_fields:

        table_name = field["table"]
        meaning = field["suggested_meaning"]
        column_name = field["source_column"]

        if meaning in ["OWNER_ID", "OWNED_ENTITY_ID"]:

            if table_name not in table_columns:
                table_columns[table_name] = {}

            table_columns[table_name][meaning] = column_name

    # Check tables containing both required fields
    for table_name, columns in table_columns.items():

        if (
            "OWNER_ID" not in columns
            or "OWNED_ENTITY_ID" not in columns
        ):
            continue

        owner_column = columns["OWNER_ID"]
        owned_column = columns["OWNED_ENTITY_ID"]

        data = source_tables[table_name]

        # Keep rows where both identifiers are available
        valid_rows = data[
            data[owner_column].notna()
            & data[owned_column].notna()
        ].copy()

        # Normalize identifiers for comparison
        valid_rows[owner_column] = (
            valid_rows[owner_column].astype(str).str.strip()
        )

        valid_rows[owned_column] = (
            valid_rows[owned_column].astype(str).str.strip()
        )

        # Find repeated owner-to-owned pairs
        duplicate_mask = valid_rows.duplicated(
            subset=[owner_column, owned_column],
            keep=False
        )

        duplicates = valid_rows[duplicate_mask]

        if not duplicates.empty:

            print("\nDuplicate Owner-Entity Pairs:")

            duplicate_pairs = duplicates[
                [owner_column, owned_column]
            ].drop_duplicates()

            print(duplicate_pairs.to_string(index=False))

        result = {
            "table": table_name,
            "owner_column": owner_column,
            "owned_column": owned_column,
            "duplicate_count": int(
                valid_rows.duplicated(
                    subset=[owner_column, owned_column],
                    keep="first"
                ).sum()
            ),
            "status": (
                "REVIEW - Duplicate ownership pairs found"
                if not duplicates.empty
                else "VALID - No duplicate ownership pairs"
            )
        }

        duplicate_results.append(result)

        print("\nTable:", table_name)
        print("Owner Column:", owner_column)
        print("Owned Entity Column:", owned_column)
        print("Duplicate Pairs:", result["duplicate_count"])
        print("Status:", result["status"])

    return duplicate_results

# =====================================================
# Step 10.2 — Ownership Percentage Validation
# =====================================================


def validate_ownership_percentages(source_tables, detected_fields):
    """
    Validate ownership percentage columns dynamically

    Checks:
    1. Missing values
    2. Non-numeric values
    3. Values below 0 or above 100
    4. Valid percentage values
    """

    print("\nOWNERSHIP PERCENTAGE VALIDATION")
    print("================================")

    percentage_results = []

    # Discover percentage columns from detected field suggestions
    for field in detected_fields:

        if field["suggested_meaning"] != "OWNERSHIP_PERCENTAGE":
            continue

        table_name = field["table"]
        column_name = field["source_column"]

        data = source_tables[table_name]
        percentage_data = data[column_name]

        # Treat empty strings and nulls as missing
        missing_mask = (
            percentage_data.isna()
            | percentage_data.astype(str).str.strip().eq("")
        )

        # Convert values to numeric for validation
        numeric_values = pd.to_numeric(
            percentage_data.where(~missing_mask),
            errors="coerce"
        )

        # Identify non-numeric values
        non_numeric_mask = (
            ~missing_mask & numeric_values.isna()
        )

        # Identify values outside the valid range
        out_of_range_mask = (
            numeric_values.notna()
            & (
                (numeric_values < 0)
                | (numeric_values > 100)
            )
        )

        # Count valid values
        valid_mask = (
            numeric_values.notna()
            & ~out_of_range_mask
        )

        missing_count = int(missing_mask.sum())
        non_numeric_count = int(non_numeric_mask.sum())
        out_of_range_count = int(out_of_range_mask.sum())
        valid_count = int(valid_mask.sum())

        # Determine validation status
        if (
            missing_count > 0
            or non_numeric_count > 0
            or out_of_range_count > 0
        ):
            status = "REVIEW - Percentage data issues"
        else:
            status = "VALID - Percentage values"

        # Store validation result
        result = {
            "table": table_name,
            "column": column_name,
            "total_records": len(percentage_data),
            "valid_values": valid_count,
            "missing_values": missing_count,
            "non_numeric_values": non_numeric_count,
            "out_of_range_values": out_of_range_count,
            "status": status
        }

        percentage_results.append(result)

        # Display validation result
        print("\nTable:", table_name)
        print("Column:", column_name)
        print("Total Records:", len(percentage_data))
        print("Valid Values:", valid_count)
        print("Missing Values:", missing_count)
        print("Non-Numeric Values:", non_numeric_count)
        print("Out-of-Range Values:", out_of_range_count)
        print("Status:", status)

    return percentage_results

# =====================================================
# 
# =====================================================


def build_relationship_percentage_review(source_tables, detected_fields):
    """
    Connect ownership relationship records with separately stored
    ownership percentages using RELATIONSHIP_ID.
    """

    print("\nRELATIONSHIP PERCENTAGE JOIN REVIEW")
    print("===================================")

    # Store detected columns by table and business meaning.
    table_fields = {}

    for field in detected_fields:
        table_name = field["table"]
        meaning = field["suggested_meaning"]
        column_name = field["source_column"]

        if table_name not in table_fields:
            table_fields[table_name] = {}

        table_fields[table_name][meaning] = column_name

    review_results = []

    # Find tables containing relationship ID, owner ID and owned entity ID.
    relationship_tables = []

    for table_name, fields in table_fields.items():
        if all(key in fields for key in [
            "RELATIONSHIP_ID",
            "OWNER_ID",
            "OWNED_ENTITY_ID"
        ]):
            relationship_tables.append(table_name)

    # Find tables containing relationship ID and ownership percentage.
    percentage_tables = []

    for table_name, fields in table_fields.items():
        if (
            "RELATIONSHIP_ID" in fields
            and "OWNERSHIP_PERCENTAGE" in fields
        ):
            percentage_tables.append(table_name)

    # Compare relationship tables with percentage tables.
    for relationship_table in relationship_tables:

        for percentage_table in percentage_tables:

            if relationship_table == percentage_table:
                continue

            relationship_df = source_tables[relationship_table]
            percentage_df = source_tables[percentage_table]

            relationship_fields = table_fields[relationship_table]
            percentage_fields = table_fields[percentage_table]

            relationship_id_col = relationship_fields["RELATIONSHIP_ID"]
            owner_col = relationship_fields["OWNER_ID"]
            owned_col = relationship_fields["OWNED_ENTITY_ID"]

            percentage_id_col = percentage_fields["RELATIONSHIP_ID"]
            percentage_col = percentage_fields["OWNERSHIP_PERCENTAGE"]

            # Select only the columns needed for the join.
            relationship_data = relationship_df[
                [relationship_id_col, owner_col, owned_col]
            ].copy()

            percentage_data = percentage_df[
                [percentage_id_col, percentage_col]
            ].copy()

            # Give the selected columns common names.
            relationship_data.columns = [
                "Relationship_ID",
                "Owner_ID",
                "Owned_Entity_ID"
            ]

            percentage_data.columns = [
                "Relationship_ID",
                "Ownership_Percentage"
            ]

            # Standardize relationship IDs before comparing.
            relationship_data["Relationship_ID"] = (
                relationship_data["Relationship_ID"]
                .astype("string")
                .str.strip()
            )

            percentage_data["Relationship_ID"] = (
                percentage_data["Relationship_ID"]
                .astype("string")
                .str.strip()
            )

            # Exclude blank relationship IDs from matching.
            relationship_data = relationship_data.dropna(
                subset=["Relationship_ID"]
            )

            percentage_data = percentage_data.dropna(
                subset=["Relationship_ID"]
            )

            # Check whether the join keys are unique.
            relationship_duplicates = int(
                relationship_data["Relationship_ID"].duplicated().sum()
            )

            percentage_duplicates = int(
                percentage_data["Relationship_ID"].duplicated().sum()
            )

            print(f"\nRelationship Table: {relationship_table}")
            print(f"Percentage Table: {percentage_table}")
            print(f"Relationship ID Duplicates: {relationship_duplicates}")
            print(f"Percentage ID Duplicates: {percentage_duplicates}")

            # Do not perform an ambiguous join.
            if relationship_duplicates > 0 or percentage_duplicates > 0:
                status = "REVIEW - Duplicate relationship IDs"

                print(f"Status: {status}")

                review_results.append({
                    "relationship_table": relationship_table,
                    "percentage_table": percentage_table,
                    "matching_records": 0,
                    "status": status
                })

                continue

            # Join percentage data to ownership relationship data.
            joined_data = relationship_data.merge(
                percentage_data,
                on="Relationship_ID",
                how="left",
                indicator=True
            )

            matching_records = int(
                (joined_data["_merge"] == "both").sum()
            )

            missing_percentages = int(
                joined_data["Ownership_Percentage"].isna().sum()
            )

            percentage_records_without_relationship = int(
                (~percentage_data["Relationship_ID"].isin(
                    relationship_data["Relationship_ID"]
                )).sum()
            )

            # Display the joined ownership records.
            print(f"Matching Records: {matching_records}")
            print(f"Missing Percentages After Join: {missing_percentages}")
            print(
                "Percentage Records Without Relationship:",
                percentage_records_without_relationship
            )

            if matching_records > 0:
                print("\nJoined Ownership Records:")
                print(
                    joined_data[
                        [
                            "Relationship_ID",
                            "Owner_ID",
                            "Owned_Entity_ID",
                            "Ownership_Percentage"
                        ]
                    ].to_string(index=False)
                )

            status = (
                "NEEDS USER CONFIRMATION"
                if matching_records > 0
                else "REVIEW - No matching relationship IDs"
            )

            print(f"Status: {status}")

            review_results.append({
                "relationship_table": relationship_table,
                "percentage_table": percentage_table,
                "matching_records": matching_records,
                "missing_percentages": missing_percentages,
                "percentage_records_without_relationship":
                    percentage_records_without_relationship,
                "status": status,
                "joined_data": joined_data
            })

    return review_results

# =====================================================

# =====================================================

def build_ownership_data_quality_review(
    source_tables,
    detected_fields,
    relationship_percentage_results
):
    """
    Consolidate important ownership data-quality issues
    into one review report
    """

    print("\nCONSOLIDATED OWNERSHIP DATA QUALITY REVIEW")
    print("==========================================")

    review_results = []
    table_fields = {}

    # Group detected fields by table
    for field in detected_fields:
        table_name = field["table"]
        meaning = field["suggested_meaning"]
        column_name = field["source_column"]

        if table_name not in table_fields:
            table_fields[table_name] = {}

        table_fields[table_name][meaning] = column_name

    # -------------------------------------------------
    # CHECK 1: MISSING OWNER IDs
    # -------------------------------------------------

    print("\n1. MISSING OWNER ID VALIDATION")
    print("------------------------------")

    for table_name, fields in table_fields.items():

        if "OWNER_ID" not in fields:
            continue

        owner_column = fields["OWNER_ID"]
        df = source_tables[table_name]

        owner_values = df[owner_column].astype("string").str.strip()

        missing_mask = (
            owner_values.isna()
            | owner_values.eq("")
        )

        missing_count = int(missing_mask.sum())

        if missing_count > 0:

            print(f"\nTable: {table_name}")
            print(f"Column: {owner_column}")
            print(f"Missing Owner IDs: {missing_count}")
            print("Status: REVIEW - Missing Owner IDs")

            review_results.append({
                "issue_type": "MISSING OWNER ID",
                "table": table_name,
                "columns": owner_column,
                "issue_count": missing_count,
                "status": "REVIEW"
            })

    # -------------------------------------------------
    # CHECK 2: MISSING OWNERSHIP PERCENTAGES
    # -------------------------------------------------

    print("\n2. MISSING OWNERSHIP PERCENTAGE VALIDATION")
    print("-----------------------------------------")

    for result in relationship_percentage_results:

        joined_data = result.get("joined_data")

        if joined_data is None:
            continue

        missing_count = int(
            joined_data["Ownership_Percentage"].isna().sum()
        )

        if missing_count > 0:

            print(
                "\nRelationship Table:",
                result["relationship_table"]
            )

            print(
                "Percentage Table:",
                result["percentage_table"]
            )

            print(f"Missing Percentages After Join: {missing_count}")
            print("Status: REVIEW - Missing Percentages")

            review_results.append({
                "issue_type": "MISSING OWNERSHIP PERCENTAGE",
                "table": result["relationship_table"],
                "columns": "Ownership_Percentage",
                "issue_count": missing_count,
                "status": "REVIEW"
            })

    # -------------------------------------------------
    # CHECK 3: DUPLICATE OWNERSHIP PAIRS
    # -------------------------------------------------

    print("\n3. DUPLICATE OWNERSHIP PAIR VALIDATION")
    print("--------------------------------------")

    for table_name, fields in table_fields.items():

        if (
            "OWNER_ID" not in fields
            or "OWNED_ENTITY_ID" not in fields
        ):
            continue

        df = source_tables[table_name]

        owner_column = fields["OWNER_ID"]
        owned_column = fields["OWNED_ENTITY_ID"]

        valid_rows = df[
            [owner_column, owned_column]
        ].copy()

        # Remove missing and blank IDs.
        valid_rows[owner_column] = (
            valid_rows[owner_column]
            .astype("string")
            .str.strip()
        )

        valid_rows[owned_column] = (
            valid_rows[owned_column]
            .astype("string")
            .str.strip()
        )

        valid_rows = valid_rows.dropna(
            subset=[owner_column, owned_column]
        )

        valid_rows = valid_rows[
            (valid_rows[owner_column] != "")
            & (valid_rows[owned_column] != "")
        ]

        duplicate_mask = valid_rows.duplicated(
            subset=[owner_column, owned_column],
            keep="first"
        )

        duplicate_count = int(duplicate_mask.sum())

        if duplicate_count > 0:

            duplicate_pairs = (
                valid_rows.loc[
                    duplicate_mask,
                    [owner_column, owned_column]
                ]
            )

            print(f"\nTable: {table_name}")
            print(f"Duplicate Ownership Pairs: {duplicate_count}")
            print("Duplicate Pairs:")

            print(
                duplicate_pairs.to_string(index=False)
            )

            print("Status: REVIEW - Duplicate Ownership Pairs")

            review_results.append({
                "issue_type": "DUPLICATE OWNERSHIP PAIR",
                "table": table_name,
                "columns": f"{owner_column}, {owned_column}",
                "issue_count": duplicate_count,
                "status": "REVIEW"
            })

    # -------------------------------------------------
    # FINAL SUMMARY
    # -------------------------------------------------

    print("\nFINAL DATA QUALITY SUMMARY")
    print("==========================")

    print(f"Total Issues Found: {len(review_results)}")

    if review_results:

        for index, issue in enumerate(review_results, start=1):

            print(f"\nIssue {index}")
            print(f"Type: {issue['issue_type']}")
            print(f"Table: {issue['table']}")
            print(f"Columns: {issue['columns']}")
            print(f"Count: {issue['issue_count']}")
            print(f"Status: {issue['status']}")

    else:
        print("No ownership data-quality issues found.")

    return review_results

# =====================================================
# Step 11 — User Confirmation of Discovered Relationships
# =====================================================

def confirm_relationship_suggestions(
    relationship_review,
    previous_decisions
):

    print("\n" + "=" * 60)
    print("USER CONFIRMATION OF DISCOVERED RELATIONSHIPS")
    print("=" * 60)

    for index, relationship in enumerate(relationship_review, start=1):

        relationship["review_id"] = f"REL-{index:03d}"

        # Create a key to identify this relationship
        relationship_key = (
            relationship["source_table"],
            relationship["source_column"],
            relationship["target_table"],
            relationship["target_column"],
            relationship["relationship_type"]
        )

        # Restore the previous decision, if available
        current_decision = previous_decisions.get(
            relationship_key,
            "PENDING"
        )

        relationship["user_decision"] = current_decision

        print(f"\nReview ID: {relationship['review_id']}")

        print(
            f"Source: "
            f"{relationship['source_table']}."
            f"{relationship['source_column']}"
        )

        print(
            f"Target: "
            f"{relationship['target_table']}."
            f"{relationship['target_column']}"
        )

        print(
            f"Relationship Type: "
            f"{relationship['relationship_type']}"
        )

        print(
            f"Matching Values: "
            f"{relationship['matching_values']}"
        )

        print(
            f"Review Status: "
            f"{relationship['review_status']}"
        )

        print(f"Previously Saved Decision: {current_decision}")

        print("\nChoose your decision:")
        print("A - Accept")
        print("R - Reject")
        print("S - Keep current decision")

        while True:
            decision = input(
                "Enter your choice (A/R/S): "
            ).strip().upper()

            if decision == "A":
                relationship["user_decision"] = "ACCEPTED"
                break

            elif decision == "R":
                relationship["user_decision"] = "REJECTED"
                break

            elif decision == "S":
                # Keep the previously saved decision
                break

            else:
                print("Invalid choice. Please enter A, R, or S.")
        # S or any other input keeps the current decision

        print(
            f"Final Decision: "
            f"{relationship['user_decision']}"
        )

    return relationship_review

# =====================================================
# 
# =====================================================


def save_relationship_decisions(relationship_review):

    output_file = "relationship_review_decisions.json"

    saved_decisions = []

    for relationship in relationship_review:

        decision_record = {
            "review_id": relationship["review_id"],
            "source_table": relationship["source_table"],
            "source_column": relationship["source_column"],
            "target_table": relationship["target_table"],
            "target_column": relationship["target_column"],
            "relationship_type": relationship["relationship_type"],
            "matching_values": relationship["matching_values"],
            "review_status": relationship["review_status"],
            "user_decision": relationship["user_decision"]
        }

        saved_decisions.append(decision_record)

    with open(output_file, "w", encoding="utf-8") as file:
        json.dump(saved_decisions, file, indent=4)

    print("\nRELATIONSHIP DECISIONS SAVED")
    print(f"File: {output_file}")
    print(f"Total decisions saved: {len(saved_decisions)}")

# =====================================================
# Step 11.3 — Restore Previously Saved Decisions
# =====================================================


def load_relationship_decisions():

    input_file = "relationship_review_decisions.json"

    if not Path(input_file).exists():
        print("\nNo previous decisions found. Starting fresh.")
        return {}

    with open(input_file, "r", encoding="utf-8") as file:
        saved_records = json.load(file)

    previous_decisions = {}

    for record in saved_records:

        # Use the relationship details to identify the same suggestion
        relationship_key = (
            record["source_table"],
            record["source_column"],
            record["target_table"],
            record["target_column"],
            record["relationship_type"]
        )

        previous_decisions[relationship_key] = record["user_decision"]

    print(
        f"\nPrevious decisions loaded: "
        f"{len(previous_decisions)}"
    )

    return previous_decisions

# =====================================================
# Step 12 — Create the Approved Relationship Dataset
# =====================================================

def get_approved_relationships(relationship_review):

    approved_relationships = []
    rejected_relationships = []
    pending_relationships = []

    print("\n" + "=" * 60)
    print("RELATIONSHIP APPROVAL SUMMARY")
    print("=" * 60)

    for relationship in relationship_review:

        decision = relationship["user_decision"]

        if decision == "ACCEPTED":
            approved_relationships.append(relationship)

        elif decision == "REJECTED":
            rejected_relationships.append(relationship)

        else:
            pending_relationships.append(relationship)

    print("\nTotal Discovered Relationships:",
          len(relationship_review))

    print("Approved Relationships:",
          len(approved_relationships))

    print("Rejected Relationships:",
          len(rejected_relationships))

    print("Pending Relationships:",
          len(pending_relationships))

    print("\nApproved relationships can proceed.")
    print("Rejected relationships are excluded.")
    print("Pending relationships remain under review.")

    return (
        approved_relationships,
        rejected_relationships,
        pending_relationships
    )


# =====================================================
# Step 13 — Normalize approved ownership data
# =====================================================


def classify_approved_relationships(approved_relationships):

    entity_references = []
    business_mappings = []

    print("\n" + "=" * 60)
    print("CLASSIFICATION OF APPROVED RELATIONSHIPS")
    print("=" * 60)

    for relationship in approved_relationships:

        print("\nDEBUG - APPROVED RELATIONSHIP TYPE:")
        print(relationship["review_id"])
        print(relationship["relationship_type"])
        print(relationship["source_table"])
        print(relationship["target_table"])   

        relationship_type = relationship["relationship_type"]

        if relationship_type == "ENTITY MASTER REFERENCE":

            entity_references.append(relationship)

            classification = "ENTITY REFERENCE"

        elif relationship_type == "SAME BUSINESS MEANING":

            business_mappings.append(relationship)

            classification = "BUSINESS FIELD MAPPING"

        else:
            classification = "NEEDS FURTHER REVIEW"

        print(f"\nReview ID: {relationship['review_id']}")

        print(
            f"Source: {relationship['source_table']}."
            f"{relationship['source_column']}"
        )

        print(
            f"Target: {relationship['target_table']}."
            f"{relationship['target_column']}"
        )

        print(f"Classification: {classification}")

    print("\n" + "-" * 60)
    print(f"Entity References: {len(entity_references)}")
    print(f"Business Field Mappings: {len(business_mappings)}")

    return entity_references, business_mappings

# =====================================================
# Step 13.2 — Identify and Approve the Actual Table Join
# =====================================================

def classify_relationship_percentage_join(
    relationship_percentage_results,
    previous_decisions
):

    approved_joins = []

    print("\n" + "=" * 60)
    print("ACTUAL TABLE JOIN REVIEW")
    print("=" * 60)

    for result in relationship_percentage_results:

        relationship_table = result["relationship_table"]
        percentage_table = result["percentage_table"]

        current_join_key = (
            relationship_table,
            percentage_table,
            "Relationship_ID"
        )

        # Restore the previous decision
        current_decision = previous_decisions.get(
            current_join_key,
            "PENDING"
        )

        result["user_decision"] = current_decision

        print(f"\nRelationship Table: {relationship_table}")
        print(f"Percentage Table: {percentage_table}")
        print("Join Key: Relationship_ID")

        print(f"Matching Records: {result['matching_records']}")

        print(
            f"Missing Percentages After Join: "
            f"{result['missing_percentages']}"
        )

        print(
            f"Percentage Records Without Relationship: "
            f"{result['percentage_records_without_relationship']}"
        )

        print(f"\nPreviously Saved Decision: {current_decision}")

        print("\nChoose your decision:")
        print("A - Accept Join")
        print("R - Reject Join")
        print("S - Keep Current Decision")

        decision = input("Enter your choice: ").strip().upper()

        if decision == "A":
            result["user_decision"] = "ACCEPTED"

        elif decision == "R":
            result["user_decision"] = "REJECTED"

        # S or another input keeps the previous decision

        print(f"Final Join Decision: {result['user_decision']}")

        if result["user_decision"] == "ACCEPTED":
            approved_joins.append(result)

    print("\n" + "-" * 60)

    print(f"Total Actual Joins: {len(relationship_percentage_results)}")
    print(f"Approved Joins: {len(approved_joins)}")

    return approved_joins

# =====================================================
# Save Actual Table Join Decisions Permanently
# =====================================================


def save_relationship_join_decisions(relationship_percentage_results):

    output_file = "relationship_join_decisions.json"

    saved_joins = []

    for result in relationship_percentage_results:

        join_record = {
            "relationship_table": result["relationship_table"],
            "percentage_table": result["percentage_table"],
            "join_key": "Relationship_ID",
            "matching_records": result["matching_records"],
            "missing_percentages": result["missing_percentages"],
            "percentage_records_without_relationship":
                result["percentage_records_without_relationship"],
            "status": result["status"],
            "user_decision": result["user_decision"]
        }

        saved_joins.append(join_record)

    with open(output_file, "w", encoding="utf-8") as file:
        json.dump(saved_joins, file, indent=4)

    print("\nACTUAL TABLE JOIN DECISIONS SAVED")
    print(f"File: {output_file}")
    print(f"Total join decisions saved: {len(saved_joins)}")

# =====================================================
# Step 13.4 — Restore Previously Saved Actual Join Decisions
# =====================================================


def load_relationship_join_decisions():

    input_file = "relationship_join_decisions.json"

    if not Path(input_file).exists():
        print("\nNo previous join decisions found.")
        return {}

    with open(input_file, "r", encoding="utf-8") as file:
        saved_joins = json.load(file)

    previous_decisions = {}

    for record in saved_joins:

        join_key = (
            record["relationship_table"],
            record["percentage_table"],
            record["join_key"]
        )

        previous_decisions[join_key] = record["user_decision"]

    print(
        f"\nPrevious join decisions loaded: "
        f"{len(previous_decisions)}"
    )

    return previous_decisions

# =====================================================
# Step 13.5 — Identify a complete ownership source
# =====================================================

def identify_complete_ownership_sources(source_tables, detected_fields):

    print("\n" + "=" * 60)
    print("COMPLETE OWNERSHIP SOURCE DISCOVERY")
    print("=" * 60)

    table_fields = {}

    for field in detected_fields:
        table_name = field["table"]
        meaning = field["suggested_meaning"]

        table_fields.setdefault(table_name, {})[meaning] = (
            field["source_column"]
        )

    required_fields = {
        "OWNER_ID",
        "OWNED_ENTITY_ID",
        "OWNERSHIP_PERCENTAGE"
    }

    complete_sources = []
    incomplete_sources = []

    for table_name, mappings in table_fields.items():

        if not required_fields.issubset(mappings.keys()):
            continue

        dataframe = source_tables[table_name]

        print(f"\nTable: {table_name}")

        missing_summary = {}
        source_columns = {}

        for meaning in required_fields:

            column = mappings[meaning]
            source_columns[meaning] = column

            missing_count = (
                dataframe[column].isna()
                | dataframe[column].astype(str).str.strip().eq("")
            ).sum()

            missing_summary[meaning] = int(missing_count)

            print(
                f"{meaning} -> {column} | "
                f"Missing: {missing_count}"
            )

        total_missing = sum(missing_summary.values())

        source_info = {
            "table": table_name,
            "source_columns": source_columns,
            "total_records": len(dataframe),
            "missing_summary": missing_summary
        }

        if total_missing == 0:
            source_info["status"] = "COMPLETE"
            complete_sources.append(source_info)

            print("Status: COMPLETE OWNERSHIP SOURCE")

        else:
            source_info["status"] = "INCOMPLETE"
            incomplete_sources.append(source_info)

            print("Status: INCOMPLETE - DATA REVIEW REQUIRED")

    print("\nDISCOVERY SUMMARY")
    print("Complete Sources:", len(complete_sources))
    print("Incomplete Sources:", len(incomplete_sources))

    return complete_sources, incomplete_sources

# =====================================================
# Step 13.6 — Normalize the complete ownership source
# =====================================================



def normalize_ownership_data(
    source_tables,
    complete_sources,
    approved_joins
):

    print("\n" + "=" * 60)
    print("OWNERSHIP DATA NORMALIZATION")
    print("=" * 60)

    normalized_datasets = []

    # PART 1: Normalize complete ownership sources.
    for source in complete_sources:

        table_name = source["table"]
        dataframe = source_tables[table_name]
        mappings = source["source_columns"]

        normalized = dataframe[
            [
                mappings["OWNER_ID"],
                mappings["OWNED_ENTITY_ID"],
                mappings["OWNERSHIP_PERCENTAGE"]
            ]
        ].copy()

        normalized.columns = [
            "Owner_ID",
            "Owned_Entity_ID",
            "Ownership_Percentage"
        ]

        normalized["Source_Table"] = table_name

        normalized_datasets.append(normalized)

        print("\nSource Table:", table_name)
        print("Normalized Records:", len(normalized))
        print(normalized.to_string(index=False))

    # PART 2: Normalize records from approved table joins.
    for join in approved_joins:

        joined_data = join["joined_data"].copy()

        # Keep only records with all three required values.
        joined_data = joined_data.dropna(
            subset=[
                "Owner_ID",
                "Owned_Entity_ID",
                "Ownership_Percentage"
            ]
        )

        normalized = joined_data[
            [
                "Owner_ID",
                "Owned_Entity_ID",
                "Ownership_Percentage"
            ]
        ].copy()

        normalized["Source_Table"] = (
            join["relationship_table"] + " + " +
            join["percentage_table"]
        )

        normalized_datasets.append(normalized)

        print("\nApproved Join Source:")
        print(join["relationship_table"])
        print("+", join["percentage_table"])

        print("Normalized Matched Records:", len(normalized))
        print(normalized.to_string(index=False))

    return normalized_datasets

# =====================================================
# Step 13.7 — Combine Normalized Ownership Data
# =====================================================


def combine_normalized_ownership_data(normalized_datasets):

    print("\n" + "=" * 60)
    print("COMBINED OWNERSHIP DATASET")
    print("=" * 60)

    # Handle the case where no complete source was discovered.
    if not normalized_datasets:
        print("No complete ownership datasets available.")
        return pd.DataFrame(
            columns=[
                "Owner_ID",
                "Owned_Entity_ID",
                "Ownership_Percentage",
                "Source_Table"
            ]
        )

    # Combine all normalized DataFrames into one.
    combined_data = pd.concat(
        normalized_datasets,
        ignore_index=True
    )

    print("Total Combined Records:", len(combined_data))

    print("\nCombined Ownership Data:")
    print(combined_data.to_string(index=False))

    return combined_data

# =====================================================
# Step 13.9 — Validate the combined ownership dataset
# =====================================================


def validate_combined_ownership_data(combined_data):

    print("\n" + "=" * 60)
    print("COMBINED OWNERSHIP DATA VALIDATION")
    print("=" * 60)

    if combined_data.empty:
        print("No ownership records available for validation.")
        return

    # Check missing values in required columns.
    required_columns = [
        "Owner_ID",
        "Owned_Entity_ID",
        "Ownership_Percentage"
    ]

    for column in required_columns:
        missing_count = combined_data[column].isna().sum()

        print(f"{column} Missing Values: {missing_count}")

    # Check whether ownership percentage is numeric.
    percentage = pd.to_numeric(
        combined_data["Ownership_Percentage"],
        errors="coerce"
    )

    invalid_numeric = percentage.isna().sum()

    # Check whether percentage is within 0 to 100.
    out_of_range = (
        (percentage < 0) | (percentage > 100)
    ).sum()

    print("\nPercentage Validation:")
    print("Invalid Numeric Values:", invalid_numeric)
    print("Out-of-Range Values:", out_of_range)

    # Check self-ownership.
    self_ownership = (
        combined_data["Owner_ID"]
        == combined_data["Owned_Entity_ID"]
    ).sum()

    print("\nSelf Ownership Records:", self_ownership)

    # Check duplicate owner-owned entity pairs.
    duplicate_pairs = combined_data.duplicated(
        subset=["Owner_ID", "Owned_Entity_ID"],
        keep=False
    )

    print("Duplicate Ownership Records:", duplicate_pairs.sum())

    print("\nValidation Completed.")

# =====================================================
# Step 13.9 — Validate Entity Master References
# =====================================================

def validate_entity_master_references(
    source_tables,
    detected_fields,
    combined_ownership_data
):
    """
    Validate whether Owner_ID and Owned_Entity_ID
    exist in the Entity Master data.
    """

    print("\n" + "=" * 60)
    print("ENTITY MASTER REFERENCE VALIDATION")
    print("=" * 60)

    # Step 1: Find columns detected as ENTITY_ID
    entity_id_fields = [
        field for field in detected_fields
        if field["suggested_meaning"] == "ENTITY_ID"
    ]

    if not entity_id_fields:
        print("ERROR: No Entity Master ID column discovered.")
        return None

    # Step 2: Collect valid entity IDs
    master_entity_ids = set()

    for field in entity_id_fields:

        table_name = field["table"]
        column_name = field["source_column"]

        df = source_tables[table_name]

        values = (
            df[column_name]
            .dropna()
            .astype(str)
            .str.strip()
        )

        master_entity_ids.update(
            value for value in values if value
        )

    # Step 3: Check Owner_ID references
    unknown_owners = (
        set(combined_ownership_data["Owner_ID"].dropna().astype(str))
        - master_entity_ids
    )

    # Step 4: Check Owned_Entity_ID references
    unknown_owned_entities = (
        set(
            combined_ownership_data["Owned_Entity_ID"]
            .dropna()
            .astype(str)
        )
        - master_entity_ids
    )

    # Step 5: Display results
    print("\nMaster Entity IDs:", len(master_entity_ids))

    print("\nOwner ID Validation:")
    print("Unknown Owner IDs:", len(unknown_owners))
    print("Unknown IDs:", sorted(unknown_owners))

    print("\nOwned Entity ID Validation:")
    print("Unknown Owned Entity IDs:", len(unknown_owned_entities))
    print("Unknown IDs:", sorted(unknown_owned_entities))

    if not unknown_owners and not unknown_owned_entities:
        print("\nStatus: VALID - All references exist in Entity Master.")
    else:
        print("\nStatus: REVIEW - Unknown entity references found.")

    return {
        "master_entity_ids": master_entity_ids,
        "unknown_owners": unknown_owners,
        "unknown_owned_entities": unknown_owned_entities
    }

# =====================================================
# Step 13.10 — Circular Ownership Validation
# =====================================================


def validate_circular_ownership(combined_ownership_data):

    print("\n" + "=" * 60)
    print("CIRCULAR OWNERSHIP VALIDATION")
    print("=" * 60)

    ownership_graph = {}

    # Build ownership graph
    for _, row in combined_ownership_data.iterrows():

        owner = str(row["Owner_ID"]).strip()
        owned = str(row["Owned_Entity_ID"]).strip()

        if not owner or not owned:
            continue

        ownership_graph.setdefault(owner, []).append(owned)

    visited = set()
    active_path = []
    active_set = set()
    cycles = set()

    def dfs(entity):

        visited.add(entity)
        active_path.append(entity)
        active_set.add(entity)

        for child in ownership_graph.get(entity, []):

            if child in active_set:

                cycle_start = active_path.index(child)
                cycle = active_path[cycle_start:] + [child]

                cycle_nodes = cycle[:-1]

                rotations = [
                    tuple(cycle_nodes[i:] + cycle_nodes[:i])
                    for i in range(len(cycle_nodes))
                ]

                cycles.add(min(rotations))

            elif child not in visited:
                dfs(child)

        active_path.pop()
        active_set.remove(entity)

    # Check every entity, including entities that only appear
    # as owned entities and never appear as owners.
    all_entities = set(ownership_graph)

    for children in ownership_graph.values():
        all_entities.update(children)

    for entity in all_entities:
        if entity not in visited:
            dfs(entity)

    print("Total Entities Checked:", len(all_entities))
    print("Circular Ownership Cycles:", len(cycles))

    if cycles:
        print("\nDetected Cycles:")

        for cycle in sorted(cycles):
            print(" -> ".join(cycle + (cycle[0],)))

        status = "REVIEW"

    else:
        print("\nStatus: VALID - No circular ownership detected.")
        status = "VALID"

    return {
        "total_entities": len(all_entities),
        "cycles": cycles,
        "status": status
    }

# =====================================================
# Step 13.11 — Ownership Percentage Aggregation Validation
# =====================================================


def validate_ownership_percentage_aggregation(combined_ownership_data):

    print("\n" + "=" * 60)
    print("OWNERSHIP PERCENTAGE AGGREGATION VALIDATION")
    print("=" * 60)

    # Step 1: Create a working copy
    data = combined_ownership_data.copy()

    # Step 2: Convert percentages into numeric values
    data["Ownership_Percentage"] = pd.to_numeric(
        data["Ownership_Percentage"],
        errors="coerce"
    )

    # Step 3: Group ownership records by owned entity
    aggregation = (
        data.groupby("Owned_Entity_ID")
        .agg(
            Total_Ownership_Percentage=(
                "Ownership_Percentage", "sum"
            ),
            Owner_Count=("Owner_ID", "nunique"),
            Relationship_Count=("Owner_ID", "count")
        )
        .reset_index()
    )

    # Step 4: Classify percentage totals
    aggregation["Status"] = aggregation[
        "Total_Ownership_Percentage"
    ].apply(
        lambda percentage:
            "REVIEW - Exceeds 100%"
            if percentage > 100
            else (
                "REVIEW - Below 100%"
                if percentage < 100
                else "VALID - Totals 100%"
            )
    )

    # Step 5: Display results
    print("\nOwnership Percentage Summary:\n")

    print(aggregation.to_string(index=False))

    # Step 6: Overall summary
    exceeds_100 = int(
        (aggregation["Total_Ownership_Percentage"] > 100).sum()
    )

    equals_100 = int(
        (aggregation["Total_Ownership_Percentage"] == 100).sum()
    )

    below_100 = int(
        (aggregation["Total_Ownership_Percentage"] < 100).sum()
    )

    print("\nSUMMARY")
    print("Entities Exceeding 100%:", exceeds_100)
    print("Entities Equal to 100%:", equals_100)
    print("Entities Below 100%:", below_100)

    return aggregation

# =====================================================
# Step 13.13 — Identify Ownership Hierarchy Roots
# =====================================================


def identify_ownership_roots(combined_ownership_data):

    print("\n" + "=" * 60)
    print("OWNERSHIP HIERARCHY ROOT DISCOVERY")
    print("=" * 60)

    # Step 1: Get all owner IDs
    owner_ids = set(
        combined_ownership_data["Owner_ID"]
        .dropna()
        .astype(str)
        .str.strip()
    )

    # Step 2: Get all owned entity IDs
    owned_entity_ids = set(
        combined_ownership_data["Owned_Entity_ID"]
        .dropna()
        .astype(str)
        .str.strip()
    )

    # Step 3: Find entities that are owners
    # but are never owned by another entity
    root_entities = owner_ids - owned_entity_ids

    # Step 4: Find entities that are only owned
    # and never appear as owners
    leaf_entities = owned_entity_ids - owner_ids

    # Step 5: Find entities appearing in both sets
    intermediate_entities = owner_ids & owned_entity_ids

    # Step 6: Display results
    print("\nRoot Entities:")
    for entity in sorted(root_entities):
        print(entity)

    print("\nIntermediate Entities:")
    for entity in sorted(intermediate_entities):
        print(entity)

    print("\nLeaf Entities:")
    for entity in sorted(leaf_entities):
        print(entity)

    print("\nSUMMARY")
    print("Root Entities:", len(root_entities))
    print("Intermediate Entities:", len(intermediate_entities))
    print("Leaf Entities:", len(leaf_entities))

    return {
        "root_entities": root_entities,
        "intermediate_entities": intermediate_entities,
        "leaf_entities": leaf_entities
    }

# =====================================================
# Step 13.13 — Build Ownership Hierarchy Structure 
# =====================================================


def build_ownership_hierarchy(combined_ownership_data):

    print("\n" + "=" * 60)
    print("OWNERSHIP HIERARCHY STRUCTURE")
    print("=" * 60)

    # Step 1: Create a copy of normalized ownership data
    hierarchy_data = combined_ownership_data.copy()

    # Step 2: Rename columns into hierarchy terminology
    hierarchy_data = hierarchy_data.rename(
        columns={
            "Owner_ID": "Parent_Entity_ID",
            "Owned_Entity_ID": "Child_Entity_ID"
        }
    )

    # Step 3: Keep the common hierarchy fields
    hierarchy_data = hierarchy_data[
        [
            "Parent_Entity_ID",
            "Child_Entity_ID",
            "Ownership_Percentage",
            "Source_Table"
        ]
    ]

    # Step 4: Display the hierarchy relationships
    print("\nParent-Child Relationships:\n")

    print(hierarchy_data.to_string(index=False))

    # Step 5: Display summary
    print("\nHIERARCHY SUMMARY")

    print(
        "Total Relationships:",
        len(hierarchy_data)
    )

    print(
        "Unique Parent Entities:",
        hierarchy_data["Parent_Entity_ID"].nunique()
    )

    print(
        "Unique Child Entities:",
        hierarchy_data["Child_Entity_ID"].nunique()
    )

    print("\nHierarchy Structure Created Successfully.")

    return hierarchy_data

# =====================================================
# Step 13.14 — Build the Ownership Hierarchy Tree
# =====================================================


def build_ownership_tree(hierarchy_data):

    print("\n" + "=" * 60)
    print("OWNERSHIP HIERARCHY TREE")
    print("=" * 60)

    # Step 1: Create an empty dictionary
    ownership_tree = {}

    # Step 2: Read each parent-child relationship
    for _, row in hierarchy_data.iterrows():

        parent_id = row["Parent_Entity_ID"]
        child_id = row["Child_Entity_ID"]
        percentage = row["Ownership_Percentage"]

        # Step 3: Create parent entry if it does not exist
        if parent_id not in ownership_tree:
            ownership_tree[parent_id] = []

        # Step 4: Add child and ownership percentage
        ownership_tree[parent_id].append({
            "Child_Entity_ID": child_id,
            "Ownership_Percentage": percentage
        })

    # Step 5: Display the tree
    print("\nParent -> Child Relationships:\n")

    for parent, children in ownership_tree.items():

        print(f"\n{parent}")

        for child in children:
            print(
                f"  |-- {child['Child_Entity_ID']} "
                f"({child['Ownership_Percentage']}%)"
            )

    # Step 6: Return the hierarchy tree
    print("\nOwnership Hierarchy Tree Created Successfully.")

    return ownership_tree

# =====================================================
# Step 13.15 — Build the Reverse Ownership Mapping
# =====================================================


def build_reverse_ownership_mapping(hierarchy_data):

    print("\n" + "=" * 60)
    print("REVERSE OWNERSHIP MAPPING")
    print("=" * 60)

    # Step 1: Create an empty dictionary
    reverse_mapping = {}

    # Step 2: Read every ownership relationship
    for _, row in hierarchy_data.iterrows():

        parent_id = row["Parent_Entity_ID"]
        child_id = row["Child_Entity_ID"]
        percentage = row["Ownership_Percentage"]

        # Step 3: Create child entry if it does not exist
        if child_id not in reverse_mapping:
            reverse_mapping[child_id] = []

        # Step 4: Store the parent and ownership percentage
        reverse_mapping[child_id].append({
            "Parent_Entity_ID": parent_id,
            "Ownership_Percentage": percentage
        })

    # Step 5: Display reverse ownership
    print("\nChild -> Parent Relationships:\n")

    for child, parents in reverse_mapping.items():

        print(f"\n{child}")

        for parent in parents:
            print(
                f"  <-- {parent['Parent_Entity_ID']} "
                f"({parent['Ownership_Percentage']}%)"
            )

    print("\nReverse Ownership Mapping Created Successfully.")

    return reverse_mapping

# =====================================================
# Step 13.17 — Build Entity-Level Ownership Summary 
# =====================================================

def build_entity_ownership_summary(
    hierarchy_data,
    ownership_tree,
    reverse_mapping
):

    print("\n" + "=" * 60)
    print("ENTITY-LEVEL OWNERSHIP SUMMARY")
    print("=" * 60)

    # Step 1: Collect every entity appearing in ownership data
    all_entities = set(
        hierarchy_data["Parent_Entity_ID"]
    ) | set(
        hierarchy_data["Child_Entity_ID"]
    )

    # Step 2: Create summary records
    summary_records = []

    for entity_id in sorted(all_entities):

        # Find entities owned by this entity
        children = ownership_tree.get(entity_id, [])

        # Find direct owners of this entity
        parents = reverse_mapping.get(entity_id, [])

        # Step 3: Classify the entity
        if parents and children:
            classification = "INTERMEDIATE"

        elif children and not parents:
            classification = "ROOT"

        elif parents and not children:
            classification = "LEAF"

        else:
            classification = "STANDALONE"

        # Step 4: Store entity summary
        summary_records.append({
            "Entity_ID": entity_id,
            "Classification": classification,
            "Parent_Count": len(parents),
            "Child_Count": len(children),
            "Parent_Entities": [
                p["Parent_Entity_ID"] for p in parents
            ],
            "Child_Entities": [
                c["Child_Entity_ID"] for c in children
            ]
        })

    # Step 5: Convert records into a DataFrame
    summary_df = pd.DataFrame(summary_records)

    # Step 6: Display summary
    print("\nEntity Ownership Summary:\n")

    print(summary_df.to_string(index=False))

    print("\nTotal Entities:", len(summary_df))

    print("\nEntity-Level Ownership Summary Created Successfully.")

    return summary_df

# =====================================================
# Step 13.17 — Build Complete Ownership Hierarchy Report
# =====================================================


def build_complete_ownership_report(
    source_tables,
    detected_fields,
    entity_ownership_summary
):

    print("\n" + "=" * 60)
    print("COMPLETE OWNERSHIP HIERARCHY REPORT")
    print("=" * 60)

    # Step 1: Find the Entity Master table
    entity_master_fields = [
        field for field in detected_fields
        if field["suggested_meaning"] == "ENTITY_ID"
    ]

    if not entity_master_fields:
        print("No Entity Master ID field found.")
        return pd.DataFrame()

    # Step 2: Select the first detected Entity ID source
    master_field = entity_master_fields[0]

    master_table = master_field["table"]
    master_column = master_field["source_column"]

    # Step 3: Get all entity IDs from Entity Master
    master_df = source_tables[master_table]

    all_entity_ids = (
        master_df[master_column]
        .dropna()
        .astype(str)
        .str.strip()
    )

    all_entity_ids = sorted(
        set(entity_id for entity_id in all_entity_ids if entity_id)
    )

    # Step 4: Prepare ownership summary lookup
    summary_lookup = entity_ownership_summary.set_index(
        "Entity_ID"
    ).to_dict("index")

    # Step 5: Build report for every master entity
    report_records = []

    for entity_id in all_entity_ids:

        if entity_id in summary_lookup:

            entity_info = summary_lookup[entity_id]

            classification = entity_info["Classification"]
            parent_count = entity_info["Parent_Count"]
            child_count = entity_info["Child_Count"]
            parents = entity_info["Parent_Entities"]
            children = entity_info["Child_Entities"]

        else:

            classification = "STANDALONE"
            parent_count = 0
            child_count = 0
            parents = []
            children = []

        report_records.append({
            "Entity_ID": entity_id,
            "Classification": classification,
            "Parent_Count": parent_count,
            "Child_Count": child_count,
            "Parent_Entities": parents,
            "Child_Entities": children
        })

    # Step 6: Convert into DataFrame
    complete_report = pd.DataFrame(report_records)

    # Step 7: Display report
    print("\nComplete Ownership Report:\n")

    print(complete_report.to_string(index=False))

    print("\nTotal Master Entities:", len(complete_report))

    print(
        "Entities in Ownership Hierarchy:",
        len(entity_ownership_summary)
    )

    print(
        "Standalone Entities:",
        (complete_report["Classification"] == "STANDALONE").sum()
    )

    print("\nComplete Ownership Report Created Successfully.")

    return complete_report

# =====================================================
# Incomplete Ownership Data Handling
# =====================================================


def build_incomplete_ownership_review(source_tables, detected_fields):

    print("\n" + "=" * 60)
    print("INCOMPLETE OWNERSHIP RECORD REVIEW")
    print("=" * 60)

    required_meanings = [
        "OWNER_ID",
        "OWNED_ENTITY_ID",
        "OWNERSHIP_PERCENTAGE"
    ]

    # Step 1: Group detected ownership fields by source table
    table_fields = {}

    for field in detected_fields:

        meaning = field["suggested_meaning"]
        table_name = field["table"]
        column_name = field["source_column"]

        if meaning in required_meanings:

            if table_name not in table_fields:
                table_fields[table_name] = {}

            table_fields[table_name][meaning] = column_name

    incomplete_records = []

    # Step 2: Examine each table containing owner and owned entity IDs
    for table_name, fields in table_fields.items():

        if (
            "OWNER_ID" not in fields
            or "OWNED_ENTITY_ID" not in fields
        ):
            continue

        df = source_tables[table_name]

        owner_column = fields["OWNER_ID"]
        owned_column = fields["OWNED_ENTITY_ID"]

        percentage_column = fields.get("OWNERSHIP_PERCENTAGE")

        # Step 3: Check every record
        for row_index, row in df.iterrows():

            missing_fields = []

            owner_id = row[owner_column]
            owned_entity_id = row[owned_column]

            if pd.isna(owner_id) or str(owner_id).strip() == "":
                missing_fields.append("OWNER_ID")

            if (
                pd.isna(owned_entity_id)
                or str(owned_entity_id).strip() == ""
            ):
                missing_fields.append("OWNED_ENTITY_ID")

            # Check whether the percentage column exists
            if percentage_column is None:

                ownership_percentage = None
                missing_fields.append("OWNERSHIP_PERCENTAGE")

            else:

                ownership_percentage = row[percentage_column]

                if (
                    pd.isna(ownership_percentage)
                    or str(ownership_percentage).strip() == ""
                ):
                    missing_fields.append("OWNERSHIP_PERCENTAGE")

            # Step 4: Preserve records having incomplete information
            if missing_fields:

                incomplete_records.append({

                    "Source_Table": table_name,

                    "Source_Row_Index": row_index,

                    "Owner_ID": owner_id,

                    "Owned_Entity_ID": owned_entity_id,

                    "Ownership_Percentage": ownership_percentage,

                    "Missing_Fields": ", ".join(missing_fields),

                    "Review_Status": "REVIEW REQUIRED"

                })

    # Step 5: Create the review DataFrame
    review_columns = [
        "Source_Table",
        "Source_Row_Index",
        "Owner_ID",
        "Owned_Entity_ID",
        "Ownership_Percentage",
        "Missing_Fields",
        "Review_Status"
    ]

    incomplete_review_df = pd.DataFrame(
        incomplete_records,
        columns=review_columns
    )

    # Step 6: Display the review results
    print("\nIncomplete Ownership Records:\n")

    if incomplete_review_df.empty:

        print("No incomplete ownership records found.")

    else:

        print(incomplete_review_df.to_string(index=False))

    print("\nTotal Incomplete Records:", len(incomplete_review_df))

    print("\nIncomplete Ownership Review Created Successfully.")

    return incomplete_review_df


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

        relationship_suggestions = suggest_table_relationships(
            join_key_results
        )

        semantic_relationships = discover_semantic_relationships(
            source_tables,
            detected_fields
        )

        semantic_results = discover_semantic_relationships(
            source_tables,
            detected_fields
        )

        relationship_review = build_relationship_review(
            source_tables,
            semantic_results
        )

        duplicate_results = detect_duplicate_ownership_relationships(
            source_tables,
            detected_fields
        )

        percentage_results = validate_ownership_percentages(
            source_tables,
            detected_fields
        )

        relationship_percentage_results = build_relationship_percentage_review(
            source_tables,
            detected_fields
        )

        data_quality_results = build_ownership_data_quality_review(
            source_tables,
            detected_fields,
            relationship_percentage_results
        )

        # Load previously saved decisions
        previous_decisions = load_relationship_decisions()

        relationship_review = confirm_relationship_suggestions(
            relationship_review,
            previous_decisions
        )

        save_relationship_decisions(relationship_review)

        approved_relationships = get_approved_relationships
        (
            approved_relationships,
            rejected_relationships,
            pending_relationships
        ) = get_approved_relationships(
            relationship_review
        )

        entity_references, business_mappings = (
            classify_approved_relationships(approved_relationships)
        )

        # Load previous join decisions
        previous_join_decisions = load_relationship_join_decisions()

        approved_joins = classify_relationship_percentage_join(
            relationship_percentage_results,
            previous_join_decisions
        )

        complete_ownership_sources, incomplete_ownership_sources = (
            identify_complete_ownership_sources(
                source_tables,
                detected_fields
            )
        )

        incomplete_ownership_review = build_incomplete_ownership_review(
            source_tables,
            detected_fields
        )

        normalized_datasets = normalize_ownership_data(
            source_tables,
            complete_ownership_sources,
            approved_joins
        )

        combined_ownership_data = combine_normalized_ownership_data(
            normalized_datasets
        )

        validate_combined_ownership_data(
            combined_ownership_data
        )

        entity_reference_results = validate_entity_master_references(
            source_tables,
            detected_fields,
            combined_ownership_data
        )

        circular_ownership_results = validate_circular_ownership(
            combined_ownership_data
        )

        ownership_percentage_aggregation = (
            validate_ownership_percentage_aggregation(
                combined_ownership_data
            )
        )

        ownership_root_results = identify_ownership_roots(
            combined_ownership_data
        )

        ownership_hierarchy_data = build_ownership_hierarchy(
            combined_ownership_data
        ) 

        ownership_tree = build_ownership_tree(
            ownership_hierarchy_data
        )

        reverse_ownership_mapping = build_reverse_ownership_mapping(
            ownership_hierarchy_data
        )

        entity_ownership_summary = build_entity_ownership_summary(
            ownership_hierarchy_data,
            ownership_tree,
            reverse_ownership_mapping
        )

        complete_ownership_report = build_complete_ownership_report(
            source_tables,
            detected_fields,
            entity_ownership_summary
        )

        print("\n" + "=" * 60)
        print("APPROVED JOIN DATA INSPECTION")
        print("=" * 60)

        for join in approved_joins:

            print("\nRelationship Table:")
            print(join["relationship_table"])

            print("\nPercentage Table:")
            print(join["percentage_table"])

            print("\nJoined Data Columns:")
            print(join["joined_data"].columns.tolist())

            print("\nFirst 5 Joined Records:")
            print(join["joined_data"].head())

            print("\nMatched Records with Ownership Percentages:")

            matched_records = join["joined_data"][
                join["joined_data"]["Ownership_Percentage"].notna()
            ]

            print(matched_records)

        save_relationship_join_decisions(
            relationship_percentage_results
        )

        print("\nTOTAL FIELD SUGGESTIONS:",
              len(detected_fields))

    except Exception as error:

        print(f"Error: {error}")