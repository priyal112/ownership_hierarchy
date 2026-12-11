import os
from tkinter import Tk, filedialog
from openpyxl import load_workbook

# ==================================================
# STEP 1: SELECT EXCEL INPUT FILES
# ==================================================

def select_excel_files():

    root = Tk()
    root.withdraw()

    file_paths = filedialog.askopenfilenames(
        title="Select Excel Files",
        filetypes=[
            ("Excel Files", "*.xlsx *.xlsm")
        ]
    )

    root.destroy()

    if not file_paths:
        print("No Excel files selected.")
        return []

    return file_paths


# ==================================================
# STEP 2: READ EXCEL WORKBOOKS
# Purpose:
# Read all sheets from each selected workbook.
# Store sheet data for further analysis.
# ==================================================

def load_excel_data(file_paths):

    all_data = {}

    for file_path in file_paths:

        workbook_name = os.path.basename(file_path)

        print("\nReading workbook:", workbook_name)

        workbook = load_workbook(
            file_path,
            read_only=True,
            data_only=True
        )

        for sheet in workbook.worksheets:

            # Read all non-empty rows from the sheet
            rows = [
                list(row)
                for row in sheet.iter_rows(values_only=True)
                if any(value is not None for value in row)
            ]

            if not rows:
                print("Skipping empty sheet:", sheet.title)
                continue

            # First row is treated as column headers
            headers = [
                str(value).strip() if value is not None else ""
                for value in rows[0]
            ]

            # Remaining rows contain actual records
            records = rows[1:]

            # Store data using workbook and sheet names
            key = f"{workbook_name}::{sheet.title}"

            all_data[key] = {
                "columns": headers,
                "records": records
            }

        workbook.close()

    return all_data


# ==================================================
# STEP 3: DISPLAY BASIC DATA SUMMARY
# Purpose:
# Show available sheets, columns and sample records
# This helps us understand the source structure
# ==================================================

def display_data_summary(all_data):

    print("\n" + "=" * 60)
    print("             EXCEL DATA SUMMARY")
    print("=" * 60)

    for table_name, table_data in all_data.items():

        columns = table_data["columns"]
        records = table_data["records"]

        print("\nTable:", table_name)
        print("Columns:", columns)
        print("Total Records:", len(records))

        print("\nSample Records:")

        for record in records[:5]:
            print(record)

        print("-" * 60)

# ==================================================
# STEP 4: DATA PROFILING
# Purpose:
# Analyze every column in every source table
#
# We check:
# 1. Data type
# 2. Null values
# 3. Unique values
# 4. Duplicate values
#
# This information will help in identifying
# possible entity IDs and relationship columns
# ==================================================

def profile_tables(all_data):

    print("\n" + "=" * 60)
    print("                 DATA PROFILING")
    print("=" * 60)

    for table_name, table_data in all_data.items():

        columns = table_data["columns"]
        records = table_data["records"]

        print("\nTable:", table_name)

        for column_index, column_name in enumerate(columns):

            # Extract values for the current column
            values = [
                row[column_index]
                for row in records
                if column_index < len(row)
            ]

            # Count missing values
            null_count = sum(
                1 for value in values
                if value is None or str(value).strip() == ""
            )

            # Ignore nulls while profiling
            valid_values = [
                value for value in values
                if value is not None and str(value).strip() != ""
            ]

            # Count unique values
            unique_values = set(
                str(value).strip()
                for value in valid_values
            )

            unique_count = len(unique_values)

            # Count duplicate occurrences
            duplicate_count = len(valid_values) - unique_count

            # Identify the data type
            data_type = (
                type(valid_values[0]).__name__
                if valid_values else "Unknown"
            )

            print("\nColumn:", column_name)
            print("Data Type:", data_type)
            print("Total Values:", len(values))
            print("Null Values:", null_count)
            print("Unique Values:", unique_count)
            print("Duplicate Values:", duplicate_count)


# ==================================================
# STEP 5: PRIMARY KEY CANDIDATE DETECTION
# Purpose:
# Identify columns whose non-empty values are unique.
# These columns are possible Primary Keys.
# ==================================================

def detect_keys(all_data):

    print("\n" + "=" * 60)
    print("          PRIMARY KEY CANDIDATES")
    print("=" * 60)

    for table_name, table_data in all_data.items():

        records = table_data["records"]
        columns = table_data["columns"]

        print("\nTable:", table_name)

        for index, column in enumerate(columns):

            values = [
                row[index]
                for row in records
                if index < len(row)
                and row[index] is not None
                and str(row[index]).strip() != ""
            ]

            # Check whether all non-empty values are unique
            unique_values = set(str(value).strip() for value in values)

            if values and len(values) == len(unique_values):

                print(
                    f"Possible PK: {column} "
                    f"({len(values)} unique values)"
                )




def discover_relationships(all_data):
    """
    Discover cross-table and self-referencing relationships.
    All discovered relationships remain suggestions.
    """

    discovered_relationships = []

    print("\n" + "=" * 65)
    print("       DYNAMIC RELATIONSHIP DISCOVERY")
    print("=" * 65)

    def normalize(value):
        if value is None:
            return None

        value = str(value).strip()

        return value.lower() if value else None

    def is_identifier(column_name):
        name = str(column_name).lower().strip()

        identifier_words = [
            "id", "key", "code", "record",
            "entity", "owner", "owned",
            "parent", "child", "node",
            "member", "customer", "company",
            "account", "link", "item",
            "source", "target", "from", "to"
        ]

        return any(word in name for word in identifier_words)

    def get_values(table_data, column_index):
        values = []

        for row in table_data["records"]:
            if column_index < len(row):
                value = normalize(row[column_index])

                if value is not None:
                    values.append(value)

        return values

    table_names = list(all_data.keys())

    for source_table in table_names:

        source_data = all_data[source_table]

        for source_index, source_column in enumerate(
            source_data["columns"]
        ):

            if not is_identifier(source_column):
                continue

            source_values = get_values(
                source_data, source_index
            )

            if not source_values:
                continue

            for target_table in table_names:

                target_data = all_data[target_table]

                for target_index, target_column in enumerate(
                    target_data["columns"]
                ):

                    if source_table == target_table:

    # Skip same column comparison.
                        if source_index == target_index:
                            continue

                    if not is_identifier(target_column):
                        continue

                    target_values = get_values(
                        target_data, target_index
                    )

                    if not target_values:
                        continue

                    # Target column must be unique.
                    if len(target_values) != len(set(target_values)):
                        continue

                    target_set = set(target_values)

                    matches = sum(
                        1 for value in source_values
                        if value in target_set
                    )

                    if matches == 0:
                        continue

                    coverage = (
                        matches / len(source_values)
                    ) * 100

                    relationship_type = (
                        "SELF-REFERENCE"
                        if source_table == target_table
                        else "CROSS-TABLE"
                    )

                    result = {
                        "Relationship_Type": relationship_type,
                        "Source_Table": source_table,
                        "Source_Column": source_column,
                        "Target_Table": target_table,
                        "Target_Column": target_column,
                        "Matching_Records": matches,
                        "Source_Records": len(source_values),
                        "Coverage": coverage,
                        "Review_Status": "Pending"
                    }

                    discovered_relationships.append(result)

                    print("\nPossible Relationship")
                    print("-" * 45)

                    print("Type:", relationship_type)
                    print("Source Table:", source_table)
                    print("Source Column:", source_column)
                    print("Target Table:", target_table)
                    print("Target Column:", target_column)

                    print(
                        "Matching Records:",
                        f"{matches}/{len(source_values)}"
                    )

                    print(
                        "Matching Coverage:",
                        f"{coverage:.2f}%"
                    )

                    print("Target Values Unique: Yes")
                    print("Status: Needs Business Review")

    print(
        "\nTotal Discovered Relationships:",
        len(discovered_relationships)
    )

    return discovered_relationships


def group_related_tables(all_data):
    """
    Group tables using discovered relationship evidence.

    Tables connected by possible relationships are placed
    in the same suggested dataset group.

    Important:
    Grouping is a discovery suggestion, not business approval.
    """

    print("\n" + "=" * 65)
    print("       AUTOMATIC DATASET GROUPING")
    print("=" * 65)

    # Store every table as an independent group initially.
    parent = {
        table_name: table_name
        for table_name in all_data
    }

    # Find the parent group of a table.
    def find(table):
        if parent[table] != table:
            parent[table] = find(parent[table])

        return parent[table]

    # Combine two table groups.
    def union(table1, table2):
        root1 = find(table1)
        root2 = find(table2)

        if root1 != root2:
            parent[root2] = root1

    # Identifier-related column names.
    identifier_words = [
        "id", "key", "code", "record",
        "entity", "owner", "owned",
        "parent", "child", "node",
        "member", "customer", "company",
        "account", "link"
    ]

    def is_identifier(column_name):
        name = column_name.lower()

        return any(
            word in name
            for word in identifier_words
        )

    # Compare table columns and identify possible connections.
    table_names = list(all_data.keys())

    for i in range(len(table_names)):

        for j in range(i + 1, len(table_names)):

            table1 = table_names[i]
            table2 = table_names[j]

            data1 = all_data[table1]
            data2 = all_data[table2]

            relationship_found = False

            for index1, column1 in enumerate(data1["columns"]):

                if not is_identifier(column1):
                    continue

                values1 = {
                    str(row[index1]).strip().lower()
                    for row in data1["records"]
                    if row[index1] is not None
                    and str(row[index1]).strip() != ""
                }

                if not values1:
                    continue

                for index2, column2 in enumerate(data2["columns"]):

                    if not is_identifier(column2):
                        continue

                    values2 = [
                        str(row[index2]).strip().lower()
                        for row in data2["records"]
                        if row[index2] is not None
                        and str(row[index2]).strip() != ""
                    ]

                    # Target values must be unique.
                    if not values2:
                        continue

                    if len(values2) != len(set(values2)):
                        continue

                    matches = values1.intersection(set(values2))

                    if matches:
                        relationship_found = True

                        print(
                            f"\nConnection found:"
                            f"\n  {table1}.{column1}"
                            f"\n  {table2}.{column2}"
                            f"\n  Matching values: {len(matches)}"
                        )

                        break

                if relationship_found:
                    break

            # Combine tables when relationship evidence exists.
            if relationship_found:
                union(table1, table2)

    # Prepare final suggested dataset groups.
    groups = {}

    for table in table_names:

        root = find(table)

        if root not in groups:
            groups[root] = []

        groups[root].append(table)

    # Display dataset groups.
    print("\n" + "=" * 65)
    print("       DISCOVERED DATASET GROUPS")
    print("=" * 65)

    group_number = 1

    for tables in groups.values():

        print(f"\nDataset Group {group_number}")

        for table in tables:
            print("  -", table)

        if len(tables) == 1:
            print("  Status: No relationship discovered")
        else:
            print("  Status: Suggested related tables")

        group_number += 1

    return groups


def is_numeric(value):
    """
    Check whether a value can be converted into a number.
    Used to identify numeric relationship attributes
    such as ownership percentage.
    """
    if value is None:
        return False

    try:
        float(value)
        return True
    except (ValueError, TypeError):
        return False


def discover_single_table_patterns(all_data):
    """
    Discover possible Group, Tree and Ownership patterns
    from individual tables.

    Current data format:
    columns = ["Record_A", "Record_B", "Value"]
    records = [["E001", "E002", 0.6], ...]
    """

    print("\n" + "=" * 60)
    print("SINGLE TABLE HIERARCHY DISCOVERY")
    print("=" * 60)

    identifier_keywords = [
        "id", "key", "code", "entity",
        "record", "customer", "company",
        "member", "node"
    ]

    for table_name, table_info in all_data.items():

        columns = table_info["columns"]
        records = table_info["records"]

        print(f"\nChecking Table: {table_name}")

        # Convert row-based data into column-based data.
        column_values = {}

        for index, column in enumerate(columns):

            values = []

            for row in records:
                if index < len(row):
                    value = row[index]

                    if value is not None and str(value).strip() != "":
                        values.append(value)

            column_values[column] = values

        # Find columns with unique values.
        unique_columns = []

        for column in columns:

            values = column_values[column]

            if values and len(values) == len(set(values)):
                unique_columns.append(column)

        # --------------------------------------------------
        # 1. GROUP PATTERN
        # --------------------------------------------------

        group_columns = [
            column for column in columns
            if any(
                word in column.lower()
                for word in ["group", "family", "reference", "ref"]
            )
        ]

        for group_column in group_columns:

            group_values = column_values[group_column]

            if not group_values:
                continue

            # Group reference should repeat across entities.
            if len(set(group_values)) >= len(group_values):
                continue

            for entity_column in unique_columns:

                # Ignore descriptive columns such as Name.
                if not any(
                    word in entity_column.lower()
                    for word in identifier_keywords
                ):
                    continue

                if entity_column == group_column:
                    continue

                print("\nPossible GROUP Pattern")
                print("Entity Column:", entity_column)
                print("Group Reference Column:", group_column)
                print("Unique Entity Count:",
                      len(set(column_values[entity_column])))
                print("Group Reference Count:",
                      len(set(group_values)))
                print("Status: Needs Business Review")

        # --------------------------------------------------
        # 2. TREE PATTERN
        # --------------------------------------------------

        parent_columns = [
            column for column in columns
            if "parent" in column.lower()
        ]

        entity_columns = [
            column for column in unique_columns
            if any(
                word in column.lower()
                for word in identifier_keywords
            )
        ]

        for parent_column in parent_columns:

            for entity_column in entity_columns:

                if parent_column == entity_column:
                    continue

                parent_values = set(column_values[parent_column])
                entity_values = set(column_values[entity_column])

                matching_values = parent_values.intersection(entity_values)

                if matching_values:
                    print("\nPossible TREE Pattern")
                    print("Entity Column:", entity_column)
                    print("Parent Column:", parent_column)
                    print("Matching Parent References:",
                          len(matching_values))
                    print("Status: Needs Business Review")

        # --------------------------------------------------
        # 3. OWNERSHIP PATTERN
        # --------------------------------------------------

        owner_columns = [
            column for column in columns
            if "owner" in column.lower()
            and "owned" not in column.lower()
        ]

        owned_columns = [
            column for column in columns
            if "owned" in column.lower()
        ]

        percentage_columns = [
            column for column in columns
            if any(
                word in column.lower()
                for word in ["percentage", "percent", "ownership_pct"]
            )
        ]

        if owner_columns and owned_columns:

            print("\nPossible OWNERSHIP Pattern")
            print("Owner Column:", owner_columns[0])
            print("Owned Entity Column:", owned_columns[0])

            if percentage_columns:
                print("Percentage Column:", percentage_columns[0])
            else:
                print("Percentage Column: Not detected")

            print("Status: Needs Business Review")

        # --------------------------------------------------
        # 4. GENERIC RELATIONSHIP PATTERN
        # --------------------------------------------------

        generic_from_columns = [
            column for column in columns
            if column.lower() in [
                "record_a", "from", "from_id", "source_id"
            ]
        ]

        generic_to_columns = [
            column for column in columns
            if column.lower() in [
                "record_b", "to", "to_id", "target_id"
            ]
        ]

        numeric_columns = [
            column for column in columns
            if column_values[column]
            and all(
                is_numeric(value)
                for value in column_values[column]
            )
        ]

        if generic_from_columns and generic_to_columns:

            print("\nPossible GENERIC RELATIONSHIP Pattern")
            print("From Column:", generic_from_columns[0])
            print("To Column:", generic_to_columns[0])

            if numeric_columns:
                print("Numeric Attribute Candidate:",
                      numeric_columns[0])
            else:
                print("Numeric Attribute Candidate: Not detected")

            print("Status: Needs Business Review")

    print("\nSingle-table discovery completed.")



def classify_single_table_patterns(all_data):
    """
    Classify discovered single-table structures into:
    GROUP, TREE, OWNERSHIP or GENERIC RELATIONSHIP.

    Classification is based on structural evidence.
    Ambiguous business meaning requires human review.
    """

    print("\n" + "=" * 65)
    print("SINGLE TABLE HIERARCHY CLASSIFICATION")
    print("=" * 65)

    for table_name, table_info in all_data.items():

        columns = table_info["columns"]
        records = table_info["records"]

        lower_columns = {
            column: column.lower()
            for column in columns
        }

        # Collect values column by column.
        column_values = {}

        for index, column in enumerate(columns):
            column_values[column] = [
                row[index]
                for row in records
                if index < len(row)
                and row[index] is not None
                and str(row[index]).strip() != ""
            ]

        print(f"\nTable: {table_name}")

        classifications = []

        # --------------------------------------------------
        # 1. GROUP CLASSIFICATION
        # --------------------------------------------------

        group_columns = [
            column for column in columns
            if any(
                word in lower_columns[column]
                for word in ["group", "family", "reference", "ref"]
            )
        ]

        entity_columns = [
            column for column in columns
            if any(
                word in lower_columns[column]
                for word in [
                    "id", "key", "code", "entity",
                    "record", "customer", "company", "member"
                ]
            )
            and "group" not in lower_columns[column]
            and "reference" not in lower_columns[column]
        ]

        for group_column in group_columns:

            values = column_values[group_column]

            if len(values) > len(set(values)):

                for entity_column in entity_columns:

                    classifications.append({
                        "type": "GROUP",
                        "entity_column": entity_column,
                        "group_column": group_column,
                        "status": "Needs Business Review"
                    })

        
        # --------------------------------------------------
        # 2. TREE CLASSIFICATION
        # --------------------------------------------------

        parent_columns = [
            column for column in columns
            if (
                "parent" in lower_columns[column]
                or (
                    "related" in lower_columns[column]
                    and "node" in lower_columns[column]
                )
            )
        ]

        for parent_column in parent_columns:

            for entity_column in entity_columns:

                # Parent/Related column itself cannot be the entity column.
                if (
                    parent_column == entity_column
                    or "parent" in lower_columns[entity_column]
                    or "related" in lower_columns[entity_column]
                ):
                    continue

                parent_values = set(column_values[parent_column])
                entity_values = set(column_values[entity_column])

                matches = parent_values.intersection(entity_values)

                if matches:
                    classifications.append({
                        "type": "TREE",
                        "entity_column": entity_column,
                        "parent_column": parent_column,
                        "matching_values": len(matches),
                        "status": "Needs Business Review"
                    })

        # --------------------------------------------------
        # 3. OWNERSHIP CLASSIFICATION
        # --------------------------------------------------

        owner_columns = [
            column for column in columns
            if "owner" in lower_columns[column]
            and "owned" not in lower_columns[column]
        ]

        owned_columns = [
            column for column in columns
            if "owned" in lower_columns[column]
        ]

        percentage_columns = [
            column for column in columns
            if any(
                word in lower_columns[column]
                for word in ["percentage", "percent", "ownership_pct"]
            )
        ]

        if owner_columns and owned_columns:

            classifications.append({
                "type": "OWNERSHIP",
                "owner_column": owner_columns[0],
                "owned_column": owned_columns[0],
                "percentage_column": (
                    percentage_columns[0]
                    if percentage_columns else None
                ),
                "status": "Needs Business Review"
            })

        # --------------------------------------------------
        # 4. GENERIC RELATIONSHIP CLASSIFICATION
        # --------------------------------------------------

        from_columns = [
            column for column in columns
            if lower_columns[column] in [
                "record_a", "from", "from_id", "source_id"
            ]
        ]

        to_columns = [
            column for column in columns
            if lower_columns[column] in [
                "record_b", "to", "to_id", "target_id"
            ]
        ]

        numeric_columns = [
            column for column in columns
            if column_values[column]
            and all(
                is_numeric(value)
                for value in column_values[column]
            )
        ]

        if from_columns and to_columns:

            classifications.append({
                "type": "GENERIC RELATIONSHIP",
                "from_column": from_columns[0],
                "to_column": to_columns[0],
                "attribute_column": (
                    numeric_columns[0]
                    if numeric_columns else None
                ),
                "status": "Business Meaning Not Confirmed"
            })

        # --------------------------------------------------
        # DISPLAY CLASSIFICATION RESULTS
        # --------------------------------------------------

        if not classifications:
            print("No recognizable hierarchy pattern found.")
            continue

        for candidate in classifications:

            print("\nDetected Type:", candidate["type"])

            for field, value in candidate.items():
                if field != "type":
                    print(field.replace("_", " ").title() + ":", value)

        print("\nTotal Classification Candidates:",
              len(classifications))

    print("\nSingle-table classification completed.")




def normalize_single_table_relationships(all_data):
    """
    Convert discovered single-table relationship patterns into a
    common relationship structure.

    Important:
    - Group: From_Node = Group Reference, To_Node = Entity
    - Generic: From_Node = Source, To_Node = Target
    - Numeric values are preserved but do not automatically mean Ownership.
    - All relationships remain Pending for business review.
    """

    normalized_relationships = []

    # These names usually represent relationship-row IDs,
    # not actual business entities.
    excluded_id_keywords = [
        "link_id",
        "relationship_id",
        "mapping_id",
        "association_id",
        "bridge_id"
    ]

    # Identify columns that may contain entity identifiers.
    def entity_column_score(column_name):
        name = column_name.lower().replace(" ", "_")

        if any(word in name for word in excluded_id_keywords):
            return -100

        score = 0

        strong_names = [
            "entity_id", "record_id", "customer_id",
            "company_id", "member_id", "node_id",
            "person_id", "account_id"
        ]

        if name in strong_names:
            score += 10
        elif name.endswith("_id"):
            score += 5

        if "name" in name:
            score -= 5

        if "group" in name or "reference" in name:
            score -= 3

        return score

    # Build a list of possible entity master IDs from other tables.
    master_ids_by_table = {}

    for table_name, table_data in all_data.items():
        columns = table_data["columns"]
        records = table_data["records"]

        for index, column in enumerate(columns):
            if entity_column_score(column) >= 5:
                values = {
                    str(row[index]).strip()
                    for row in records
                    if row[index] is not None
                    and str(row[index]).strip() != ""
                }

                if values:
                    master_ids_by_table.setdefault(
                        table_name, {}
                    )[column] = values

    # Process each table.
    for table_name, table_data in all_data.items():

        columns = table_data["columns"]
        records = table_data["records"]

        lower_columns = [
            str(column).lower().replace(" ", "_")
            for column in columns
        ]


        # --------------------------------------------------
        # CASE 0: TREE RELATIONSHIP
        # --------------------------------------------------

        parent_candidates = []
        entity_candidates = []

        for index, column in enumerate(lower_columns):

            # Parent ID identifies the parent node.
            if (
                ("parent" in column and "id" in column)
                or ("related" in column and "node" in column)
            ):
                parent_candidates.append(index)

            # Company_ID, Entity_ID, Record_ID etc.
            elif entity_column_score(columns[index]) > 0:
                entity_candidates.append(index)

        if parent_candidates and entity_candidates:

            parent_index = parent_candidates[0]

            # Select the strongest entity ID candidate.
            entity_index = max(
                entity_candidates,
                key=lambda index: entity_column_score(columns[index])
            )

            for row in records:

                child_value = row[entity_index]
                parent_value = row[parent_index]

                # Root nodes have no parent.
                if parent_value is None:
                    continue

                child_value = str(child_value).strip()
                parent_value = str(parent_value).strip()

                if not child_value or not parent_value:
                    continue

                normalized_relationships.append({
                    "Source_Table": table_name,
                    "Detail_Table": detail_table_name,
                    "Hierarchy_Type": "PENDING REVIEW",
                    "From_Node": from_value,
                    "To_Node": to_value,
                    "Relationship_Value": relationship_value,
                    "Review_Status": "Pending",
                    "Validation_Status": "Not Checked",
                    "From_Column": from_column,
                    "To_Column": to_column
                })

            continue

        # --------------------------------------------------
        # CASE 1: GROUP RELATIONSHIP
        # --------------------------------------------------

        group_candidates = []

        for index, column in enumerate(lower_columns):
            if any(word in column for word in [
                "group", "family", "household", "reference"
            ]):
                group_candidates.append(index)

        if group_candidates:

            group_index = group_candidates[0]
            entity_candidates = []

            for index, column in enumerate(columns):
                score = entity_column_score(column)

                if score > 0:
                    entity_candidates.append((index, score))

            if entity_candidates:

                best_entity_index = None
                best_score = -100

                for entity_index, base_score in entity_candidates:

                    score = base_score
                    entity_values = {
                        str(row[entity_index]).strip()
                        for row in records
                        if row[entity_index] is not None
                        and str(row[entity_index]).strip() != ""
                    }

                    # Compare with entity IDs found in other tables.
                    for other_table, master_columns in master_ids_by_table.items():

                        if other_table == table_name:
                            continue

                        for master_values in master_columns.values():
                            if entity_values:
                                overlap = len(
                                    entity_values.intersection(master_values)
                                ) / len(entity_values)

                                score += overlap * 20

                    if score > best_score:
                        best_score = score
                        best_entity_index = entity_index

                entity_index = best_entity_index

                # Find whether another table can act as an entity master.
                known_entity_ids = set()

                for other_table, master_columns in master_ids_by_table.items():
                    if other_table == table_name:
                        continue

                    for master_values in master_columns.values():
                        known_entity_ids.update(master_values)

                has_master_reference = bool(known_entity_ids)

                for row in records:

                    group_value = row[group_index]
                    entity_value = row[entity_index]

                    if group_value is None or entity_value is None:
                        continue

                    group_value = str(group_value).strip()
                    entity_value = str(entity_value).strip()

                    if not group_value or not entity_value:
                        continue

                    validation_status = "Not Checked"

                    if has_master_reference:
                        if entity_value in known_entity_ids:
                            validation_status = "Entity Reference Found"
                        else:
                            validation_status = "Unresolved Entity Reference"

                    normalized_relationships.append({
                        "Source_Table": table_name,
                        "Hierarchy_Type": "GROUP",
                        "From_Node": group_value,
                        "To_Node": entity_value,
                        "Relationship_Value": None,
                        "Review_Status": "Pending",
                        "Validation_Status": validation_status,
                        "From_Column": columns[group_index],
                        "To_Column": columns[entity_index]
                    })

                # Do not process the same table again as generic.
                continue

        # --------------------------------------------------
        # CASE 2: GENERIC RELATIONSHIP
        # --------------------------------------------------

        from_candidates = []
        to_candidates = []

        for index, column in enumerate(lower_columns):

            if any(word in column for word in [
                "from", "owner", "parent", "record_a"
            ]):
                from_candidates.append(index)

            if any(word in column for word in [
                "to", "owned", "child", "record_b"
            ]):
                to_candidates.append(index)

        if from_candidates and to_candidates:

            from_index = from_candidates[0]
            to_index = to_candidates[0]

            # Find a possible numeric relationship attribute.
            value_index = None

            for index, column in enumerate(columns):
                if index in [from_index, to_index]:
                    continue

                if any(
                    is_numeric(row[index])
                    for row in records
                    if row[index] is not None
                ):
                    value_index = index
                    break

            for row in records:

                from_value = row[from_index]
                to_value = row[to_index]

                if from_value is None or to_value is None:
                    continue

                from_value = str(from_value).strip()
                to_value = str(to_value).strip()

                if not from_value or not to_value:
                    continue

                relationship_value = (
                    row[value_index] if value_index is not None else None
                )

                normalized_relationships.append({
                    "Source_Table": table_name,
                    "Hierarchy_Type": "GENERIC_RELATIONSHIP",
                    "From_Node": from_value,
                    "To_Node": to_value,
                    "Relationship_Value": relationship_value,
                    "Review_Status": "Pending",
                    "Validation_Status": "Not Checked",
                    "From_Column": columns[from_index],
                    "To_Column": columns[to_index]
                })

    # --------------------------------------------------
    # DISPLAY NORMALIZED OUTPUT
    # --------------------------------------------------

    print("\n" + "=" * 60)
    print("NORMALIZED RELATIONSHIPS")
    print("=" * 60)

    if not normalized_relationships:
        print("No recognizable relationships available for normalization.")

    for relationship in normalized_relationships:
        print(relationship)

    print("\nTotal Normalized Relationships:",
          len(normalized_relationships))

    return normalized_relationships


def validate_normalized_relationships(normalized_relationships, all_data):

    print("\n" + "=" * 60)
    print("RELATIONSHIP VALIDATION")
    print("=" * 60)

    excluded_keywords = [
        "link_id",
        "relationship_id",
        "mapping_id",
        "association_id",
        "bridge_id"
    ]

    # STEP 1: Collect ID columns from every table
    entity_ids_by_table = {}

    for table_name, table_data in all_data.items():

        columns = table_data["columns"]
        records = table_data["records"]

        entity_ids_by_table[table_name] = {}

        for index, column in enumerate(columns):

            name = (
                str(column)
                .lower()
                .strip()
                .replace(" ", "_")
            )

            if any(word in name for word in excluded_keywords):
                continue

            is_id_column = (
                name == "id"
                or name.endswith("_id")
                or name.endswith("_key")
            )

            if not is_id_column:
                continue

            values = {
                str(row[index]).strip()
                for row in records
                if index < len(row)
                and row[index] is not None
                and str(row[index]).strip() != ""
            }

            if values:
                entity_ids_by_table[table_name][column] = values

    # STEP 2: Identify master entity IDs dynamically
    master_entity_ids = set()

    for table_name, table_data in all_data.items():

        table_lower = table_name.lower()

        # Skip relationship and bridge tables
        if any(word in table_lower for word in [
            "relationship",
            "mapping",
            "association",
            "bridge",
            "link"
        ]):
            continue

        columns = table_data["columns"]
        records = table_data["records"]

        for index, column in enumerate(columns):

            column_name = (
                str(column)
                .lower()
                .strip()
                .replace(" ", "_")
            )

            is_entity_id = (
                column_name == "id"
                or column_name.endswith("_id")
                or column_name.endswith("_key")
            )

            if not is_entity_id:
                continue

            values = [
                str(row[index]).strip()
                for row in records
                if index < len(row)
                and row[index] is not None
                and str(row[index]).strip() != ""
            ]

            # Master identifier columns should contain unique values
            if values and len(values) == len(set(values)):
                master_entity_ids.update(values)

    # STEP 3: Duplicate relationship counts
    relationship_counts = {}

    for relationship in normalized_relationships:

        key = (
            relationship["Hierarchy_Type"],
            str(relationship["From_Node"]).strip(),
            str(relationship["To_Node"]).strip()
        )

        relationship_counts[key] = (
            relationship_counts.get(key, 0) + 1
        )

    # STEP 4: Validate each relationship
    for relationship in normalized_relationships:

        semantic_type = relationship.get("Semantic_Suggestion")

        if semantic_type in {"OWNERSHIP", "TREE", "GROUP"}:
            relationship["Hierarchy_Type"] = semantic_type
            relationship["Suggested_Hierarchy_Type"] = semantic_type

        hierarchy_type = relationship["Hierarchy_Type"]

        from_node = str(
            relationship["From_Node"]
        ).strip()

        to_node = str(
            relationship["To_Node"]
        ).strip()

        source_table = relationship["Source_Table"]

        source_ids = entity_ids_by_table.get(
            source_table, {}
        )

        from_column = relationship.get("From_Column")
        to_column = relationship.get("To_Column")

        validation_issues = []

        # TREE VALIDATION
        if hierarchy_type == "TREE":

            entity_ids = source_ids.get(
                to_column, set()
            )

            if entity_ids:
                from_exists = from_node in entity_ids
                to_exists = to_node in entity_ids
            else:
                from_exists = from_node in master_entity_ids
                to_exists = to_node in master_entity_ids

            if from_exists and to_exists:
                reference_status = "Entity References Found"
            else:
                reference_status = "Unresolved Entity Reference"

                validation_issues.append(
                    "Parent or child entity not found in entity master"
                )

        # GROUP VALIDATION
        elif hierarchy_type == "GROUP":

            # Group reference itself need not be an entity ID.
            # The member node must exist in the entity master.
            if to_node in master_entity_ids:
                reference_status = "Entity Reference Found"
            else:
                reference_status = "Unresolved Entity Reference"

                validation_issues.append(
                    "Member entity not found in entity master"
                )

        # OWNERSHIP / GENERIC VALIDATION
        elif hierarchy_type in [
            "OWNERSHIP",
            "GENERIC RELATIONSHIP"
        ]:

            from_exists = from_node in master_entity_ids
            to_exists = to_node in master_entity_ids

            if from_exists and to_exists:
                reference_status = "Entity References Found"
            else:
                reference_status = "Unresolved Entity Reference"

                validation_issues.append(
                    "From or To entity not found in entity master"
                )

        else:

            reference_status = "Unknown Hierarchy Type"

            validation_issues.append(
                "Hierarchy type is not recognized"
            )

        # DUPLICATE CHECK
        duplicate_key = (
            hierarchy_type,
            from_node,
            to_node
        )

        if relationship_counts.get(duplicate_key, 0) > 1:

            validation_issues.append(
                "Duplicate Relationship"
            )

        # VALUE VALIDATION
        relationship_value = relationship.get(
            "Relationship_Value"
        )

        if hierarchy_type == "OWNERSHIP":

            if relationship_value is None:

                value_status = "Missing Required Value"

                validation_issues.append(
                    "Ownership percentage is missing"
                )

            else:

                try:

                    percentage = float(relationship_value)

                    if percentage < 0 or percentage > 100:

                        value_status = "Invalid Value"

                        validation_issues.append(
                            "Ownership percentage must be between 0 and 100"
                        )

                    else:

                        value_status = "Value Present"

                except (ValueError, TypeError):

                    value_status = "Invalid Value"

                    validation_issues.append(
                        "Ownership percentage is not numeric"
                    )

        else:

            value_status = (
                "Value Present"
                if relationship_value is not None
                else "Not Required"
            )

        # FINAL VALIDATION STATUS
        relationship["Validation_Status"] = reference_status

        relationship["Validation_Details"] = (
            "; ".join(validation_issues)
            if validation_issues
            else "No detected issues"
        )

        relationship["Value_Status"] = value_status

        # Every relationship requires business review
        relationship["Review_Status"] = "Pending"

    # STEP 5: Display validation results
    for relationship in normalized_relationships:

        print(
            f"\n{relationship['From_Node']} "
            f"-> {relationship['To_Node']}"
        )

        print(
            "Hierarchy Type:",
            relationship["Hierarchy_Type"]
        )

        print(
            "Reference Status:",
            relationship["Validation_Status"]
        )

        print(
            "Validation Details:",
            relationship["Validation_Details"]
        )

        print(
            "Value Status:",
            relationship["Value_Status"]
        )

        print(
            "Business Review:",
            relationship["Review_Status"]
        )

    print(
        "\nTotal Relationships Validated:",
        len(normalized_relationships)
    )

    print(
        "Total Master Entity IDs Found:",
        len(master_entity_ids)
    )

    return normalized_relationships

def normalize_multi_table_relationships(all_data):
    """
    Normalize relationships spread across multiple tables.

    1. Detect relationship tables using From/To-style columns.
    2. Detect a common relationship ID in another table.
    3. Join additional relationship attributes using that ID.
    4. Keep the hierarchy type GENERIC until business meaning
       (Tree, Group, or Ownership) is confirmed.
    """

    normalized = []

    from_keywords = [
        "record_a", "from_id", "source_id",
        "owner_id", "parent_id", "from"
    ]

    to_keywords = [
        "record_b", "to_id", "target_id",
        "owned_id", "child_id", "to"
    ]

    relationship_id_names = [
        "link_id", "relationship_id",
        "mapping_id", "association_id", "bridge_id"
    ]

    # Find tables containing both relationship endpoints.
    for table_name, table_data in all_data.items():

        columns = table_data["columns"]
        records = table_data["records"]

        lower_columns = {
            str(col).lower().replace(" ", "_"): col
            for col in columns
        }

        from_column = next(
            (lower_columns[c] for c in from_keywords
             if c in lower_columns),
            None
        )

        to_column = next(
            (lower_columns[c] for c in to_keywords
             if c in lower_columns),
            None
        )

        if not from_column or not to_column:
            continue

        from_index = columns.index(from_column)
        to_index = columns.index(to_column)

        # Find a relationship-row ID, if available.
        relationship_id_column = next(
            (lower_columns[c] for c in relationship_id_names
             if c in lower_columns),
            None
        )

        relationship_id_index = (
            columns.index(relationship_id_column)
            if relationship_id_column else None
        )

        # Look for another table containing the same relationship ID.
        detail_lookup = {}

        if relationship_id_column:

            for detail_table, detail_data in all_data.items():

                if detail_table == table_name:
                    continue

                detail_columns = detail_data["columns"]
                detail_records = detail_data["records"]

                matching_id_column = next(
                    (col for col in detail_columns
                     if str(col).lower().replace(" ", "_")
                     == str(relationship_id_column).lower().replace(" ", "_")),
                    None
                )

                if not matching_id_column:
                    continue

                id_index = detail_columns.index(matching_id_column)

                # Find a numeric attribute, excluding IDs and dates.
                value_column = next(
                    (
                        col for i, col in enumerate(detail_columns)
                        if i != id_index
                        and not any(word in str(col).lower()
                                    for word in ["date", "id", "key"])
                        and any(
                            is_numeric(row[i])
                            for row in detail_records
                            if i < len(row) and row[i] is not None
                        )
                    ),
                    None
                )

                if not value_column:
                    continue

                value_index = detail_columns.index(value_column)

                for row in detail_records:
                    if id_index < len(row) and value_index < len(row):
                        key = str(row[id_index]).strip()

                        if key:
                            detail_lookup[key] = {
                                "value": row[value_index],
                                "column": value_column,
                                "table": detail_table
                            }

                break

        # Create one normalized edge for each relationship row.
        for row in records:

            if max(from_index, to_index) >= len(row):
                continue

            from_node = row[from_index]
            to_node = row[to_index]

            if from_node is None or to_node is None:
                continue

            relationship = {
                "Hierarchy_Type": "GENERIC RELATIONSHIP",
                "Source_Table": table_name,
                "From_Column": from_column,
                "To_Column": to_column,
                "From_Node": str(from_node).strip(),
                "To_Node": str(to_node).strip(),
                "Relationship_Value": None,
                "Review_Status": "Pending"
            }

            # Attach detail-table value through relationship ID.
            if relationship_id_index is not None:
                if relationship_id_index < len(row):
                    relationship_id = str(
                        row[relationship_id_index]
                    ).strip()

                    detail = detail_lookup.get(relationship_id)

                    if detail:
                        relationship["Relationship_Value"] = detail["value"]
                        relationship["Value_Source_Table"] = detail["table"]
                        relationship["Value_Source_Column"] = detail["column"]
                    else:
                        relationship["Value_Details_Status"] = (
                            "No matching detail record"
                        )

            normalized.append(relationship)

    print("\nMULTI-TABLE NORMALIZATION")
    print("Total normalized relationships:", len(normalized))

    for item in normalized:
        print(
            item["From_Node"], "->", item["To_Node"],
            "| Value:", item["Relationship_Value"],
            "| Type:", item["Hierarchy_Type"]
        )

    return normalized



def normalize_multi_table_relationships(
    all_data,
    discovered_relationships
):
    """
    Normalize discovered cross-table and self-reference
    relationships into a common relationship structure.

    Every relationship remains Pending for business review.
    """

    normalized_relationships = []

    print("\n" + "=" * 60)
    print("GENERIC MULTI-TABLE NORMALIZATION")
    print("=" * 60)

    def normalize_value(value):
        if value is None:
            return None

        value = str(value).strip()

        return value if value else None

    def add_relationship(
        table_name,
        hierarchy_type,
        from_value,
        to_value,
        from_column,
        to_column,
        source_record,
        relationship_value=None
    ):

        from_value = normalize_value(from_value)
        to_value = normalize_value(to_value)

        if from_value is None or to_value is None:
            return

        normalized_relationships.append({
            "Source_Table": table_name,
            "Hierarchy_Type": hierarchy_type,
            "Suggested_Hierarchy_Type": hierarchy_type,
            "From_Node": from_value,
            "To_Node": to_value,
            "Relationship_Value": relationship_value,
            "From_Column": from_column,
            "To_Column": to_column,
            "Source_Record": list(source_record),
            "Validation_Status": "Not Checked",
            "Review_Status": "Pending"
        })

    # Find a likely entity identifier column in a table.
    def find_entity_column(table_data, excluded_column):

        columns = table_data["columns"]
        records = table_data["records"]

        preferred_names = [
            "entity_id", "item_id", "record_id",
            "customer_id", "company_id", "node_id",
            "account_id", "member_id"
        ]

        candidates = []

        for index, column in enumerate(columns):

            if column == excluded_column:
                continue

            values = [
                normalize_value(row[index])
                for row in records
                if index < len(row)
                and normalize_value(row[index]) is not None
            ]

            if not values:
                continue

            # Entity identifier should be unique.
            if len(values) != len(set(values)):
                continue

            candidates.append(column)

        for preferred in preferred_names:
            for column in candidates:
                if str(column).lower().strip() == preferred:
                    return column

        return candidates[0] if candidates else None

    # Process discovered relationship evidence.
    for discovery in discovered_relationships:

        source_table = discovery["Source_Table"]
        target_table = discovery["Target_Table"]

        source_column = discovery["Source_Column"]
        target_column = discovery["Target_Column"]

        source_data = all_data[source_table]
        target_data = all_data[target_table]

        source_index = source_data["columns"].index(
            source_column
        )

        target_index = target_data["columns"].index(
            target_column
        )

        # ------------------------------------------------
        # CROSS-TABLE RELATIONSHIP
        # ------------------------------------------------
        if discovery["Relationship_Type"] == "CROSS-TABLE":

            source_column_name = str(
                source_column
            ).lower().strip().replace(" ", "_")

            group_reference_hints = [
                "group_id",
                "group_code",
                "family_code",
                "household_id",
                "node_reference",
                "group_reference"
            ]

# Only clear group-reference candidates are normalized here.
# Other cross-table matches are preserved as discovery evidence.
            if source_column_name not in group_reference_hints:
                continue

            entity_column = find_entity_column(
                source_data,
                source_column
            )

            if entity_column is None:
                print(
                    "Could not identify entity column:",
                    source_table
                )
                continue

            entity_index = source_data["columns"].index(
                entity_column
            )

            source_column_name = str(
                source_column
            ).lower().strip().replace(" ", "_")

            # A group candidate is suggested only when
            # the source reference looks like a group reference.
            group_reference_hints = [
                "group_id", "group_code",
                "family_code", "household_id",
                "node_reference", "group_reference"
            ]

            if source_column_name in group_reference_hints:
                suggested_type = "GROUP"
            else:
                suggested_type = "GENERIC RELATIONSHIP"

            # Create target master lookup.
            target_lookup = {}

            for target_record in target_data["records"]:

                if target_index >= len(target_record):
                    continue

                target_value = normalize_value(
                    target_record[target_index]
                )

                if target_value is not None:
                    target_lookup[target_value] = target_value

            # Group/reference -> entity relationship.
            for record in source_data["records"]:

                if (
                    source_index >= len(record)
                    or entity_index >= len(record)
                ):
                    continue

                reference_value = normalize_value(
                    record[source_index]
                )

                entity_value = normalize_value(
                    record[entity_index]
                )

                if (
                    reference_value is None
                    or entity_value is None
                ):
                    continue

                if reference_value not in target_lookup:
                    continue

                add_relationship(
                    source_table,
                    suggested_type,
                    reference_value,
                    entity_value,
                    source_column,
                    entity_column,
                    record
                )

        # ------------------------------------------------
        # SELF-REFERENCE RELATIONSHIP
        # ------------------------------------------------
        elif discovery["Relationship_Type"] == "SELF-REFERENCE":

            table_data = all_data[source_table]

            from_column = source_column
            to_column = target_column

            from_index = table_data["columns"].index(
                from_column
            )

            to_index = table_data["columns"].index(
                to_column
            )

            from_name = str(from_column).lower().strip()
            to_name = str(to_column).lower().strip()

            parent_hints = [
                "parent_id", "parent_entity_id",
                "parent_node", "parent",
                "parent_node",
                "parent",
                "related_node_id"
            ]

            child_hints = [
                "child_id", "child_entity_id",
                "child_node", "child"
            ]

            if (
                from_name in parent_hints
                or to_name in child_hints
            ):
                suggested_type = "TREE"
            else:
                suggested_type = "GENERIC RELATIONSHIP"

            for record in table_data["records"]:

                if (
                    from_index >= len(record)
                    or to_index >= len(record)
                ):
                    continue

                add_relationship(
                    source_table,
                    suggested_type,
                    record[from_index],
                    record[to_index],
                    from_column,
                    to_column,
                    record
                )

    print(
        "\nTotal normalized relationships:",
        len(normalized_relationships)
    )

    for relationship in normalized_relationships:

        print(
            f'{relationship["From_Node"]} -> '
            f'{relationship["To_Node"]} | '
            f'Suggested: '
            f'{relationship["Suggested_Hierarchy_Type"]}'
        )

    if normalized_relationships:
        print("\nDEBUG: FIRST NORMALIZED RELATIONSHIP")
        print(normalized_relationships[0])

    return normalized_relationships



def profile_relationship_attributes(relationships):
    """
    Profile attributes attached to normalized relationships.

    Detects:
    - Data type
    - Missing values
    - Unique values
    - Numeric range
    - Date-like values
    - Semantic hints

    Does not automatically approve hierarchy semantics.
    """

    print("\n" + "=" * 65)
    print("RELATIONSHIP ATTRIBUTE PROFILING")
    print("=" * 65)

    if not relationships:
        print("No relationships available for profiling.")
        return

    attribute_values = {}

    # Collect attributes across relationships
    for relationship in relationships:

        attributes = relationship.get(
            "Relationship_Attributes", {}
        )

        for attribute_name, value in attributes.items():

            attribute_values.setdefault(
                attribute_name, []
            ).append(value)

    if not attribute_values:
        print("No relationship attributes found.")
        return

    profiling_results = {}

    for attribute_name, values in attribute_values.items():

        total = len(values)

        non_null_values = [
            value for value in values
            if value is not None
        ]

        missing = total - len(non_null_values)

        unique_count = len({
            str(value) for value in non_null_values
        })

        numeric_values = []

        for value in non_null_values:
            try:
                numeric_values.append(float(value))
            except (ValueError, TypeError):
                pass

        is_numeric = (
            len(numeric_values) == len(non_null_values)
            and len(non_null_values) > 0
        )

        result = {
            "Attribute": attribute_name,
            "Total_Values": total,
            "Missing_Values": missing,
            "Unique_Values": unique_count,
            "Data_Type": "Unknown",
            "Minimum": None,
            "Maximum": None,
            "Semantic_Hints": []
        }

        if is_numeric:

            result["Data_Type"] = "Numeric"
            result["Minimum"] = min(numeric_values)
            result["Maximum"] = max(numeric_values)

            if all(
                0 <= value <= 100
                for value in numeric_values
            ):
                result["Semantic_Hints"].append(
                    "Percentage or weightage candidate"
                )

            if all(
                0 <= value <= 1
                for value in numeric_values
            ):
                result["Semantic_Hints"].append(
                    "Fraction or ratio candidate"
                )

        elif non_null_values:

            result["Data_Type"] = type(
                non_null_values[0]
            ).__name__

        name_lower = attribute_name.lower()

        if any(word in name_lower for word in [
            "percent", "percentage", "ownership", "share"
        ]):
            result["Semantic_Hints"].append(
                "Ownership-related name hint"
            )

        if any(word in name_lower for word in [
            "date", "effective", "valid_from", "valid_to"
        ]):
            result["Semantic_Hints"].append(
                "Date-related name hint"
            )

        profiling_results[attribute_name] = result

        print("\nAttribute:", attribute_name)
        print("Data Type:", result["Data_Type"])
        print("Total Values:", total)
        print("Missing Values:", missing)
        print("Unique Values:", unique_count)

        if is_numeric:
            print("Minimum:", result["Minimum"])
            print("Maximum:", result["Maximum"])

        print(
            "Semantic Hints:",
            result["Semantic_Hints"]
            if result["Semantic_Hints"]
            else "No semantic hint detected"
        )

    print("\nAttribute profiling completed.")

    return profiling_results


from datetime import datetime, timedelta


def classify_relationship_semantics(relationships):

    print("\n" + "=" * 65)
    print("DYNAMIC RELATIONSHIP SEMANTIC CLASSIFICATION")
    print("=" * 65)

    ownership_terms = {
        "OWNS", "OWNERSHIP", "OWNED_BY",
        "SHAREHOLDER_OF", "HOLDS_STAKE_IN"
    }

    tree_terms = {
        "PARENT_OF", "CHILD_OF", "SUBSIDIARY_OF",
        "REPORTS_TO", "BRANCH_OF"
    }

    group_terms = {
        "MEMBER_OF", "GROUP_MEMBER",
        "BELONGS_TO_GROUP", "PART_OF_GROUP"
    }

    for relationship in relationships:

        attributes = relationship.get(
            "Relationship_Attributes", {}
        )

        print("\nDEBUG ATTRIBUTES:")
        print(relationship.get("From_Node"), "->",
            relationship.get("To_Node"))
        print(attributes)

        label = None
        numeric_values = []

        # 1. Detect semantic labels dynamically
        for key, value in attributes.items():

            normalized_key = (
                str(key).lower().replace(" ", "_")
            )

            if any(word in normalized_key for word in [
                "type", "code", "relation", "name"
            ]):
                if value is not None:
                    candidate = str(value).strip().upper()

                    if candidate:
                        label = candidate
                        break

        # 2. Profile numeric relationship attributes
        for key, value in attributes.items():

            try:
                if value is None:
                    continue

                number = float(value)

                if 0 <= number <= 100:
                    numeric_values.append(number)

            except (ValueError, TypeError):
                continue

        # 3. Suggest semantic type
        if label in ownership_terms:
            suggested_type = "OWNERSHIP"
            evidence = "Recognized ownership relationship label"

        elif label in tree_terms:
            suggested_type = "TREE"
            evidence = "Recognized tree relationship label"

        elif label in group_terms:
            suggested_type = "GROUP"
            evidence = "Recognized group relationship label"

        elif numeric_values and any(
            0 < value <= 1 for value in numeric_values
        ):
            suggested_type = "OWNERSHIP"
            evidence = (
                "Fractional numeric relationship value detected; "
                "possible ownership percentage. Business confirmation required."
            )

        elif numeric_values:
            suggested_type = "GENERIC RELATIONSHIP"
            evidence = (
                "Numeric relationship attribute detected; "
                "business confirmation required"
            )

        else:
            suggested_type = "GENERIC RELATIONSHIP"
            evidence = "No recognized semantic evidence"

        # 4. Store suggestion and evidence
        relationship["Semantic_Suggestion"] = suggested_type
        if suggested_type == "OWNERSHIP" and numeric_values:
            fraction = next(
                value for value in numeric_values
                if 0 < value <= 1
            )

            relationship["Relationship_Value"] = round(
                fraction * 100, 2
            )

        relationship["Semantic_Evidence"] = evidence

        relationship["Possible_Ownership_Evidence"] = (
            bool(numeric_values)
        )

        relationship["Numeric_Attribute_Count"] = (
            len(numeric_values)
        )

        print(
            relationship.get("From_Node"),
            "->",
            relationship.get("To_Node"),
            "| Suggested:",
            suggested_type,
            "| Possible Ownership Evidence:",
            bool(numeric_values),
            "| Evidence:",
            evidence
        )

    return relationships


def detect_excel_serial_dates(relationships):
    """
    Detect and interpret Excel serial date attributes.
    Preserve original values and add converted date values.
    """

    print("\n" + "=" * 65)
    print("EXCEL SERIAL DATE DETECTION")
    print("=" * 65)

    excel_epoch = datetime(1899, 12, 30)

    converted_count = 0

    for relationship in relationships:

        attributes = relationship.get(
            "Relationship_Attributes", {}
        )

        for attribute_name, value in list(attributes.items()):

            name = attribute_name.lower()

            # Date-related attribute names only
            if not any(keyword in name for keyword in [
                "date", "effective", "valid_from", "valid_to"
            ]):
                continue

            if not isinstance(value, (int, float)):
                continue

            try:
                converted_date = (
                    excel_epoch + timedelta(days=float(value))
                )

                attributes[attribute_name + "_Converted"] = (
                    converted_date.strftime("%Y-%m-%d")
                )

                converted_count += 1

            except (ValueError, OverflowError):
                print(
                    "Could not convert:",
                    attribute_name,
                    value
                )

    print("Converted date values:", converted_count)

    if relationships:
        print("\nDEBUG: DATE CONVERSION EXAMPLE")
        print(
            relationships[0].get(
                "Relationship_Attributes", {}
            )
        )

    return relationships

def suggest_hierarchy_type(columns):

    column_names = [col.lower().strip() for col in columns]

    owner_hints = ["owner", "owned", "ownership"]
    tree_hints = ["parent", "child"]
    group_hints = ["group", "family"]

    owner_found = any(
        hint in col
        for col in column_names
        for hint in owner_hints
    )

    tree_found = any(
        hint in col
        for col in column_names
        for hint in tree_hints
    )

    group_found = any(
        hint in col
        for col in column_names
        for hint in group_hints
    )

    if owner_found:
        return "OWNERSHIP"

    elif tree_found:
        return "TREE"

    elif group_found:
        return "GROUP"

    else:
        return "GENERIC RELATIONSHIP"

def classify_multi_table_relationships(normalized_relationships, all_data):

    for relationship in normalized_relationships:

        semantic_type = relationship.get("Semantic_Suggestion")

        if semantic_type in {"OWNERSHIP", "TREE", "GROUP"}:
            relationship["Hierarchy_Type"] = semantic_type
            relationship["Suggested_Hierarchy_Type"] = semantic_type

        relationship["Suggested_Hierarchy_Type"] = (
            relationship["Hierarchy_Type"]
        )

        relationship["Hierarchy_Type"] = "PENDING REVIEW"
        relationship["Review_Status"] = "Pending"

    print("\nMULTI-TABLE BUSINESS CLASSIFICATION")

    for relationship in normalized_relationships:
        print(
            f'{relationship["From_Node"]} -> '
            f'{relationship["To_Node"]} | '
            f'Suggested: {relationship["Suggested_Hierarchy_Type"]} | '
            f'Review: {relationship["Review_Status"]}'
        )

    return normalized_relationships




def business_review_relationships(normalized_relationships):
    """
    Allow business users to confirm or change hierarchy type.
    Approval is blocked when entity reference validation fails.
    """

    print("\n" + "=" * 65)
    print("BUSINESS REVIEW")
    print("=" * 65)

    valid_reference_statuses = {
        "entity reference found",
        "entity references found"
    }

    hierarchy_options = {
        "1": "OWNERSHIP",
        "2": "TREE",
        "3": "GROUP",
        "4": "GENERIC RELATIONSHIP",
        "5": "PENDING"
    }

    approved_count = 0
    rejected_count = 0
    pending_count = 0

    for relationship in normalized_relationships:

        from_node = relationship.get("From_Node")
        to_node = relationship.get("To_Node")

        suggested_type = (
            relationship.get("Suggested_Hierarchy_Type")
            or relationship.get("Suggested_Type")
            or relationship.get("Semantic_Suggestion")
            or relationship.get("Hierarchy_Type")
            or "GENERIC RELATIONSHIP"
        )

        validation_status = str(
            relationship.get(
                "Reference_Status",
                relationship.get("Validation_Status", "")
            )
        ).strip().lower()

        print("\n" + "-" * 55)
        print("Relationship:", from_node, "->", to_node)
        print("Suggested Type:", suggested_type)
        print("Validation:", validation_status)

        print("\nChoose Final Hierarchy Type:")
        for key, value in hierarchy_options.items():
            print(f"{key}. {value}")

        while True:
            type_choice = input("Select Type [1-5]: ").strip()

            if type_choice in hierarchy_options:
                selected_type = hierarchy_options[type_choice]
                break

            print("Invalid choice. Enter a number from 1 to 5.")

        relationship["Business_Selected_Type"] = selected_type

        if selected_type == "PENDING":
            relationship["Hierarchy_Type"] = "PENDING REVIEW"
            relationship["Review_Status"] = "Pending"
            pending_count += 1
            print("Relationship kept pending.")
            continue

        print("\nDecision [A=Approve / R=Reject / P=Pending]:")
        decision = input("Enter decision: ").strip().upper()

        print("\n--- VALIDATION DEBUG ---")
        print("Relationship:", from_node, "->", to_node)
        print("Hierarchy Type:", relationship.get("Hierarchy_Type"))
        print("Validation Status:", validation_status)
        print("Validation Details:", relationship.get("Validation_Details"))

        if decision == "A":

            if validation_status not in valid_reference_statuses:
                relationship["Hierarchy_Type"] = "PENDING REVIEW"
                relationship["Review_Status"] = "Pending"
                pending_count += 1

                print(
                    "APPROVAL BLOCKED: Entity reference "
                    "validation is incomplete or failed."
                )
                print("Actual validation status:", validation_status)
                print(
                    "Validation details:",
                    relationship.get("Validation_Details", "Not available")
                )

            else:
                relationship["Hierarchy_Type"] = selected_type
                relationship["Review_Status"] = "Approved"
                approved_count += 1
                print("Relationship Approved.")

        elif decision == "R":
            relationship["Hierarchy_Type"] = "REJECTED"
            relationship["Review_Status"] = "Rejected"
            rejected_count += 1
            print("Relationship Rejected.")

        else:
            relationship["Hierarchy_Type"] = "PENDING REVIEW"
            relationship["Review_Status"] = "Pending"
            pending_count += 1
            print("Relationship kept pending.")

    print("\n" + "=" * 65)
    print("BUSINESS REVIEW SUMMARY")
    print("=" * 65)

    for relationship in normalized_relationships:
        suggested_type = (
            relationship.get("Semantic_Suggestion")
            or relationship.get("Suggested_Hierarchy_Type")
            or relationship.get("Suggested_Type")
            or "GENERIC RELATIONSHIP"
        )

        print(
            relationship.get("From_Node"),
            "->",
            relationship.get("To_Node"),
            "| Suggested:",
            suggested_type,
            "| Selected:",
            relationship.get("Business_Selected_Type"),
            "| Final:",
            relationship.get("Hierarchy_Type"),
            "| Review:",
            relationship.get("Review_Status")
        )

    print("\nREVIEW COUNTS")
    print("Approved:", approved_count)
    print("Rejected:", rejected_count)
    print("Pending:", pending_count)

    return normalized_relationships



def build_hierarchy_graph(reviewed_relationships):
    """
    Build a schema-agnostic directed graph from approved relationships.

    Only business-approved relationships are included.
    """

    print("\n" + "=" * 65)
    print("HIERARCHY GRAPH GENERATION")
    print("=" * 65)

    graph = {
        "Nodes": set(),
        "Edges": [],
        "Adjacency": {},
        "By_Type": {
            "OWNERSHIP": [],
            "TREE": [],
            "GROUP": [],
            "GENERIC RELATIONSHIP": []
        }
    }

    for relationship in reviewed_relationships:

        # Only approved relationships are eligible.
        if relationship.get("Review_Status") != "Approved":
            continue

        hierarchy_type = relationship.get("Hierarchy_Type")

        if hierarchy_type not in graph["By_Type"]:
            continue

        from_node = relationship.get("From_Node")
        to_node = relationship.get("To_Node")

        if from_node is None or to_node is None:
            continue

        edge = {
            "From_Node": from_node,
            "To_Node": to_node,
            "Hierarchy_Type": hierarchy_type,
            "Relationship_ID": relationship.get("Relationship_ID"),
            "Relationship_Value": relationship.get("Relationship_Value"),
            "Relationship_Attributes": relationship.get(
                "Relationship_Attributes", {}
            )
        }

        graph["Nodes"].add(from_node)
        graph["Nodes"].add(to_node)

        graph["Edges"].append(edge)
        graph["By_Type"][hierarchy_type].append(edge)

        graph["Adjacency"].setdefault(from_node, []).append(to_node)
        graph["Adjacency"].setdefault(to_node, [])

    print("Total Nodes:", len(graph["Nodes"]))
    print("Total Approved Edges:", len(graph["Edges"]))

    print("\nEDGES BY HIERARCHY TYPE")

    for hierarchy_type, edges in graph["By_Type"].items():

        print(f"\n{hierarchy_type}: {len(edges)} edges")

        for edge in edges:
            print(
                edge["From_Node"],
                "->",
                edge["To_Node"]
            )

    print("\nGRAPH ADJACENCY")

    for node, children in graph["Adjacency"].items():
        print(node, "->", children)

    print("\nHierarchy graph generation completed.")

    return graph

def validate_hierarchy_graph(graph):
    """
    Perform structural validation on the generated graph.
    Does not infer or approve business hierarchy semantics.
    """

    print("\n" + "=" * 65)
    print("HIERARCHY GRAPH VALIDATION")
    print("=" * 65)

    edges = graph["Edges"]
    nodes = graph["Nodes"]

    # 1. Self-loop detection
    self_loops = [
        edge for edge in edges
        if edge["From_Node"] == edge["To_Node"]
    ]

    # 2. Duplicate edge detection
    edge_pairs = [
        (edge["From_Node"], edge["To_Node"])
        for edge in edges
    ]

    duplicate_edges = {
        pair for pair in edge_pairs
        if edge_pairs.count(pair) > 1
    }

    # 3. Incoming and outgoing connections
    incoming = {node: 0 for node in nodes}
    outgoing = {node: 0 for node in nodes}

    for edge in edges:
        outgoing[edge["From_Node"]] += 1
        incoming[edge["To_Node"]] += 1

    # 4. Root nodes
    root_nodes = [
        node for node in nodes
        if incoming[node] == 0
    ]

    # 5. Isolated nodes
    isolated_nodes = [
        node for node in nodes
        if incoming[node] == 0 and outgoing[node] == 0
    ]

    # 6. Cycle detection using DFS
    adjacency = graph["Adjacency"]
    visited = set()
    recursion_stack = set()
    cycles = []

    def detect_cycle(node, path):

        visited.add(node)
        recursion_stack.add(node)
        path.append(node)

        for neighbor in adjacency.get(node, []):

            if neighbor not in visited:
                detect_cycle(neighbor, path)

            elif neighbor in recursion_stack:
                cycle_start = path.index(neighbor)
                cycles.append(path[cycle_start:] + [neighbor])

        path.pop()
        recursion_stack.remove(node)

    for node in nodes:
        if node not in visited:
            detect_cycle(node, [])

    # Results
    print("\n1. SELF-LOOP CHECK")
    print("Self-loops found:", len(self_loops))

    print("\n2. DUPLICATE EDGE CHECK")
    print("Duplicate edges found:", len(duplicate_edges))

    for edge in duplicate_edges:
        print(edge[0], "->", edge[1])

    print("\n3. ROOT NODE CHECK")
    print("Root nodes:", root_nodes)

    print("\n4. ISOLATED NODE CHECK")
    print("Isolated nodes:", isolated_nodes)

    print("\n5. CYCLE DETECTION")
    print("Cycles found:", len(cycles))

    for cycle in cycles:
        print(" -> ".join(cycle))

    print("\nGraph structural validation completed.")

    return {
        "Self_Loops": self_loops,
        "Duplicate_Edges": list(duplicate_edges),
        "Root_Nodes": root_nodes,
        "Isolated_Nodes": isolated_nodes,
        "Cycles": cycles
    }

def join_intermediate_relationship_tables(all_data, discovered_relationships):
    """
    Discover relationship-detail joins separately from entity references.

    Uses:
    1. Self-reference evidence to identify relationship tables.
    2. Actual value overlap to find detail-table joins.
    3. Unique join keys to avoid accidental many-to-many joins.

    All detected joins remain candidates for business review.
    """

    print("\n" + "=" * 60)
    print("INTERMEDIATE RELATIONSHIP DETAIL JOIN")
    print("=" * 60)

    # Step 1: Identify tables having self-reference evidence
    relationship_tables = set()

    for rel in discovered_relationships:

        if rel.get("Relationship_Type") == "SELF-REFERENCE":
            relationship_tables.add(rel["Source_Table"])

    if not relationship_tables:
        print("No relationship table identified from self-reference evidence.")
        return []

    enriched_relationships = []

    # Step 2: Find detail-table candidates
    for relationship_table in relationship_tables:

        if relationship_table not in all_data:
            continue

        relationship_data = all_data[relationship_table]
        relationship_columns = relationship_data["columns"]
        relationship_records = relationship_data["records"]

        candidates = []

        for detail_table, detail_data in all_data.items():

            if detail_table == relationship_table:
                continue

            detail_columns = detail_data["columns"]
            detail_records = detail_data["records"]

            for source_column in relationship_columns:

                source_index = relationship_columns.index(source_column)

                source_values = [
                    str(row[source_index]).strip()
                    for row in relationship_records
                    if source_index < len(row)
                    and row[source_index] is not None
                    and str(row[source_index]).strip()
                ]

                # Relationship table join key must be unique
                if not source_values or len(set(source_values)) != len(source_values):
                    continue

                for target_column in detail_columns:

                    target_index = detail_columns.index(target_column)

                    target_values = [
                        str(row[target_index]).strip()
                        for row in detail_records
                        if target_index < len(row)
                        and row[target_index] is not None
                        and str(row[target_index]).strip()
                    ]

                    # Detail-side key must also be unique
                    if not target_values:
                        continue

                    if len(set(target_values)) != len(target_values):
                        continue

                    target_set = set(target_values)

                    matched = sum(
                        1 for value in source_values
                        if value in target_set
                    )

                    coverage = (matched / len(source_values)) * 100

                    # Keep strong candidates only
                    if coverage >= 80:
                        candidates.append({
                            "detail_table": detail_table,
                            "source_column": source_column,
                            "target_column": target_column,
                            "matched": matched,
                            "source_count": len(source_values),
                            "coverage": coverage
                        })

        # Step 3: Select strongest candidate
        if not candidates:
            print("\nNo suitable detail-table join found for:", relationship_table)
            continue

        candidates.sort(
            key=lambda item: (
                item["coverage"],
                item["matched"]
            ),
            reverse=True
        )

        best = candidates[0]

        detail_table = best["detail_table"]
        detail_data = all_data[detail_table]

        source_index = relationship_columns.index(
            best["source_column"]
        )
        target_index = detail_data["columns"].index(
            best["target_column"]
        )

        # Step 4: Build detail lookup
        lookup = {}

        for row in detail_data["records"]:

            if target_index >= len(row):
                continue

            key = row[target_index]

            if key is None:
                continue

            lookup[str(key).strip()] = row

        matched_count = 0
        unmatched_count = 0

        print("\nSelected Join:")
        print(relationship_table, ".", best["source_column"])
        print("->")
        print(detail_table, ".", best["target_column"])
        print("Coverage:", round(best["coverage"], 2), "%")

        # Step 5: Enrich relationship records
        for source_row in relationship_records:

            if source_index >= len(source_row):
                continue

            key = source_row[source_index]

            if key is None:
                unmatched_count += 1
                continue

            key = str(key).strip()
            detail_row = lookup.get(key)

            if detail_row is None:
                unmatched_count += 1
                continue

            matched_count += 1

            attributes = {}

            for index, column in enumerate(detail_data["columns"]):

                if index == target_index:
                    continue

                if index < len(detail_row):
                    attributes[column] = detail_row[index]

            enriched_relationships.append({
                "Source_Table": relationship_table,
                "Detail_Table": detail_table,
                "Join_Key": key,
                "Join_Source_Column": best["source_column"],
                "Join_Target_Column": best["target_column"],
                "Source_Record": source_row,
                "Detail_Attributes": attributes,
                "Join_Status": "Matched",
                "Review_Status": "Pending"
            })

        print("Matched Records:", matched_count)
        print("Unmatched Records:", unmatched_count)

    print("\nTotal Enriched Records:", len(enriched_relationships))

    return enriched_relationships


def generate_group_hierarchy(normalized_relationships):

    print("\n" + "=" * 60)
    print("FINAL GROUP HIERARCHY")
    print("=" * 60)

    group_hierarchy = {}

    for relationship in normalized_relationships:

        # Only approved GROUP relationships
        if relationship.get("Hierarchy_Type") != "GROUP":
            continue

        if relationship.get("Review_Status") != "Approved":
            continue

        # Only technically validated relationships
        if relationship.get("Validation_Status") != "Entity Reference Found":
            continue

        group_id = relationship["From_Node"]
        entity_id = relationship["To_Node"]

        if group_id not in group_hierarchy:
            group_hierarchy[group_id] = []

        if entity_id not in group_hierarchy[group_id]:
            group_hierarchy[group_id].append(entity_id)

    # Display final groups
    for group_id, members in group_hierarchy.items():

        print(f"\nGroup: {group_id}")
        print("Members:")

        for member in members:
            print("  -", member)

    print("\n" + "=" * 60)
    print("GROUP HIERARCHY SUMMARY")
    print("=" * 60)

    print("Total Groups:", len(group_hierarchy))

    total_members = sum(
        len(members)
        for members in group_hierarchy.values()
    )

    print("Total Group Members:", total_members)

    return group_hierarchy


# ==================================================
# MAIN FUNCTION
# Purpose:
# Execute all hierarchy discovery steps in order.
# ==================================================


def main():

    print("DYNAMIC HIERARCHY DISCOVERY SYSTEM")

    # STEP 1: Select Excel files
    file_paths = select_excel_files()

    if not file_paths:
        print("No Excel files selected.")
        return

    # STEP 2: Read Excel data
    all_data = load_excel_data(file_paths)

    # STEP 3: Display source table information
    display_data_summary(all_data)

    # STEP 4: Profile source data
    profile_tables(all_data)

    # STEP 5: Detect possible Primary Keys
    detect_keys(all_data)

    # STEP 6: Discover relationships
    discovered_relationships = discover_relationships(all_data)

    print("\nSTRUCTURED DISCOVERY OUTPUT")
    print(discovered_relationships)

    # STEP 7: Join intermediate relationship detail tables
    enriched_relationships = join_intermediate_relationship_tables(
        all_data,
        discovered_relationships
    )

    print("\nDEBUG: ENRICHED RELATIONSHIP COUNT")
    print(len(enriched_relationships))

    if enriched_relationships:
        print("\nDEBUG: FIRST ENRICHED RECORD")
        print(enriched_relationships[0])

    # STEP 8: Group related datasets
    groups = group_related_tables(all_data)

    # STEP 9: Normalize relationship records
    multi_table_relationships = normalize_multi_table_relationships(
        all_data,
        discovered_relationships
    )

    # STEP 10: Merge intermediate detail attributes
    print("\n" + "=" * 60)
    print("MERGING RELATIONSHIP DETAIL ATTRIBUTES")
    print("=" * 60)

    table_columns = {
        table_name: table_data["columns"]
        for table_name, table_data in all_data.items()
    }

    # Create lookup using source table and original source record
    enriched_lookup = {}

    for item in enriched_relationships:

        if item.get("Join_Status") != "Matched":
            continue

        source_table = item.get("Source_Table")
        source_record = item.get("Source_Record")

        if source_table is None or source_record is None:
            continue

        source_columns = table_columns.get(source_table, [])
        join_column = item.get("Join_Source_Column")

        if join_column not in source_columns:
            continue

        join_index = source_columns.index(join_column)

        if join_index >= len(source_record):
            continue

        join_key = str(source_record[join_index]).strip()

        enriched_lookup[
            (source_table, join_key)
        ] = item.get("Detail_Attributes", {})

    merged_count = 0
    unmatched_count = 0

    for relationship in multi_table_relationships:

        source_table = relationship.get("Source_Table")
        source_record = relationship.get("Source_Record", [])

        source_columns = table_columns.get(source_table, [])

        relationship["Relationship_Attributes"] = {}

        matched_detail = False

        for item in enriched_relationships:

            if item.get("Join_Status") != "Matched":
                continue

            if item.get("Source_Table") != source_table:
                continue

            if item.get("Source_Record") != source_record:
                continue

            join_key = item.get("Join_Key")

            attributes = enriched_lookup.get(
                (source_table, str(join_key).strip())
            )

            if attributes is not None:

                relationship["Relationship_Attributes"] = attributes
                relationship["Relationship_ID"] = join_key

                merged_count += 1
                matched_detail = True

            break

        if not matched_detail:
            unmatched_count += 1

    print("Relationships enriched:", merged_count)
    print("Relationships without details:", unmatched_count)

    attribute_profiles = profile_relationship_attributes(
        multi_table_relationships
    )

    multi_table_relationships = detect_excel_serial_dates(
        multi_table_relationships
    )
    multi_table_relationships = classify_relationship_semantics(
        multi_table_relationships
    )
    if multi_table_relationships:
        print("\nDEBUG: FIRST MERGED RELATIONSHIP")
        print(multi_table_relationships[0])

    # STEP 11: Validate normalized relationships
    validated_multi_table_relationships = validate_normalized_relationships(
        multi_table_relationships,
        all_data
    )

    # STEP 12: Classify relationships
    classified_relationships = classify_multi_table_relationships(
        validated_multi_table_relationships,
        all_data
    )

    # STEP 13: Business review
    reviewed_relationships = business_review_relationships(
        classified_relationships
    )
    hierarchy_graph = build_hierarchy_graph(
        reviewed_relationships
    )
    graph_validation = validate_hierarchy_graph(
        hierarchy_graph
    )
    # STEP 14: Final summary
    print("\nFINAL CLASSIFICATION SUMMARY")

    for relationship in reviewed_relationships:
        print(
            f'{relationship["From_Node"]} -> '
            f'{relationship["To_Node"]} | '
            f'Suggested Type: {relationship["Suggested_Hierarchy_Type"]} | '
            f'Final Type: {relationship["Hierarchy_Type"]} | '
            f'Review: {relationship["Review_Status"]}'
        )

    print("\nData discovery completed!")


# ==================================================
# PROGRAM ENTRY POINT
# Purpose:
# Start the application.
# ==================================================

if __name__ == "__main__":
    main()
