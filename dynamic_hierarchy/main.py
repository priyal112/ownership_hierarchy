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
    Discover possible relationships between all available tables.

    Supports:
    1. Relationships between different tables.
    2. Self-referencing relationships within the same table.
    3. Intermediate relationship tables.

    All results are suggestions, not confirmed business relationships.
    """

    print("\n" + "=" * 65)
    print("       DYNAMIC RELATIONSHIP DISCOVERY")
    print("=" * 65)

    # Convert values into a comparable format.
    # This handles numbers, strings and blank Excel cells consistently.
    def normalize(value):
        if value is None:
            return None

        value = str(value).strip()

        if value == "":
            return None

        return value.lower()

    # Identify columns that may contain entity or relationship identifiers.
    def is_identifier(column_name):
        name = column_name.lower()

        identifier_words = [
            "id", "key", "code", "record",
            "entity", "owner", "owned",
            "parent", "child", "node",
            "member", "customer", "company",
            "account", "link"
        ]

        return any(word in name for word in identifier_words)

    # Extract non-null values from a particular column.
    def get_values(table_data, column_index):
        return [
            normalize(row[column_index])
            for row in table_data["records"]
            if normalize(row[column_index]) is not None
        ]

    # Compare every table with every other table.
    table_names = list(all_data.keys())

    for source_table in table_names:

        source_data = all_data[source_table]

        for source_index, source_column in enumerate(
            source_data["columns"]
        ):

            if not is_identifier(source_column):
                continue

            source_values = get_values(source_data, source_index)

            if not source_values:
                continue

            for target_table in table_names:

                target_data = all_data[target_table]

                for target_index, target_column in enumerate(
                    target_data["columns"]
                ):

                    # Do not compare a column with itself.
                    if (
                        source_table == target_table
                        and source_index == target_index
                    ):
                        continue

                    if not is_identifier(target_column):
                        continue

                    target_values = get_values(target_data, target_index)

                    if not target_values:
                        continue

                    # A referenced key should have unique values.
                    if len(target_values) != len(set(target_values)):
                        continue

                    target_set = set(target_values)

                    # Count how many source records match the target.
                    matches = sum(
                        1 for value in source_values
                        if value in target_set
                    )

                    if matches == 0:
                        continue

                    coverage = (matches / len(source_values)) * 100

                    # Display the discovered relationship.
                    relationship_type = (
                        "SELF-REFERENCE"
                        if source_table == target_table
                        else "CROSS-TABLE"
                    )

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



def discover_single_table_patterns(all_data):
    """
    Discover possible Group, Tree, and Ownership patterns
    inside individual tables.

    This function only suggests patterns.
    It does not confirm business meaning automatically.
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

        # Collect non-null values for every column.
        column_values = {}

        for column in columns:
            column_values[column] = [
                row.get(column)
                for row in records
                if row.get(column) is not None
                and str(row.get(column)).strip() != ""
            ]

        # Identify columns whose values are unique.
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

            # A group reference should normally repeat.
            if not group_values:
                continue

            if len(set(group_values)) >= len(group_values):
                continue

            for entity_column in unique_columns:

                # Do not treat descriptive columns such as Name
                # as entity identifiers just because they are unique.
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
            and all(is_numeric(value) for value in column_values[column])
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
        return

    # STEP 2: Read Excel data
    all_data = load_excel_data(file_paths)

    # STEP 3: Display source table information
    display_data_summary(all_data)

    # STEP 4: Profile source data
    profile_tables(all_data)

    # STEP 5: Detect possible Primary Keys
    detect_keys(all_data)

    discover_relationships(all_data)
    groups = group_related_tables(all_data)
    discover_single_table_patterns(all_data)
    print("\nData discovery completed!")




# ==================================================
# PROGRAM ENTRY POINT
# Purpose:
# Start the application.
# ==================================================

if __name__ == "__main__":
    main()
