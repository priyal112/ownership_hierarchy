import os
from openpyxl import load_workbook


# ============================================================
# 1. HIERARCHY CONFIGURATION
# ============================================================

# This object stores the hierarchy configuration and
# metadata discovered from the selected source file

hierarchy_config = {

    "hierarchy_name": None,

    "hierarchy_type": None,

    "source_configuration": {

        "source_file": None,

        "source_format": None,

        "sheets": []

    },

    "entity_configuration": {

        "source_table": None,

        "entity_id_column": None

    },

    "relationship_configuration": {

        "source_table": None,

        "from_column": None,

        "to_column": None,

        "relationship_attributes": []

    }

}


# ============================================================
# 2. DISPLAY PROJECT CONFIGURATION
# ============================================================

# Display the current configuration object.

def display_project_information(config):

    print("\n========================================")
    print("DYNAMIC HIERARCHY ENGINE")
    print("========================================")

    print("\nProject Initialization Successful")

    print("\nConfiguration Object:")

    print("\nHierarchy Name:")
    print(config["hierarchy_name"])

    print("\nHierarchy Type:")
    print(config["hierarchy_type"])

    print("\nSource Configuration:")
    print(config["source_configuration"])

    print("\nEntity Configuration:")
    print(config["entity_configuration"])

    print("\nRelationship Configuration:")
    print(config["relationship_configuration"])


# ============================================================
# 3. DETECT AVAILABLE SOURCE FILES
# ============================================================

def detect_source_files():

    supported_extensions = (".xlsx", ".xlsm")

    detected_files = [

        file_name

        for file_name in os.listdir(".")

        if file_name.lower().endswith(supported_extensions)

        and not file_name.startswith("~$")

    ]

    if not detected_files:

        raise FileNotFoundError(
            "No Excel source files found in the project folder."
        )

    return detected_files


# ============================================================
# 4. ASK USER TO SELECT ONE SOURCE FILE
# ============================================================

def select_source_file(detected_files):

    print("\n========================================")
    print("AVAILABLE SOURCE FILES")
    print("========================================")

    for index, file_name in enumerate(detected_files, start=1):

        print(f"{index}. {file_name}")

    while True:

        try:

            choice = int(
                input("\nSelect source file number: ")
            )

            if 1 <= choice <= len(detected_files):

                return detected_files[choice - 1]

            print("Invalid selection. Please choose a listed number.")

        except ValueError:

            print("Please enter a valid number.")


# ============================================================
# 5. AUTOMATICALLY PROFILE ALL SHEETS
# ============================================================

# Read every sheet from the selected workbook.
# Automatically identify columns, data types, null values,
# record counts and sample records.

def profile_source_file(file_name):

    workbook = load_workbook(
        file_name,
        read_only=True,
        data_only=True
    )

    sheet_profiles = []

    for worksheet in workbook.worksheets:

        all_rows = list(
            worksheet.iter_rows(values_only=True)
        )

        # Skip completely empty sheets.
        if not all_rows:

            continue

        # Read the first row as column headers.
        headers = [

            str(value).strip() if value is not None else None

            for value in all_rows[0]

        ]

        # Identify columns that have headers.
        valid_columns = [

            index

            for index, name in enumerate(headers)

            if name is not None

        ]

        records = []

        # Convert worksheet rows into dictionaries.
        for row in all_rows[1:]:

            record = {}

            for index in valid_columns:

                column_name = headers[index]

                value = (

                    row[index]

                    if index < len(row)

                    else None

                )

                record[column_name] = value

            # Ignore completely empty records.
            if any(
                value is not None
                for value in record.values()
            ):

                records.append(record)

        column_profiles = []

        # Profile each column.
        for index in valid_columns:

            column_name = headers[index]

            values = [

                record[column_name]

                for record in records

                if record[column_name] is not None

            ]

            data_types = sorted({

                type(value).__name__

                for value in values

            })

            column_profiles.append({

                "column_name": column_name,

                "data_types": data_types,

                "total_values": len(values),

                "null_values": len(records) - len(values)

            })

        # Store the discovered metadata for this sheet.
        sheet_profiles.append({

            "sheet_name": worksheet.title,

            "total_records": len(records),

            "total_columns": len(column_profiles),

            "columns": column_profiles,

            "sample_records": records[:5],

            "records": records

        })

    workbook.close()

    return sheet_profiles


# ============================================================
# 6. DISPLAY AUTOMATIC SOURCE PROFILING RESULTS
# ============================================================

# Display the metadata discovered from each sheet.

def display_source_profiles(sheet_profiles):

    print("\n========================================")
    print("AUTOMATIC SOURCE PROFILING")
    print("========================================")

    for sheet in sheet_profiles:

        print("\n----------------------------------------")

        print("Sheet Name:", sheet["sheet_name"])

        print("Total Records:", sheet["total_records"])

        print("Total Columns:", sheet["total_columns"])

        print("\nColumn Information:")

        for column in sheet["columns"]:

            print(column)

        print("\nSample Records:")

        for record in sheet["sample_records"]:

            print(record)


# ============================================================
# 7. USER HIERARCHY CONFIGURATION
# ============================================================

# Ask the user to define the hierarchy name and type.
# The engine will store these values in the configuration.

def configure_hierarchy_details(config):

    print("\n========================================")
    print("HIERARCHY CONFIGURATION")
    print("========================================")

    # Ask user to enter hierarchy name.
    while True:

        hierarchy_name = input(
            "\nEnter Hierarchy Name: "
        ).strip()

        if hierarchy_name:
            break

        print("Hierarchy name cannot be empty.")

    # Available hierarchy types.
    hierarchy_types = {
        "1": "GROUP",
        "2": "TREE",
        "3": "OWNERSHIP"
    }

    print("\nSelect Hierarchy Type:")

    for number, hierarchy_type in hierarchy_types.items():

        print(f"{number}. {hierarchy_type}")

    # Ask user to select hierarchy type.
    while True:

        choice = input(
            "\nEnter your choice (1-3): "
        ).strip()

        if choice in hierarchy_types:
            break

        print("Invalid choice. Please select 1, 2, or 3.")

    # Store user-defined values in the configuration.
    config["hierarchy_name"] = hierarchy_name

    config["hierarchy_type"] = hierarchy_types[choice]

    print("\nHierarchy Configuration Saved Successfully.")

    print("Hierarchy Name:", config["hierarchy_name"])

    print("Hierarchy Type:", config["hierarchy_type"])

# ============================================================
# 8. USER ENTITY CONFIGURATION
# ============================================================

def configure_entity_details(config):

    print("\n========================================")
    print("ENTITY CONFIGURATION")
    print("========================================")

    sheets = config["source_configuration"]["sheets"]

    if not sheets:
        raise ValueError("No source sheets available.")

    # Display all discovered sheets
    print("\nAvailable Entity Sources:")

    for index, sheet in enumerate(sheets, start=1):

        print(
            f"{index}. {sheet['sheet_name']} "
            f"({sheet['total_records']} records)"
        )

    # Ask user to select the entity source
    while True:

        try:

            choice = int(
                input("\nSelect Entity Source Sheet: ")
            )

            if 1 <= choice <= len(sheets):
                selected_sheet = sheets[choice - 1]
                break

            print("Invalid selection. Please select a listed number.")

        except ValueError:

            print("Please enter a valid number.")

    # Get columns from the selected sheet
    columns = selected_sheet["columns"]

    if not columns:
        raise ValueError("No columns found in the selected sheet.")

    # Display available columns
    print("\nAvailable Entity ID Columns:")

    for index, column in enumerate(columns, start=1):

        print(
            f"{index}. {column['column_name']}"
        )

    # Ask user to select the entity identifier column
    while True:

        try:

            choice = int(
                input("\nSelect Entity ID Column: ")
            )

            if 1 <= choice <= len(columns):
                selected_column = columns[choice - 1]
                break

            print("Invalid selection. Please select a listed number.")

        except ValueError:

            print("Please enter a valid number.")

    # Store user-defined entity configuration
    config["entity_configuration"]["source_table"] = (
        selected_sheet["sheet_name"]
    )

    config["entity_configuration"]["entity_id_column"] = (
        selected_column["column_name"]
    )

    print("\nEntity Configuration Saved Successfully.")

    print(
        "Entity Source:",
        config["entity_configuration"]["source_table"]
    )

    print(
        "Entity ID Column:",
        config["entity_configuration"]["entity_id_column"]
    )


# ============================================================
# 9. USER RELATIONSHIP CONFIGURATION
# ============================================================

# Ask the user to select the relationship source
# and define the From and To columns.

def configure_relationship_details(config):

    print("\n========================================")
    print("RELATIONSHIP CONFIGURATION")
    print("========================================")

    sheets = config["source_configuration"]["sheets"]

    if not sheets:
        raise ValueError("No source sheets available.")

    # Display all available relationship sources.
    print("\nAvailable Relationship Sources:")

    for index, sheet in enumerate(sheets, start=1):

        print(
            f"{index}. {sheet['sheet_name']} "
            f"({sheet['total_records']} records)"
        )

    # Ask user to select relationship source.
    while True:

        try:

            choice = int(
                input("\nSelect Relationship Source Sheet: ")
            )

            if 1 <= choice <= len(sheets):
                selected_sheet = sheets[choice - 1]
                break

            print("Invalid selection. Please select a listed number.")

        except ValueError:

            print("Please enter a valid number.")

    # Get available columns from selected sheet.
    columns = selected_sheet["columns"]

    if len(columns) < 2:
        raise ValueError(
            "At least two columns are required for a relationship."
        )

    # Display available columns.
    print("\nAvailable Relationship Columns:")

    for index, column in enumerate(columns, start=1):

        print(
            f"{index}. {column['column_name']}"
        )

    # Ask user to select From Column.
    while True:

        try:

            choice = int(
                input("\nSelect From Column: ")
            )

            if 1 <= choice <= len(columns):
                from_column = columns[choice - 1]["column_name"]
                break

            print("Invalid selection. Please select a listed number.")

        except ValueError:

            print("Please enter a valid number.")

    # Ask user to select To Column.
    while True:

        try:

            choice = int(
                input("\nSelect To Column: ")
            )

            if 1 <= choice <= len(columns):

                to_column = columns[choice - 1]["column_name"]

                if to_column == from_column:

                    print(
                        "From Column and To Column cannot be the same."
                    )

                    continue

                break

            print("Invalid selection. Please select a listed number.")

        except ValueError:

            print("Please enter a valid number.")

    # Store user-defined relationship configuration.
    config["relationship_configuration"]["source_table"] = (
        selected_sheet["sheet_name"]
    )

    config["relationship_configuration"]["from_column"] = (
        from_column
    )

    config["relationship_configuration"]["to_column"] = (
        to_column
    )

    print("\nRelationship Configuration Saved Successfully.")

    print(
        "Relationship Source:",
        config["relationship_configuration"]["source_table"]
    )

    print(
        "From Column:",
        config["relationship_configuration"]["from_column"]
    )

    print(
        "To Column:",
        config["relationship_configuration"]["to_column"]
    )


# ============================================================
# 10. OPTIONAL RELATIONSHIP ATTRIBUTES
# ============================================================

# Allow the user to select additional columns that describe
# a relationship. The user can also skip this configuration.

def configure_relationship_attributes(config):

    print("\n========================================")
    print("RELATIONSHIP ATTRIBUTES CONFIGURATION")
    print("========================================")

    relationship_config = config["relationship_configuration"]

    source_name = relationship_config["source_table"]

    # Find the selected relationship source sheet.
    selected_sheet = next(
        sheet
        for sheet in config["source_configuration"]["sheets"]
        if sheet["sheet_name"] == source_name
    )

    columns = selected_sheet["columns"]

    # Exclude the already selected From and To columns.
    from_column = relationship_config["from_column"]
    to_column = relationship_config["to_column"]

    available_columns = [
        column["column_name"]
        for column in columns
        if column["column_name"] not in [from_column, to_column]
    ]

    if not available_columns:

        print("\nNo additional columns available.")

        return

    print("\nAvailable Additional Columns:")

    for index, column_name in enumerate(
        available_columns,
        start=1
    ):

        print(f"{index}. {column_name}")

    print("\nSelect additional relationship attributes.")
    print("Enter multiple numbers separated by commas.")
    print("Enter 0 to skip.")

    while True:

        choice = input(
            "\nSelect Relationship Attributes: "
        ).strip()

        if choice == "0":

            selected_attributes = []

            break

        try:

            selected_numbers = [
                int(value.strip())
                for value in choice.split(",")
            ]

            if not selected_numbers:

                print("Please enter a selection or 0 to skip.")

                continue

            if len(set(selected_numbers)) != len(selected_numbers):

                print("Duplicate selections are not allowed.")

                continue

            if any(
                number < 1 or number > len(available_columns)
                for number in selected_numbers
            ):

                print("Invalid selection. Please select listed numbers.")

                continue

            selected_attributes = [
                available_columns[number - 1]
                for number in selected_numbers
            ]

            break

        except ValueError:

            print("Enter valid numbers separated by commas.")

    # Save selected relationship attributes.
    relationship_config["relationship_attributes"] = (
        selected_attributes
    )

    print("\nRelationship Attributes Saved:")

    print(relationship_config["relationship_attributes"])

# ============================================================
# 
# ============================================================


def extract_hierarchy_data(config):

    # Read entity and relationship configuration.
    entity_config = config["entity_configuration"]
    relationship_config = config["relationship_configuration"]

    # Read all discovered sheet metadata.
    sheet_profiles = config["source_configuration"]["sheets"]

    # Get configured sheet names.
    entity_sheet_name = entity_config["source_table"]
    relationship_sheet_name = relationship_config["source_table"]

    # Get configured column names.
    entity_id_column = entity_config["entity_id_column"]

    from_column = relationship_config["from_column"]
    to_column = relationship_config["to_column"]

    relationship_attributes = relationship_config["relationship_attributes"]

    # Find the entity sheet selected by the user.
    entity_sheet = next(
        (
            sheet for sheet in sheet_profiles
            if sheet["sheet_name"] == entity_sheet_name
        ),
        None
    )

    # Find the relationship sheet selected by the user.
    relationship_sheet = next(
        (
            sheet for sheet in sheet_profiles
            if sheet["sheet_name"] == relationship_sheet_name
        ),
        None
    )

    # Stop if a configured sheet cannot be found.
    if entity_sheet is None:
        raise ValueError("Configured entity sheet was not found.")

    if relationship_sheet is None:
        raise ValueError("Configured relationship sheet was not found.")

    # Read source records from the selected sheets.
    entity_records = entity_sheet["records"]
    relationship_records = relationship_sheet["records"]

    # Validate that configured columns exist.
    
    # Extract actual column names from profiling metadata.
    entity_columns = [
        column["column_name"]
        for column in entity_sheet["columns"]
    ]

    relationship_columns = [
        column["column_name"]
        for column in relationship_sheet["columns"]
    ]

    # Validate configured entity ID column.
    if entity_id_column not in entity_columns:
        raise ValueError(
            f"Entity ID column '{entity_id_column}' was not found."
        )

    # Validate configured relationship columns.
    for column in [from_column, to_column] + relationship_attributes:

        if column not in relationship_columns:
            raise ValueError(
                f"Relationship column '{column}' was not found."
            )

    # Extract entity records using the configured entity ID.
    entities = []

    for record in entity_records:

        entities.append({

            "entity_id": record.get(entity_id_column),

            "source_record": record

        })

    # Extract relationship records using configured columns.
    relationships = []

    for record in relationship_records:

        attributes = {}

        # Extract optional relationship attributes.
        for attribute in relationship_attributes:

            attributes[attribute] = record.get(attribute)

        relationships.append({

            "from_id": record.get(from_column),

            "to_id": record.get(to_column),

            "attributes": attributes,

            "source_record": record

        })

    # Return a common data structure for all hierarchy types.
    extracted_data = {

        "entities": entities,

        "relationships": relationships

    }

    return extracted_data

# ============================================================
# 7. MAIN EXECUTION
# ============================================================

if __name__ == "__main__":

    try:

        # Display initial project configuration.
        display_project_information(hierarchy_config)

        # Detect all available Excel files.
        detected_files = detect_source_files()

        # Ask the user to select one file.
        selected_file = select_source_file(detected_files)

        print("\nSelected Source File:", selected_file)

        # Automatically profile all sheets in the selected file.
        sheet_profiles = profile_source_file(selected_file)

        # Store discovered metadata in the configuration object.
        hierarchy_config["source_configuration"]["source_file"] = (
            selected_file
        )

        hierarchy_config["source_configuration"]["source_format"] = (
            "EXCEL"
        )

        hierarchy_config["source_configuration"]["sheets"] = (
            sheet_profiles
        )

        # Display profiling results.
        display_source_profiles(sheet_profiles)

        configure_hierarchy_details(hierarchy_config)

        configure_entity_details(hierarchy_config)

        configure_relationship_details(hierarchy_config)

        configure_relationship_attributes(hierarchy_config)

        extracted_data = extract_hierarchy_data(hierarchy_config)

        # Display extraction summary.
        print("\n========================================")
        print("CONFIGURATION-BASED DATA EXTRACTION")
        print("========================================")

        print("Total Entities:", len(extracted_data["entities"]))

        print(
            "Total Relationships:",
            len(extracted_data["relationships"])
        )

        print("\nSample Extracted Entity:")
        print(extracted_data["entities"][0])

        print("\nSample Extracted Relationship:")
        print(extracted_data["relationships"][0])

        # Display the updated configuration.
        print("\n========================================")
        print("UPDATED HIERARCHY CONFIGURATION")
        print("========================================")

        print(hierarchy_config)

        print("\n========================================")
        print("SOURCE PROFILING COMPLETED")
        print("========================================")

    except Exception as error:

        print("\nERROR:", error)
