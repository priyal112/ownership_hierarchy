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



def validate_hierarchy_data(extracted_data, config):

    # Store validation errors.
    errors = []

    # Read configured hierarchy type.
    hierarchy_type = config["hierarchy_type"]

    # Read extracted entities and relationships.
    entities = extracted_data["entities"]
    relationships = extracted_data["relationships"]

    # Identify values that represent missing IDs.
    def is_missing_identifier(value):

        if value is None:
            return True

        if str(value).strip().upper() in [
            "", "NULL", "NONE", "NAN", "N/A"
        ]:
            return True

        return False

    # Normalize IDs for consistent comparison.
    def normalize_identifier(value):

        return str(value).strip()

    # Collect valid entity IDs.
    entity_ids = set()

    for index, entity in enumerate(entities, start=1):

        entity_id = entity["entity_id"]

        # Check for missing entity ID.
        if is_missing_identifier(entity_id):

            errors.append(
                f"Entity record {index}: Entity ID is missing."
            )

            continue

        normalized_id = normalize_identifier(entity_id)

        # Check for duplicate entity ID.
        if normalized_id in entity_ids:

            errors.append(
                f"Entity record {index}: Duplicate Entity ID '{entity_id}'."
            )

        else:

            entity_ids.add(normalized_id)

    # Count valid Tree root relationships.
    root_relationship_count = 0

    # Validate each relationship.
    for index, relationship in enumerate(relationships, start=1):

        from_id = relationship["from_id"]
        to_id = relationship["to_id"]

        from_missing = is_missing_identifier(from_id)
        to_missing = is_missing_identifier(to_id)

        # A missing From ID is allowed for a Tree root.
        if from_missing:

            if hierarchy_type == "TREE" and not to_missing:

                root_relationship_count += 1

            else:

                errors.append(
                    f"Relationship record {index}: From ID is missing."
                )

        # To ID must always be present.
        if to_missing:

            errors.append(
                f"Relationship record {index}: To ID is missing."
            )

        # Check whether From ID exists in entity records.
        if not from_missing:

            if normalize_identifier(from_id) not in entity_ids:

                errors.append(
                    f"Relationship record {index}: "
                    f"From ID '{from_id}' does not exist."
                )

        # Check whether To ID exists in entity records.
        if not to_missing:

            if normalize_identifier(to_id) not in entity_ids:

                errors.append(
                    f"Relationship record {index}: "
                    f"To ID '{to_id}' does not exist."
                )

        # Check for self-referencing relationships.
        if not from_missing and not to_missing:

            if normalize_identifier(from_id) == normalize_identifier(to_id):

                errors.append(
                    f"Relationship record {index}: "
                    f"Self-reference found for ID '{from_id}'."
                )
    

    # Check for duplicate relationships.
    seen_relationships = set()

    for index, relationship in enumerate(relationships, start=1):

        from_id = normalize_identifier(relationship["from_id"])
        to_id = normalize_identifier(relationship["to_id"])

        # Skip relationships with missing identifiers.
        if from_id is None or to_id is None:
            continue

        # Create a unique key for the relationship pair.
        relationship_key = (from_id, to_id)

        # Report duplicate relationship pairs.
        if relationship_key in seen_relationships:

            errors.append(
                f"Duplicate relationship detected at record {index}: "
                f"{from_id} -> {to_id}"
            )

        else:

            seen_relationships.add(relationship_key)

    # Check for circular ownership relationships.
    if hierarchy_type == "OWNERSHIP":

        ownership_graph = {}

        # Build owner-to-owned graph.
        for relationship in relationships:

            from_id = relationship["from_id"]
            to_id = relationship["to_id"]

            if is_missing_identifier(from_id) or is_missing_identifier(to_id):
                continue

            owner_id = normalize_identifier(from_id)
            owned_id = normalize_identifier(to_id)

            if owner_id not in ownership_graph:
                ownership_graph[owner_id] = []

            ownership_graph[owner_id].append(owned_id)

        # Track visited entities and current traversal path.
        visited = set()
        recursion_path = set()

        # Detect circular paths.
        def has_cycle(entity_id):

            if entity_id in recursion_path:
                return True

            if entity_id in visited:
                return False

            visited.add(entity_id)
            recursion_path.add(entity_id)

            for connected_id in ownership_graph.get(entity_id, []):

                if has_cycle(connected_id):
                    return True

            recursion_path.remove(entity_id)

            return False

        # Check every entity in the ownership graph.
        for entity_id in ownership_graph:

            if has_cycle(entity_id):

                errors.append(
                    "Circular ownership relationship detected."
                )

                break

    # Validate ownership percentages.
    if hierarchy_type == "OWNERSHIP":

        percentage_values = []

        percentage_column = None

        # Find the configured ownership percentage attribute.
        for attribute in config["relationship_configuration"]["relationship_attributes"]:

            if "percentage" in attribute.lower():

                percentage_column = attribute
                break

        # Validate only when a percentage attribute is configured.
        if percentage_column is not None:

            for index, relationship in enumerate(relationships, start=1):

                percentage = relationship["attributes"].get(
                    percentage_column
                )

                # Check for missing percentage.
                if percentage is None:

                    errors.append(
                        f"Relationship record {index}: "
                        "Ownership percentage is missing."
                    )
                    continue

                # Check whether percentage is numeric.
                try:

                    percentage = float(percentage)

                except (ValueError, TypeError):

                    errors.append(
                        f"Relationship record {index}: "
                        "Ownership percentage must be numeric."
                    )
                    continue

                # Check percentage range.
                if percentage < 0 or percentage > 100:

                    errors.append(
                        f"Relationship record {index}: "
                        f"Invalid ownership percentage '{percentage}'."
                    )
                    continue

                percentage_values.append(percentage)

            # Check whether percentage formats are mixed.
            has_decimal_format = any(
                0 < value < 1 for value in percentage_values
            )

            has_whole_number_format = any(
                value > 1 for value in percentage_values
            )

            if has_decimal_format and has_whole_number_format:

                errors.append(
                    "Ownership percentages use mixed formats. "
                    "Use either decimal format (0.6) or "
                    "whole-number format (60)."
                )

    # Prepare the final validation report.
    validation_report = {

        "is_valid": len(errors) == 0,

        "total_entities": len(entities),

        "total_relationships": len(relationships),

        "root_relationships": root_relationship_count,

        "total_errors": len(errors),

        "errors": errors

    }

    return validation_report


def process_tree_hierarchy(entities, relationships):

    # Create a node for every entity.
    nodes = {}

    for entity in entities:

        entity_id = str(entity["entity_id"]).strip()

        nodes[entity_id] = {
            "entity_id": entity_id,
            "source_record": entity["source_record"],
            "children": []
        }

    # Store root entities.
    roots = []

    # Connect parent and child entities.
    for relationship in relationships:

        parent_id = relationship["from_id"]
        child_id = relationship["to_id"]

        # Skip the root relationship because it has no parent.
        if parent_id is None or str(parent_id).strip().upper() in [
            "", "NULL", "NONE", "NAN", "N/A"
        ]:
            roots.append(str(child_id).strip())
            continue

        parent_id = str(parent_id).strip()
        child_id = str(child_id).strip()

        # Add child to its parent.
        nodes[parent_id]["children"].append({
            "entity_id": child_id,
            "attributes": relationship["attributes"]
        })

    return {
        "roots": roots,
        "nodes": nodes
    }


def process_group_hierarchy(entities, relationships):

    # Create an adjacency list for all entities.
    adjacency = {}

    for entity in entities:

        entity_id = str(entity["entity_id"]).strip()

        adjacency[entity_id] = set()

    # Group relationships are treated as undirected connections.
    for relationship in relationships:

        from_id = str(relationship["from_id"]).strip()
        to_id = str(relationship["to_id"]).strip()

        adjacency[from_id].add(to_id)
        adjacency[to_id].add(from_id)

    # Find connected entities using graph traversal.
    visited = set()
    groups = []

    for entity_id in adjacency:

        if entity_id in visited:
            continue

        pending = [entity_id]
        members = []

        while pending:

            current_id = pending.pop()

            if current_id in visited:
                continue

            visited.add(current_id)
            members.append(current_id)

            for connected_id in adjacency[current_id]:

                if connected_id not in visited:
                    pending.append(connected_id)

        groups.append({
            "group_id": f"GROUP_{len(groups) + 1:03d}",
            "members": members
        })

    return {
        "groups": groups
    }


def process_ownership_hierarchy(entities, relationships):

    # Keep all configured entities.
    entity_records = {}

    for entity in entities:

        entity_id = str(entity["entity_id"]).strip()

        entity_records[entity_id] = entity["source_record"]

    # Prepare owner-to-owned relationship output.
    ownership_relationships = []

    for relationship in relationships:

        ownership_relationships.append({

            "owner_id": str(relationship["from_id"]).strip(),

            "owned_id": str(relationship["to_id"]).strip(),

            "attributes": relationship["attributes"]

        })

    return {

        "entities": entity_records,

        "ownership_relationships": ownership_relationships

    }


def process_hierarchy(extracted_data, config):

    # Read the configured hierarchy type.
    hierarchy_type = config["hierarchy_type"]

    # Read extracted entities and relationships.
    entities = extracted_data["entities"]
    relationships = extracted_data["relationships"]

    # Process according to the selected hierarchy type.
    if hierarchy_type == "TREE":

        hierarchy_data = process_tree_hierarchy(
            entities,
            relationships
        )

    elif hierarchy_type == "GROUP":

        hierarchy_data = process_group_hierarchy(
            entities,
            relationships
        )

    elif hierarchy_type == "OWNERSHIP":

        hierarchy_data = process_ownership_hierarchy(
            entities,
            relationships
        )

    else:

        raise ValueError(
            f"Unsupported hierarchy type: {hierarchy_type}"
        )

    # Return a common hierarchy output structure.
    return {

        "hierarchy_name": config["hierarchy_name"],

        "hierarchy_type": hierarchy_type,

        "hierarchy_data": hierarchy_data

    }


def create_hierarchy_output(hierarchy_result, validation_report):

    # Prepare common output for Explorer and Review.
    hierarchy_output = {

        "hierarchy_name": hierarchy_result["hierarchy_name"],

        "hierarchy_type": hierarchy_result["hierarchy_type"],

        "validation_status": (
            "PASSED" if validation_report["is_valid"] else "FAILED"
        ),

        "total_entities": validation_report["total_entities"],

        "total_relationships": validation_report["total_relationships"],

        "hierarchy_data": hierarchy_result["hierarchy_data"],

        "validation_errors": validation_report["errors"]

    }

    return hierarchy_output

# ============================================================
# 7. MAIN EXECUTION
# ============================================================


if __name__ == "__main__":

    try:

        # Display initial project configuration.
        display_project_information(hierarchy_config)

        # Detect all available Excel files.
        detected_files = detect_source_files()

        # Ask the user to select one source file.
        selected_file = select_source_file(detected_files)

        print("\nSelected Source File:", selected_file)

        # Automatically profile all sheets in selected workbook.
        sheet_profiles = profile_source_file(selected_file)

        # Store discovered source metadata.
        hierarchy_config["source_configuration"]["source_file"] = (
            selected_file
        )

        hierarchy_config["source_configuration"]["source_format"] = (
            "EXCEL"
        )

        hierarchy_config["source_configuration"]["sheets"] = (
            sheet_profiles
        )

        # Display source profiling results.
        display_source_profiles(sheet_profiles)

        # Configure hierarchy name and type.
        configure_hierarchy_details(hierarchy_config)

        # Configure entity source and entity ID.
        configure_entity_details(hierarchy_config)

        # Configure relationship source and endpoint columns.
        configure_relationship_details(hierarchy_config)

        # Configure additional relationship attributes.
        configure_relationship_attributes(hierarchy_config)

        # Extract entities and relationships using configuration.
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

        # Validate extracted entities and relationships.
        validation_report = validate_hierarchy_data(
            extracted_data,
            hierarchy_config
        )

        # Display validation results.
        print("\n========================================")
        print("HIERARCHY DATA VALIDATION")
        print("========================================")

        print("Total Entities:", validation_report["total_entities"])

        print(
            "Total Relationships:",
            validation_report["total_relationships"]
        )

        print(
            "Root Relationships:",
            validation_report["root_relationships"]
        )

        print("Total Errors:", validation_report["total_errors"])

        if validation_report["is_valid"]:

            print("\nValidation Status: PASSED")

        else:

            print("\nValidation Status: FAILED")

            print("\nValidation Errors:")

            for error in validation_report["errors"]:

                print("-", error)

        
        # Process hierarchy only when validation passes.
        if validation_report["is_valid"]:

            hierarchy_result = process_hierarchy(
                extracted_data,
                hierarchy_config
            )

            print("\n========================================")
            print("HIERARCHY PROCESSING RESULT")
            print("========================================")

            print("Hierarchy Name:", hierarchy_result["hierarchy_name"])

            print("Hierarchy Type:", hierarchy_result["hierarchy_type"])

            print("\nGenerated Hierarchy Data:")

            print(hierarchy_result["hierarchy_data"])

        else:

            print("\nHierarchy Processing Skipped.")
            print("Please correct validation errors first.")

        # Create common output for Explorer and Review.
        hierarchy_output = create_hierarchy_output(
                hierarchy_result,
                validation_report
            )

        # Display final hierarchy output
        print("\n========================================")
        print("FINAL HIERARCHY OUTPUT")
        print("========================================")

        print(hierarchy_output)

        # Display the updated hierarchy configuration.
        print("\n========================================")
        print("UPDATED HIERARCHY CONFIGURATION")
        print("========================================")

        print(hierarchy_config)

        print("\n========================================")
        print("SOURCE PROFILING COMPLETED")
        print("========================================")

    except Exception as error:

        print("\nERROR:", error)
