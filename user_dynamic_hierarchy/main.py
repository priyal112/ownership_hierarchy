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

    print("\nInitialization Successful")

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

    # Display all available entity source sheets.
    print("\nAvailable Entity Sources:")

    for index, sheet in enumerate(sheets, start=1):
        print(
            f"{index}. {sheet['sheet_name']} "
            f"({sheet['total_records']} records)"
        )

    # Ask how many entity source sheets the user wants to configure.
    while True:
        try:
            total_sources = int(
                input("\nHow many Entity Source Sheets do you want to select? ")
            )

            if 1 <= total_sources <= len(sheets):
                break

            print(f"Please enter a number between 1 and {len(sheets)}.")

        except ValueError:
            print("Please enter a valid number.")

    # Store each selected entity source and its ID column.
    entity_sources = []
    selected_sheet_names = []

    for source_number in range(1, total_sources + 1):

        print(f"\nConfigure Entity Source {source_number}")

        # Ask the user to select a source sheet.
        while True:
            try:
                choice = int(
                    input("\nSelect Entity Source Sheet: ")
                )

                if 1 <= choice <= len(sheets):

                    selected_sheet = sheets[choice - 1]

                    if selected_sheet["sheet_name"] in selected_sheet_names:
                        print("This sheet is already selected.")
                        continue

                    break

                print("Invalid selection. Please select a listed number.")

            except ValueError:
                print("Please enter a valid number.")

        selected_sheet_names.append(selected_sheet["sheet_name"])

        # Get columns from the selected sheet.
        columns = selected_sheet["columns"]

        if not columns:
            raise ValueError("No columns found in the selected sheet.")

        # Display available Entity ID columns.
        print("\nAvailable Entity ID Columns:")

        for index, column in enumerate(columns, start=1):
            print(f"{index}. {column['column_name']}")

        # Ask the user to select the Entity ID column.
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

        # Save this entity source configuration.
        entity_sources.append({
            "source_table": selected_sheet["sheet_name"],
            "entity_id_column": selected_column["column_name"]
        })

    # Save all selected entity sources.
    config["entity_configuration"]["sources"] = entity_sources

    # Preserve legacy fields for existing single-source functionality.
    config["entity_configuration"]["source_table"] = (
        entity_sources[0]["source_table"]
    )

    config["entity_configuration"]["entity_id_column"] = (
        entity_sources[0]["entity_id_column"]
    )

    print("\nEntity Configuration Saved Successfully.")

    print("\nConfigured Entity Sources:")

    for source in entity_sources:
        print(
            "Source:", source["source_table"],
            "| Entity ID Column:", source["entity_id_column"]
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

    # Ask how many relationship source sheets the user wants.
    while True:
        try:
            source_count = int(
                input("\nHow many Relationship Source Sheets? ")
            )

            if 1 <= source_count <= len(sheets):
                break

            print("Please enter a valid number.")

        except ValueError:
            print("Please enter a valid number.")

    relationship_sources = []
    selected_sheet_names = []

    # Configure each relationship source independently.
    for source_number in range(source_count):

        print("\n----------------------------------------")
        print(f"RELATIONSHIP SOURCE {source_number + 1}")
        print("----------------------------------------")

        print("\nAvailable Relationship Sources:")

        for index, sheet in enumerate(sheets, start=1):
            print(
                f"{index}. {sheet['sheet_name']} "
                f"({sheet['total_records']} records)"
            )

        # Select a relationship source sheet.
        while True:
            try:
                choice = int(
                    input("\nSelect Relationship Source Sheet: ")
                )

                if 1 <= choice <= len(sheets):
                    selected_sheet = sheets[choice - 1]

                    if selected_sheet["sheet_name"] in selected_sheet_names:
                        print("This sheet is already selected.")
                        continue

                    selected_sheet_names.append(
                        selected_sheet["sheet_name"]
                    )
                    break

                print("Invalid selection.")

            except ValueError:
                print("Please enter a valid number.")

        columns = selected_sheet["columns"]

        if len(columns) < 2:
            raise ValueError(
                "At least two columns are required for a relationship."
            )

        print("\nAvailable Relationship Columns:")

        for index, column in enumerate(columns, start=1):
            print(f"{index}. {column['column_name']}")

        # Select From Column.
        while True:
            try:
                choice = int(input("\nSelect From Column: "))

                if 1 <= choice <= len(columns):
                    from_column = columns[choice - 1]["column_name"]
                    break

                print("Invalid selection.")

            except ValueError:
                print("Please enter a valid number.")

        # Select To Column.
        while True:
            try:
                choice = int(input("\nSelect To Column: "))

                if 1 <= choice <= len(columns):
                    to_column = columns[choice - 1]["column_name"]

                    if to_column == from_column:
                        print(
                            "From Column and To Column cannot be the same."
                        )
                        continue

                    break

                print("Invalid selection.")

            except ValueError:
                print("Please enter a valid number.")

        # Save configuration for this relationship source.
        relationship_sources.append({
            "source_table": selected_sheet["sheet_name"],
            "from_column": from_column,
            "to_column": to_column,
            "relationship_attributes": []
        })

    # Store all relationship source configurations.
    config["relationship_configuration"]["sources"] = (
        relationship_sources
    )

    # Preserve the first source in legacy configuration fields.
    first_source = relationship_sources[0]

    config["relationship_configuration"]["source_table"] = (
        first_source["source_table"]
    )

    config["relationship_configuration"]["from_column"] = (
        first_source["from_column"]
    )

    config["relationship_configuration"]["to_column"] = (
        first_source["to_column"]
    )

    print("\nRelationship Configuration Saved Successfully.")

    print("\nConfigured Relationship Sources:")

    for source in relationship_sources:
        print(source)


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

    # Get all configured relationship sources.
    relationship_sources = relationship_config.get("sources", [])

    # Backward compatibility for older single-source configuration.
    if not relationship_sources and relationship_config.get("source_table"):

        relationship_sources = [{
            "source_table": relationship_config["source_table"],
            "from_column": relationship_config["from_column"],
            "to_column": relationship_config["to_column"],
            "relationship_attributes": []
        }]

        relationship_config["sources"] = relationship_sources

    sheets = config["source_configuration"]["sheets"]

    # Configure attributes separately for every relationship source.
    for source in relationship_sources:

        source_name = source["source_table"]

        selected_sheet = next(
            sheet for sheet in sheets
            if sheet["sheet_name"] == source_name
        )

        columns = selected_sheet["columns"]

        # Exclude the From and To columns from additional attributes.
        available_columns = [
            column["column_name"]
            for column in columns
            if column["column_name"] not in [
                source["from_column"],
                source["to_column"]
            ]
        ]

        print("\n----------------------------------------")
        print(f"Relationship Source: {source_name}")
        print("----------------------------------------")

        if not available_columns:
            print("No additional relationship attributes available.")
            source["relationship_attributes"] = []
            continue

        print("\nAvailable Additional Columns:")

        for index, column in enumerate(available_columns, start=1):
            print(f"{index}. {column}")

        print("0. Skip")

        while True:

            choice = input(
                "\nSelect Relationship Attributes "
                "(comma-separated numbers): "
            ).strip()

            if choice == "0" or choice == "":
                selected_attributes = []
                break

            try:
                selected_numbers = [
                    int(number.strip())
                    for number in choice.split(",")
                ]

                if (
                    len(selected_numbers) != len(set(selected_numbers))
                    or any(
                        number < 1 or number > len(available_columns)
                        for number in selected_numbers
                    )
                ):
                    print("Please enter valid column numbers.")
                    continue

                selected_attributes = [
                    available_columns[number - 1]
                    for number in selected_numbers
                ]

                break

            except ValueError:
                print("Please enter valid numbers separated by commas.")

        # Save attributes against their own relationship source.
        source["relationship_attributes"] = selected_attributes

        print("\nSaved Attributes:")
        print(source["relationship_attributes"])

    print("\nRelationship Attributes Configuration Completed.")

# ============================================================
# 
# ============================================================


def extract_hierarchy_data(config):

    print("\n========================================")
    print("CONFIGURATION-BASED DATA EXTRACTION")
    print("========================================")

    workbook = load_workbook(
        config["source_configuration"]["source_file"],
        data_only=True
    )

    # ----------------------------------------
    # STEP 1: Extract entities from all sources
    # ----------------------------------------

    entities = []

    entity_config = config["entity_configuration"]

    entity_sources = entity_config.get("sources", [])

    # Backward compatibility for single entity source.
    if not entity_sources and entity_config.get("source_table"):

        entity_sources = [{
            "source_table": entity_config["source_table"],
            "entity_id_column": entity_config["entity_id_column"]
        }]

    for source in entity_sources:

        sheet_name = source["source_table"]
        entity_id_column = source["entity_id_column"]

        worksheet = workbook[sheet_name]

        headers = [
            cell.value
            for cell in worksheet[1]
        ]

        for row in worksheet.iter_rows(min_row=2, values_only=True):

            record = dict(zip(headers, row))

            entities.append({
                "entity_id": record.get(entity_id_column),
                "entity_source": sheet_name,
                "source_record": record
            })

    # ----------------------------------------
    # STEP 2: Extract relationships from all sources
    # ----------------------------------------

    relationships = []

    relationship_config = config["relationship_configuration"]

    relationship_sources = relationship_config.get("sources", [])

    # Backward compatibility for single relationship source.
    if not relationship_sources and relationship_config.get("source_table"):

        relationship_sources = [{
            "source_table": relationship_config["source_table"],
            "from_column": relationship_config["from_column"],
            "to_column": relationship_config["to_column"],
            "relationship_attributes": relationship_config.get(
                "relationship_attributes", []
            )
        }]

    for source in relationship_sources:

        sheet_name = source["source_table"]
        from_column = source["from_column"]
        to_column = source["to_column"]

        selected_attributes = source.get(
            "relationship_attributes", []
        )

        worksheet = workbook[sheet_name]

        headers = [
            cell.value
            for cell in worksheet[1]
        ]

        for row in worksheet.iter_rows(min_row=2, values_only=True):

            record = dict(zip(headers, row))

            attributes = {
                attribute: record.get(attribute)
                for attribute in selected_attributes
            }

            # Skip records where the parent ID is missing or NULL.
            if (
                record.get(from_column) is None
                or str(record.get(from_column)).strip().upper() in ["", "NULL", "NONE"]
            ):
                continue

            relationships.append({
                "from_id": record.get(from_column),
                "to_id": record.get(to_column),
                "attributes": attributes,
                "relationship_source": sheet_name,
                "source_record": record
            })

    workbook.close()

    # ----------------------------------------
    # STEP 3: Return extracted hierarchy data
    # ----------------------------------------

    print(f"Total Entities: {len(entities)}")
    print(f"Total Relationships: {len(relationships)}")

    print("\nRelationship Records Extracted From:")

    for source in relationship_sources:
        print(source["source_table"])

    return {
        "entities": entities,
        "relationships": relationships
    }



def validate_hierarchy_data(extracted_data, config):

    # Store all validation errors.
    errors = []

    # Read hierarchy type.
    hierarchy_type = config["hierarchy_type"]

    # Read extracted entities and relationships.
    entities = extracted_data["entities"]
    relationships = extracted_data["relationships"]

    # Identify missing identifier values.
    def is_missing_identifier(value):

        if value is None:
            return True

        if str(value).strip().upper() in [
            "", "NULL", "NONE", "NAN", "N/A"
        ]:
            return True

        return False

    # Normalize identifiers for comparison.
    def normalize_identifier(value):

        return str(value).strip()

    # ------------------------------------------------
    # 1. Validate Entity IDs.
    # ------------------------------------------------

    entity_ids = set()

    for index, entity in enumerate(entities, start=1):

        entity_id = entity["entity_id"]

        if is_missing_identifier(entity_id):

            errors.append(
                f"Entity record {index}: Entity ID is missing."
            )

            continue

        normalized_id = normalize_identifier(entity_id)

        if normalized_id in entity_ids:

            errors.append(
                f"Entity record {index}: "
                f"Duplicate Entity ID '{entity_id}'."
            )

        else:

            entity_ids.add(normalized_id)

    # ------------------------------------------------
    # 2. Validate Relationship IDs and references.
    # ------------------------------------------------

    root_relationship_count = 0

    for index, relationship in enumerate(relationships, start=1):

        from_id = relationship["from_id"]
        to_id = relationship["to_id"]

        from_missing = is_missing_identifier(from_id)
        to_missing = is_missing_identifier(to_id)

        # TREE can have a root record with one missing endpoint.
        if hierarchy_type == "TREE":

            if from_missing and to_missing:

                errors.append(
                    f"Relationship record {index}: "
                    "Both relationship endpoints are missing."
                )

            elif from_missing or to_missing:

                root_relationship_count += 1

        else:

            if from_missing:

                errors.append(
                    f"Relationship record {index}: From ID is missing."
                )

            if to_missing:

                errors.append(
                    f"Relationship record {index}: To ID is missing."
                )

        # Validate From ID reference.
        if not from_missing:

            normalized_from = normalize_identifier(from_id)

            if normalized_from not in entity_ids:

                errors.append(
                    f"Relationship record {index}: "
                    f"From ID '{from_id}' does not exist."
                )

        # Validate To ID reference.
        if not to_missing:

            normalized_to = normalize_identifier(to_id)

            if normalized_to not in entity_ids:

                errors.append(
                    f"Relationship record {index}: "
                    f"To ID '{to_id}' does not exist."
                )

        # Check self-referencing relationships.
        if not from_missing and not to_missing:

            if normalize_identifier(from_id) == normalize_identifier(to_id):

                errors.append(
                    f"Relationship record {index}: "
                    f"Self-reference found for ID '{from_id}'."
                )

    # ------------------------------------------------
    # 3. Check duplicate relationships.
    # ------------------------------------------------

    seen_relationships = set()

    for index, relationship in enumerate(relationships, start=1):

        from_id = relationship["from_id"]
        to_id = relationship["to_id"]

        # Skip records with missing endpoints.
        if (
            is_missing_identifier(from_id)
            or is_missing_identifier(to_id)
        ):
            continue

        from_id = normalize_identifier(from_id)
        to_id = normalize_identifier(to_id)

        relationship_key = (from_id, to_id)

        if relationship_key in seen_relationships:

            errors.append(
                f"Duplicate relationship at record {index}: "
                f"{from_id} -> {to_id}"
            )

        else:

            seen_relationships.add(relationship_key)

    # ------------------------------------------------
    # 4. Validate strict TREE one-parent rule.
    # ------------------------------------------------

    if hierarchy_type == "TREE":

        # Identify relationship direction for each source.
        source_directions = {}

        for relationship in relationships:

            source_name = relationship["relationship_source"]

            from_id = relationship["from_id"]
            to_id = relationship["to_id"]

            from_missing = is_missing_identifier(from_id)
            to_missing = is_missing_identifier(to_id)

            if from_missing and not to_missing:

                direction = "FROM_PARENT"

            elif to_missing and not from_missing:

                direction = "TO_PARENT"

            else:

                continue

            # Check whether a source has conflicting directions.
            if source_name in source_directions:

                if source_directions[source_name] != direction:

                    errors.append(
                        f"TREE validation error: "
                        f"Inconsistent relationship direction "
                        f"in source '{source_name}'."
                    )

            else:

                source_directions[source_name] = direction

        # Store the parent of each child.
        child_parent_map = {}

        for relationship in relationships:

            source_name = relationship["relationship_source"]

            from_id = relationship["from_id"]
            to_id = relationship["to_id"]

            if (
                is_missing_identifier(from_id)
                or is_missing_identifier(to_id)
            ):
                continue

            direction = source_directions.get(
                source_name,
                "FROM_PARENT"
            )

            if direction == "TO_PARENT":

                child_id = normalize_identifier(from_id)
                parent_id = normalize_identifier(to_id)

            else:

                parent_id = normalize_identifier(from_id)
                child_id = normalize_identifier(to_id)

            # Check whether the child already has a parent.
            if child_id in child_parent_map:

                existing_parent = child_parent_map[child_id]

                if existing_parent != parent_id:

                    errors.append(
                        f"TREE validation error: "
                        f"Child '{child_id}' has multiple parents: "
                        f"'{existing_parent}' and '{parent_id}'. "
                        "Each child can have only one parent."
                    )

            else:

                child_parent_map[child_id] = parent_id

        # ------------------------------------------------
        # 5. Detect circular relationships in TREE.
        # ------------------------------------------------

        # Create a parent-to-child graph.
        tree_graph = {}

        for relationship in relationships:

            source_name = relationship["relationship_source"]

            from_id = relationship["from_id"]
            to_id = relationship["to_id"]

            if (
                is_missing_identifier(from_id)
                or is_missing_identifier(to_id)
            ):
                continue

            direction = source_directions.get(
                source_name,
                "FROM_PARENT"
            )

            if direction == "TO_PARENT":

                child_id = normalize_identifier(from_id)
                parent_id = normalize_identifier(to_id)

            else:

                parent_id = normalize_identifier(from_id)
                child_id = normalize_identifier(to_id)

            # Only use valid entity references.
            if parent_id not in entity_ids or child_id not in entity_ids:
                continue

            if parent_id not in tree_graph:

                tree_graph[parent_id] = []

            tree_graph[parent_id].append(child_id)

        # Track visited entities and current traversal path.
        visited = set()
        current_path = set()

        def detect_tree_cycle(entity_id):

            # Entity already exists in current path.
            if entity_id in current_path:
                return True

            # Entity was already completely checked.
            if entity_id in visited:
                return False

            visited.add(entity_id)
            current_path.add(entity_id)

            # Check all children.
            for child_id in tree_graph.get(entity_id, []):

                if detect_tree_cycle(child_id):
                    return True

            current_path.remove(entity_id)

            return False

        # Check every entity in the TREE graph.
        all_tree_entities = set(tree_graph.keys())

        for children in tree_graph.values():

            all_tree_entities.update(children)

        for entity_id in all_tree_entities:

            if detect_tree_cycle(entity_id):

                errors.append(
                    "TREE validation error: "
                    "Circular relationship detected. "
                    "TREE hierarchy cannot contain cycles."
                )

                break

    # ------------------------------------------------
    # 6. Check circular OWNERSHIP relationships.
    # ------------------------------------------------

    if hierarchy_type == "OWNERSHIP":

        ownership_graph = {}

        for relationship in relationships:

            from_id = relationship["from_id"]
            to_id = relationship["to_id"]

            if (
                is_missing_identifier(from_id)
                or is_missing_identifier(to_id)
            ):
                continue

            owner_id = normalize_identifier(from_id)
            owned_id = normalize_identifier(to_id)

            if owner_id not in ownership_graph:

                ownership_graph[owner_id] = []

            ownership_graph[owner_id].append(owned_id)

        visited = set()
        recursion_path = set()

        def has_ownership_cycle(entity_id):

            if entity_id in recursion_path:
                return True

            if entity_id in visited:
                return False

            visited.add(entity_id)
            recursion_path.add(entity_id)

            for connected_id in ownership_graph.get(entity_id, []):

                if has_ownership_cycle(connected_id):
                    return True

            recursion_path.remove(entity_id)

            return False

        for entity_id in ownership_graph:

            if has_ownership_cycle(entity_id):

                errors.append(
                    "Circular ownership relationship detected."
                )

                break

    # ------------------------------------------------
    # 7. Validate OWNERSHIP percentages.
    # ------------------------------------------------

    if hierarchy_type == "OWNERSHIP":

        percentage_values = []

        for index, relationship in enumerate(relationships, start=1):

            attributes = relationship.get("attributes", {})

            # Find percentage attributes in this relationship source.
            percentage_attributes = [
                key for key in attributes
                if "percentage" in key.lower()
            ]

            for percentage_column in percentage_attributes:

                percentage = attributes.get(percentage_column)

                if percentage is None:

                    errors.append(
                        f"Relationship record {index}: "
                        "Ownership percentage is missing."
                    )

                    continue

                try:

                    percentage = float(percentage)

                except (ValueError, TypeError):

                    errors.append(
                        f"Relationship record {index}: "
                        "Ownership percentage must be numeric."
                    )

                    continue

                if percentage < 0 or percentage > 100:

                    errors.append(
                        f"Relationship record {index}: "
                        f"Invalid ownership percentage '{percentage}'."
                    )

                    continue

                percentage_values.append(percentage)

        # Check percentage format consistency.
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

    # ------------------------------------------------
    # 8. Prepare final validation report.
    # ------------------------------------------------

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

    # Store root entities and child IDs.
    roots = []
    child_ids = set()

    # Identify relationship direction for each source.
    source_directions = {}

    for relationship in relationships:

        source_name = relationship["relationship_source"]

        from_id = relationship["from_id"]
        to_id = relationship["to_id"]

        from_missing = (
            from_id is None
            or str(from_id).strip().upper() in [
                "", "NULL", "NONE", "NAN", "N/A"
            ]
        )

        to_missing = (
            to_id is None
            or str(to_id).strip().upper() in [
                "", "NULL", "NONE", "NAN", "N/A"
            ]
        )

        # Identify direction using the root record.
        if from_missing and not to_missing:

            source_directions[source_name] = "FROM_PARENT"

        elif to_missing and not from_missing:

            source_directions[source_name] = "TO_PARENT"

    # Connect parent and child entities.
    for relationship in relationships:

        source_name = relationship["relationship_source"]

        from_id = relationship["from_id"]
        to_id = relationship["to_id"]

        from_missing = (
            from_id is None
            or str(from_id).strip().upper() in [
                "", "NULL", "NONE", "NAN", "N/A"
            ]
        )

        to_missing = (
            to_id is None
            or str(to_id).strip().upper() in [
                "", "NULL", "NONE", "NAN", "N/A"
            ]
        )

        # Determine relationship direction.
        direction = source_directions.get(
            source_name,
            "FROM_PARENT"
        )

        # Handle root records.
        if from_missing or to_missing:

            if direction == "TO_PARENT" and not from_missing:

                root_id = str(from_id).strip()

            elif direction == "FROM_PARENT" and not to_missing:

                root_id = str(to_id).strip()

            else:
                continue

            if root_id in nodes and root_id not in roots:
                roots.append(root_id)

            continue

        # Identify parent and child.
        if direction == "TO_PARENT":

            child_id = str(from_id).strip()
            parent_id = str(to_id).strip()

        else:

            parent_id = str(from_id).strip()
            child_id = str(to_id).strip()

        # Skip IDs that do not exist in entity nodes.
        if parent_id not in nodes or child_id not in nodes:
            continue

        # Record entities that have a parent.
        child_ids.add(child_id)

        # Add child to its parent.
        nodes[parent_id]["children"].append({
            "entity_id": child_id,
            "attributes": relationship["attributes"]
        })

    # Identify roots that have no parent.
    for entity_id in nodes:

        if entity_id not in child_ids and entity_id not in roots:

            roots.append(entity_id)

    return {
        "roots": roots,
        "nodes": nodes
    }

# ============================================================
# GROUP HIERARCHY PROCESSING
# ============================================================

def process_group_hierarchy(extracted_data, config):

    entities = extracted_data["entities"]
    relationships = extracted_data["relationships"]

    # Create a node for every entity
    nodes = {}

    for entity in entities:
        entity_id = entity["entity_id"]

        nodes[entity_id] = {
            "entity_id": entity_id,
            "entity_source": entity["entity_source"],
            "source_record": entity["source_record"],
            "members": []
        }

    # Connect related entities into groups
    for relationship in relationships:

        from_id = relationship["from_id"]
        to_id = relationship["to_id"]

        if from_id in nodes and to_id in nodes:

            nodes[from_id]["members"].append(nodes[to_id])

    return nodes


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
        print("COMPLETED")
        print("========================================")

    except Exception as error:

        print("\nERROR:", error)
