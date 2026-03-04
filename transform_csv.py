
import csv
import sys
import logging
import json
import os
import tempfile
from collections import defaultdict

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.StreamHandler(sys.stdout)
    ]
)
logger = logging.getLogger(__name__)

# Define Tag to Metafield Mappings
tag_mappings = {
    'Collection': 'filter_collection',
    'Material': 'filter_material',
    'Style': 'filter_style',
    'frame_shape': 'filter_frame_shape',
    'product_type': 'filter_product_type',
    'shop_by_age': 'filter_shop_by_age',
    'heel_height': 'filter_heel_height',
    'Print': 'filter_print',
    'Feature': 'filter_feature',
    'responsibly_made': 'filter_responsibly_made',
    'Responsibly_made': 'filter_responsibly_made',
    'Gender': 'filter_gender',
    'Product_type': 'filter_product_type',
    'Product Type': 'filter_product_type',
    'frame_style': 'filter_frame_shape',
    'Stylee': 'filter_style',
    'shop_by': 'filter_product_type',
    'Filter: Responsibly Made': 'filter_responsibly_made',
    'Filter: Shop By': 'filter_shop_by',
    'shop_by': 'filter_shop_by'
}

# Define new columns to handle
metafield_definitions = {
    'filter_collection': 'list.single_line_text_field',
    'filter_material': 'list.single_line_text_field',
    'filter_style': 'list.single_line_text_field',
    'filter_frame_shape': 'list.single_line_text_field',
    'filter_product_type': 'list.single_line_text_field',
    'filter_shop_by_age': 'list.single_line_text_field',
    'filter_heel_height': 'list.single_line_text_field',
    'filter_print': 'list.single_line_text_field',
    'filter_feature': 'list.single_line_text_field',
    'filter_gender': 'list.single_line_text_field',
    'filter_responsibly_made': 'list.single_line_text_field',
    'filter_shop_by': 'list.single_line_text_field',
}

def convert_xlsx_to_csv(xlsx_path):
    """Convert an .xlsx file to a temporary .csv file and return the csv path."""
    if not HAS_OPENPYXL:
        logger.error("openpyxl is required to read .xlsx files. Install it with: pip install openpyxl")
        sys.exit(1)

    logger.info(f"Converting {xlsx_path} from XLSX to CSV...")
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active

    tmp_fd, tmp_path = tempfile.mkstemp(suffix='.csv')
    with os.fdopen(tmp_fd, 'w', encoding='utf-8', newline='') as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            writer.writerow([cell if cell is not None else '' for cell in row])

    wb.close()
    logger.info(f"XLSX converted to temporary CSV: {tmp_path}")
    return tmp_path

def clean_tag_value(value):
    """Clean and normalize tag values"""
    return value.strip()

def format_list_field(values):
    """Format list for Shopify CSV import (JSON array string)"""
    if not values:
        return ''
    # Remove duplicates and sort
    unique_values = sorted(list(set(values)))
    return json.dumps(unique_values)

def process_product_group(handle, rows):
    """
    Process a group of rows belonging to the same product (Handle).
    Returns the processed rows with updated metafields.
    """
    
    # 1. Identify the 'Parent' row (usually the one with Title or Tags)
    # We will aggregate tags from all rows just in case, but usually they are on the first row.
    parent_row = rows[0]
    
    # Initialize data containers
    extracted_data = {k: set() for k in metafield_definitions.keys() if 'list' in metafield_definitions[k]}
    
    # 2. Extract Data from Tags (Product Level)
    # Tags might only be on the first row, but check all just in case
    all_tags = set()
    for row in rows:
        tags_str = row.get('Tags', '')
        if tags_str:
            for tag in tags_str.split(','):
                all_tags.add(tag.strip())
                
    for tag in all_tags:
        if ':' in tag:
            prefix, value = tag.split(':', 1)
            prefix = prefix.strip()
            value = value.strip()
            
            if prefix in tag_mappings:
                metafield_key = tag_mappings[prefix]
                extracted_data[metafield_key].add(value)
            # Add explicit support for 'Filter: Responsibly Made' and 'Filter: Shop By' tags
            if prefix == 'Filter' and value.strip() in ['Responsibly Made', 'Shop By']:
                if value.strip() == 'Responsibly Made':
                    extracted_data['filter_responsibly_made'].add('Yes')
                elif value.strip() == 'Shop By':
                    extracted_data['filter_shop_by'].add('Yes')
    
    # 3. Extract Data from Existing Metafields (e.g. Color, Gender)
    # Look at the parent row primarily

    cql_gender = parent_row.get('Metafield: cql.gender [single_line_text_field]', '')
    if cql_gender:
        extracted_data['filter_gender'].add(cql_gender.strip())

    # 4. Determine Final Values
    final_values = {}
    
    # Formats lists
    for key, values in extracted_data.items():
        if values:
            final_values[f'Metafield: custom.{key} [{metafield_definitions[key]}]'] = format_list_field(list(values))
        else:
             final_values[f'Metafield: custom.{key} [{metafield_definitions[key]}]'] = '' # explicit empty?


    # 5. Apply to All Rows
    # We update every row for this product to ensure the metadata is consistent
    updated_rows = []
    for row in rows:
        # Handle column renames in data
        if 'Variant Metafield: harmonized_system_code [string]' in row:
            row['Variant HS Code'] = row.pop('Variant Metafield: harmonized_system_code [string]')
        
        row.update(final_values)
        updated_rows.append(row)
        
    return updated_rows

def main():
    if len(sys.argv) != 3:
        print("Usage: python3 transform_csv.py <input_file> <output_file>")
        sys.exit(1)

    input_path = sys.argv[1]
    output_path = sys.argv[2]

    # Auto-convert .xlsx to .csv
    tmp_csv_path = None
    if input_path.lower().endswith('.xlsx'):
        tmp_csv_path = convert_xlsx_to_csv(input_path)
        input_path = tmp_csv_path

    logger.info(f"Reading from {input_path}")
    
    # 1. Read all rows and group by Handle
    product_groups = defaultdict(list)
    fieldnames = []
    
    try:
        with open(input_path, 'r', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            fieldnames = reader.fieldnames
            for row in reader:
                handle = row.get('Handle')
                if handle:
                    product_groups[handle].append(row)
    except Exception as e:
        logger.error(f"Failed to read input file: {e}")
        return

    logger.info(f"Found {len(product_groups)} products.")

    # 2. Prepare Output Columns
    # Identify new columns to add
    new_columns = [f'Metafield: custom.{k} [{v}]' for k, v in metafield_definitions.items()]
    
    # Handle column renames in header
    col_rename_map = {
        'Variant Metafield: harmonized_system_code [string]': 'Variant HS Code'
    }
    
    updated_fieldnames = []
    for col in fieldnames:
        if col in col_rename_map:
            updated_fieldnames.append(col_rename_map[col])
        else:
            updated_fieldnames.append(col)

    # Filter out columns that might already exist to avoid duplication
    final_new_columns = [col for col in new_columns if col not in updated_fieldnames]
    output_fieldnames = updated_fieldnames + final_new_columns
    
    logger.info(f"Adding {len(final_new_columns)} new metafield columns.")

    # 3. Process and Write
    total_rows = 0
    with open(output_path, 'w', encoding='utf-8', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=output_fieldnames)
        writer.writeheader()
        
        for handle, rows in product_groups.items():
            processed_rows = process_product_group(handle, rows)
            writer.writerows(processed_rows)
            total_rows += len(processed_rows)
            
            if total_rows % 1000 == 0:
                logger.info(f"Written {total_rows} rows...")

    logger.info("Transformation complete!")
    logger.info(f"Total rows processed: {total_rows}")
    logger.info(f"Output saved to {output_path}")

    # Clean up temporary file if we converted from xlsx
    if tmp_csv_path and os.path.exists(tmp_csv_path):
        os.remove(tmp_csv_path)
        logger.info("Cleaned up temporary CSV file.")

if __name__ == "__main__":
    main()
