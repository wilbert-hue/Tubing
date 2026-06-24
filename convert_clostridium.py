"""
Convert C. difficile Excel dataset to value.json, volume.json, and segmentation_analysis.json.

Excel structure (rows starting at row 19):
  indent 0: Geography (U.S., Northeast, Southeast, Midwest, Southwest, West)
  indent 1: Segment type (By Product / Assay Format, etc.) - has total year data (SKIPPED to avoid double-counting)
  indent 2: Sub-segment (leaf or parent with children)
  indent 3: Leaf sub-segment under parent

Output JSON structure (per the json-processor.ts expectations):
{
  "U.S.": {
    "By Product / Assay Format": {
      "Assay Kits and Reagents": {
        "2021": 160.33,  // parent total (has children below)
        "Combined GDH + Toxin A/B Rapid Tests": {"2021": 19.09, ...},
        ...
      },
      "Instruments (...)": {"2021": 69.10, ...}
    },
    "By Testing Technology": {...},
    "By Testing Setting / Clinical Location": {...},
    "By Region": {
      "Northeast": {"2021": 41.58, ...},
      ...
    }
  },
  "Northeast": {
    "By Product / Assay Format": {...},
    "By Testing Technology": {...},
    "By Testing Setting / Clinical Location": {...}
  },
  ...
}
"""
import json
import openpyxl

EXCEL_FILE = 'Copy of 287 Dataset-U.S. Clostridium Difficile Testing Market.xlsx'
YEARS = list(range(2021, 2034))  # 2021-2033
DATA_START_ROW = 19  # First data row (after header at row 18)


def read_sheet(sheet_name):
    """Read the given sheet and return a list of rows with hierarchy info."""
    wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws = wb[sheet_name]

    rows = []
    for row_idx in range(DATA_START_ROW, ws.max_row + 1):
        label = ws.cell(row=row_idx, column=1).value
        if label is None:
            continue

        cell = ws.cell(row=row_idx, column=1)
        indent = int(cell.alignment.indent) if cell.alignment and cell.alignment.indent else 0

        # Read year data (columns 2-14 for 2021-2033)
        year_data = {}
        has_data = False
        for i, year in enumerate(YEARS):
            val = ws.cell(row=row_idx, column=2 + i).value
            if val is not None:
                year_data[str(year)] = round(float(val), 2)
                has_data = True
            else:
                year_data[str(year)] = 0.0

        label = label.strip() if isinstance(label, str) else str(label)

        rows.append({
            'row_idx': row_idx,
            'label': label,
            'indent': indent,
            'year_data': year_data if has_data else None,
        })

    wb.close()
    return rows


def build_json(rows):
    """
    Build the nested JSON from the hierarchical data.

    Rules:
    - indent=0: Geography key (no data in JSON, just a container)
    - indent=1: Segment type key (SKIP year data to avoid double-counting)
    - indent=2: Sub-segment (if has indent=3 children: include year data + children; else: leaf with year data)
    - indent=3: Leaf sub-segment (year data only)
    """
    result = {}

    # First pass: find which indent=2 items have indent=3 children
    sub_seg_has_children = set()
    current_geo = None
    current_seg = None
    for i, row in enumerate(rows):
        if row['indent'] == 0:
            current_geo = row['label']
            current_seg = None
        elif row['indent'] == 1:
            current_seg = row['label']
        elif row['indent'] == 2:
            current_sub = row['label']
            # Look ahead for indent=3 children
            for j in range(i + 1, len(rows)):
                if rows[j]['indent'] == 3:
                    sub_seg_has_children.add((current_geo, current_seg, current_sub))
                    break
                elif rows[j]['indent'] <= 2:
                    break

    # Second pass: build the JSON
    current_geo = None
    current_seg_type = None
    current_sub_seg = None

    for row in rows:
        label = row['label']
        indent = row['indent']
        year_data = row['year_data']

        if indent == 0:
            current_geo = label
            current_seg_type = None
            current_sub_seg = None
            if current_geo not in result:
                result[current_geo] = {}
            continue

        if current_geo is None:
            continue

        if indent == 1:
            # Segment type - create container, skip year data
            current_seg_type = label
            current_sub_seg = None
            if current_seg_type not in result[current_geo]:
                result[current_geo][current_seg_type] = {}
            continue

        if current_seg_type is None:
            continue

        geo_data = result[current_geo][current_seg_type]

        if indent == 2:
            current_sub_seg = label
            if year_data is None:
                continue

            has_children = (current_geo, current_seg_type, label) in sub_seg_has_children

            if has_children:
                # Parent node: include year data alongside children
                if label not in geo_data:
                    geo_data[label] = {}
                for year_key, year_val in year_data.items():
                    geo_data[label][year_key] = year_val
            else:
                # Leaf node: just year data
                geo_data[label] = year_data

        elif indent == 3:
            if current_sub_seg is None or year_data is None:
                continue
            if current_sub_seg not in geo_data:
                geo_data[current_sub_seg] = {}
            geo_data[current_sub_seg][label] = year_data

    return result


def build_segmentation_analysis(value_json):
    """
    Build the segmentation_analysis.json (structure only, no year data).
    This tells the dashboard about the hierarchy without numeric values.
    """
    def strip_year_data(node):
        """Remove year data keys, keeping only child object keys."""
        if not isinstance(node, dict):
            return {}
        result = {}
        for key, val in node.items():
            if str(key).isdigit() or key in ('CAGR', '_aggregated', '_level'):
                continue
            if isinstance(val, dict):
                result[key] = strip_year_data(val)
            else:
                result[key] = {}
        return result

    segmentation = {}
    for geo, geo_data in value_json.items():
        segmentation[geo] = {}
        for seg_type, seg_data in geo_data.items():
            segmentation[geo][seg_type] = strip_year_data(seg_data)

    return segmentation


def verify_no_double_counting(value_json):
    """Check that leaf children sum to parent totals (no double counting)."""
    print("\n=== Verification: No Double Counting ===")

    us_product = value_json.get('U.S.', {}).get('By Product / Assay Format', {})
    akr = us_product.get('Assay Kits and Reagents', {})
    parent_2021 = akr.get('2021', 'MISSING')
    children = {k: v for k, v in akr.items() if not str(k).isdigit()}
    child_sum = sum(v.get('2021', 0) for v in children.values() if isinstance(v, dict))
    print(f"\nU.S. > By Product / Assay Format > Assay Kits and Reagents:")
    print(f"  Parent 2021: {parent_2021}")
    print(f"  Children: {list(children.keys())}")
    print(f"  Children sum 2021: {child_sum:.2f}")
    print(f"  Match: {'✓' if abs(parent_2021 - child_sum) < 0.5 else '✗ MISMATCH'}")

    us_region = value_json.get('U.S.', {}).get('By Region', {})
    region_sum = sum(v.get('2021', 0) for v in us_region.values() if isinstance(v, dict))
    print(f"\nU.S. > By Region 2021 sum: {region_sum:.2f}")
    print(f"U.S. > By Product / Assay Format total 2021: {list(value_json.get('U.S.', {}).get('By Product / Assay Format', {}).values())[0].get('2021', 0) if value_json.get('U.S.', {}).get('By Product / Assay Format') else 'N/A'}")


def main():
    print("Reading Value sheet...")
    value_rows = read_sheet('Value')
    print(f"  Found {len(value_rows)} rows")

    geos = [r['label'] for r in value_rows if r['indent'] == 0]
    print(f"  Geographies: {geos}")

    print("\nBuilding value JSON...")
    value_json = build_json(value_rows)
    for geo in value_json:
        seg_types = list(value_json[geo].keys())
        print(f"  {geo}: {seg_types}")

    print("\nWriting value.json...")
    with open('public/data/value.json', 'w') as f:
        json.dump(value_json, f, indent=2)
    print("  Done!")

    print("\nReading Volume sheet...")
    volume_rows = read_sheet('Volume')
    print(f"  Found {len(volume_rows)} rows")

    print("\nBuilding volume JSON...")
    volume_json = build_json(volume_rows)
    print("\nWriting volume.json...")
    with open('public/data/volume.json', 'w') as f:
        json.dump(volume_json, f, indent=2)
    print("  Done!")

    print("\nBuilding segmentation_analysis.json...")
    seg_json = build_segmentation_analysis(value_json)
    with open('public/data/segmentation_analysis.json', 'w') as f:
        json.dump(seg_json, f, indent=2)
    print("  Done!")

    verify_no_double_counting(value_json)

    print("\n=== Summary ===")
    for geo in value_json:
        for seg_type in value_json[geo]:
            items = list(value_json[geo][seg_type].keys())
            print(f"  {geo} > {seg_type}: {[str(i)[:40] for i in items if not str(i).isdigit()]}")

    print("\nConversion complete!")


if __name__ == '__main__':
    main()
