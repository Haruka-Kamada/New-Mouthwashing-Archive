import zipfile
import xml.etree.ElementTree as ET
import json
import os

def extract_to_json(filepath, output_path):
    z = zipfile.ZipFile(filepath, 'r')
    
    # 1. Load Shared Strings
    strings = []
    try:
        with z.open('xl/sharedStrings.xml') as f:
            tree = ET.parse(f)
            for elem in tree.iter():
                elem.tag = elem.tag.split('}')[-1]
            root = tree.getroot()
            for si in root.findall('si'):
                parts = []
                for t in si.iter('t'):
                    if t.text: parts.append(t.text)
                strings.append("".join(parts))
    except Exception as e:
        print(f"Error reading shared strings: {e}")
        return

    # 2. Parse Sheet 1
    relationships = []
    try:
        with z.open('xl/worksheets/sheet1.xml') as f:
            tree = ET.parse(f)
            for elem in tree.iter():
                elem.tag = elem.tag.split('}')[-1]
            root = tree.getroot()
            sheetData = root.find('sheetData')
            
            headers = [] # Mapping columns to some identifier if needed
            
            # Map of character names to their rows
            data = {}
            
            for row in sheetData.findall('row'):
                r_idx = int(row.get('r'))
                # We saw characters in rows 10 to 14
                if 10 <= r_idx <= 14:
                    char_name = ""
                    row_data = []
                    for c in row.findall('c'):
                        coord = c.get('r')
                        col_letter = "".join([x for x in coord if x.isalpha()])
                        t_attr = c.get('t')
                        v_tag = c.find('v')
                        val = ""
                        if v_tag is not None:
                            val = v_tag.text
                            if t_attr == 's' and val.isdigit():
                                idx = int(val)
                                if idx < len(strings):
                                    val = strings[idx]
                        
                        if col_letter == 'A':
                            char_name = val.strip()
                        else:
                            # Other columns contain relationship info
                            if val.strip():
                                row_data.append({
                                    "col": col_letter,
                                    "content": val.strip()
                                })
                    
                    if char_name:
                        data[char_name] = row_data

            # 3. Structure the data for the chart
            # We need Target -> Quote mapping
            # Based on debug output, columns C onwards contain "Name -> Quote"
            structured_data = {}
            for source, contents in data.items():
                source_relationships = []
                for entry in contents:
                    text = entry['content']
                    # Pattern: "Target -> Quote"
                    if "→" in text:
                        parts = text.split("→", 1)
                        target = parts[0].strip()
                        quote = parts[1].strip()
                        source_relationships.append({
                            "target": target,
                            "quote": quote
                        })
                    elif "→" not in text and len(text) > 5:
                        # Fallback or special notes
                        source_relationships.append({
                            "note": text
                        })
                structured_data[source] = source_relationships

            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(structured_data, f, ensure_ascii=False, indent=2)
            
            print(f"Successfully extracted data to {output_path}")

    except Exception as e:
        print(f"Error reading worksheet: {e}")

if __name__ == "__main__":
    excel_file = '/Users/arcturus/Desktop/Mouthwashing Archive/マウスウォッシング.xlsx'
    json_file = '/Users/arcturus/Desktop/Mouthwashing Archive/data.json'
    extract_to_json(excel_file, json_file)
