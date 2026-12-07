import zipfile
import xml.etree.ElementTree as ET
import re

def parse_xlsx(filepath):
    try:
        z = zipfile.ZipFile(filepath, 'r')
    except Exception as e:
        print(f"Failed to open zip: {e}")
        return

    # Parse Shared Strings
    strings = []
    try:
        with z.open('xl/sharedStrings.xml') as f:
            tree = ET.parse(f)
            root = tree.getroot()
            # Namespace
            ns = {'ns': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            
            for si in root.findall('ns:si', ns):
                # Text can be in <t> or <r><t>
                text_parts = []
                # Direct t
                t = si.find('ns:t', ns)
                if t is not None and t.text:
                    text_parts.append(t.text)
                
                # Rich text runs
                for r in si.findall('ns:r', ns):
                    rt = r.find('ns:t', ns)
                    if rt is not None and rt.text:
                        text_parts.append(rt.text)
                
                strings.append("".join(text_parts))
                
    except Exception as e:
        print(f"Error reading sharedStrings: {e}")
        # Proceeding? Without strings we can't do much.
        return

    # print(f"Found {len(strings)} shared strings.")

    # Parse Sheet 1
    try:
        with z.open('xl/worksheets/sheet1.xml') as f:
            tree = ET.parse(f)
            root = tree.getroot()
            ns = {'ns': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            
            sheetData = root.find('ns:sheetData', ns)
            if sheetData is None:
                print("No sheetData found")
                return

            for row in sheetData.findall('ns:row', ns):
                col_a_val = ""
                col_c_val = ""
                
                for c in row.findall('ns:c', ns):
                    r_attr = c.get('r') # A1, B1...
                    t_attr = c.get('t') # s, str, etc
                    
                    val = ""
                    v_tag = c.find('ns:v', ns)
                    
                    if v_tag is not None and v_tag.text:
                        if t_attr == 's':
                            idx = int(v_tag.text)
                            if idx < len(strings):
                                val = strings[idx]
                            else:
                                val = f"[MISSING_STRING_{idx}]"
                        else:
                            val = v_tag.text
                    # elif t_attr == 'inlineStr' ... (rare but possible)

                    # Determine Column
                    # r_attr is like "A1", "AA10"
                    match = re.match(r"([A-Z]+)(\d+)", r_attr)
                    if match:
                        col_letter = match.group(1)
                        if col_letter == 'A':
                            col_a_val = val
                        elif col_letter == 'C':
                            col_c_val = val
                
                # Only print if we have something interesting
                if col_a_val or col_c_val:
                    # Clean up newlines for display
                    a_clean = col_a_val.replace('\n', ' ')
                    c_clean = col_c_val.replace('\n', ' ')
                    print(f"{a_clean} | {c_clean}")

    except Exception as e:
        print(f"Error reading sheet1: {e}")

parse_xlsx('/Users/arcturus/Desktop/Mouthwashing Archive/マウスウォッシング.xlsx')
