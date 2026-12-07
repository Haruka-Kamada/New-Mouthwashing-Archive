import zipfile
import xml.etree.ElementTree as ET

def debug_xlsx(filepath):
    z = zipfile.ZipFile(filepath, 'r')
    
    # Load Strings
    strings = []
    try:
        with z.open('xl/sharedStrings.xml') as f:
            tree = ET.parse(f)
            # Remove namespace for easier processing
            for elem in tree.iter():
                elem.tag = elem.tag.split('}')[-1]
            root = tree.getroot()
            for si in root.findall('si'):
                parts = []
                for t in si.iter('t'):
                    if t.text: parts.append(t.text)
                strings.append("".join(parts))
    except:
        pass
    
    # Debug Sheet
    with z.open('xl/worksheets/sheet1.xml') as f:
        tree = ET.parse(f)
        # Remove namespaces
        for elem in tree.iter():
            elem.tag = elem.tag.split('}')[-1]
        
        root = tree.getroot()
        sheetData = root.find('sheetData')
        
        for row in sheetData.findall('row'):
            r_idx = row.get('r')
            cells = []
            for c in row.findall('c'):
                coord = c.get('r')
                t_attr = c.get('t')
                v_tag = c.find('v')
                val = ""
                if v_tag is not None:
                   val = v_tag.text
                   if t_attr == 's' and val.isdigit():
                       idx = int(val)
                       if idx < len(strings):
                           val = strings[idx]
                cells.append(f"{coord}={val}")
            
            print(f"Row {r_idx}: " + ", ".join(cells))
            if int(r_idx) > 50: break # Only first 50 rows

debug_xlsx('/Users/arcturus/Desktop/Mouthwashing Archive/マウスウォッシング.xlsx')
