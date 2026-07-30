import zipfile
import xml.etree.ElementTree as ET
import re

def get_shared_strings(z):
    for name in z.namelist():
        if name.endswith('sharedStrings.xml'):
            tree = ET.parse(z.open(name))
            root = tree.getroot()
            ns = {'ns': root.tag.split('}')[0].strip('{')} if '}' in root.tag else {}
            strings = []
            for t in root.findall('.//ns:t', ns) if ns else root.findall('.//t'):
                strings.append(t.text)
            return strings
    return []

def print_cursos_lm(z, strings):
    for name in z.namelist():
        if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
            tree = ET.parse(z.open(name))
            root = tree.getroot()
            ns = {'ns': root.tag.split('}')[0].strip('{')} if '}' in root.tag else {}
            for row in root.findall('.//ns:row', ns) if ns else root.findall('.//row'):
                cells = row.findall('ns:c', ns) if ns else row.findall('c')
                is_curso = False
                vals = []
                for c in cells:
                    v_node = c.find('ns:v', ns) if ns else c.find('v')
                    if v_node is not None:
                        val = v_node.text
                        if c.get('t') == 's':
                            val = strings[int(val)] if val.isdigit() and int(val) < len(strings) else val
                        vals.append(val)
                        if val and 'CURSOS [LM]' in str(val).upper():
                            is_curso = True
                if is_curso:
                    print(f"Row {row.get('r')}: {vals}")

try:
    with zipfile.ZipFile('Banco_De_Dados_Dash.xlsx', 'r') as z:
        strings = get_shared_strings(z)
        print_cursos_lm(z, strings)
except Exception as e:
    print(e)
