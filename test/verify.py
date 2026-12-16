"""Check generated XML and CSV independently using the Python standard library."""
import csv
from decimal import Decimal
from pathlib import Path
import xml.etree.ElementTree as ET

root = ET.parse('out/demo-4df.xml').getroot()
assert root.tag == 'Demo4DF' and root.get('filing') == 'false'
with Path('out/demo-register.csv').open(encoding='utf-8-sig', newline='') as file:
    header, *rows, total = csv.reader(file, delimiter=';')
assert len(rows) == len(root.findall('Row')) == 6
for row, element in zip(rows, root.findall('Row')):
    assert [row[0], row[1], row[4]] == [element.get(k) for k in ('party', 'code', 'sources')]
for index, key, expected in [(2, 'accrued', '43850.50'), (3, 'paid', '43600.75')]:
    amounts = [Decimal(row[index].replace(',', '.')) for row in rows]
    assert amounts == [Decimal(e.get(key)) for e in root.findall('Row')]
    assert sum(amounts) == Decimal(expected) == Decimal(root.find('Total').get(key))
    assert sum(amounts) == Decimal(total[index].replace(',', '.'))
print('XML and CSV verified')
