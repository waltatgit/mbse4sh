from pathlib import Path
from openpyxl import Workbook
root = Path(__file__).parent
files = {
 'Organization': [
  ['Organization_ID','organization_name','organization_type','organization_country','organization_parent_organization'],
  ['ORG-003','Engineering Directorate','Government','USA','ORG-002'],
  ['ORG-001','NASA','Government','USA',None],
  ['ORG-005','Kennedy Space Center','Government','USA','ORG-001'],
  ['ORG-004','Flight Systems Division','Government','USA','ORG-003'],
  ['ORG-002','Johnson Space Center','Government','USA','ORG-001']],
 'GFI': [
  ['GFI_ID','gfi_name','gfi_received_date','gfi_organization_owner'],
  ['GFI-001','Technical Report','2026-01-10','ORG-003'],
  ['GFI-002','Design Specification','2026-02-15','ORG-005']]
}
for name, rows in files.items():
    wb = Workbook(); sheet = wb.active
    for row in rows: sheet.append(row)
    wb.save(root / (name + '.xlsx'))
