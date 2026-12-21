from pathlib import Path
from openpyxl import Workbook
base=Path(__file__).parent/'examples'
data={
'Organization':[['Organization_ID','organization_name','organization_type','organization_country'],['ORG-001','NASA','Government','USA'],['ORG-002','ESA','Government','France']],
'GFI':[['GFI_ID','gfi_name','gfi_received_date','gfi_organization_owner'],['GFI-001','Technical Report','2026-01-10','ORG-001'],['GFI-002','Design Specification','2026-01-15','ORG-002'],['GFI-003','Test Report','2026-02-01','ORG-001']],
'Project':[['Project_ID','project_name','project_organization'],['PRJ-001','Example Project','ORG-001']]}
for name,rows in data.items():
    wb=Workbook(); ws=wb.active
    for row in rows: ws.append(row)
    wb.save(base/f'{name}.xlsx')
