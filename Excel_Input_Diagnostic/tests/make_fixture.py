from pathlib import Path
from openpyxl import Workbook
root=Path(__file__).parent/'fixtures';root.mkdir(exist_ok=True)
w=Workbook();s=w.active;s.title='Checklist';s.append(['STT','Item','Design','Unit','Rule','Result','Note'])
for i in range(1,8):s.append([i,'Synthetic item '+str(i),i*10,'mm','Example',f'=C{i+1}*2','Public fake data'])
w.save(root/'synthetic.xlsx')
(root/'synthetic.csv').write_text('Item,Value\nSynthetic,42\n',encoding='utf-8-sig')
