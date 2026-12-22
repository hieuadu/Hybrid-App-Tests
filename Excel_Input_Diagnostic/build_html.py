from pathlib import Path
import base64,sys,json,hashlib
root=Path(__file__).resolve().parent
out=Path(sys.argv[2])
template=(root/'web/index.html').read_text(encoding='utf8')
sample=(root/'tests/fixtures/synthetic.xlsx').read_bytes()
for marker,value in {
'SAMPLE':base64.b64encode(sample).decode(),
'META':json.dumps({'length':len(sample),'sha256':hashlib.sha256(sample).hexdigest()}),
'EXCELJS':(root/'vendor/exceljs.min.js').read_text(encoding='utf8'),
'EXCEL':(root/'web/excel.js').read_text(encoding='utf8'),
'APP':(root/'web/app.js').read_text(encoding='utf8')
}.items():
    assert template.count('<!--'+marker+'-->')==1
    template=template.replace('<!--'+marker+'-->',value.replace('</script','<\\/script'))
out.parent.mkdir(parents=True,exist_ok=True);out.write_text(template,encoding='utf8');print(out,len(template.encode('utf8')),'bytes')
