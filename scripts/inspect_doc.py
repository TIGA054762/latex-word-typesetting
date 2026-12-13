"""Show body block numbers, previews and equation counts without writing any files."""
import hashlib,sys,zipfile
from pathlib import Path
from lxml import etree as E
p=Path(sys.argv[1])
print("source_sha256",hashlib.sha256(p.read_bytes()).hexdigest())
with zipfile.ZipFile(p) as z:
    body=E.fromstring(z.read('word/document.xml'))[0]
    for i,e in enumerate(body):
        print(i,E.QName(e).localname,len(e.findall('.//{*}oMath')),''.join(n.text or '' for n in e.iterfind('.//{*}t'))[:55])
