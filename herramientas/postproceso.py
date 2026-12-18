import sys, zipfile, re
src, dst = sys.argv[1], sys.argv[2]
zin = zipfile.ZipFile(src); zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
wbx = zin.read('xl/workbook.xml').decode()
rels = zin.read('xl/_rels/workbook.xml.rels').decode()
rid2file = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="/?(?:xl/)?([^"]+)"', rels)}
rid2file.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship[^>]*Target="/?(?:xl/)?([^"]+)"[^>]*Id="([^"]+)"', rels)})
flash = set()
for m in re.finditer(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx):
    if m.group(1).startswith('Flash '): flash.add('xl/' + rid2file[m.group(2)])
n = 0
for it in zin.infolist():
    data = zin.read(it.filename)
    if it.filename in flash:
        s = data.decode()
        def fix(m):
            r = int(m.group(1))
            if 28 <= r <= 42:
                t = re.sub(r'\s(ht|customHeight)="[^"]*"', '', m.group(0)); return t
            return m.group(0)
        s = re.sub(r'<row r="(\d+)"[^>]*>', fix, s); data = s.encode(); n += 1
    elif it.filename.startswith('xl/charts/chart'):
        s = data.decode(); s = s.replace('formatCode="0;;;"/>', 'formatCode="0;;;" sourceLinked="0"/>'); data = s.encode()
    elif it.filename == 'docProps/core.xml':
        s = data.decode(); s = re.sub(r'<cp:lastModifiedBy>.*?</cp:lastModifiedBy>', '<cp:lastModifiedBy>DSSO Ventanas</cp:lastModifiedBy>', s)
        s = s.replace('>openpyxl</dc:creator>', '>DSSO Ventanas</dc:creator>'); data = s.encode()
    zout.writestr(it, data)
zout.close(); print('fichas ajustadas:', n)
