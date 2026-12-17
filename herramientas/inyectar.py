import re, io, zipfile, struct, base64, uuid, os
from urllib.parse import quote
def inyectar(tmp, out, QT, M, borrar_nombres=()):
    # ---- Power Query: consultas, conexiones y tablas de consulta ----
    
    cargadas = {q for _, _, _, _, q in QT}
    todas = re.findall(r'shared\s+(#"[^"]+"|[A-Za-z_]\w*)\s*=', M)
    todas = [x.strip('#"') if x.startswith('#') else x for x in todas]
    def entries(name):
        if name in cargadas:
            return f'<Entry Type="IsPrivate" Value="l0" /><Entry Type="ResultType" Value="sTable" /><Entry Type="FillEnabled" Value="l1" /><Entry Type="FillToDataModelEnabled" Value="l0" /><Entry Type="FillObjectType" Value="sTable" /><Entry Type="FillTarget" Value="s{name}" /><Entry Type="FillStatus" Value="sComplete" /><Entry Type="NavigationStepName" Value="sNavigation" />'
        return '<Entry Type="IsPrivate" Value="l0" /><Entry Type="FillEnabled" Value="l0" /><Entry Type="FillToDataModelEnabled" Value="l0" /><Entry Type="FillObjectType" Value="sConnectionOnly" /><Entry Type="FillStatus" Value="sComplete" /><Entry Type="NavigationStepName" Value="sNavigation" />'
    from urllib.parse import quote
    items = '<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item>' + ''.join(
        f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{quote(n)}</ItemPath></ItemLocation><StableEntries>{entries(n)}</StableEntries></Item>' for n in todas)
    metaxml = ('\ufeff<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Items>' + items + '</Items></LocalPackageMetadataFile>').encode('utf-8')
    bz = io.BytesIO()
    with zipfile.ZipFile(bz, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', '\ufeff<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="text/plain" /></Types>')
        z.writestr('Config/Package.xml', '\ufeff<?xml version="1.0" encoding="utf-8"?><Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Version>2.160.1228.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>es-GT</Culture></Package>')
        z.writestr('Formulas/Section1.m', M)
    pkg = bz.getvalue()
    perm = '\ufeff<?xml version="1.0" encoding="utf-8"?><PermissionList xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>'.encode('utf-8')
    empty_zip = b'PK\x05\x06' + b'\x00' * 18
    metablk = struct.pack('<II', 0, len(metaxml)) + metaxml + struct.pack('<I', len(empty_zip)) + empty_zip
    dm = struct.pack('<II', 0, len(pkg)) + pkg + struct.pack('<I', len(perm)) + perm + struct.pack('<I', len(metablk)) + metablk + struct.pack('<I', 0)
    item = ('\ufeff<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">' + base64.b64encode(dm).decode() + '</DataMashup>').encode('utf-16-le')
    
    zin = zipfile.ZipFile(tmp); files = {n: zin.read(n) for n in zin.namelist()}
    ct = files['[Content_Types].xml'].decode()
    wbx = files['xl/workbook.xml'].decode(); wbr = files['xl/_rels/workbook.xml.rels'].decode()
    sheets = re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx)
    rid = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', wbr)); rid.update({b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"', wbr)})
    conns = []; dnames = []
    esc = lambda s: s.replace('&', '&amp;').replace('"', '&quot;').replace('<', '&lt;')
    for k, (sheet, tname, ref, cols, qname) in enumerate(QT, 1):
        # buscar el xml de la tabla
        tf = [n for n in files if n.startswith('xl/tables/') and f'displayName="{tname}"' in files[n].decode()][0]
        tx = files[tf].decode()
        tx = tx.replace('<table ', '<table tableType="queryTable" ', 1)
        def colfix(mm, c=[0]):
            c[0] += 1; i = c[0]
            return mm.group(0).replace('<tableColumn ', f'<tableColumn queryTableFieldId="{i}" ', 1)
        cnt = [0]
        tx = re.sub(r'<tableColumn [^>]*?/?>', lambda mm: (cnt.__setitem__(0, cnt[0] + 1) or mm.group(0).replace('<tableColumn ', f'<tableColumn uniqueName="{cnt[0]}" queryTableFieldId="{cnt[0]}" ', 1)), tx)
        files[tf] = tx.encode()
        qt = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="ExternalData_{k}" connectionId="{k}" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0">'
              f'<queryTableRefresh nextId="{len(cols) + 1}"><queryTableFields count="{len(cols)}">' +
              ''.join(f'<queryTableField id="{i}" name="{esc(c)}" tableColumnId="{i}"/>' for i, c in enumerate(cols, 1)) + '</queryTableFields></queryTableRefresh></queryTable>')
        files[f'xl/queryTables/queryTable{k}.xml'] = qt.encode()
        rel = tf.replace('xl/tables/', 'xl/tables/_rels/') + '.rels'
        files[rel] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" Target="../queryTables/queryTable{k}.xml"/></Relationships>'.encode()
        ct = ct.replace('</Types>', f'<Override PartName="/xl/queryTables/queryTable{k}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>')
        loc = qname if re.fullmatch(r'\w+', qname) else f'&quot;{qname}&quot;'
        conns.append(f'<connection id="{k}" keepAlive="1" name="Query - {esc(qname)}" description="Connection to the \'{esc(qname)}\' query in the workbook." type="5" refreshedVersion="8" background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={loc};Extended Properties=&quot;&quot;" command="SELECT * FROM [{esc(qname)}]"/></connection>')
        si = [i for i, (n, _) in enumerate(sheets) if n == sheet][0]
        a, b = ref.split(':')
        absr = lambda x: '$' + re.match(r'[A-Z]+', x).group(0) + '$' + re.search(r'\d+', x).group(0)
        dnames.append(f'<definedName name="ExternalData_{k}" localSheetId="{si}" hidden="1">\'{sheet}\'!{absr(a)}:{absr(b)}</definedName>')
    files['xl/connections.xml'] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' + ''.join(conns) + '</connections>').encode()
    ct = ct.replace('</Types>', '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/><Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>')
    wbr = wbr.replace('</Relationships>', '<Relationship Id="rIdCn1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections" Target="connections.xml"/><Relationship Id="rIdCx1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>')
    if '<definedNames>' in wbx: wbx = wbx.replace('<definedNames>', '<definedNames>' + ''.join(dnames))
    else: wbx = wbx.replace('</sheets>', '</sheets><definedNames>' + ''.join(dnames) + '</definedNames>')
    files['xl/workbook.xml'] = wbx.encode(); files['xl/_rels/workbook.xml.rels'] = wbr.encode(); files['[Content_Types].xml'] = ct.encode()
    gid = '{' + str(uuid.uuid4()).upper() + '}'
    files['customXml/item1.xml'] = item
    files['customXml/itemProps1.xml'] = f'<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="{gid}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.microsoft.com/DataMashup"/></ds:schemaRefs></ds:datastoreItem>'.encode()
    files['customXml/_rels/item1.xml.rels'] = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>'
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in ['[Content_Types].xml'] + [n for n in files if n != '[Content_Types].xml']: z.writestr(n, files[n])
    os.remove(tmp)
    return files
    