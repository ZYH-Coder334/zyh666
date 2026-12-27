#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""清除 AI 指纹：
docx —— 删除 AILabel 水印段落 / docProps/thumbnail.jpeg / customXml 部件及其关系
xlsx —— workbook.xml 去掉 fullCalcOnLoad、calcId 124519→191029、补 defaultThemeVersion
"""
import io
import os
import re
import zipfile

TASKS = [
    ('1673', '/workspace/高经济价值第八期_会员储值合规审计/会员储值合规审计_v1_附件', '会员储值合规审计'),
    ('1676', '/workspace/高经济价值第八期_项目工时利润审计/咨询项目工时利润审计_v1_附件', '咨询项目工时利润审计'),
    ('1679', '/workspace/高经济价值第八期_合伙人分润审计/合伙人分润审计_v1_附件', '合伙人分润审计'),
    ('1680', '/workspace/高经济价值第八期_数据合规审计/数据合规审计_v1_附件', '数据合规审计'),
]

DROP_IN_DOCX = {'docProps/thumbnail.jpeg', 'customXml/item1.xml',
                'customXml/_rels/item1.xml.rels', 'customXml/itemProps1.xml'}


def patch_xlsx(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    out = []
    changed = False
    for info, blob in items:
        if info.filename == 'xl/workbook.xml':
            t = blob.decode('utf-8')
            t0 = t
            t = t.replace(' fullCalcOnLoad="1"', '')
            t = t.replace('calcId="124519"', 'calcId="191029"')
            if '<workbookPr/>' in t:
                t = t.replace('<workbookPr/>', '<workbookPr defaultThemeVersion="124226"/>')
            if t != t0:
                changed = True
            blob = t.encode('utf-8')
        out.append((info, blob))
    if not changed:
        return data, False
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for info, blob in out:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            z.writestr(zi, blob)
    return buf.getvalue(), True


def patch_docx(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    out = []
    removed = []
    for info, blob in items:
        n = info.filename
        if n in DROP_IN_DOCX:
            removed.append(n)
            continue
        if n == 'word/document.xml':
            t = blob.decode('utf-8')
            # 删除含 AILabel 的整段
            t = re.sub(r'<w:p\b[^>]*>(?:(?!</w:p>).)*?AILabel(?:(?!</w:p>).)*?</w:p>', '', t, flags=re.S)
            # 兜底：残留 drawing 块
            t = re.sub(r'<w:drawing>(?:(?!</w:drawing>).)*?AILabel(?:(?!</w:drawing>).)*?</w:drawing>', '', t, flags=re.S)
            blob = t.encode('utf-8')
        elif n == '_rels/.rels':
            t = blob.decode('utf-8')
            t = re.sub(r'<Relationship[^>]*thumbnail\.jpeg[^>]*/>', '', t)
            blob = t.encode('utf-8')
        elif n == 'word/_rels/document.xml.rels':
            t = blob.decode('utf-8')
            t = re.sub(r'<Relationship[^>]*Target="\.\./customXml/[^"]*"[^>]*/>', '', t)
            blob = t.encode('utf-8')
        elif n == '[Content_Types].xml':
            t = blob.decode('utf-8')
            t = re.sub(r'<Override[^>]*PartName="/customXml/[^"]*"[^>]*/>', '', t)
            blob = t.encode('utf-8')
        out.append((info, blob))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for info, blob in out:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            z.writestr(zi, blob)
    return buf.getvalue(), removed


def rewrite_zip(path, transform):
    """transform(name, data) -> data"""
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for info, blob in items:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            z.writestr(zi, transform(info.filename, blob))
    data = buf.getvalue()
    with open(path, 'wb') as f:
        f.write(data)
    st = os.stat(path)
    os.utime(path, (st.st_atime, st.st_mtime))


stats = []
for tag, d, base in TASKS:
    docx = f'{d}/{base}_v1_题目.docx'
    with open(docx, 'rb') as f:
        blob, removed = patch_docx(f.read())
    with open(docx, 'wb') as f:
        f.write(blob)
    n_x = 0
    for fn in sorted(os.listdir(d)):
        if not fn.endswith(('.zip', '.rar')):
            continue
        p = os.path.join(d, fn)
        cnt = [0]

        def tr(name, data):
            if name.endswith('.xlsx'):
                nd, ch = patch_xlsx(data)
                if ch:
                    cnt[0] += 1
                return nd
            return data

        rewrite_zip(p, tr)
        n_x += cnt[0]
    stats.append((tag, os.path.basename(docx), len(removed), n_x))
    print(f'{tag}: docx删除部件{removed}, xlsx修补{n_x}个')

print('\n完成')
