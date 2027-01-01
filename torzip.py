#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""1673/1680 附件由 .rar 改为 .zip（改扩展名并重打包，保证内部结构与时间戳不变），docx 引用同步"""
import datetime
import io
import os
import re
import zipfile

from docx import Document

WORD_APP = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<Application>Microsoft Office Word</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>'
            '<Company>睿衡企业管理咨询有限公司</Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
            '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>')
CORE_TPL = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:creator>{creator}</dc:creator><cp:lastModifiedBy>{creator}</cp:lastModifiedBy>'
            '<cp:revision>{rev}</cp:revision>'
            '<dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>'
            '<dcterms:modified xsi:type="dcterms:W3CDTF">{modified}</dcterms:modified></cp:coreProperties>')

TASKS = [
    dict(d='/workspace/高经济价值第八期_会员储值合规审计', base='会员储值合规审计',
         doc_dt=(2026, 7, 5, 10, 0, 0), doc_created='2026-07-05T02:00:00Z'),
    dict(d='/workspace/高经济价值第八期_数据合规审计', base='数据合规审计',
         doc_dt=(2027, 1, 5, 10, 0, 0), doc_created='2027-01-05T02:00:00Z'),
]


def repack(src, dst):
    """读原 zip(rar伪装)，按原有成员顺序与时间戳写入 .zip"""
    with zipfile.ZipFile(src) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o600 << 16
            z.writestr(zi, data)
    ts = int(datetime.datetime(*items[0][0].date_time).timestamp())
    os.utime(dst, (ts, ts))
    return len(items)


def set_para_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


def scrub_docx(path, app_xml, created, modified, dt, creator, rev='3'):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'docProps/app.xml':
                data = app_xml.encode('utf-8')
            elif item.filename == 'docProps/core.xml':
                data = CORE_TPL.format(creator=creator, created=created, modified=modified, rev=rev).encode('utf-8')
            zi = zipfile.ZipInfo(item.filename, date_time=dt)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o600 << 16
            zout.writestr(zi, data)
    os.replace(tmp, path)
    ts = int(datetime.datetime(*dt).timestamp())
    os.utime(path, (ts, ts))


for t in TASKS:
    out = f"{t['d']}/{t['base']}_v1_附件"
    base = t['base']
    print('='*10, base)
    for kind in ['输入附件', '标准答案']:
        rar = f'{out}/{base}_v1_{kind}.rar'
        zp = f'{out}/{base}_v1_{kind}.zip'
        if os.path.exists(rar):
            n = repack(rar, zp)
            os.remove(rar)
            print(f'  {base}_v1_{kind}: rar -> zip, {n} 个成员')
        else:
            print(f'  跳过（无 rar）: {kind}')

    docp = f'{out}/{base}_v1_题目.docx'
    doc = Document(docp)
    changed = 0
    for p in doc.paragraphs:
        if '_v1_输入附件.rar' in p.text or '_v1_标准答案.rar' in p.text:
            nt = p.text.replace('_v1_输入附件.rar', '_v1_输入附件.zip').replace('_v1_标准答案.rar', '_v1_标准答案.zip')
            set_para_text(p, nt)
            changed += 1
    doc.save(docp)
    scrub_docx(docp, WORD_APP, t['doc_created'], t['doc_created'], t['doc_dt'], '审计与合规项目组')
    print(f'  docx 引用更新 {changed} 处')

print('\n== 校验 ==')
for t in TASKS:
    out = f"{t['d']}/{t['base']}_v1_附件"
    base = t['base']
    print(base, sorted(os.listdir(out)))
    for kind in ['输入附件', '标准答案']:
        zp = f'{out}/{base}_v1_{kind}.zip'
        with zipfile.ZipFile(zp) as z:
            names = z.namelist()
            print(f'  {kind}.zip: {len(names)}xlsx testzip={z.testzip()} 全xlsx={all(n.endswith(".xlsx") for n in names)}')
    text = '\n'.join(p.text for p in Document(f'{out}/{base}_v1_题目.docx').paragraphs)
    print('  残留 .rar 引用:', re.findall(r'[^\s（），。]*\.rar', text) or '无')
    print('  .zip 引用:', sorted(set(re.findall(r'\S+?\.zip', text))))
