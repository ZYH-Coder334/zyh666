#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""docx AI 水印清理（lxml 结构化删除，避免断标签）
- 删除含 AILabel 的 drawing 所在顶层段落
- 删除 docProps/thumbnail.jpeg、customXml/* 及其关系与内容类型
"""
import io
import os
import re
import shutil
import zipfile

from lxml import etree

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
DROP = {'docProps/thumbnail.jpeg', 'customXml/item1.xml',
        'customXml/_rels/item1.xml.rels', 'customXml/itemProps1.xml'}

TASKS = [
    ('1673', '/workspace/高经济价值第八期_会员储值合规审计/会员储值合规审计_v1_附件', '会员储值合规审计', '/tmp/bak/1673_zip_bak'),
    ('1676', '/workspace/高经济价值第八期_项目工时利润审计/咨询项目工时利润审计_v1_附件', '咨询项目工时利润审计', '/tmp/bak/1676_bak'),
    ('1679', '/workspace/高经济价值第八期_合伙人分润审计/合伙人分润审计_v1_附件', '合伙人分润审计', '/tmp/bak/1679_zip_bak'),
    ('1680', '/workspace/高经济价值第八期_数据合规审计/数据合规审计_v1_附件', '数据合规审计', '/tmp/bak/1680_zip_bak'),
]


def local(tag):
    return tag.rsplit('}', 1)[-1] if '}' in tag else tag


def clean_document_xml(blob):
    root = etree.fromstring(blob)
    body = None
    for el in root.iter():
        if local(el.tag) == 'body':
            body = el
            break
    removed = 0
    for el in list(root.iter()):
        if local(el.tag) != 'drawing':
            continue
        s = etree.tostring(el, encoding='unicode')
        if 'AILabel' not in s:
            continue
        # 上溯到 body 的直接子节点
        node = el
        while node is not None and not (node.getparent() is body):
            node = node.getparent()
        if node is not None and node.getparent() is body:
            body.remove(node)
            removed += 1
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), removed


def process_docx(path):
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    out = []
    dropped = []
    n_draw = 0
    for info, blob in items:
        n = info.filename
        if n in DROP:
            dropped.append(n)
            continue
        if n == 'word/document.xml':
            blob, n_draw = clean_document_xml(blob)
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
    with open(path, 'wb') as f:
        f.write(buf.getvalue())
    return dropped, n_draw


for tag, d, base, bak in TASKS:
    src = f'{bak}/{base}_v1_题目.docx'
    dst = f'{d}/{base}_v1_题目.docx'
    shutil.copy2(src, dst)
    dropped, n_draw = process_docx(dst)
    print(f'{tag}: 恢复并清理, 删除水印段={n_draw}, 删除部件={len(dropped)}')
