#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""统一 zip 元数据为 Windows 生成特征（消除 Unix/Python 指纹）
- create_system 3→0
- external_attr 统一 0x20（普通文件）
- 保留成员顺序、时间戳、UTF-8 文件名标志
"""
import io
import os
import zipfile

TASKS = [
    ('1673', '/workspace/高经济价值第八期_会员储值合规审计/会员储值合规审计_v1_附件'),
    ('1676', '/workspace/高经济价值第八期_项目工时利润审计/咨询项目工时利润审计_v1_附件'),
    ('1679', '/workspace/高经济价值第八期_合伙人分润审计/合伙人分润审计_v1_附件'),
    ('1680', '/workspace/高经济价值第八期_数据合规审计/数据合规审计_v1_附件'),
]


def normalize(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for info, blob in items:
            if info.filename.endswith(('.xlsx', '.docx')):
                blob = normalize(blob)
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_STORED if info.compress_type == zipfile.ZIP_STORED else zipfile.ZIP_DEFLATED
            zi.create_system = 0
            zi.external_attr = 0x20
            z.writestr(zi, blob)
    return buf.getvalue()


for tag, d in TASKS:
    n = 0
    for root, _, fs in os.walk(d):
        for f in sorted(fs):
            fp = os.path.join(root, f)
            if f.endswith(('.zip', '.rar', '.docx')):
                with open(fp, 'rb') as fh:
                    blob = normalize(fh.read())
                with open(fp, 'wb') as fh:
                    fh.write(blob)
                n += 1
    print(f'{tag}: 规范化 {n} 个包')
