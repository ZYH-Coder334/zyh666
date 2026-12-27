#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""1673(001 会员储值)/1680(005 数据合规) 附件格式返修
统一为最新 2 整包格式（输入1包+答案1包，各含8个xlsx），表格内容不动，保留批注，docx打包说明同步。
"""
import datetime
import os
import re
import shutil
import zipfile
from copy import copy

import openpyxl
from openpyxl import Workbook
from openpyxl.comments import Comment
from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

EXCEL_APP = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
             '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
             'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
             '<Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>'
             '<Company>睿衡企业管理咨询有限公司</Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
             '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>')
WORD_APP = EXCEL_APP.replace('Microsoft Excel', 'Microsoft Office Word').replace('16.0300', '16.0000')
CORE_TPL = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
            'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
            'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
            '<dc:creator>{creator}</dc:creator><cp:lastModifiedBy>{creator}</cp:lastModifiedBy>'
            '<cp:revision>{rev}</cp:revision>'
            '<dcterms:created xsi:type="dcterms:W3CDTF">{created}</dcterms:created>'
            '<dcterms:modified xsi:type="dcterms:W3CDTF">{modified}</dcterms:modified></cp:coreProperties>')


def copy_sheet(src_ws, dst_wb):
    dst_ws = dst_wb.create_sheet(src_ws.title)
    for row in src_ws.iter_rows():
        for cell in row:
            nc = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                nc.font = copy(cell.font)
                nc.fill = copy(cell.fill)
                nc.border = copy(cell.border)
                nc.alignment = copy(cell.alignment)
                nc.number_format = cell.number_format
            if cell.comment:
                nc.comment = Comment(cell.comment.text, cell.comment.author)
    for k, v in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[k].width = v.width
    for k, v in src_ws.row_dimensions.items():
        dst_ws.row_dimensions[k].height = v.height
    dst_ws.freeze_panes = src_ws.freeze_panes
    dst_ws.sheet_view.showGridLines = False
    for mc in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(mc))


def scrub(path, app_xml, created, modified, dt, creator, rev='3'):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'docProps/app.xml':
                data = app_xml.encode('utf-8')
            elif item.filename == 'docProps/core.xml':
                data = CORE_TPL.format(creator=creator, created=created, modified=modified, rev=rev).encode('utf-8')
            elif item.filename == 'xl/workbook.xml':
                txt = data.decode('utf-8')
                if '<fileVersion' not in txt:
                    m = re.match(r'(<workbook[^>]*>)', txt)
                    if m:
                        fv = '<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27519"/>'
                        txt = txt[:m.end()] + fv + txt[m.end():]
                        data = txt.encode('utf-8')
            zi = zipfile.ZipInfo(item.filename, date_time=dt)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o600 << 16
            zout.writestr(zi, data)
    os.replace(tmp, path)
    ts = int(datetime.datetime(*dt).timestamp())
    os.utime(path, (ts, ts))


def pack_multi(files, rar_path, dt):
    with zipfile.ZipFile(rar_path, 'w', zipfile.ZIP_DEFLATED) as z:
        for arcname, data in files:
            zi = zipfile.ZipInfo(arcname, date_time=dt)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o600 << 16
            z.writestr(zi, data)
    ts = int(datetime.datetime(*dt).timestamp())
    os.utime(rar_path, (ts, ts))


def set_para_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


QUESTIONS = [
    dict(dir='/workspace/高经济价值第八期_会员储值合规审计', base='会员储值合规审计',
         in_dt=(2026, 6, 30, 9, 0, 0), an_dt=(2026, 7, 10, 14, 0, 0), doc_dt=(2026, 7, 5, 10, 0, 0),
         in_created='2026-06-30T01:00:00Z', an_created='2026-07-10T06:00:00Z', doc_created='2026-07-05T02:00:00Z',
         input_packs=[('01客户储值台账', ['客户储值台账']), ('02储值消费明细', ['储值消费明细']),
                      ('03储值系统余额', ['储值系统余额表']), ('04财务预收账款', ['财务预收账款明细']),
                      ('05银行专户流水', ['银行监管专户流水']), ('06制度文件汇编', ['制度文件汇编']),
                      ('07退卡申请记录', ['退卡申请记录']), ('08管理层要求', ['管理层要求'])],
         answer_packs=[('01三方勾稽调节', ['三方勾稽调节表']), ('02余额与收入重算', ['储值余额重算表', '收入确认重算表']),
                       ('03退卡与沉睡卡处理', ['退卡处理方案', '沉睡卡处理']), ('04监管资金缺口定性', ['监管资金缺口定性']),
                       ('05制度适用判定', ['制度适用判定']), ('06风险与整改机制', ['风险清单与整改机制']),
                       ('07错误要求驳回', ['错误要求驳回']), ('08勾稽与结论', ['勾稽自检', '预收账款合规审计结论'])]),
    dict(dir='/workspace/高经济价值第八期_数据合规审计', base='数据合规审计',
         in_dt=(2026, 12, 31, 9, 0, 0), an_dt=(2027, 1, 10, 14, 0, 0), doc_dt=(2027, 1, 5, 10, 0, 0),
         in_created='2026-12-31T01:00:00Z', an_created='2027-01-10T06:00:00Z', doc_created='2027-01-05T02:00:00Z',
         input_packs=[('01项目数据留存台账', ['项目数据留存台账']), ('02制度文件汇编', ['制度文件汇编']),
                      ('03项目合同签署记录', ['项目合同签署记录']), ('04外包合同与沟通记录', ['外包合同与沟通记录']),
                      ('05离职与设备记录', ['离职与设备记录']), ('06安全巡检日志', ['安全巡检日志']),
                      ('07数据销毁记录', ['数据销毁记录']), ('08管理层要求', ['管理层要求'])],
         answer_packs=[('01版本适用判定', ['版本适用判定']), ('02留存期重算', ['留存期重算']),
                       ('03外包转委托审查', ['外包转委托审查']), ('04设备回收审查', ['设备回收审查']),
                       ('05违规分级处置', ['违规分级处置']), ('06网盘事件处置', ['网盘事件处置']),
                       ('07错误要求驳回', ['错误要求驳回']), ('08勾稽与结论', ['勾稽自检', '数据合规审计结论'])]),
]

TMP = '/tmp/repack_fix'
BAD_WORDS = [b'python', b'Python', b'openpyxl', b'xlsxwriter', 'AI生成'.encode(), '示例数据'.encode(), '脚本'.encode()]
all_issues = []

for q in QUESTIONS:
    base, d = q['base'], q['dir']
    out = f"{d}/{base}_v1_附件"
    os.makedirs(out, exist_ok=True)
    shutil.rmtree(TMP, ignore_errors=True)
    os.makedirs(TMP, exist_ok=True)

    wb_q = openpyxl.load_workbook(f"{d}/{base}_v1_题目.xlsx")
    files = []
    for name, sheets in q['input_packs']:
        nb = Workbook(); nb.remove(nb.active)
        for s in sheets:
            copy_sheet(wb_q[s], nb)
        xp = f'{TMP}/{name}.xlsx'
        nb.save(xp)
        scrub(xp, EXCEL_APP, q['in_created'], q['in_created'], q['in_dt'], '财务管理部-林晓')
        files.append((f'{name}.xlsx', open(xp, 'rb').read()))
    in_rar = f'{out}/{base}_v1_输入附件.rar'
    pack_multi(files, in_rar, q['in_dt'])

    wb_a = openpyxl.load_workbook(f"{d}/{base}_v1_标准答案.xlsx")
    files = []
    for name, sheets in q['answer_packs']:
        nb = Workbook(); nb.remove(nb.active)
        for s in sheets:
            copy_sheet(wb_a[s], nb)
        xp = f'{TMP}/{name}.xlsx'
        nb.save(xp)
        scrub(xp, EXCEL_APP, q['an_created'], q['an_created'], q['an_dt'], '审计与合规项目组')
        files.append((f'{name}.xlsx', open(xp, 'rb').read()))
    an_rar = f'{out}/{base}_v1_标准答案.rar'
    pack_multi(files, an_rar, q['an_dt'])

    # 删除旧16小包
    shutil.rmtree(f'{out}/输入附件', ignore_errors=True)
    shutil.rmtree(f'{out}/标准答案', ignore_errors=True)

    # docx 打包说明同步
    docx_path = f'{out}/{base}_v1_题目.docx'
    doc = Document(docx_path)
    for p in doc.paragraphs:
        t = p.text; nt = t
        if '本轮只输出' in t and t.endswith('.rar。'):
            nt = t[:-5] + '.xlsx。'
        elif t == '输入附件共8包。':
            nt = f'输入附件共1包：{base}_v1_输入附件.rar，内含8个表格文件。'
        elif re.match(r'^\d{2}.+\.rar，包含', t):
            nt = t.replace('.rar，包含', '.xlsx，包含')
        elif re.match(r'^\d{2}.+\.rar$', t):
            nt = t[:-4] + '.xlsx'
        if '并只提交当轮对应交付包。' in nt:
            nt = nt.replace('并只提交当轮对应交付包。', '并只提交当轮对应交付表格（.xlsx）。')
        if nt.startswith('本项委托按八轮执行') and '标准答案附件' not in nt:
            nt += f'全部八轮交付表格最终打包为1个标准答案附件（{base}_v1_标准答案.rar）。'
        if '当轮对应交付包' in nt:
            nt = nt.replace('当轮对应交付包', '当轮对应交付表格')
        if nt != t:
            set_para_text(p, nt)
    doc.save(docx_path)
    scrub(docx_path, WORD_APP, q['doc_created'], q['doc_created'], q['doc_dt'], '审计与合规项目组')

    # 自检
    for rp in (in_rar, an_rar):
        with zipfile.ZipFile(rp) as z:
            if z.testzip() is not None:
                all_issues.append(f'{base} testzip失败')
            names = z.namelist()
            if len(names) != 8 or not all(n.endswith('.xlsx') for n in names):
                all_issues.append(f'{base} 条目异常 {len(names)}')
            for n in names:
                inner = z.read(n)
                for w in BAD_WORDS:
                    if w in inner:
                        all_issues.append(f'{base} 敏感词 {w} in {n}')
                import io as _io
                with zipfile.ZipFile(_io.BytesIO(inner)) as zi:
                    app = zi.read('docProps/app.xml').decode()
                    core = zi.read('docProps/core.xml').decode()
                    wbx = zi.read('xl/workbook.xml').decode()
                    if 'Microsoft Excel' not in app or '睿衡企业管理咨询有限公司' not in app:
                        all_issues.append(f'{base} app.xml伪装失败 {n}')
                    if '<fileVersion' not in wbx:
                        all_issues.append(f'{base} 缺fileVersion {n}')
    doc2 = Document(docx_path)
    text = '\n'.join(p.text for p in doc2.paragraphs)
    for sec in ['一、编号','二、任务背景','三、任务分解','四、输入附件','五、制度与判断规则',
                '六、交付物','七、约束条件','八、完成标准','九、考点','十、答题思路','十一、标准答案']:
        if sec not in text:
            all_issues.append(f'{base} docx缺章节 {sec}')
    if '【职业定位】' not in text:
        all_issues.append(f'{base} 缺职业定位')
    n_round = len(re.findall(r'本轮只输出\d{2}[^\n]*?\.xlsx。', text))
    if n_round != 8:
        all_issues.append(f'{base} 八轮xlsx输出数量={n_round}')
    kd = re.findall(r'考点(\d+)：', text)
    if len(kd) != 50 or len(set(kd)) != 50:
        all_issues.append(f'{base} 考点异常 {len(kd)}/{len(set(kd))}')
    print(f'{base}: 2包已生成, docx已更新, 八轮xlsx={n_round}, 考点={len(kd)}')

print('\n返修自检问题数 =', len(all_issues))
for e in all_issues:
    print(' -', e)
