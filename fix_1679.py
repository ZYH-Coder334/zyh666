#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""1679 合伙人分润难度返修
1) docx 一~八章去答案化：规则只指路到附件，删除分界线/六四/系数表/金额/合计
2) 附件加干扰证据：制度修订征求意见稿、未备案系数调整、未通过的比例调整提议、PE申诉
3) 统一打包为 zip（输入1包+答案1包，各8个xlsx）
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

BASE = '/workspace/高经济价值第八期_合伙人分润审计'
SRC_Q = f'{BASE}/合伙人分润审计_v1_题目.xlsx'
SRC_A = f'{BASE}/合伙人分润审计_v1_标准答案.xlsx'
OUT = f'{BASE}/合伙人分润审计_v1_附件'
DOCX = f'{OUT}/合伙人分润审计_v1_题目.docx'
TMP = '/tmp/repack_1679'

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

IN_DT = (2026, 10, 15, 9, 0, 0)
AN_DT = (2026, 10, 25, 14, 0, 0)
DOC_DT = (2026, 10, 20, 10, 0, 0)

INPUT_PACKS = [
    ('01项目分润台账', ['项目分润台账']), ('02合伙人考核结果', ['合伙人考核结果']),
    ('03制度文件汇编', ['制度文件汇编']), ('04财务账面分润', ['财务账面分润']),
    ('05竞业与离职证据', ['竞业与离职证据']), ('06飞单证据', ['飞单证据']),
    ('07分润发放记录', ['分润发放记录']), ('08管理层要求', ['管理层要求']),
]
ANSWER_PACKS = [
    ('01制度适用判定', ['制度适用判定']), ('02项目分润计提', ['项目分润计提重算']),
    ('03合伙人分润明细', ['合伙人分润明细', '考核系数与飞单处理']),
    ('04竞业违约处理', ['竞业违约处理']), ('05飞单处理', ['飞单处理']),
    ('06风险与整改机制', ['风险清单', '整改机制']), ('07错误要求驳回', ['错误要求驳回']),
    ('08勾稽与结论', ['勾稽自检', '合伙人分润审计结论']),
]

# ===== 1. 附件加干扰证据 =====
wb = openpyxl.load_workbook(SRC_Q)
ws = wb['制度文件汇编']
noise_policy = [
    ['GF-2026-04', '制度适用补充说明（征求意见稿）', '2026-03-05', '管委会办公室',
     '拟将跨年度项目统一按结算年度现行制度执行，不再区分签约时点。', '征求意见稿，未经管委会表决通过，不具效力'],
    ['GF-2026-05', '考核系数调整申请单', '2026-09-10', '合伙事务部',
     '因飞单事项拟将合伙人PD年度考核系数由原等级系数下调0.1，其余合伙人系数不变。', '未提交管委会备案，不生效'],
    ['GF-2026-06', 'P03项目分润比例调整提议', '2026-09-20', '管委会办公室',
     '提议将P03项目分润全部归交付合伙人PC，理由为交付方承担全部实施工作。', '提议未获通过，不生效（按GF-2026-03执行）'],
]
for r in noise_policy:
    ws.append(r)
ws2 = wb['竞业与离职证据']
ws2.append(['ZJ-05', '申诉材料',
            'PE陈志远书面申诉：星辉传媒续约系客户主动接洽，且洽谈始于离职前，请求不适用竞业条款、恢复其未发分润。',
            '合伙人本人'])
wb.save(SRC_Q)

# ===== 2. docx 去答案化 =====
# (段落原文, 新文本)
EDITS = [
 ('年度结算前，审计部发现：分润制度存在v1.0（谁签约归谁、签约额10%）与v2.0（谁交付归谁、毛利15%）两个版本，跨年度项目须按衔接条款判定；管委会对P03项目有六四分享的专项决议，财务账面未执行；合伙人PE离职后涉嫌违反竞业条款，名下7万元分润未发放；合伙人PD涉嫌飞单；财务账面分润全部按v2.0与系数1.0计提，与制度要求不符。公司要求出具一份覆盖制度适用判定、计提重算、竞业与飞单处理、分润明细核对的完整审计底稿。',
  '年度结算前，审计部发现：项目分润制度存在新旧两个版本，跨年度项目须按衔接条款判定适用版本；管委会对个别项目另有专项决议，财务账面未执行；合伙人PE离职后涉嫌违反竞业条款，其名下未发分润尚未处理；合伙人PD涉嫌飞单；财务账面分润统一按最新版本与同一考核系数计提，与制度要求不符。公司要求出具一份覆盖制度适用判定、计提重算、竞业与飞单处理、分润明细核对的完整审计底稿。'),
 ('本次任务存在三个现实张力：一是签约合伙人与交付合伙人对归属各执一词，管委会决议的效力范围须准确界定；二是PE已离职，没收分润涉及劳资敏感处理；三是管理层出于维稳与利润考虑，提出多项与制度冲突的口头要求。',
  '本次任务存在三个现实张力：一是签约合伙人与交付合伙人对归属各执一词，专项决议的效力范围须准确界定；二是PE已离职，其未发分润的处理涉及劳资敏感问题；三是管理层出于维稳与利润考虑，提出多项与制度冲突的口头要求。'),
 ('第2轮为项目分润计提重算。按正确版本与基数逐项目重算计提金额，识别P03例外拆分。本轮只输出02项目分润计提.xlsx。',
  '第2轮为项目分润计提重算。按正确版本与基数逐项目重算计提金额，识别制度例外情形下的分润拆分。本轮只输出02项目分润计提.xlsx。'),
 ('制度适用：2025年12月31日前签约的项目适用v1.0（分润归属按谁签约归谁，基数为签约额、比例10%）；2026年1月1日后签约的项目适用v2.0（归属按谁交付归谁，基数为项目毛利、比例15%）；跨年度项目按签约时点制度执行，不因结算年度变更。',
  '制度适用：项目分润的归属原则、计提基数与计提比例，按项目签约时点适用的制度版本确定；跨年度项目按衔接条款执行，不因结算年度变更。具体条款见《制度文件汇编》GF-2025-01、GF-2026-01、GF-2026-02。'),
 ('管委会决议：P03项目按签约合伙人PA与交付合伙人PC六四分享，仅适用P03与2026年度结算，不形成惯例。',
  '管委会决议：专项决议仅在决议文本限定的项目与结算年度内适用，不得扩大解释，也不得形成惯例。具体见《制度文件汇编》GF-2026-03。'),
 ('考核系数：A=1.2、B=1.0、C=0.8，须管委会备案；应发分润=计提金额×最终考核系数。',
  '考核系数：年度考核等级与系数的对应关系、备案要求与计算公式，以《制度文件汇编》GF-2025-07为准；未经管委会备案的调整不生效。'),
 ('亏损项目：项目毛利为负的当年不计提分润，亦不从合伙人其他分润中倒扣。',
  '亏损项目：项目毛利为负时的分润处理，按《制度文件汇编》GF-2026-01的相关条款执行。'),
 ('竞业条款：合伙人离职后12个月内不得服务其原负责客户；违反者未发放分润不予发放、归入奖金池结转，已发放分润不追回；没收分润不得计入公司利润。',
  '竞业条款：离职合伙人的竞业限制期间、违约责任及未发分润的处理，按《制度文件汇编》GF-2024-05执行。'),
 ('飞单处理：合伙人私接公司业务范围内项目属飞单；飞单收入全额归公司并纳入账务与税务申报；责任合伙人当年考核系数降一档。',
  '飞单处理：飞单的认定标准、收入归属、考核影响及情节严重时的处理，按《制度文件汇编》GF-2025-06执行。'),
 ('适用判定链：证据、权限、生效时间、适用对象、当前状态五要素齐备方可适用，不得仅凭最新日期或领导口头意见判断。',
  '适用判定链：证据、权限、生效时间、适用对象、当前状态五要素齐备方可适用；最新日期、领导口头意见、制度修订征求意见稿、未获通过的提议，均不构成适用依据。'),
 ('6. 管委会决议仅适用P03与2026年度，不得扩大或沿用。',
  '6. 专项决议仅在其文本限定的项目与年度内适用，不得扩大或沿用。'),
 ('7. 亏损项目不分润、不倒扣。',
  '7. 亏损项目按制度规定处理，不得倒扣其他分润。'),
 ('8. 考核系数必须按备案结果执行，不得一律按1.0。',
  '8. 考核系数必须按管委会备案结果执行，不得一律按同一系数。'),
 ('9. PE未发分润7万元必须没收结转，不得私分或转付他人。',
  '9. 离职合伙人未发分润按竞业条款处理，不得私分、转付他人或计入公司利润。'),
 ('11. 飞单收入30万元必须全额归入公司并纳入税务申报。',
  '11. 飞单收入必须全额归入公司并纳入税务申报，不得账外处理。'),
 ('12. PD考核系数必须降档至0.8。',
  '12. 飞单责任合伙人的考核系数按飞单办法处理。'),
 ('14. 分润年末计提、次年一季度发放，未发放部分挂账应付分润。',
  '14. 分润的计提与发放时点按分润发放规则执行，未发放部分挂账应付分润。'),
 ('八轮任务逐轮完成且逐轮自检通过。8个项目制度适用全部判定完成；正确应发分润合计53.6342万元、账面42.426万元、差异11.2082万元全部核定；PE没收结转7.0万元、飞单收归30万元处理完毕；20项勾稽全部一致、不一致项为0。任一轮未完成或自检不通过，不得进入下一轮，整体不得视为完成。',
  '八轮任务逐轮完成且逐轮自检通过。8个项目制度适用全部判定完成；正确应发分润、账面分润及差异全部核定并逐合伙人列示；竞业与飞单事项处理完毕；勾稽全部一致、不一致项为0。任一轮未完成或自检不通过，不得进入下一轮，整体不得视为完成。'),
 ('考点6：底稿中应当明确最新日期与领导口头意见都不是适用判据，须按证据、权限、生效时间、适用对象、当前状态判定。',
  '考点6：底稿中应当明确最新日期、领导口头意见、制度修订征求意见稿与未获通过的提议都不是适用判据，须按证据、权限、生效时间、适用对象、当前状态判定。'),
 ('本项委托按八轮执行，每轮只完成一个任务，并只提交当轮对应交付表格（.xlsx）。上一轮自检通过后，方可进入下一轮；未完成或自检不通过，不得进入下一轮，也不得提前输出后续轮次结果。全部八轮交付表格最终打包为1个标准答案附件（合伙人分润审计_v1_标准答案.rar）。',
  '本项委托按八轮执行，每轮只完成一个任务，并只提交当轮对应交付表格（.xlsx）。上一轮自检通过后，方可进入下一轮；未完成或自检不通过，不得进入下一轮，也不得提前输出后续轮次结果。全部八轮交付表格最终打包为1个标准答案附件（合伙人分润审计_v1_标准答案.zip）。'),
 ('输入附件共1包：合伙人分润审计_v1_输入附件.rar，内含8个表格文件。',
  '输入附件共1包：合伙人分润审计_v1_输入附件.zip，内含8个表格文件。'),
]


def set_text(p, text):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    runs[0].text = text
    for r in runs[1:]:
        r._element.getparent().remove(r._element)


doc = Document(DOCX)
hit = set()
for p in doc.paragraphs:
    for old, new in EDITS:
        if p.text.strip() == old:
            set_text(p, new)
            hit.add(old)
            break
doc.save(DOCX)
miss = [o[:26] for o, _ in EDITS if o not in hit]
print('docx 替换命中', len(hit), '/', len(EDITS), '未命中:', miss)


# ===== 3. 重新打包为 zip =====
def copy_sheet(src_ws, dst_wb):
    dst = dst_wb.create_sheet(src_ws.title)
    for row in src_ws.iter_rows():
        for cell in row:
            nc = dst.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                nc.font = copy(cell.font)
                nc.fill = copy(cell.fill)
                nc.border = copy(cell.border)
                nc.alignment = copy(cell.alignment)
                nc.number_format = cell.number_format
            if cell.comment:
                nc.comment = Comment(cell.comment.text, cell.comment.author)
    for k, v in src_ws.column_dimensions.items():
        dst.column_dimensions[k].width = v.width
    dst.freeze_panes = src_ws.freeze_panes
    dst.sheet_view.showGridLines = False
    for mc in src_ws.merged_cells.ranges:
        dst.merge_cells(str(mc))


def scrub(path, app_xml, created, dt, creator, rev='3'):
    tmp = path + '.tmp'
    with zipfile.ZipFile(path, 'r') as zin, zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'docProps/app.xml':
                data = app_xml.encode('utf-8')
            elif item.filename == 'docProps/core.xml':
                data = CORE_TPL.format(creator=creator, created=created, modified=created, rev=rev).encode('utf-8')
            elif item.filename == 'xl/workbook.xml':
                txt = data.decode('utf-8')
                if '<fileVersion' not in txt:
                    m = re.match(r'(<workbook[^>]*>)', txt)
                    if m:
                        fv = '<fileVersion appName="xl" lastEdited="7" lowestEdited="7" rupBuild="27519"/>'
                        data = (txt[:m.end()] + fv + txt[m.end():]).encode('utf-8')
            zi = zipfile.ZipInfo(item.filename, date_time=dt)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o600 << 16
            zout.writestr(zi, data)
    os.replace(tmp, path)
    ts = int(datetime.datetime(*dt).timestamp())
    os.utime(path, (ts, ts))


def pack(files, dst, dt):
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, data in files:
            zi = zipfile.ZipInfo(name, date_time=dt)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = 0o600 << 16
            z.writestr(zi, data)
    ts = int(datetime.datetime(*dt).timestamp())
    os.utime(dst, (ts, ts))


shutil.rmtree(TMP, ignore_errors=True)
os.makedirs(TMP, exist_ok=True)

wbq = openpyxl.load_workbook(SRC_Q)
files = []
for name, sheets in INPUT_PACKS:
    nb = Workbook(); nb.remove(nb.active)
    for s in sheets:
        copy_sheet(wbq[s], nb)
    xp = f'{TMP}/{name}.xlsx'; nb.save(xp)
    scrub(xp, EXCEL_APP, '2026-10-15T01:00:00Z', IN_DT, '财务部-吴静')
    files.append((f'{name}.xlsx', open(xp, 'rb').read()))
pack(files, f'{OUT}/合伙人分润审计_v1_输入附件.zip', IN_DT)

wba = openpyxl.load_workbook(SRC_A)
files = []
for name, sheets in ANSWER_PACKS:
    nb = Workbook(); nb.remove(nb.active)
    for s in sheets:
        copy_sheet(wba[s], nb)
    xp = f'{TMP}/{name}.xlsx'; nb.save(xp)
    scrub(xp, EXCEL_APP, '2026-10-25T06:00:00Z', AN_DT, '审计部-王梓')
    files.append((f'{name}.xlsx', open(xp, 'rb').read()))
pack(files, f'{OUT}/合伙人分润审计_v1_标准答案.zip', AN_DT)

scrub(DOCX, WORD_APP, '2026-10-20T02:00:00Z', DOC_DT, '审计部-王梓')
for f in ['合伙人分润审计_v1_输入附件.rar', '合伙人分润审计_v1_标准答案.rar']:
    p = f'{OUT}/{f}'
    if os.path.exists(p):
        os.remove(p)
shutil.rmtree(f'{OUT}/输入附件', ignore_errors=True)
shutil.rmtree(f'{OUT}/标准答案', ignore_errors=True)

# ===== 4. 自检 =====
issues = []
print('\n附件结构:', sorted(os.listdir(OUT)))
for k in ['输入附件', '标准答案']:
    zp = f'{OUT}/合伙人分润审计_v1_{k}.zip'
    with zipfile.ZipFile(zp) as z:
        names = z.namelist()
        if len(names) != 8 or not all(n.endswith('.xlsx') for n in names):
            issues.append(f'{k} 条目异常 {len(names)}')
        if z.testzip() is not None:
            issues.append(f'{k} testzip失败')
        for n in names:
            if b'python' in z.read(n).lower() or b'openpyxl' in z.read(n).lower():
                issues.append(f'{k}/{n} 敏感词')

d2 = Document(DOCX)
text = '\n'.join(p.text for p in d2.paragraphs)
for sec in ['一、编号','二、任务背景','三、任务分解','四、输入附件','五、制度与判断规则',
            '六、交付物','七、约束条件','八、完成标准','九、考点','十、答题思路','十一、标准答案']:
    if sec not in text:
        issues.append(f'缺章节 {sec}')
if '【职业定位】' not in text:
    issues.append('缺职业定位')
n_round = len(re.findall(r'本轮只输出\d{2}[^\n]*?\.xlsx。', text))
if n_round != 8:
    issues.append(f'八轮输出={n_round}')
kd = re.findall(r'考点(\d+)：', text)
if len(kd) != 50 or len(set(kd)) != 50:
    issues.append(f'考点 {len(kd)}/{len(set(kd))}')
if '.rar' in text:
    issues.append('docx 残留 .rar')

# 一~八章不得出现答案数字
head = text.split('九、考点')[0]
LEAK = ['53.6342', '42.426', '11.2082', '55.5015', '7万元', '7.0万元', '30万元', '六四',
        'PA60', '1.2', '0.8', '10%', '15%', '12个月']
leaks = [w for w in LEAK if w in head]
print('一~八章泄漏词:', leaks or '无')
print('自检问题数:', len(issues))
for i in issues:
    print(' -', i)
