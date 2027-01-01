#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""AI 痕迹全量自检：元数据、二进制指纹、内部结构、文本措辞"""
import io
import os
import re
import zipfile

TASKS = [
    ('1673 会员储值', '/workspace/高经济价值第八期_会员储值合规审计/会员储值合规审计_v1_附件', '会员储值合规审计'),
    ('1676 工时利润', '/workspace/高经济价值第八期_项目工时利润审计/咨询项目工时利润审计_v1_附件', '咨询项目工时利润审计'),
    ('1679 合伙人分润', '/workspace/高经济价值第八期_合伙人分润审计/合伙人分润审计_v1_附件', '合伙人分润审计'),
    ('1680 数据合规', '/workspace/高经济价值第八期_数据合规审计/数据合规审计_v1_附件', '数据合规审计'),
]

BIN_WORDS = [b'openpyxl', b'python', b'Python', b'PYTHON', b'xlsxwriter', b'AILabel',
             'AI生成'.encode(), '人工智能生成'.encode(), '示例数据'.encode(), '脚本'.encode(),
             b'ChatGPT', b'Claude', b'GPT-', b'DeepSeek', b'Kimi', b'Trae', b'trae',
             b'lorem', b'Lorem', b'TODO', b'FIXME', '占位'.encode()]

AI_PHRASES = ['首先，', '其次，', '最后，', '综上所述', '值得注意的是', '总而言之', '总的来说',
              '赋能', '抓手', '闭环思维', '颗粒度', '底层逻辑', '组合拳', '护城河',
              '在当今', '随着...的发展', '本文将', '让我们', '不难发现', '显而易见',
              '作为一个AI', '语言模型', '希望对你有帮助', '以上内容仅供参考']


def scan_pkg(tag, path, issues):
    """扫描 xlsx / docx"""
    with zipfile.ZipFile(path) as z:
        raw = open(path, 'rb').read()
        # 1 二进制指纹
        for w in BIN_WORDS:
            if w.lower() in raw.lower():
                issues.append(f'{tag} 二进制含 {w!r}')
        # 2 zip 注释
        if z.comment:
            issues.append(f'{tag} zip注释非空: {z.comment[:40]!r}')
        names = z.namelist()
        # 3 可疑部件
        for bad in ['docProps/thumbnail.jpeg', 'docProps/custom.xml', 'customXml/item1.xml',
                    'xl/externalLinks/externalLink1.xml']:
            if bad in names:
                issues.append(f'{tag} 存在部件 {bad}')
        # 4 app/core 元数据
        if 'docProps/app.xml' in names:
            app = z.read('docProps/app.xml').decode('utf-8', 'ignore')
            if 'Microsoft' not in app:
                issues.append(f'{tag} app.xml 非 Office 应用')
            if 'openpyxl' in app.lower() or 'python' in app.lower():
                issues.append(f'{tag} app.xml 含工具名')
        if 'docProps/core.xml' in names:
            core = z.read('docProps/core.xml').decode('utf-8', 'ignore')
            for bad in ['openpyxl', 'python', 'unknown', 'Anonymous']:
                if bad.lower() in core.lower():
                    issues.append(f'{tag} core.xml 含 {bad}')
            if 'dc:creator' not in core:
                issues.append(f'{tag} core.xml 缺 creator')
        # 5 Excel 指纹
        if 'xl/workbook.xml' in names:
            wbx = z.read('xl/workbook.xml').decode('utf-8', 'ignore')
            if '<fileVersion' not in wbx:
                issues.append(f'{tag} workbook 缺 fileVersion')
            if 'fullCalcOnLoad' in wbx:
                issues.append(f'{tag} workbook 含 fullCalcOnLoad（openpyxl指纹）')
            m = re.search(r'calcId="(\d+)"', wbx)
            if m and m.group(1) in ('124519', '124519'):
                issues.append(f'{tag} calcId={m.group(1)}（openpyxl指纹）')
        # 6 docx 指纹
        if path.endswith('.docx'):
            doc = z.read('word/document.xml').decode('utf-8', 'ignore')
            if 'AILabel' in doc:
                issues.append(f'{tag} document.xml 含 AILabel')
            if 'python-docx' in doc:
                issues.append(f'{tag} document.xml 含 python-docx')
            txt = re.sub(r'<[^>]+>', '', doc)
            for p in AI_PHRASES:
                if p in txt:
                    issues.append(f'{tag} 正文含AI腔 {p}')
            # 检查是否有超长无标点重复
            if re.search(r'(底稿中应当){4,}', txt):
                issues.append(f'{tag} 正文含机械重复句式')
        else:
            # xlsx 文本扫描
            for n in names:
                if n.startswith('xl/sharedStrings') or n.startswith('xl/worksheets/sheet'):
                    t = re.sub(r'<[^>]+>', '', z.read(n).decode('utf-8', 'ignore'))
                    for p in AI_PHRASES:
                        if p in t:
                            issues.append(f'{tag}/{n} 含AI腔 {p}')


def main():
    issues = []
    for tag, d, base in TASKS:
        print('=' * 14, tag)
        if not os.path.isdir(d):
            issues.append(f'{tag} 目录不存在')
            continue
        for f in sorted(os.listdir(d)):
            p = os.path.join(d, f)
            if f.endswith('.docx'):
                scan_pkg(f'{tag}/docx', p, issues)
                print(f'  扫描 docx: {f}')
            elif f.endswith('.zip') or f.endswith('.rar'):
                with zipfile.ZipFile(p) as z:
                    print(f'  扫描包: {f} ({len(z.namelist())}件)')
                    raw = open(p, 'rb').read()
                    for w in BIN_WORDS:
                        if w.lower() in raw.lower():
                            issues.append(f'{tag}/{f} 包体含 {w!r}')
                    for n in z.namelist():
                        data = z.read(n)
                        tmp = f'/tmp/scan_{base}_{n}'
                        with open(tmp, 'wb') as fh:
                            fh.write(data)
                        scan_pkg(f'{tag}/{f}::{n}', tmp, issues)
                        os.remove(tmp)
            else:
                print(f'  跳过: {f}')

    print('\n' + '=' * 40)
    print('问题总数:', len(issues))
    for i in issues:
        print('  -', i)
    return issues


if __name__ == '__main__':
    main()
