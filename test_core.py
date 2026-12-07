# -*- coding: utf-8 -*-
"""核心逻辑自动化测试（不启动 GUI）。"""
import os
import sys
import tempfile
import xml.etree.ElementTree as ET
from datetime import datetime

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import codesafe_upload_gui as m

TMP = tempfile.mkdtemp(prefix='codesafe_test_')
PASS = 0
FAIL = []


def check(name, cond, detail=''):
    global PASS
    if cond:
        PASS += 1
    else:
        FAIL.append(f'{name}: {detail}')


# ---------- 1. 配置 ----------
cfg = m.load_config()
check('config default sn', cfg['sn'] == m.DEFAULT_SN, cfg)
cfg2 = m.load_config.__wrapped__ if hasattr(m.load_config, '__wrapped__') else None


def test_config_roundtrip():
    p = m._config_path()
    backup = None
    if os.path.exists(p):
        backup = open(p, encoding='utf-8').read()
    try:
        m.save_config({'sn': '1234567'})
        got = m.load_config()
        check('config roundtrip', got['sn'] == '1234567', got)
        open(p, 'w', encoding='utf-8').write('{bad json')
        got2 = m.load_config()
        check('config bad json fallback', got2['sn'] == m.DEFAULT_SN, got2)
    finally:
        if backup is not None:
            open(p, 'w', encoding='utf-8').write(backup)
        elif os.path.exists(p):
            os.remove(p)


test_config_roundtrip()

# ---------- 2b. v2.2 符号结尾/分隔解析 ----------
check('parse trailing 。', m.parse_codes_from_text('10000000000000000006。') == ['10000000000000000006'],
      m.parse_codes_from_text('10000000000000000006。'))
mixed = '10000000000000000006, 10000000000000000007.|10000000000000000008\\;10000000000000000009'
check('parse mixed seps', m.parse_codes_from_text(mixed) ==
      ['10000000000000000006', '10000000000000000007', '10000000000000000008', '10000000000000000009'],
      m.parse_codes_from_text(mixed))
check('parse keeps sci', m.parse_codes_from_text('1.00000000000000000E+19') == ['1.00000000000000000E+19'],
      m.parse_codes_from_text('1.00000000000000000E+19'))

# ---------- 2. 文本解析 ----------
codes = m.parse_codes_from_text('123\n456, 789；【abc】、def')
# v2.2：字母等非数字字符也是分隔符，只有数字段才是码候选
check('parse text split', codes == ['123', '456', '789'], codes)
check('parse empty', m.parse_codes_from_text('  \n  ') == [], 'should be empty')

# ---------- 2c. v2.3 单号后缀递增 ----------
check('bump base', m.bump_order_label('TEST000011') == 'TEST000011-v1', m.bump_order_label('TEST000011'))
check('bump v1', m.bump_order_label('TEST000011-v1') == 'TEST000011-v2', m.bump_order_label('TEST000011-v1'))
check('bump v3', m.bump_order_label('TEST000011-v3') == 'TEST000011-v4', m.bump_order_label('TEST000011-v3'))
check('bump empty', m.bump_order_label('') == '', 'empty')
check('bump strips dash', m.bump_order_label('TEST000011-') == 'TEST000011-v1', m.bump_order_label('TEST000011-'))

# ---------- 3. 校验 ----------
ok, errs = m.validate_codes(['12345678901234567890'])
check('validate ok', ok, errs)
ok, errs = m.validate_codes(['1234567890123456789'])       # 19位
check('validate 19', not ok and any('20位' in e for e in errs), errs)
ok, errs = m.validate_codes(['1.00000000000000000E+19'])        # 科学计数法
check('validate sci', not ok and any('科学计数法' in e for e in errs), errs)
ok, errs = m.validate_codes(['12345678901234567890', '12345678901234567890'])
check('validate dup', not ok and any('重复' in e for e in errs), errs)

# ---------- 4. 生成 XML ----------
sn = '0000002'
test_codes = ['10000000000000000001', '10000000000000000002']
content = m.build_document_xml(sn, test_codes, 'TEST000003', '2026-09-08 09:00:00', 'User1')
out1 = os.path.join(TMP, 'gen.xml')
m.write_xml(out1, content)

with open(out1, 'rb') as f:
    head = f.read(3)
check('BOM present', head == b'\xef\xbb\xbf', head)

with open(out1, encoding='utf-8-sig', newline='') as f:
    raw = f.read()
check('CRLF line endings', '\r\n' in raw and '\n' not in raw.replace('\r\n', ''), 'CRLF')

root = ET.parse(out1).getroot()
check('SN in doc', root.get('SN') == sn, root.get('SN'))
datas = root.findall('Events/Event/DataField/Data')
check('data count', len(datas) == 2, len(datas))
check('code preserved', datas[0].get('Code') == '10000000000000000001', datas[0].get('Code'))
check('corp order', datas[0].get('CorpOrderID') == 'TEST000003', datas[0].get('CorpOrderID'))
check('actor fixed', datas[0].get('Actor') == 'User1', datas[0].get('Actor'))


# 特殊字符转义
content_esc = m.build_document_xml(sn, ['12345678901234567890'], '1&2<3"4', '2026-09-08 09:00:00', 'User1')
check('xml escape', '&amp;' in content_esc and '&lt;' in content_esc and '&quot;' in content_esc, content_esc[:300])

# ---------- 5. inspect ----------
info = m.inspect_xml(out1)
check('inspect ok', info['ok'], info)
check('inspect count', info['count'] == 2, info['count'])
check('inspect sn', info['sn'] == sn, info['sn'])
check('inspect bom', info['has_bom'], info)
check('inspect bad', not m.inspect_xml(os.path.join(TMP, 'nope.xml'))['ok'], 'should fail')

# ---------- 6. 修改 ----------
# 6a. 仅改单号
in2 = os.path.join(TMP, 'in2.xml')
m.write_xml(in2, content)
out2 = os.path.join(TMP, 'out2.xml')
ok, errs = m.modify_xml(in2, 'TEST000096', None, None, None, out2)
check('modify order ok', ok, errs)
root2 = ET.parse(out2).getroot()
d2 = root2.findall('Events/Event/DataField/Data')
check('modify order changed', d2[0].get('CorpOrderID') == 'TEST000096', d2[0].get('CorpOrderID'))
check('modify date kept', d2[0].get('ActDate') == '2026-09-08 09:00:00', d2[0].get('ActDate'))
check('modify sn kept', root2.get('SN') == '0000002', root2.get('SN'))

# 6b. 改时间
out3 = os.path.join(TMP, 'out3.xml')
ok, errs = m.modify_xml(in2, None, '2026-09-01 08:30:00', None, None, out3)
d3 = ET.parse(out3).getroot().findall('Events/Event/DataField/Data')
check('modify date', ok and d3[0].get('ActDate') == '2026-09-01 08:30:00', (ok, errs, d3[0].get('ActDate')))

# 6c. 换码
new_codes = ['10000000000000000011', '10000000000000000012', '10000000000000000013']
out4 = os.path.join(TMP, 'out4.xml')
ok, errs = m.modify_xml(in2, 'TEST000010', '2026-09-08 10:00:00', None, new_codes, out4)
check('recode ok', ok, errs)
root4 = ET.parse(out4).getroot()
d4 = root4.findall('Events/Event/DataField/Data')
check('recode count', len(d4) == 3, len(d4))
check('recode codes', [d.get('Code') for d in d4] == new_codes, [d.get('Code') for d in d4])
check('recode corp', all(d.get('CorpOrderID') == 'TEST000010' for d in d4), 'corp')
check('recode tocorp kept', all(d.get('ToCorpID') == '' for d in d4), 'tocorp')
check('recode sn kept', root4.get('SN') == '0000002', root4.get('SN'))
with open(out4, encoding='utf-8-sig', newline='') as f:
    check('recode CRLF', '\r\n' in f.read(), 'CRLF')

# 6d. 换码校验失败时不写文件
out5 = os.path.join(TMP, 'out5.xml')
ok, errs = m.modify_xml(in2, None, None, None, ['short'], out5)
check('modify invalid codes rejected', not ok and not os.path.exists(out5), (ok, errs))

# 6e. 坏文件
ok, errs = m.modify_xml(os.path.join(TMP, 'nonexist.xml'), 'x', None, None, None, out5)
check('modify missing input', not ok, (ok, errs))

# ---------- 7. Excel 模板 + 智能读取 ----------
try:
    import openpyxl
    tpl = os.path.join(TMP, 'tpl.xlsx')
    m.make_template(tpl)
    wb = openpyxl.load_workbook(tpl)
    ws = wb.active
    check('tpl A col text format', ws.cell(row=5, column=1).number_format == '@', ws.cell(row=5, column=1).number_format)
    check('tpl minimal: only header', ws['A2'].value is None and ws['D1'].value is None,
          (ws['A2'].value, ws['D1'].value))
    wb.close()

    # 模拟用户在 A 列第 2 行起填码
    wb = openpyxl.load_workbook(tpl)
    ws = wb.active
    ws['A2'] = '10000000000000000001'
    ws['A3'] = '10000000000000000002'
    wb.save(os.path.join(TMP, 'filled.xlsx'))
    wb.close()
    got, errs = m.read_codes_from_excel([os.path.join(TMP, 'filled.xlsx')])
    check('excel A col read', got == test_codes, (got, errs))

    # 用户直接在 A1 表头位置起粘贴（第1行扫描）也能读到
    wb = openpyxl.Workbook()
    ws = wb.active
    ws['A1'] = '10000000000000000001'
    ws['A2'] = '10000000000000000002'
    wb.save(os.path.join(TMP, 'from_a1.xlsx'))
    wb.close()
    got, errs = m.read_codes_from_excel([os.path.join(TMP, 'from_a1.xlsx')])
    check('excel read from row1', got == test_codes, (got, errs))

    # v2.2：码尾带符号、一格多码、杂文字混场
    wb = openpyxl.Workbook()
    ws = wb.active
    ws['A1'] = '10000000000000000006。'
    ws['A2'] = '10000000000000000007.'
    ws['A3'] = "'10000000000000000008'"
    ws['A4'] = '10000000000000000009|10000000000000000010'
    ws['A5'] = '备注：今天没有码'
    ws['A6'] = '12345。'
    wb.save(os.path.join(TMP, 'symbols.xlsx'))
    wb.close()
    got, errs = m.read_codes_from_excel([os.path.join(TMP, 'symbols.xlsx')])
    check('excel symbols stripped', got == ['10000000000000000006', '10000000000000000007',
          '10000000000000000008', '10000000000000000009', '10000000000000000010'], (got, errs))
    check('excel symbols invalid reported', len(errs) == 1 and '12345' in errs[0], errs)

    # 药厂赋码表：J 列有码（A 列是文字表头）
    wb = openpyxl.Workbook()
    ws = wb.active
    ws['A1'] = '产品代码'
    ws['J1'] = '码'
    ws['J2'] = '10000000000000000003'
    ws['J3'] = '10000000000000000004'
    wb.save(os.path.join(TMP, 'factory.xlsx'))
    wb.close()
    got, errs = m.read_codes_from_excel([os.path.join(TMP, 'factory.xlsx')])
    check('excel J col read', got == ['10000000000000000003', '10000000000000000004'], (got, errs))

    # J 列坏码被响亮报告
    wb = openpyxl.Workbook()
    ws = wb.active
    ws['J1'] = '码'
    ws['J2'] = 1.0000000000000000e+19     # 数字型 → 损坏
    ws['J3'] = '123'                    # 3 位 → 长度错
    wb.save(os.path.join(TMP, 'bad.xlsx'))
    wb.close()
    got, errs = m.read_codes_from_excel([os.path.join(TMP, 'bad.xlsx')])
    check('excel bad reported', got == [] and len(errs) == 2, (got, errs))
except ImportError:
    FAIL.append('openpyxl not installed - excel tests skipped')

# ---------- 8. v2.5 官方替换模板 ----------
try:
    import openpyxl as _opx
    rt = os.path.join(TMP, 'replace_tpl.xlsx')
    m.make_replace_template(rt)
    wb = _opx.load_workbook(rt)
    ws = wb.worksheets[0]
    check('rtpl headers', [ws.cell(row=1, column=c).value for c in (1, 2, 3)] == ['序号', '原追溯码', '新追溯码'],
          [ws.cell(row=1, column=c).value for c in (1, 2, 3)])
    check('rtpl text format', ws.cell(row=5, column=2).number_format == '@' and ws.cell(row=5, column=3).number_format == '@', 'fmt')
    wb.close()

    # 模拟填表：正常行 + 符号结尾行 + 坏码行 + 重复行
    wb = _opx.load_workbook(rt)
    ws = wb.worksheets[0]
    ws['B2'] = test_codes[0]              # 正常
    ws['C2'] = new_codes[0] + '。'         # 符号结尾
    ws['B3'] = test_codes[1] + '.'         # 符号结尾
    ws['C3'] = new_codes[1]
    ws['B4'] = '123'                       # 少数字
    ws['C4'] = new_codes[2]
    ws['B5'] = test_codes[0]               # 原码重复
    ws['C5'] = '1.00000000000000000E+19'         # 科学计数法
    wb.save(os.path.join(TMP, 'filled_replace.xlsx'))
    wb.close()
    pairs, errs, row_errs = m.read_replace_pairs([os.path.join(TMP, 'filled_replace.xlsx')])
    check('rpairs count', len(pairs) == 4, len(pairs))
    check('rpairs good', pairs[0]['old'] == test_codes[0] and pairs[0]['new'] == new_codes[0], pairs[0])
    check('rpairs sym stripped', pairs[1]['old'] == test_codes[1] and pairs[1]['new'] == new_codes[1], pairs[1])
    check('rpairs errs reported', len(errs) >= 3, errs)
    check('rpairs row_errs keyed', 4 in row_errs and 5 in row_errs, sorted(row_errs))

    # 错误标注版
    ann = os.path.join(TMP, 'annotated.xlsx')
    m.save_annotated_template(pairs, row_errs, ann, 5)
    wb = _opx.load_workbook(ann)
    ws = wb.worksheets[0]
    check('annotated fill', ws.cell(row=4, column=2).fill.start_color.rgb.endswith('FFFF00'),
          ws.cell(row=4, column=2).fill.start_color.rgb)
    check('annotated note', bool(ws.cell(row=4, column=4).value), ws.cell(row=4, column=4).value)
    wb.close()

    # 与单内码比对 + 按位替换
    xml_codes5 = test_codes + ['10000000000000000005']
    pairs2, errs2, _ = m.read_replace_pairs([os.path.join(TMP, 'filled_replace.xlsx')])
    okp, errsP, plan, _ = m.validate_pairs_against_xml(pairs2, xml_codes5)
    check('vpair plan size', len(plan) == 2, (plan, errsP))
    check('vpair not ok', not okp, errsP)


    # 真实 .xls（xlrd 路径）：用 xlwt 造一份填好的老格式表
    try:
        import xlwt
        wbk = xlwt.Workbook()
        wsh = wbk.add_sheet('Sheet1')
        for c, h in enumerate(['序号', '原追溯码', '新追溯码']):
            wsh.write(0, c, h)
        wsh.write(1, 0, 1); wsh.write(1, 1, test_codes[0] + '。'); wsh.write(1, 2, new_codes[0])
        wsh.write(2, 0, 2); wsh.write(2, 1, test_codes[1]); wsh.write(2, 2, new_codes[1] + '.')
        xls_filled = os.path.join(TMP, 'filled_replace.xls')
        wbk.save(xls_filled)
        xp, xe, xr = m.read_replace_pairs([xls_filled])
        check('xls read pairs', len(xp) == 2 and xe == [], (xp, xe))
        check('xls symbols stripped', xp[0]['old'] == test_codes[0] and xp[1]['new'] == new_codes[1], xp)
        okx, errsX, planX, _ = m.validate_pairs_against_xml(xp, xml_codes5)
        check('xls plan', okx and len(planX) == 2, (okx, errsX, planX))
    except ImportError:
        FAIL.append('xlwt missing - xls write test skipped')

    in5 = os.path.join(TMP, 'in5.xml')
    m.write_xml(in5, m.build_document_xml('0000002', xml_codes5, 'TEST000022', '2026-09-08 11:30:00', 'User1'))
    out5b = os.path.join(TMP, 'out5b.xml')
    okr, errsR = m.modify_xml(in5, None, None, None, None, out5b, replacements=plan)
    check('repl modify ok', okr, errsR)
    r5 = m.inspect_xml(out5b)
    check('repl count kept', r5['count'] == 3, r5['count'])
    check('repl applied', r5['codes'][0] == new_codes[0] and r5['codes'][1] == new_codes[1]
          and r5['codes'][2] == '10000000000000000005', r5['codes'])
    check('repl order kept', r5['codes'][0] != xml_codes5[0] and r5['codes'][2] == xml_codes5[2], r5['codes'])

    # 原码不在单内 → 报错
    pairs3 = [{'row': 2, 'old': '11111111111111111111', 'new': new_codes[0], 'raw_old': '', 'raw_new': ''}]
    okp3, errsP3, plan3, re3 = m.validate_pairs_against_xml(pairs3, xml_codes5)
    check('vpair missing old', not okp3 and any('不存在' in e for e in errsP3) and plan3 == [] and 2 in re3,
          (errsP3, plan3, re3))
except ImportError:
    FAIL.append('openpyxl missing - v2.5 tests skipped')

# ---------- 8. 备份 ----------
src = os.path.join(TMP, 'backup_src.xml')
m.write_xml(src, content)
b1 = m.backup_file(src, 2)
check('backup exists', os.path.exists(b1), b1)
b2 = m.backup_file(src, 2)
check('backup no overwrite', b1 != b2 and os.path.exists(b2) and os.path.exists(b1), (b1, b2))
check('backup name has count', '原2码' in b1, b1)
import re as _re
check('backup name has ts', _re.search(r'_\d{8}_\d{6}_', b1), b1)

# ---------- 9. v3.3 提取汇总（zip/xlsx → 审核 → 统计/导入文件） ----------
try:
    import openpyxl as _oxl
    import zipfile as _zipmod

    def _make_fuma(path, rows):
        """造一份仿真的赋码表（9列，表头名与真实平台导出一致）。
        rows: (产品名称, 批号, 码原值, 流水号)。列位故意不同于 J/B/D/L，
        以验证表头名定位（而非写死列位）。"""
        wb = _oxl.Workbook()
        ws = wb.active
        ws.title = 'sheet1'
        for c, h in enumerate(['产品代码', '产品名称', '规格型号', '批号', '生产日期',
                               '失效日期', '码级别', '码', '流水号（物流码）'], 1):
            ws.cell(row=1, column=c, value=h)
        r = 2
        for product, batch, code, serial in rows:
            ws.cell(row=r, column=2, value=product)
            ws.cell(row=r, column=4, value=batch)
            ws.cell(row=r, column=8, value=code)
            ws.cell(row=r, column=9, value=serial)
            r += 1
        wb.save(path)
        wb.close()

    ec1, ec2, ec3 = '10000000000000000006', '10000000000000000007', '10000000000000000008'
    ec9 = '10000000000000000009'
    fuma1 = os.path.join(TMP, 'fuma1.xlsx')
    fuma2 = os.path.join(TMP, 'fuma2.xlsx')
    _make_fuma(fuma1, [('产品甲', 'BATCH0001', ec1, 1),
                       ('产品甲', 'BATCH0001', ec2, 2),
                       ('产品甲', 'BATCH0001', ec3, 3)])
    _make_fuma(fuma2, [('产品乙', 'BATCH0002', ec9, 1),
                       ('产品乙', 'BATCH0002', ec1, 2)])  # ec1 跨文件重复

    resA = m.run_extract([fuma1, fuma2])
    check('extract ok', resA['ok'] and not resA['errors'], resA['errors'])
    check('extract per_file', resA['per_file'] == {'fuma1.xlsx': 3, 'fuma2.xlsx': 2}, resA['per_file'])
    check('extract dedup', len(resA['dedup_rows']) == 4 and resA['total'] == 4, resA['total'])
    check('extract dup info', len(resA['duplicates']) == 1
          and resA['duplicates'][0]['code'] == ec1
          and 'fuma1' in resA['duplicates'][0]['first']
          and 'fuma2' in resA['duplicates'][0]['again'], resA['duplicates'])
    check('extract groups', resA['groups'] == [
        ('产品甲', 'BATCH0001', 3, ['fuma1.xlsx']),
        ('产品乙', 'BATCH0002', 1, ['fuma2.xlsx'])], resA['groups'])
    check('extract keep-first order', [r['code'] for r in resA['dedup_rows']] == [ec1, ec2, ec3, ec9],
          [r['code'] for r in resA['dedup_rows']])

    # 表头名定位：故意把码放在 H 列（不是 J 列）也能读到
    check('extract header locate', resA['all_rows'][0]['row'] == 2
          and resA['all_rows'][0]['src'] == 'fuma1.xlsx', resA['all_rows'][0])

    # 生成两个文件 → 新建导入文件能被 read_codes_from_excel 原样读回
    stat_out = os.path.join(TMP, 'stat_out.xlsx')
    imp_out = os.path.join(TMP, 'imp_out.xlsx')
    m.write_extract_stats(resA['groups'], resA['total'], resA['dedup_rows'],
                          resA['duplicates'], resA['n_files'], stat_out)
    m.write_extract_import(resA['dedup_rows'], imp_out)
    back_codes, back_errs = m.read_codes_from_excel([imp_out])
    check('extract import readable', back_codes == [ec1, ec2, ec3, ec9] and back_errs == [],
          (back_codes, back_errs))
    wbs = _oxl.load_workbook(stat_out)
    wss = wbs.worksheets[0]
    check('extract stat total', wss.cell(row=4, column=1).value == '合计'
          and wss.cell(row=4, column=3).value == 4, (wss.cell(row=4, column=1).value,
                                                     wss.cell(row=4, column=3).value))
    check('extract stat group row', wss.cell(row=2, column=1).value == '产品甲'
          and wss.cell(row=2, column=2).value == 'BATCH0001'
          and wss.cell(row=2, column=3).value == 3, (wss.cell(row=2, column=1).value,
                                                     wss.cell(row=2, column=3).value))
    wsd = wbs.worksheets[1]
    check('extract stat detail rows', wsd.max_row == 5
          and wsd.cell(row=2, column=3).value == ec1, wsd.max_row)
    check('extract stat dup note', wss.cell(row=6, column=1).value and '共 4 件' in wss.cell(row=6, column=1).value
          and wss.cell(row=7, column=1).value and '重复码 1 个' in wss.cell(row=7, column=1).value,
          (wss.cell(row=6, column=1).value, wss.cell(row=7, column=1).value))
    wbs.close()

    # 坏码/漏码拦截：19位码、科学计数法、有产品但码为空
    fuma3 = os.path.join(TMP, 'fuma3.xlsx')
    _make_fuma(fuma3, [('产品甲', 'BATCH0003', ec2[:19], 1),
                       ('产品甲', 'BATCH0003', '1.00000000000000000E+19', 2),
                       ('产品甲', 'BATCH0003', '', 3)])
    resB = m.run_extract([fuma3])
    check('extract block not ok', not resB['ok'], resB)
    check('extract block 3 errors', len(resB['errors']) == 3, resB['errors'])
    check('extract block msg', any('不是20位' in e for e in resB['errors'])
          and any('科学计数法' in e for e in resB['errors'])
          and any('疑似漏码' in e for e in resB['errors']), resB['errors'])

    # zip 直接提取 + 嵌套 zip / .xls 成员报错
    z1 = os.path.join(TMP, 'fuma1.zip')
    with _zipmod.ZipFile(z1, 'w') as zf:
        zf.write(fuma1, 'fuma1.xlsx')
    resC = m.run_extract([z1])
    check('extract zip ok', resC['ok'] and resC['total'] == 3 and resC['tempdir'], resC['errors'])
    z2 = os.path.join(TMP, 'nested.zip')
    with _zipmod.ZipFile(z2, 'w') as zf:
        zf.write(z1, 'inner.zip')
    resD = m.run_extract([z2])
    check('extract nested zip blocked', not resD['ok'] and any('嵌套' in e for e in resD['errors']), resD['errors'])
    try:
        import xlwt as _xwt
        xls_f = os.path.join(TMP, 'old.xls')
        wbx = _xwt.Workbook()
        wbx.add_sheet('Sheet1')  # xlwt 至少要一个工作表才能保存
        wbx.save(xls_f)
        z3 = os.path.join(TMP, 'withxls.zip')
        with _zipmod.ZipFile(z3, 'w') as zf:
            zf.write(xls_f, 'old.xls')
        resE = m.run_extract([z3])
        check('extract xls blocked', not resE['ok'] and any('另存为 .xlsx' in e for e in resE['errors']), resE['errors'])
    except ImportError:
        FAIL.append('xlwt missing - extract xls member test skipped')
    if resC.get('tempdir') and os.path.isdir(resC['tempdir']):
        import shutil as _sh
        _sh.rmtree(resC['tempdir'], ignore_errors=True)
except ImportError:
    FAIL.append('openpyxl missing - v3.3 extract tests skipped')

print(f'PASS={PASS} FAIL={len(FAIL)}')
for f_ in FAIL:
    print('FAIL ->', f_)
sys.exit(1 if FAIL else 0)
