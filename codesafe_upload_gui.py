#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
码上放心出库 XML 工具 (GUI) v3.3
================================
扫码枪故障替代方案 · 图形界面版
两个功能页面：
  1. 新建 —— 从追溯码生成全新出库 XML（终端号SN/单号/时间可填，操作员固定 User1）
  2. 修改 —— 在已有 XML 上改单号/时间（可选：手动改码 / 批量导入替换全部码）

v2.0 相对 v1.0 的修订（2026-09-08 评审结论落实）：
  1. Excel 智能识别：优先 J 列（药厂赋码表），其次 A 列（本工具生成的模板），两者都认
  2. 生成的 Excel 模板 A 列预设为文本格式（number_format='@'），杜绝 20 位码被转科学计数法
  3. 终端号 SN 可配置（默认内置占位值，保存在 exe 同目录 codesafe_tool_config.json，自动记忆）
  4. 修改页"手动改码"模式自动预填当前 XML 里的全部码，可逐行增删改
  5. 输出换行符与扫码枪原版一致（CRLF）
  6. 原属性读取改用 ElementTree 解析，不再依赖正则假定属性顺序
  7. 出库时间强校验 YYYY-MM-DD HH:MM:SS，并提供"现在"按钮一键填当前时间
  8. 备份文件名带时间戳与原码数（xxx_备份_YYYYMMDD_HHMMSS_原N码.xml），不再互相覆盖
  9. 删除死代码，模板生成收敛为唯一函数 build_document_xml()

v2.1 修订（2026-09-08 用户实测反馈）：
  10. Excel 模板极简化：只保留 A 列表头「追溯码」，删除全部填写说明文字
  11. 两个页面的「生成」按钮固定在页面底部：高 DPI 缩放/矮窗口下不再被挤出可视区
  12. Excel 读取从第 1 行开始扫描（表头等文字自动跳过），从 A1 起粘贴也不丢码

v2.2 修订（2026-09-08 用户实测反馈）：
  13. 码尾/码间任何非数字字符都视为分隔符：逗号、句号(。/.)、竖线、反斜杠、顿号、
      分号、引号、空格等符号结尾的码自动剥离符号（如「12345...。」→ 12345...）；
      一个单元格里含多个码也可拆出。纯数字段交由校验，坏码依旧响亮报错

v2.3 修订（2026-09-08 用户实测反馈）：
  14. 修改页默认保存文件名跟随新填的单号（如填 TEST000033 → 默认存为
      SalesWareHouseOut_TEST000033.xml），不再沿用原文件名
  15. 新增 v+ 按钮（两页都有）：点一下单号自动加 -v1，再点变 -v2/-v3…；
      修改页单号留空时按原文件单号起算

v2.4 修订（2026-09-08 用户实测反馈）：
  16. 修改页未填新单号时，默认保存名直接用原单号（SalesWareHouseOut_TEST000022.xml），
      不再加 _v2 后缀；同名保存前仍会自动备份原文件，原件不会丢

v2.5 修订（2026-09-08 用户需求）：
  17. 新增官方《追溯码批量替换模板》支持：严格按官方格式生成（序号|原追溯码|新追溯码），
      修改页第四个选项「按官方替换模板改码」，指哪换哪、其余码原位不动
  18. .xls/.xlsx 双格式读取（xlrd/openpyxl）；码尾带任何符号自动剥离，只读数字进 XML
  19. 导入即校验：重复码、少数字/多位、一格多码、原码不在单内、原码多次出现均明确报行号；
      可生成「错误标注版」模板（问题单元格黄色标注+D列说明）；确认后可强制生成（跳过问题行）

v2.6 修订（2026-09-08 用户实测反馈）：
  20. 顶栏新增第三个页面「替换」（新建｜修改｜替换）：替换功能从「修改」页独立成页，
      页面内左右两个输入框（左=旧追溯码，右=新追溯码，逐行一一对应）
  21. 「修改」页恢复三项模式（不改码/手动改码/批量替换全部）；官方替换模板的
      生成/导入/标注版全部移入「替换」页

v3.2 修订（2026-10-13 用户实测反馈）：
  22. 修复高DPI缩放（如150%）下默认窗口高度超过屏幕可视区、底部「生成」按钮
      被任务栏遮挡的问题：启动时用 SPI_GETWORKAREA 取真实工作区（自动排除
      任务栏），必要时收小窗口并居中；渲染后再兜底校准一次。任何环境下
      API 异常都静默跳过，不影响启动。

v3.3 修订（2026-11-21 用户需求）：
  23. 顶部新增第四个页面「提取」（新建｜修改｜替换｜提取）：把码上放心平台导出的
      赋码表（zip 压缩包或 .xlsx，可多选）一次提取成两个文件——
        ① 提取汇总_统计_时间.xlsx：sheet「统计」= 产品名称|批号|件数|来源文件 + 合计行；
          sheet「明细」= 每码一行留档（产品|批号|码|来源|行号），供审核备查
        ② 新建导入_N码_时间.xlsx：A列纯码、文本格式，与「新建」页自产模板同构，
          直接「导入Excel追溯码」即可，不打乱新建录入
  24. 提取审核过程（先审核、后生成，两步走）：按表头名定位 码/产品名称/批号/流水号
      列（缺表头时回退 J/B/D/L 固定列位）；坏码（非20位/科学计数法/数字格式损坏）
      与空码行（疑似漏码）响亮拦截；重复码（文件内+跨文件）自动排除、保留首次出现
      并在报告中列明；流水号断号给出“源表可能缺行”提醒（不阻断）。
  25. 统计口径：1个追溯码=1件；分组键=产品名称+批号；合计=各组之和。

v3.4 修订（2026-11 开源版）：
  26. 开源脱敏：默认终端号 SN 改为通用占位 0000001（真实设备号在界面填一次即自动记忆）；
      删除测试中依赖作者本机文件的用例
  27. 去除内嵌的官方《追溯码批量替换模板》原件，改为代码仿制官方版式
      （宋体11pt、三列表头、列宽、文本格式、序号预填）——.xls 用 xlwt 生成，
      .xlsx/.xlsm 用 openpyxl 生成；本仓库不分发任何第三方原始文件

运行：python codesafe_upload_gui.py   （Windows + Python 3.8+，tkinter 内置）
打包：PyInstaller --onefile --windowed（见文末说明）
"""

import json
import os
import re
import shutil
import sys
from collections import Counter
from datetime import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

APP_NAME = '码上放心出库XML工具'
DEFAULT_SN = '0000001'
FIXED_ACTOR = 'User1'

CODE_RE = re.compile(r'^\d{20}$')
NON_DIGIT_RE = re.compile(r'[^0-9]+')
SCI_RE = re.compile(r'^\d+(?:\.\d+)?[Ee][+-]?\d+$')
DT_RE = re.compile(r'^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$')
SN_RE = re.compile(r'^\d{1,16}$')

CRLF = '\r\n'

# 开源版 v3.4：不再内嵌官方模板原件，改由 make_replace_template 代码仿制官方版式



# ======================================================================
# 一、配置（终端号 SN 的小口子：exe 同目录 json，自动记忆）
# ======================================================================

def app_dir():
    """exe 所在目录（打包后）或脚本所在目录（源码运行）。"""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _config_path():
    return os.path.join(app_dir(), 'codesafe_tool_config.json')


def load_config():
    try:
        with open(_config_path(), encoding='utf-8') as f:
            cfg = json.load(f)
        sn = str(cfg.get('sn', '')).strip()
        return {'sn': sn if SN_RE.match(sn) else DEFAULT_SN}
    except Exception:
        return {'sn': DEFAULT_SN}


def save_config(cfg):
    try:
        with open(_config_path(), 'w', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass  # 只读目录下静默降级，不影响生成


# ======================================================================
# 二、核心逻辑（与界面无关，可单独测试）
# ======================================================================

def esc(s):
    """XML 属性值转义。"""
    return (str(s).replace('&', '&amp;').replace('<', '&lt;')
            .replace('>', '&gt;').replace('"', '&quot;'))


def _classify_cell(v):
    """对 Excel 单元格值分类（v2.2：任何非数字字符都视为码的分隔符/结尾符）。
    返回 None（整格跳过）/ ('valid', 一个码) / ('multi', 多个码) /
    ('invalid', 展示值, 提示)。
    码尾/码间的 , . | \ 、 ; ' 。 等符号自动剥离；表头等无数字的纯文字整格跳过；
    数字型单元格视为已被 Excel 损坏，响亮报错而非静默跳过。"""
    if v is None:
        return None
    if isinstance(v, float) and v != v:  # NaN
        return None
    if isinstance(v, (int, float)):
        return ('invalid', str(v), '该单元格是数字格式，20位码可能已被Excel损坏，请把码列设为文本格式后重新填写')
    s = str(v).strip()
    if not s:
        return None
    if SCI_RE.search(s):
        return ('invalid', s, '科学计数法，疑似码已被Excel转换，请把码列设为文本格式后重新填写')
    parts = [t for t in NON_DIGIT_RE.split(s) if t]
    if not parts:
        return None  # 无任何数字（表头/说明等纯文字）
    good = [t for t in parts if CODE_RE.match(t)]
    if good and len(good) == len(parts):
        return ('valid', good[0]) if len(good) == 1 else ('multi', good)
    if len(parts) == 1:
        hint = (f'不是20位数字（当前{len(parts[0])}位）' if parts[0].isdigit()
                else '未拆出完整20位数字段')
        return ('invalid', s, hint)
    bad = '、'.join(t for t in parts if not CODE_RE.match(t))
    return ('invalid', s, f'拆分出非20位数字段: {bad}')


def _scan_column(ws, col, base):
    """扫描工作表某一列（第1行起，表头等文字自动跳过），返回 (有效码列表, 错误列表)。"""
    valid, invalid = [], []
    for r in range(1, ws.max_row + 1):
        res = _classify_cell(ws.cell(row=r, column=col).value)
        if res is None:
            continue
        if res[0] == 'valid':
            valid.append(res[1])
        elif res[0] == 'multi':
            valid.extend(res[1])
        else:
            invalid.append(f'{base} 第{r}行: {res[1]} —— {res[2]}')
    return valid, invalid


def read_codes_from_excel(paths):
    """智能读取追溯码：每个工作表优先 J 列（药厂赋码表），其次 A 列（本工具模板）。
    返回 (码列表, 错误列表)。"""
    import openpyxl
    codes, errors = [], []
    for p in paths:
        base = os.path.basename(p)
        try:
            wb = openpyxl.load_workbook(p, data_only=False)
        except Exception as e:
            errors.append(f'无法打开 {base}: {e}')
            continue
        try:
            chosen = None  # (valid, invalid)
            first_invalid_only = None
            for ws in wb.worksheets:
                vj, ij = _scan_column(ws, 10, base)   # J 列
                if vj:
                    chosen = (vj, ij)
                    break
                va, ia = _scan_column(ws, 1, base)    # A 列
                if va:
                    chosen = (va, ia)
                    break
                if ij and first_invalid_only is None:
                    first_invalid_only = ([], ij)
                if ia and first_invalid_only is None:
                    first_invalid_only = ([], ia)
            if chosen is None:
                chosen = first_invalid_only
            if chosen is None:
                errors.append(f'{base}: 未找到追溯码（请确认码写在 J 列或 A 列）')
                continue
            v, i = chosen
            if v:
                codes.extend(v)
            errors.extend(i)
        finally:
            wb.close()
    return codes, errors


def parse_codes_from_text(text):
    """从多行文本解析追溯码（v2.2：任何非数字字符都视为码的结尾/分隔符）。
    逗号、句号(。/.)、竖线、反斜杠、顿号、分号、引号、空格、换行等符号结尾均可，
    如「10000000000000000006。」会取出码 10000000000000000006。
    纯数字段作为码候选返回，交由 validate_codes 校验；
    科学计数法行保留原样以便校验时给出精准提示。"""
    tokens = []
    for line in text.splitlines():
        line = line.strip()
        if not line:
            continue
        if SCI_RE.search(line):
            tokens.append(line)
            continue
        tokens.extend(t for t in NON_DIGIT_RE.split(line) if t)
    return tokens


def validate_codes(codes):
    """校验：20位数字、无重复。返回 (是否通过, 错误列表)。"""
    errors = []
    for i, c in enumerate(codes, 1):
        if not CODE_RE.match(c):
            hint = ''
            if SCI_RE.match(c):
                hint = '（疑似被Excel转为科学计数法，请把码列设为文本格式后重新填写）'
            errors.append(f'第{i}个码格式异常（须为20位数字）: {c} {hint}'.rstrip())
    for c, n in Counter(codes).items():
        if n > 1:
            errors.append(f'重复码（出现{n}次）: {c}')
    return (len(errors) == 0), errors


def clip_errors(errors, limit=30):
    """错误太多时截断显示，避免弹窗巨长。"""
    if len(errors) <= limit:
        return '\n'.join(errors)
    return '\n'.join(errors[:limit]) + f'\n……（其余 {len(errors) - limit} 条略）'


def build_document_xml(sn, codes, corp_order_id, act_date, actor):
    """按扫码枪原版结构生成全新出库 XML（UTF-8 带 BOM 由写文件函数处理，CRLF 换行）。"""
    data_lines = CRLF.join(
        f'        <Data Code="{esc(c)}" Actor="{esc(actor)}" ActDate="{esc(act_date)}" '
        f'ToCorpID="" CorpOrderID="{esc(corp_order_id)}" />'
        for c in codes)
    return (
        '<?xml version="1.0" encoding="UTF-8"?>' + CRLF +
        '<Document xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" '
        'noNamespaceSchemaLocation="终端接口XML Schema-3.0.xsd" '
        f'SN="{esc(sn)}" Version="3.0" License="01">' + CRLF +
        '  <Events>' + CRLF +
        '    <Event Name="SalesWareHouseOut" MainAction="WareHouseOut">' + CRLF +
        '      <DataField>' + CRLF +
        data_lines + CRLF +
        '      </DataField>' + CRLF +
        '    </Event>' + CRLF +
        '  </Events>' + CRLF +
        '</Document>')  # 末尾不带换行，与扫码枪原版一致


def write_xml(path, content):
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        f.write(content)


def inspect_xml(path):
    """解析码上放心出库 XML。返回 dict：ok/error/sn/count/codes/corps/dates/actors/has_bom。"""
    import xml.etree.ElementTree as ET
    info = {'ok': False, 'error': '', 'sn': '', 'count': 0, 'codes': [],
            'corps': [], 'dates': [], 'actors': [], 'has_bom': False}
    try:
        with open(path, 'rb') as f:
            info['has_bom'] = f.read(3) == b'\xef\xbb\xbf'
        tree = ET.parse(path)
        root = tree.getroot()
        info['sn'] = root.get('SN', '') or ''
        datafield = root.find('Events/Event/DataField')
        if datafield is None:
            info['error'] = '未找到 Events/Event/DataField 节点，请确认是码上放心出库XML'
            return info
        datas = datafield.findall('Data')
        info['codes'] = [d.get('Code', '') or '' for d in datas]
        info['count'] = len(datas)
        info['corps'] = sorted({d.get('CorpOrderID', '') or '' for d in datas})
        info['dates'] = sorted({d.get('ActDate', '') or '' for d in datas})
        info['actors'] = sorted({d.get('Actor', '') or '' for d in datas})
        info['ok'] = True
    except Exception as e:
        info['error'] = f'无法解析该文件: {e}'
    return info


def backup_file(path, code_count=None):
    """带时间戳与原码数的备份名，绝不覆盖旧备份。"""
    stem, ext = os.path.splitext(path)
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    n = f'_原{code_count}码' if code_count is not None else ''
    bak = f'{stem}_备份_{ts}{n}{ext or ".xml"}'
    i = 2
    while os.path.exists(bak):  # 同秒或重名时递增序号，绝不覆盖旧备份
        bak = f'{stem}_备份_{ts}_{i}{n}{ext or ".xml"}'
        i += 1
    shutil.copy2(path, bak)
    return bak


def modify_xml(input_path, corp_order_id, act_date, actor, codes, output_path, replacements=None):
    """修改已有 XML：改属性（留空保留原值）+ 可选整批换码（codes）+ 可选按位替换
    （replacements=[(Data序号, 新码)]，v2.5 官方替换模板用）。
    保留原文件的 SN、ToCorpID、缩进与 CRLF。返回 (ok, errors)。"""
    import xml.etree.ElementTree as ET
    try:
        with open(input_path, encoding='utf-8-sig', newline='') as f:
            content = f.read()
    except Exception as e:
        return False, [f'无法读取原文件: {e}']

    try:
        root = ET.fromstring(content)
        datafield = root.find('Events/Event/DataField')
        datas = datafield.findall('Data') if datafield is not None else []
    except Exception as e:
        return False, [f'原文件不是可解析的XML: {e}']
    if not datas:
        return False, ['原文件中没有找到任何追溯码（Data节点），请确认是码上放心出库XML']

    first = datas[0]
    actor_v = first.get('Actor', '') or FIXED_ACTOR
    actdate_v = first.get('ActDate', '') or ''
    tocorp_v = first.get('ToCorpID', '') or ''
    corp_v = first.get('CorpOrderID', '') or ''
    if actor:
        actor_v = actor
    if act_date:
        actdate_v = act_date
    if corp_order_id:
        corp_v = corp_order_id

    # 属性替换（用 lambda 作替换串，避免用户输入里的反斜杠被 re.sub 误解释）
    if actor:
        content = re.sub(r'Actor="[^"]*"', lambda m: f'Actor="{esc(actor_v)}"', content)
    if act_date:
        content = re.sub(r'ActDate="[^"]*"', lambda m: f'ActDate="{esc(actdate_v)}"', content)
    if corp_order_id:
        content = re.sub(r'CorpOrderID="[^"]*"', lambda m: f'CorpOrderID="{esc(corp_v)}"', content)

    # 可选：整批换码（内部再校验一次，防御未来调用方漏检）
    if codes is not None:
        okc, errc = validate_codes(codes)
        if not okc:
            return False, errc
        m_open = re.search(r'<DataField>\r?\n', content)
        m_close = re.search(r'(\r?\n[ \t]*)</DataField>', content)
        if not m_open or not m_close:
            return False, ['原文件缺少 DataField 区块，无法换码']
        s = m_open.end()
        e = m_close.start()
        indent_close = m_close.group(1)  # 保留关闭标签前的缩进与换行风格
        lines = CRLF.join(
            f'        <Data Code="{esc(c)}" Actor="{esc(actor_v)}" ActDate="{esc(actdate_v)}" '
            f'ToCorpID="{esc(tocorp_v)}" CorpOrderID="{esc(corp_v)}" />'
            for c in codes)
        content = content[:s] + lines + indent_close + '</DataField>' + content[m_close.end():]

    # 可选：按位替换指定码（v2.5 官方替换模板；从后往前替换避免位置偏移）
    if replacements:
        data_pat = re.compile(r'<Data\b[^>]*\bCode="([^"]*)"')
        matches = list(data_pat.finditer(content))
        if len(matches) != len(datas):
            return False, ['文件结构与解析结果不一致，中止修改以保安全']
        for idx, new_code in sorted(replacements, key=lambda t: -t[0]):
            if idx < 0 or idx >= len(matches):
                return False, [f'替换位置越界（第{idx + 1}个码），中止修改']
            m = matches[idx]
            seg = m.group(0)
            s1 = m.start(1) - m.start(0)
            e1 = m.end(1) - m.start(0)
            new_seg = seg[:s1] + esc(new_code) + seg[e1:]
            content = content[:m.start(0)] + new_seg + content[m.end(0):]

    write_xml(output_path, content)
    return True, None


def make_template(output_path):
    """生成追溯码填写模板（Excel）：只有 A 列（表头「追溯码」），无任何说明文字。
    A 列预设文本格式（number_format='@'），长数字不会被 Excel 转科学计数法。"""
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '追溯码'
    ws['A1'] = '追溯码'
    ws['A1'].font = Font(bold=True)
    # A 列预设文本格式：长数字不会被 Excel 转科学计数法
    for r in range(2, 1001):
        ws.cell(row=r, column=1).number_format = '@'
    ws.column_dimensions['A'].width = 34
    ws.freeze_panes = 'A2'
    wb.save(output_path)


def now_str():
    return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def bump_order_label(s):
    """单号后缀递增（v2.3）：TEST000011 → TEST000011-v1 → TEST000011-v2 …
    空值返回空串；已有 -vN 后缀则递增。"""
    s = (s or '').strip().rstrip('-')
    if not s:
        return ''
    m = re.match(r'^(.*?)(?:-v(\d+))?$', s)
    base, n = m.group(1), int(m.group(2) or 0)
    return f'{base}-v{n + 1}'


# ======================================================================
# 二之五、官方替换模板（v2.5：序号 | 原追溯码 | 新追溯码，指哪换哪）
# ======================================================================

OLD_HEADERS = ('原追溯码', '旧追溯码', '原代码', '旧代码', '原码')
NEW_HEADERS = ('新追溯码', '新代码', '新码')


def _official_header_texts():
    """《追溯码批量替换模板》三列表头。"""
    return ('序号', '原追溯码', '新追溯码')


def _xlwt_official_styles():
    """xlwt 版官方版式：宋体11pt + 文本格式（表头居中）。返回 (表头样式, 单元格样式)。"""
    import xlwt
    font_song = xlwt.Font()
    font_song.name = '宋体'
    font_song.height = 220  # 11pt
    style_hdr = xlwt.XFStyle()
    style_hdr.font = font_song
    style_hdr.alignment = xlwt.Alignment()
    style_hdr.alignment.horz = xlwt.Alignment.HORZ_CENTER
    style_hdr.alignment.vert = xlwt.Alignment.VERT_CENTER
    style_hdr.num_format_str = '@'
    style_cell = xlwt.XFStyle()
    style_cell.font = font_song
    style_cell.num_format_str = '@'
    return style_hdr, style_cell


def make_replace_template(output_path, rows=500):
    """生成《追溯码批量替换模板》（开源版 v3.4：代码仿制官方版式，不含任何第三方文件）。
    版式：宋体11pt、三列表头（序号|原追溯码|新追溯码）、官方列宽、文本格式、A列序号预填。
    .xls 用 xlwt 生成；.xlsx/.xlsm 用 openpyxl 生成；无 xlwt 时 .xls 自动降级为 .xlsx。"""
    ext = os.path.splitext(output_path)[1].lower()
    if ext == '.xls':
        try:
            import xlwt
            wb = xlwt.Workbook()
            ws = wb.add_sheet('Sheet1')
            style_hdr, style_cell = _xlwt_official_styles()
            for i, w in enumerate((2015, 5471, 5697)):
                ws.col(i).width = w
            for c, h in enumerate(_official_header_texts()):
                ws.write(0, c, h, style_hdr)
            for r in range(1, max(int(rows), 6) + 1):
                ws.write(r, 0, str(r), style_cell)  # 文本型序号
            wb.save(output_path)
            return output_path
        except ImportError:
            output_path = output_path + '.xlsx'  # 无 xlwt：降级为 xlsx 仿制

    # openpyxl 仿制（.xlsx/.xlsm，或 .xls 降级路径）
    import openpyxl
    from openpyxl.styles import Font, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    song = Font(name='宋体', size=11)
    center = Alignment(horizontal='center', vertical='center')
    for c, h in zip((1, 2, 3), _official_header_texts()):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = song
        cell.alignment = center
        cell.number_format = '@'
    for col, w in (('A', 2015 / 256), ('B', 5471 / 256), ('C', 5697 / 256)):
        ws.column_dimensions[col].width = w
    for r in range(2, max(int(rows), 6) + 2):
        ws.cell(row=r, column=1, value=str(r - 1)).font = song
        for c in (1, 2, 3):
            ws.cell(row=r, column=c).number_format = '@'
    ws.freeze_panes = 'A2'
    wb.save(output_path)
    return output_path


def _cell_digits(v):
    """从单元格提取数字段（v2.5：任何非数字字符都是分隔符，只读数字）。
    返回 (数字段列表, 错误信息或None)。数字型浮点视为已被Excel损坏。"""
    if v is None:
        return [], None
    if isinstance(v, float) and v != v:  # NaN
        return [], None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and not float(v).is_integer():
            return [], '数字格式(含小数/科学计数法)，码可能已被Excel损坏，请把码列设为文本格式'
        return [str(int(v))], None
    s = str(v).strip()
    if not s:
        return [], None
    if SCI_RE.search(s):
        return [], '科学计数法，码可能已被Excel损坏，请把码列设为文本格式后重新填写'
    return [g for g in NON_DIGIT_RE.split(s) if g], None


def read_replace_pairs(paths):
    """读取填好的官方替换模板（.xls 用 xlrd，.xlsx/.xlsm 用 openpyxl）。
    返回 (pairs, errors, row_errors)：
      pairs = [{'row':Excel行号,'old':20位或None,'new':20位或None,
                'raw_old':显示值,'raw_new':显示值}]
      errors = 全部问题（含行号，弹窗用）；row_errors = {行号:[问题]}（标注用）"""
    pairs, errors, row_errors = [], [], {}
    for p in paths:
        base = os.path.basename(p)
        ext = os.path.splitext(p)[1].lower()
        rows_data = []
        try:
            if ext == '.xls':
                import xlrd
                book = xlrd.open_workbook(p)
                ws = book.sheet_by_index(0)
                hdr, col_old, col_new = 0, 1, 2
                for r in range(min(ws.nrows, 10)):
                    vals = [str(ws.cell_value(r, c)).strip() for c in range(ws.ncols)]
                    if any(v in OLD_HEADERS or v in NEW_HEADERS for v in vals):
                        hdr = r
                        for i, v in enumerate(vals):
                            if v in OLD_HEADERS:
                                col_old = i
                            if v in NEW_HEADERS:
                                col_new = i
                        break
                for r in range(hdr + 1, ws.nrows):
                    old_raw = ws.cell_value(r, col_old) if col_old < ws.ncols else None
                    new_raw = ws.cell_value(r, col_new) if col_new < ws.ncols else None
                    rows_data.append((r + 1, old_raw, new_raw))
            else:
                import openpyxl
                wb = openpyxl.load_workbook(p, data_only=False)
                ws = wb.worksheets[0]
                hdr, col_old, col_new = 1, 2, 3
                for r in range(1, min(ws.max_row, 10) + 1):
                    vals = [str(ws.cell(row=r, column=c).value or '').strip()
                            for c in range(1, ws.max_column + 1)]
                    if any(v in OLD_HEADERS or v in NEW_HEADERS for v in vals):
                        hdr = r
                        for i, v in enumerate(vals, start=1):
                            if v in OLD_HEADERS:
                                col_old = i
                            if v in NEW_HEADERS:
                                col_new = i
                        break
                for r in range(hdr + 1, ws.max_row + 1):
                    old_raw = ws.cell(row=r, column=col_old).value
                    new_raw = ws.cell(row=r, column=col_new).value
                    rows_data.append((r, old_raw, new_raw))
                wb.close()
        except Exception as e:
            errors.append(f'无法打开 {base}: {e}')
            continue

        for (rno, old_raw, new_raw) in rows_data:
            og, oe = _cell_digits(old_raw)
            ng, ne = _cell_digits(new_raw)
            has_old = bool(og) or oe is not None
            has_new = bool(ng) or ne is not None
            if not has_old and not has_new:
                continue  # 整行空

            def _err(msg):
                errors.append(f'{base} {msg}')
                row_errors.setdefault(rno, []).append(msg)

            if oe:
                _err(f'第{rno}行 原追溯码: {oe}')
            if ne:
                _err(f'第{rno}行 新追溯码: {ne}')
            old = og[0] if len(og) == 1 else None
            new = ng[0] if len(ng) == 1 else None
            if len(og) > 1:
                _err(f'第{rno}行 原追溯码一格里有多个数字段，无法确定原码（一格只填一个码）')
            if len(ng) > 1:
                _err(f'第{rno}行 新追溯码一格里有多个数字段，无法确定新码（一格只填一个码）')
            if not og and oe is None:
                _err(f'第{rno}行 原追溯码为空')
            if not ng and ne is None:
                _err(f'第{rno}行 新追溯码为空')
            if old is not None and (len(old) != 20 or not old.isdigit()):
                _err(f'第{rno}行 原追溯码不是20位数字: {old}（当前{len(old)}位；若该格为数字格式，码可能已被Excel损坏）')
            if new is not None and (len(new) != 20 or not new.isdigit()):
                _err(f'第{rno}行 新追溯码不是20位数字: {new}（当前{len(new)}位；若该格为数字格式，码可能已被Excel损坏）')
            if old and new and old == new:
                _err(f'第{rno}行 原追溯码与新追溯码相同，无需替换')
            pairs.append({'row': rno, 'old': old, 'new': new,
                          'raw_old': '' if old_raw is None else str(old_raw).strip(),
                          'raw_new': '' if new_raw is None else str(new_raw).strip()})

        # 跨行查重
        seen_old, seen_new = {}, {}
        for pr in pairs:
            rno = pr['row']
            if pr['old'] is not None:
                if pr['old'] in seen_old:
                    msg = f'第{rno}行 原追溯码与第{seen_old[pr["old"]]}行重复（一个原码只能替换一次）: {pr["old"]}'
                    errors.append(f'{base} {msg}')
                    row_errors.setdefault(rno, []).append(msg)
                else:
                    seen_old[pr['old']] = rno
            if pr['new'] is not None:
                if pr['new'] in seen_new:
                    msg = f'第{rno}行 新追溯码与第{seen_new[pr["new"]]}行重复（多个原码不能换成同一个新码）: {pr["new"]}'
                    errors.append(f'{base} {msg}')
                    row_errors.setdefault(rno, []).append(msg)
                else:
                    seen_new[pr['new']] = rno
    return pairs, errors, row_errors


def validate_pairs_against_xml(pairs, xml_codes):
    """比对校验（v2.5）：原码必须在当前单据中恰好出现一次。
    返回 (ok, errors, plan, row_errors)：
      plan=[(XML中Data序号, 新码)]，只含可安全执行的行；
      row_errors={行号:[问题]}（与格式错误合并后供标注版模板用）。"""
    errors, plan, row_errors = [], [], {}

    def _err(rno, msg):
        errors.append(msg)
        row_errors.setdefault(rno, []).append(msg)

    pos = {}
    for i, c in enumerate(xml_codes):
        pos.setdefault(c, []).append(i)
    planned_old = set()
    for pr in pairs:
        rno, old, new = pr['row'], pr['old'], pr['new']
        if old is None or new is None:
            continue  # 问题行不进计划（导入时已报错）
        if old in planned_old:
            _err(rno, f'第{rno}行 原追溯码重复替换，只执行一次: {old}')
            continue
        planned_old.add(old)
        locs = pos.get(old, [])
        if not locs:
            _err(rno, f'第{rno}行 原追溯码在当前单据中不存在: {old}')
        elif len(locs) > 1:
            _err(rno, f'第{rno}行 原追溯码在当前单据中出现{len(locs)}次，无法定位: {old}')
        else:
            plan.append((locs[0], new))
    keep = {c for i, c in enumerate(xml_codes) if i not in {idx for idx, _ in plan}}
    for idx, new in plan:
        if new in keep:
            _err(pr['row'] if False else idx + 1,
                 f'新追溯码与单据中保留的码相同（第{idx + 1}个Data）: {new}')
    return (len(errors) == 0), errors, plan, row_errors


def save_annotated_template(pairs, row_errors, out_path, max_row):
    """生成错误标注版模板（.xlsx）：问题行 B/C 单元格黄色标注，D 列写明问题。"""
    import openpyxl
    from openpyxl.styles import PatternFill
    make_replace_template(out_path, rows=max(6, max_row))
    wb = openpyxl.load_workbook(out_path)
    ws = wb.worksheets[0]
    yellow = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
    for pr in pairs:
        r = pr['row']
        if r <= max_row:
            ws.cell(row=r, column=2, value=pr['raw_old'])
            ws.cell(row=r, column=3, value=pr['raw_new'])
    for rno, msgs in row_errors.items():
        if rno > max_row:
            continue
        ws.cell(row=rno, column=2).fill = yellow
        ws.cell(row=rno, column=3).fill = yellow
        ws.cell(row=rno, column=4, value='；'.join(msgs))
    ws.column_dimensions['D'].width = 60
    wb.save(out_path)


# ======================================================================
# 二之六、提取汇总（v3.3：赋码表 zip/xlsx → 审核 → 统计 + 新建导入文件）
# ======================================================================

# 赋码表表头关键字（按表头名精确定位列；找不到表头时回退固定列位）
EXTRACT_CODE_HDRS = ('码', '追溯码')      # 精确等于（不会误中「码级别」「物流码」）
EXTRACT_PROD_HDRS = ('产品名称', '品名')  # 精确等于
EXTRACT_BATCH_HDRS = ('批号',)            # 精确等于
EXTRACT_SN_HDR = '流水号'                 # 包含即认（如「流水号（物流码）」）
# 回退固定列位（1-based）：药厂赋码表标准布局 J=码 B=产品名称 D=批号 L=流水号
EXTRACT_FALLBACK = {'code': 10, 'product': 2, 'batch': 4, 'serial': 12}


def extract_zip_members(zip_paths):
    """把 zip 里能当赋码表用的 .xlsx/.xlsm 解压到系统临时目录（v3.3）。
    嵌套 zip / 旧格式 .xls 不做转换，报错提示用户先处理（响亮失败原则）。
    返回 (解压出的Excel路径列表, 临时目录, 错误列表)。"""
    import zipfile
    import tempfile
    out_paths, errors = [], []
    tmpdir = tempfile.mkdtemp(prefix='codesafe_extract_')
    for zp in zip_paths:
        base = os.path.basename(zp)
        found = 0
        noted = False
        try:
            with zipfile.ZipFile(zp) as zf:
                for name in zf.namelist():
                    low = name.lower()
                    if low.endswith('/') or low.endswith('\\'):
                        continue
                    if low.endswith('.zip'):
                        errors.append(f'{base}: 内还嵌套压缩包 {os.path.basename(name)}，'
                                      '请先手动解压外层压缩包再提取（不做嵌套解压，避免出错）')
                        noted = True
                    elif low.endswith('.xls') and not low.endswith('.xlsx'):
                        errors.append(f'{base}: {os.path.basename(name)} 是旧格式 .xls，'
                                      '请在 Excel 里另存为 .xlsx 后再提取')
                        noted = True
                    elif low.endswith('.xlsx') or low.endswith('.xlsm'):
                        zf.extract(name, tmpdir)  # zipfile 自动过滤 ../ 路径穿越
                        out_paths.append(os.path.join(tmpdir, name))
                        found += 1
            if found == 0 and not noted:
                errors.append(f'{base}: 压缩包里没有找到 .xlsx 赋码表')
        except zipfile.BadZipFile:
            errors.append(f'{base}: 不是有效的 zip 压缩包，无法解压')
    return out_paths, tmpdir, errors


def _locate_extract_columns(ws):
    """在前 5 行里找表头行（含精确「码」表头的那一行），定位 码/产品名称/批号/流水号 列。
    找不到表头时按 J/B/D/L 固定列位、第 1 行起扫（纯文字行会被分类器跳过）。"""
    col = {}
    header_row = 0
    for r in range(1, min(ws.max_row, 5) + 1):
        vals = {}
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None and str(v).strip():
                vals[str(v).strip()] = c
        code_col = None
        for h in EXTRACT_CODE_HDRS:
            if h in vals:
                code_col = vals[h]
                break
        if code_col:
            header_row = r
            col['code'] = code_col
            for h in EXTRACT_PROD_HDRS:
                if h in vals:
                    col['product'] = vals[h]
                    break
            for h in EXTRACT_BATCH_HDRS:
                if h in vals:
                    col['batch'] = vals[h]
                    break
            for name, c in vals.items():
                if EXTRACT_SN_HDR in name:
                    col['serial'] = c
                    break
            break
    for k, fb in EXTRACT_FALLBACK.items():
        col.setdefault(k, fb)
    return {'header_row': header_row, 'col': col}


def _extract_classify_code(v):
    """码列单元格分类（v3.3，与 _classify_cell 同一哲学：数字型=已损坏，响亮报错）。
    返回 None（空格）/ ('ok', 码) / ('bad', 展示值, 原因)。"""
    if v is None:
        return None
    if isinstance(v, float) and v != v:  # NaN
        return None
    if isinstance(v, (int, float)):
        return ('bad', str(v), '数字格式单元格，20位码可能已被Excel损坏，请把码列设为文本格式后重新导出')
    s = str(v).strip()
    if not s:
        return None
    if SCI_RE.search(s):
        return ('bad', s, '科学计数法，码可能已被Excel转换，请把码列设为文本格式后重新导出')
    parts = [t for t in NON_DIGIT_RE.split(s) if t]
    if not parts:
        return ('bad', s, '未拆出数字段')
    if len(parts) == 1 and CODE_RE.match(parts[0]):
        return ('ok', parts[0], '')
    if len(parts) == 1:
        return ('bad', s, f'不是20位数字（当前{len(parts[0])}位）')
    return ('bad', s, f'一格里拆出多个数字段: {"、".join(parts)}')


def read_extract_rows(path):
    """读一个赋码表 .xlsx（v3.3）：按表头定位列，逐行提取 码+产品名称+批号。
    返回 (rows, errors, warnings)：
      rows    = [{'code':20位, 'product':str, 'batch':str, 'row':Excel行号, 'src':文件名}]
      errors  = 阻断问题（坏码/空码疑似漏码/读不到码）
      warnings= 非阻断提醒（流水号断号=源表可能缺行、产品批号缺失）"""
    import openpyxl
    base = os.path.basename(path)
    rows, errors, warnings = [], [], []
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        ws = wb.worksheets[0]
        loc = _locate_extract_columns(ws)
        col = loc['col']
        start = loc['header_row'] + 1 if loc['header_row'] else 1
        serials = []
        for r in range(start, ws.max_row + 1):
            cv = ws.cell(row=r, column=col['code']).value
            pv = ws.cell(row=r, column=col['product']).value
            bv = ws.cell(row=r, column=col['batch']).value
            product = str(pv).strip() if pv is not None else ''
            batch = str(bv).strip() if bv is not None else ''
            sv = ws.cell(row=r, column=col['serial']).value
            if sv is not None:
                try:
                    serials.append(int(float(str(sv).strip())))
                except (ValueError, TypeError):
                    pass
            res = _extract_classify_code(cv)
            if res is None:
                if product or batch:
                    errors.append(f'{base} 第{r}行 追溯码为空（产品={product or "（空）"} '
                                  f'批号={batch or "（空）"}）——疑似漏码，请核对源表')
                continue  # 整行全空：跳过
            if res[0] == 'bad':
                errors.append(f'{base} 第{r}行 追溯码: {res[2]}（原值: {res[1]}）')
                continue
            if not product or not batch:
                warnings.append(f'{base} 第{r}行 产品名称或批号为空（码照常提取，统计里归为“（未注明）”）')
            rows.append({'code': res[1], 'product': product, 'batch': batch,
                         'row': r, 'src': base})
        # 流水号断号提醒（非阻断）：断号通常意味着源表缺行
        if len(serials) >= 2 and serials == sorted(serials):
            for a, b in zip(serials, serials[1:]):
                if b != a + 1:
                    warnings.append(f'{base} 流水号 {a}→{b} 之间缺 {b - a - 1} 个，'
                                    '源表可能缺行，请核对是否漏码')
        if not rows and not errors:
            errors.append(f'{base}: 未提取到任何追溯码（表头需含「码」「产品名称」「批号」，'
                          '或按 J/B/D 列读取；只读第一个工作表）')
    finally:
        wb.close()
    return rows, errors, warnings


def audit_extracted(all_rows):
    """跨文件审核（v3.3）：重复码排除、保留首次出现（文件内+跨文件都覆盖）。
    返回 (dedup_rows, duplicates)：duplicates=[{'code','first','again'}]。"""
    seen = {}
    dedup, duplicates = [], []
    for row in all_rows:
        c = row['code']
        if c in seen:
            duplicates.append({'code': c,
                               'first': f'{seen[c]["src"]} 第{seen[c]["row"]}行',
                               'again': f'{row["src"]} 第{row["row"]}行'})
            continue
        seen[c] = row
        dedup.append(row)
    return dedup, duplicates


def summarize_extract(dedup_rows):
    """按（产品名称, 批号）分组统计（v3.3）。口径：1个追溯码=1件。
    返回 (groups, total)：groups=[(product, batch, count, src_files列表)]，
    按首次出现顺序；total=合计件数。"""
    order = []
    agg = {}
    for row in dedup_rows:
        key = (row['product'] or '（未注明）', row['batch'] or '（未注明）')
        if key not in agg:
            agg[key] = {'count': 0, 'srcs': []}
            order.append(key)
        agg[key]['count'] += 1
        if row['src'] not in agg[key]['srcs']:
            agg[key]['srcs'].append(row['src'])
    groups = [(k[0], k[1], agg[k]['count'], agg[k]['srcs']) for k in order]
    total = sum(g[2] for g in groups)
    return groups, total


def write_extract_stats(groups, total, dedup_rows, duplicates, n_files, out_path):
    """统计文件（v3.3）：sheet「统计」= 产品名称|批号|件数|来源文件 + 合计行 + 注记；
    sheet「明细」= 每码一行（产品名称|批号|追溯码|来源文件|表内行号）留档备查。"""
    import openpyxl
    from openpyxl.styles import Font, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '统计'
    bold = Font(bold=True)
    for c, h in enumerate(('产品名称', '批号', '件数', '来源文件'), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = bold
        cell.alignment = Alignment(horizontal='center')
    r = 2
    for product, batch, count, srcs in groups:
        ws.cell(row=r, column=1, value=product)
        ws.cell(row=r, column=2, value=batch)
        ws.cell(row=r, column=3, value=count).number_format = '0'
        ws.cell(row=r, column=4, value='；'.join(srcs))
        r += 1
    ws.cell(row=r, column=1, value='合计').font = bold
    ws.cell(row=r, column=3, value=total).font = bold
    ws.cell(row=r, column=3).number_format = '0'
    r += 2
    notes = [f'来源赋码表 {n_files} 个，共 {total} 件（1码=1件）']
    if duplicates:
        notes.append(f'已排除重复码 {len(duplicates)} 个（保留首次出现；明细见提取时审核报告）')
    for note in notes:
        ws.cell(row=r, column=1, value=note).font = Font(size=9, color='808080')
        r += 1
    for cl, w in (('A', 22), ('B', 14), ('C', 8), ('D', 60)):
        ws.column_dimensions[cl].width = w
    ws.freeze_panes = 'A2'

    ws2 = wb.create_sheet('明细')
    for c, h in enumerate(('产品名称', '批号', '追溯码', '来源文件', '表内行号'), 1):
        cell = ws2.cell(row=1, column=c, value=h)
        cell.font = bold
        cell.alignment = Alignment(horizontal='center')
    for i, row in enumerate(dedup_rows, 2):
        ws2.cell(row=i, column=1, value=row['product'])
        ws2.cell(row=i, column=2, value=row['batch'])
        ws2.cell(row=i, column=3, value=row['code']).number_format = '@'
        ws2.cell(row=i, column=4, value=row['src'])
        ws2.cell(row=i, column=5, value=row['row'])
    for cl, w in (('A', 22), ('B', 14), ('C', 26), ('D', 46), ('E', 10)):
        ws2.column_dimensions[cl].width = w
    ws2.freeze_panes = 'A2'
    wb.save(out_path)


def write_extract_import(dedup_rows, out_path):
    """新建导入文件（v3.3）：A列「追溯码」表头 + 每行一码 + A列文本格式，
    与「新建」页自产模板同构——导入不打乱新建录入，码序=统计明细顺序。"""
    import openpyxl
    from openpyxl.styles import Font
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '追溯码'
    ws['A1'] = '追溯码'
    ws['A1'].font = Font(bold=True)
    for i, row in enumerate(dedup_rows, 2):
        ws.cell(row=i, column=1, value=row['code']).number_format = '@'
    for r in range(len(dedup_rows) + 2, len(dedup_rows) + 102):  # 尾部预留100行文本格式
        ws.cell(row=r, column=1).number_format = '@'
    ws.column_dimensions['A'].width = 34
    ws.freeze_panes = 'A2'
    wb.save(out_path)
    return out_path


def run_extract(paths):
    """提取页主入口（v3.3）：zip/xlsx（可多选）→ 解压 → 逐表提取 → 跨文件审核 → 分组。
    返回 dict：
      ok         = 无阻断错误（坏码/漏码/打不开）
      errors     = 阻断问题（含文件名与行号）
      warnings   = 非阻断提醒（流水号断号、产品批号缺失）
      duplicates = [{'code','first','again'}]，已排除（保留首次）
      dedup_rows = 排除重复后的码行（首次出现顺序）
      all_rows   = 排除前的全部有效码行
      per_file   = {文件名: 有效码数}
      groups,total = 分组统计与合计（1码=1件）
      n_files    = 读到有效码的赋码表个数
      tempdir    = zip 解压临时目录（用完由界面层清理）"""
    errors, warnings = [], []
    zip_paths, xlsx_paths = [], []
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        if ext == '.zip':
            zip_paths.append(p)
        elif ext in ('.xlsx', '.xlsm'):
            xlsx_paths.append(p)
        elif ext == '.xls':
            errors.append(f'{os.path.basename(p)}: 旧格式 .xls 请在 Excel 里另存为 .xlsx 后再提取')
        else:
            errors.append(f'{os.path.basename(p)}: 请选择 zip 压缩包或 .xlsx Excel 文件')
    tempdir = None
    extracted = []
    if zip_paths:
        extracted, tempdir, zerr = extract_zip_members(zip_paths)
        errors.extend(zerr)
    all_rows, per_file = [], {}
    n_files = 0
    for p in xlsx_paths + extracted:
        try:
            rows, errs, warns = read_extract_rows(p)
        except Exception as e:
            errors.append(f'无法打开 {os.path.basename(p)}: {e}')
            continue
        all_rows.extend(rows)
        errors.extend(errs)
        warnings.extend(warns)
        per_file[os.path.basename(p)] = len(rows)
        if rows:
            n_files += 1
    dedup, duplicates = audit_extracted(all_rows)
    groups, total = summarize_extract(dedup)
    if not all_rows and not errors:
        errors.append('没有从所选文件中提取到任何追溯码（赋码表表头需含「码」「产品名称」「批号」）')
    return {'ok': not errors, 'errors': errors, 'warnings': warnings,
            'duplicates': duplicates, 'dedup_rows': dedup, 'all_rows': all_rows,
            'per_file': per_file, 'groups': groups, 'total': total,
            'n_files': n_files, 'tempdir': tempdir}


# ======================================================================
# 三、GUI 界面
# ======================================================================

class CodesafeApp:
    def __init__(self, root):
        self.root = root
        self.cfg = load_config()
        setup_style(root)
        root.title(APP_NAME)
        root.geometry('820x660')
        root.minsize(720, 580)
        root.update_idletasks()
        # v3.2：高DPI缩放下逻辑尺寸会被放大到超出屏幕可视高度，
        # 底部生成按钮被任务栏遮挡；启动后按真实工作区收敛窗口并居中
        fit_to_workarea(root, '820x660', '720x580')
        root.configure(bg=C_BG)

        # 顶部：标题 + 终端号（内容不变，仅视觉层级）
        top = ttk.Frame(root, style='Bg.TFrame', padding=(16, 12, 16, 8))
        top.pack(fill='x')
        ttk.Label(top, text='扫码枪故障替代方案：追溯码 生成/修改/替换/提取 码上放心出库XML',
                  style='Title.TLabel').pack(anchor='w')
        ttk.Label(top, text=f'终端号SN当前值：{self.cfg["sn"]}（新建页面可修改，自动记住）',
                  style='Hint.TLabel').pack(anchor='w')

        # 胶囊分段页签（新建/修改/替换）
        self.nb = PillNotebook(root)
        self.nb.pack(fill='both', expand=True, padx=16, pady=(0, GAP_SEC))
        self.tab_new = ttk.Frame(self.nb._body, style='Bg.TFrame')
        self.tab_mod = ttk.Frame(self.nb._body, style='Bg.TFrame')
        self.tab_rep = ttk.Frame(self.nb._body, style='Bg.TFrame')
        self.tab_ext = ttk.Frame(self.nb._body, style='Bg.TFrame')
        self.nb.add(self.tab_new, text='  新建  ')
        self.nb.add(self.tab_mod, text='  修改  ')
        self.nb.add(self.tab_rep, text='  替换  ')
        self.nb.add(self.tab_ext, text='  提取  ')

        self.build_tab_new()
        self.build_tab_mod()
        self.build_tab_rep()
        self.build_tab_ext()
        self.nb.select(0)

        # v3.1：全部输入框与码栏启用右键菜单（粘贴/复制/剪切/全选）
        for w in (self.new_corp, self.new_date, self.new_sn,
                  self.mod_path, self.mod_corp, self.mod_date,
                  self.new_text, self.mod_text,
                  self.rep_old, self.rep_new, self.ext_path):
            enable_right_click_paste(w)

    # ---------- 页面1：新建 ----------
    def build_tab_new(self):
        f = self.tab_new
        pad = {'padx': 8, 'pady': 4}

        # 生成按钮先占住页面底部：高DPI缩放/矮窗口下也不会被挤出可视区（v2.1）
        self.new_generate_btn = rounded_button(f, '生 成 新 XML', self.new_generate)
        self.new_generate_btn.pack(side='bottom', pady=GAP_SEC)

        box = ttk.LabelFrame(f, text=' 单据信息 ', style='Card.TLabelframe', padding=PAD_CARD)
        box.pack(fill='x', padx=16, pady=(GAP_SEC, 4))
        r1 = ttk.Frame(box); r1.pack(fill='x', **pad)
        ttk.Label(r1, text='企业订单号', style='CardLabel.TLabel').pack(side='left')
        ttk.Label(r1, text='*', foreground=C_ACCENT_RED, style='Card.TLabel').pack(side='left')
        self.new_corp = ttk.Entry(r1, width=16, style='Card.TEntry'); self.new_corp.pack(side='left', padx=(2, 4))
        ttk.Button(r1, text='v+', width=4, style='Ghost.TButton',
                   command=lambda: self._bump_order(self.new_corp)).pack(side='left')
        ttk.Label(r1, text='出库时间', style='CardLabel.TLabel').pack(side='left')
        ttk.Label(r1, text='*', foreground=C_ACCENT_RED, style='Card.TLabel').pack(side='left')
        self.new_date = ttk.Entry(r1, width=21, style='Card.TEntry'); self.new_date.pack(side='left', padx=(2, 4))
        self.new_date.insert(0, now_str())
        ttk.Button(r1, text='现在', width=5, style='Ghost.TButton',
                   command=lambda: self._set_now(self.new_date)).pack(side='left')
        ttk.Label(r1, text='终端号SN', style='CardLabel.TLabel').pack(side='left')
        ttk.Label(r1, text='*', foreground=C_ACCENT_RED, style='Card.TLabel').pack(side='left')
        self.new_sn = ttk.Entry(r1, width=11, style='Card.TEntry'); self.new_sn.pack(side='left', padx=(2, 4))
        self.new_sn.insert(0, self.cfg['sn'])
        ttk.Label(r1, text='操作员', style='CardLabel.TLabel').pack(side='left')
        ttk.Label(r1, text=f'{FIXED_ACTOR}（固定）', style='CardHint.TLabel').pack(side='left')

        box2 = ttk.LabelFrame(f, text=' 追溯码录入（手动粘贴 与 Excel导入 可随时混用） ', style='Card.TLabelframe', padding=PAD_CARD)
        box2.pack(fill='both', expand=True, padx=16, pady=4)
        btnrow = ttk.Frame(box2); btnrow.pack(fill='x', **pad)
        ttk.Button(btnrow, text='① 生成可填写模板…', style='Ghost.TButton',
                   command=self.new_make_template).pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(btnrow, text='② 导入Excel追溯码…', style='Ghost.TButton',
                   command=self.new_import_excel).pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(btnrow, text='清除全部', style='Ghost.TButton',
                   command=self._new_clear).pack(side='left')
        self.new_hint = ttk.Label(box2, text='手动方式：逐行粘贴追溯码，码尾带逗号/句号/竖线/分号等符号会自动去掉；或用上方按钮批量导入',
                                  style='CardHint.TLabel')
        self.new_hint.pack(anchor='w', **pad)
        self.new_text = tk.Text(box2, height=13, font=F_MONO, undo=True,
                                bg='#FFFFFF', fg=C_TEXT, insertbackground=C_TEXT,
                                relief='solid', bd=1, highlightthickness=1,
                                highlightbackground=C_BORDER_STRONG, highlightcolor=C_PRIMARY)
        self.new_text.pack(fill='both', expand=True, padx=0, pady=6)
        self.new_count = ttk.Label(box2, text='已录入 0 行', style='CardHint.TLabel')
        self.new_count.pack(anchor='e')
        self.new_text.bind('<KeyRelease>', lambda e: self._update_count())

    def _new_clear(self):
        self.new_text.delete('1.0', 'end')
        self._update_count()

    def _update_count(self):
        n = len(parse_codes_from_text(self.new_text.get('1.0', 'end')))
        self.new_count.config(text=f'已录入 {n} 行')
        if hasattr(self, 'mod_count') and hasattr(self, 'mod_text'):
            m = len(parse_codes_from_text(self.mod_text.get('1.0', 'end'))) \
                if str(self.mod_text.cget('state')) == 'normal' else 0
            self.mod_count.config(text=f'当前 {m} 行' if self.mod_mode.get() != 'keep' else '不改码模式下无需填写')

    # ---------- 页面2：修改 ----------
    def build_tab_mod(self):
        f = self.tab_mod
        pad = {'padx': 8, 'pady': 4}

        # 生成按钮先占住页面底部：高DPI缩放/矮窗口下也不会被挤出可视区（v2.1 修复）
        self.mod_generate_btn = rounded_button(f, '生 成 修改后 XML', self.mod_generate)
        self.mod_generate_btn.pack(side='bottom', pady=GAP_SEC)

        box = ttk.LabelFrame(f, text=' 第1步：选择已有 XML ', style='Card.TLabelframe', padding=PAD_CARD)
        box.pack(fill='x', padx=16, pady=(GAP_SEC, 4))
        r0 = ttk.Frame(box); r0.pack(fill='x', **pad)
        self.mod_path = ttk.Entry(r0, width=62, style='Card.TEntry'); self.mod_path.pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(r0, text='浏览…', style='Ghost.TButton', command=self.mod_browse).pack(side='left')
        self.mod_info = ttk.Label(box, text='（尚未选择文件）', style='CardHint.TLabel')
        self.mod_info.pack(anchor='w', **pad)

        box2 = ttk.LabelFrame(f, text=' 第2步：修改属性（留空 = 保留原文件值；点 v+ 单号自动加 -v1/-v2） ', style='Card.TLabelframe', padding=PAD_CARD)
        box2.pack(fill='x', padx=16, pady=4)
        r1 = ttk.Frame(box2); r1.pack(fill='x', **pad)
        ttk.Label(r1, text='新企业订单号', style='CardLabel.TLabel').pack(side='left')
        self.mod_corp = ttk.Entry(r1, width=16, style='Card.TEntry'); self.mod_corp.pack(side='left', padx=(2, 4))
        ttk.Button(r1, text='v+', width=4, style='Ghost.TButton',
                   command=lambda: self._bump_order(self.mod_corp)).pack(side='left')
        ttk.Label(r1, text='新出库时间', style='CardLabel.TLabel').pack(side='left')
        self.mod_date = ttk.Entry(r1, width=21, style='Card.TEntry'); self.mod_date.pack(side='left', padx=(2, 4))
        ttk.Button(r1, text='现在', width=5, style='Ghost.TButton',
                   command=lambda: self._set_now(self.mod_date)).pack(side='left')

        box3 = ttk.LabelFrame(f, text=' 第3步：追溯码处理 ', style='Card.TLabelframe', padding=PAD_CARD)
        box3.pack(fill='both', expand=True, padx=16, pady=4)
        self.mod_mode = tk.StringVar(value='keep')
        ttk.Radiobutton(box3, text='不改码（仅改单号/时间）', variable=self.mod_mode,
                        value='keep', command=self._toggle_mod).pack(anchor='w', **pad)
        ttk.Radiobutton(box3, text='手动修改码（自动载入现有码，可逐行增/删/改）', variable=self.mod_mode,
                        value='manual', command=self._toggle_mod).pack(anchor='w', **pad)
        ttk.Radiobutton(box3, text='批量导入替换全部码（Excel J列/A列均可）', variable=self.mod_mode,
                        value='batch', command=self._toggle_mod).pack(anchor='w', **pad)
        btnrow = ttk.Frame(box3); btnrow.pack(fill='x', **pad)
        ttk.Button(btnrow, text='导入Excel追溯码…', style='Ghost.TButton',
                   command=self.mod_import_excel).pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(btnrow, text='清空码列表', style='Ghost.TButton',
                   command=self._mod_clear).pack(side='left')
        self.mod_hint = ttk.Label(box3, text='不改码模式下无需填写',
                                  style='CardHint.TLabel')
        self.mod_hint.pack(anchor='w', **pad)
        self.mod_text = tk.Text(box3, height=8, font=F_MONO, undo=True,
                                bg='#FFFFFF', fg=C_TEXT, insertbackground=C_TEXT,
                                relief='solid', bd=1, highlightthickness=1,
                                highlightbackground=C_BORDER_STRONG, highlightcolor=C_PRIMARY)
        self.mod_text.pack(fill='both', expand=True, padx=0, pady=6)
        self.mod_count = ttk.Label(box3, text='不改码模式下无需填写', style='CardHint.TLabel')
        self.mod_count.pack(anchor='e')
        self.mod_text.bind('<KeyRelease>', lambda e: self._update_count())

    def _mod_clear(self):
        self.mod_text.delete('1.0', 'end')
        self._update_count()

    def _toggle_mod(self):
        mode = self.mod_mode.get()
        enabled = mode != 'keep'
        self.mod_text.config(state='normal' if enabled else 'disabled')
        if mode == 'manual':
            # 预填当前文件的码，便于逐行增删改
            p = self.mod_path.get().strip()
            self.mod_text.delete('1.0', 'end')
            if p and os.path.exists(p):
                info = inspect_xml(p)
                if info['ok'] and info['codes']:
                    self.mod_text.insert('1.0', '\n'.join(info['codes']))
            self.mod_hint.config(text='已载入现有码，可直接增/删/改；改完点下方按钮生成')
        elif mode == 'batch':
            self.mod_text.delete('1.0', 'end')
            self.mod_hint.config(text='导入或粘贴"完整的新码列表"，生成时将整体替换原文件里的全部码')
        else:
            self.mod_hint.config(text='不改码模式下无需填写')
        self._update_count()

    def _set_now(self, entry):
        entry.delete(0, 'end')
        entry.insert(0, now_str())

    def _bump_order(self, entry):
        """v+ 按钮：单号后缀递增；修改页单号留空时按原文件单号起算。"""
        cur = entry.get().strip()
        if not cur:
            if entry is getattr(self, 'mod_corp', None):
                info = getattr(self, 'mod_info_data', None) or {}
                corps = info.get('corps') or []
                if corps and corps[0]:
                    cur = corps[0]
            if not cur:
                return
        entry.delete(0, 'end')
        entry.insert(0, bump_order_label(cur))

    # ---------- 页面3：替换（v2.6：旧码框 → 新码框，指哪换哪） ----------
    def build_tab_rep(self):
        f = self.tab_rep
        pad = {'padx': 8, 'pady': 4}

        # 主按钮：输出官方模板（v3.0：替换页 = 官方模板填写器，无单据信息、无XML）
        self.rep_export_btn = rounded_button(f, '输 出 官方模板', self.rep_export_official)
        self.rep_export_btn.pack(side='bottom', pady=GAP_SEC)

        # v3.0：替换页只有两栏 + 官方模板区；单据信息与 XML 生成已移除

        # v2.8：两栏等宽上下排布，各带「批量导入/清空」；官方模板按钮集中到底部区
        box3 = ttk.LabelFrame(f, text=' 旧追溯码（要换掉的）—— 手动逐行粘贴，或点「批量导入」 ', style='Card.TLabelframe', padding=PAD_CARD)
        box3.pack(fill='both', expand=True, padx=16, pady=(GAP_SEC, 4))
        btnL = ttk.Frame(box3, style='Card.TFrame'); btnL.pack(fill='x', **pad)
        ttk.Button(btnL, text='批量导入（Excel/文本）…', style='Ghost.TButton',
                   command=lambda: self.rep_import_to('old')).pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(btnL, text='清空', style='Ghost.TButton',
                   command=lambda: self._rep_clear_one('old')).pack(side='left')
        self.rep_old = tk.Text(box3, height=8, font=F_MONO, undo=True,
                               bg='#FFFFFF', fg=C_TEXT, insertbackground=C_TEXT,
                               relief='solid', bd=1, highlightthickness=1,
                               highlightbackground=C_BORDER_STRONG, highlightcolor=C_PRIMARY)
        self.rep_old.pack(fill='both', expand=True, padx=0, pady=6)

        box4 = ttk.LabelFrame(f, text=' 新追溯码（换上去的）—— 手动逐行粘贴，或点「批量导入」 ', style='Card.TLabelframe', padding=PAD_CARD)
        box4.pack(fill='both', expand=True, padx=16, pady=4)
        btnR = ttk.Frame(box4, style='Card.TFrame'); btnR.pack(fill='x', **pad)
        ttk.Button(btnR, text='批量导入（Excel/文本）…', style='Ghost.TButton',
                   command=lambda: self.rep_import_to('new')).pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(btnR, text='清空', style='Ghost.TButton',
                   command=lambda: self._rep_clear_one('new')).pack(side='left')
        self.rep_new = tk.Text(box4, height=8, font=F_MONO, undo=True,
                               bg='#FFFFFF', fg=C_TEXT, insertbackground=C_TEXT,
                               relief='solid', bd=1, highlightthickness=1,
                               highlightbackground=C_BORDER_STRONG, highlightcolor=C_PRIMARY)
        self.rep_new.pack(fill='both', expand=True, padx=0, pady=6)

        box5 = ttk.LabelFrame(f, text=' 官方替换模板（A序号自动生成 ｜ B旧追溯码 ｜ C新追溯码） ', style='Card.TLabelframe', padding=PAD_CARD)
        box5.pack(fill='x', padx=16, pady=(4, GAP_SEC))
        btnrow = ttk.Frame(box5, style='Card.TFrame'); btnrow.pack(fill='x', **pad)
        ttk.Button(btnrow, text='导入官方模板…', style='Ghost.TButton',
                   command=self.rep_import_template).pack(side='left')
        self.rep_hint = ttk.Label(box5, text='输出即按官方模板原样生成：宋体、列宽、表头、序号，一字不差', style='CardHint.TLabel')
        self.rep_hint.pack(anchor='w', **pad)

    def _rep_clear_one(self, which):
        w = self.rep_old if which == 'old' else self.rep_new
        w.delete('1.0', 'end')
        self._rep_update_count()

    def rep_import_to(self, which):
        """单栏批量导入：Excel（J列/A列均可）或 txt/csv 文本，追加进对应栏。"""
        files = filedialog.askopenfilenames(
            title=f'选择{"旧" if which == "old" else "新"}追溯码来源（Excel J列/A列 或 txt/csv）',
            filetypes=[('Excel/文本', '*.xlsx *.xlsm *.xls *.txt *.csv'), ('所有文件', '*.*')])
        if not files:
            return
        codes, errors = [], []
        txt_paths, excel_paths = [], []
        for pth in files:
            ext = os.path.splitext(pth)[1].lower()
            if ext in ('.txt', '.csv'):
                txt_paths.append(pth)
            else:
                excel_paths.append(pth)
        if excel_paths:
            c, e = read_codes_from_excel(excel_paths)
            codes.extend(c); errors.extend(e)
        for t in txt_paths:
            try:
                with open(t, encoding='utf-8-sig', errors='replace') as fh:
                    codes.extend(parse_codes_from_text(fh.read()))
            except Exception as e:
                errors.append(f'无法读取 {os.path.basename(t)}: {e}')
        if errors:
            messagebox.showwarning('导入提示（有问题行已跳过）', clip_errors(errors))
        if codes:
            w = self.rep_old if which == 'old' else self.rep_new
            w.insert('end', '\n' + '\n'.join(codes) + '\n')
            self._rep_update_count()
            messagebox.showinfo('导入成功', f'已导入 {len(codes)} 个追溯码到'
                                 f'{"旧码" if which == "old" else "新码"}栏')
        else:
            messagebox.showwarning('提示', '未读取到追溯码（Excel 请放 J 列或 A 列）')

    def _rep_clear(self):
        self.rep_old.delete('1.0', 'end')
        self.rep_new.delete('1.0', 'end')
        self._rep_update_count()

    def _rep_update_count(self):
        n_old = len(parse_codes_from_text(self.rep_old.get('1.0', 'end')))
        n_new = len(parse_codes_from_text(self.rep_new.get('1.0', 'end')))
        if n_old == 0 and n_new == 0:
            self.rep_hint.config(text='', foreground=C_TEXT_MUTE)
        elif n_old == n_new:
            self.rep_hint.config(text=f'已填 {n_old} 对，两边对齐✓——点下方「输 出 官方模板」导出', foreground=C_PRIMARY)
        else:
            self.rep_hint.config(text=f'两边数量不一致：旧码 {n_old} 行 / 新码 {n_new} 行（第N行旧码对第N行新码）',
                                 foreground=C_ACCENT_RED)

    def rep_import_template(self):
        files = filedialog.askopenfilenames(
            title='选择填好的替换模板（官方.xls 或 本工具.xlsx 均可）',
            filetypes=[('Excel 文件', '*.xls *.xlsx *.xlsm'), ('所有文件', '*.*')])
        if not files:
            return
        pairs, errors, row_errors = read_replace_pairs(list(files))
        if not pairs:
            messagebox.showwarning('没读到替换行', '模板里没有读到任何替换行。\n'
                                   '请在 B列填旧码、C列填新码，从表头下一行开始。')
            return
        # v2.9：换外包=全新出库单，不再与任何旧文件比对，只报格式问题
        self.rep_pairs = pairs
        self.rep_row_errors = row_errors
        # 回填到两个框（B列→旧码栏，C列→新码栏）
        self.rep_old.delete('1.0', 'end')
        self.rep_new.delete('1.0', 'end')
        self.rep_old.insert('1.0', '\n'.join((pr['raw_old'] or pr['old'] or '') for pr in pairs))
        self.rep_new.insert('1.0', '\n'.join((pr['raw_new'] or pr['new'] or '') for pr in pairs))
        self._rep_update_count()
        if errors:
            if messagebox.askyesno('发现 %d 个问题' % len(errors),
                                   clip_errors(errors) +
                                   '\n\n是否生成「错误标注版模板」？\n'
                                   '（问题行黄色标注，D列写明原因；修正后重新导入即可）'):
                out = filedialog.asksaveasfilename(
                    title='保存错误标注版模板', initialfile='替换模板_错误标注.xlsx',
                    defaultextension='.xlsx', filetypes=[('Excel 文件', '*.xlsx')])
                if out:
                    try:
                        save_annotated_template(pairs, row_errors, out, max(pr['row'] for pr in pairs))
                        if messagebox.askyesno('完成', f'错误标注版已生成：\n{out}\n\n'
                                               '黄色单元格为问题行，D列写明原因。\n'
                                               '修正后重新导入；或直接点下方生成按钮选择"强制生成（跳过问题行）"。\n'
                                               '现在打开看看吗？'):
                            os.startfile(out)
                    except Exception as e:
                        messagebox.showerror('错误', f'生成标注版失败：{e}')
        else:
            messagebox.showinfo('校验通过', f'共 {len(pairs)} 对替换，格式全部正确。\n'
                                '点下方「输 出 官方模板」即可导出。')

    def rep_export_official(self):
        """v3.0：替换页唯一出口——按官方模板原样导出填好的替换表。"""
        old_codes = parse_codes_from_text(self.rep_old.get('1.0', 'end'))
        new_codes = parse_codes_from_text(self.rep_new.get('1.0', 'end'))
        if not old_codes and not new_codes:
            messagebox.showerror('没有内容', '请先在两栏填入旧码/新码，或导入官方模板。')
            return
        if len(old_codes) != len(new_codes):
            messagebox.showerror('两边数量不一致',
                                 f'旧码 {len(old_codes)} 行，新码 {len(new_codes)} 行。\n'
                                 '左右必须一一对齐（第N行旧码对第N行新码）。')
            return
        # 行级格式提示（不阻断导出：官方模板允许先交差后修正，但明确告知）
        warns = []
        for i, (o, n) in enumerate(zip(old_codes, new_codes), start=1):
            if not CODE_RE.match(o):
                warns.append(f'第{i}行 旧码不是20位数字: {o}')
            if not CODE_RE.match(n):
                warns.append(f'第{i}行 新码不是20位数字: {n}')
        if warns:
            if not messagebox.askyesno('有 %d 个格式提醒' % len(warns),
                                       clip_errors(warns) +
                                       '\n\n仍要继续输出吗？'):
                return
        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        out = filedialog.asksaveasfilename(
            title='输出官方替换模板', initialfile='追溯码批量替换模板.xls',
            initialdir=desktop if os.path.isdir(desktop) else None,
            defaultextension='.xls',
            filetypes=[('官方模板 (推荐)', '*.xls'), ('Excel 2007+ (兼容)', '*.xlsx')])
        if not out:
            return
        try:
            n_rows = max(len(old_codes), len(new_codes), 6)
            if os.path.splitext(out)[1].lower() == '.xls':
                # 开源版 v3.4：xlwt 直接生成（不再内嵌官方原件），版式与官方一致
                try:
                    import xlwt
                except ImportError:
                    messagebox.showerror('缺少组件',
                                         '输出 .xls 需要 xlwt 组件（pip install xlwt）。\n'
                                         '也可以改选 .xlsx 格式输出，版式一致。')
                    return
                wb = xlwt.Workbook()
                ws = wb.add_sheet('Sheet1')
                style_hdr, style_cell = _xlwt_official_styles()
                for i, w in enumerate((2015, 5471, 5697)):
                    ws.col(i).width = w
                for c, h in enumerate(_official_header_texts()):
                    ws.write(0, c, h, style_hdr)
                for i in range(n_rows):
                    ws.write(i + 1, 0, str(i + 1), style_cell)  # 文本型序号
                for i in range(len(old_codes)):
                    ws.write(i + 1, 1, old_codes[i], style_cell)  # B列：原追溯码
                    ws.write(i + 1, 2, new_codes[i], style_cell)  # C列：新追溯码
                wb.save(out)
            else:
                make_replace_template(out, rows=n_rows)
                import openpyxl
                wb = openpyxl.load_workbook(out)
                ws = wb.worksheets[0]
                for i in range(len(old_codes)):
                    ws.cell(row=i + 2, column=2, value=old_codes[i])
                    ws.cell(row=i + 2, column=3, value=new_codes[i])
                wb.save(out)
        except Exception as e:
            messagebox.showerror('错误', f'输出失败：{e}')
            return
        if messagebox.askyesno('完成',
                               f'官方模板已输出（{len(old_codes)} 对）：\n{out}\n\n'
                               '格式与官方完全一致：宋体、列宽、表头、序号自动生成。\n'
                               '现在打开看看吗？'):
            os.startfile(os.path.dirname(os.path.abspath(out)))

    # ---------- 页面4：提取（v3.3：赋码表 → 审核 → 统计 + 新建导入） ----------
    def build_tab_ext(self):
        f = self.tab_ext
        pad = {'padx': 8, 'pady': 4}

        # 生成按钮先占住页面底部：高DPI缩放/矮窗口下也不会被挤出可视区（v2.1 同款）
        self.ext_generate_btn = rounded_button(f, '生 成 统计与导入文件', self.ext_generate)
        self.ext_generate_btn.pack(side='bottom', pady=GAP_SEC)

        box = ttk.LabelFrame(f, text=' 第1步：选择赋码表压缩包或Excel（可多选；zip 自动解压） ',
                             style='Card.TLabelframe', padding=PAD_CARD)
        box.pack(fill='x', padx=16, pady=(GAP_SEC, 4))
        r0 = ttk.Frame(box); r0.pack(fill='x', **pad)
        self.ext_path = ttk.Entry(r0, width=62, style='Card.TEntry')
        self.ext_path.pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(r0, text='浏览…', style='Ghost.TButton',
                   command=self.ext_browse).pack(side='left')
        self.ext_info = ttk.Label(box, text='（尚未选择文件）', style='CardHint.TLabel')
        self.ext_info.pack(anchor='w', **pad)

        box2 = ttk.LabelFrame(f, text=' 第2步：提取并审核（坏码/漏码拦截；重复码自动排除、保留首次） ',
                              style='Card.TLabelframe', padding=PAD_CARD)
        box2.pack(fill='both', expand=True, padx=16, pady=4)
        btnrow = ttk.Frame(box2); btnrow.pack(fill='x', **pad)
        ttk.Button(btnrow, text='① 提取并审核', style='Ghost.TButton',
                   command=self.ext_audit).pack(side='left', padx=(0, GAP_CTL))
        ttk.Button(btnrow, text='清除结果', style='Ghost.TButton',
                   command=self._ext_clear).pack(side='left')
        self.ext_hint = ttk.Label(box2, text='审核通过后，点下方按钮一次生成两个文件：'
                                  '①统计汇总（给人看） ②新建导入（「新建」页直接导入，不打乱录入）',
                                  style='CardHint.TLabel')
        self.ext_hint.pack(anchor='w', **pad)
        self.ext_text = tk.Text(box2, height=12, font=F_MONO, state='disabled',
                                bg='#FFFFFF', fg=C_TEXT, insertbackground=C_TEXT,
                                relief='solid', bd=1, highlightthickness=1,
                                highlightbackground=C_BORDER_STRONG, highlightcolor=C_PRIMARY)
        self.ext_text.pack(fill='both', expand=True, padx=0, pady=6)

    def ext_browse(self):
        files = filedialog.askopenfilenames(
            title='选择赋码表压缩包/Excel（可多选）',
            filetypes=[('赋码表 zip/Excel', '*.zip *.xlsx *.xlsm'), ('所有文件', '*.*')])
        if not files:
            return
        self.ext_path.delete(0, 'end')
        self.ext_path.insert(0, '；'.join(files))
        self.ext_info.config(text=f'已选 {len(files)} 个文件——点「① 提取并审核」开始')

    def _ext_cleanup_temp(self):
        """清掉上一次 zip 解压的临时目录（幂等）。"""
        res = getattr(self, 'ext_res', None)
        if res and res.get('tempdir') and os.path.isdir(res['tempdir']):
            shutil.rmtree(res['tempdir'], ignore_errors=True)
        if res:
            res['tempdir'] = None

    def _ext_clear(self):
        self._ext_cleanup_temp()
        self.ext_res = None
        self.ext_text.config(state='normal')
        self.ext_text.delete('1.0', 'end')
        self.ext_text.config(state='disabled')
        self.ext_hint.config(text='审核通过后，点下方按钮一次生成两个文件：'
                             '①统计汇总（给人看） ②新建导入（「新建」页直接导入，不打乱录入）')

    def ext_audit(self):
        raw = self.ext_path.get().strip()
        paths = [p.strip().strip('"') for p in re.split(r'[；;\n]', raw) if p.strip().strip('"')]
        if not paths:
            messagebox.showerror('还没选文件', '请先点「浏览…」选择赋码表压缩包（zip）或 Excel（xlsx），可一次多选。')
            return
        for p in paths:
            if not os.path.exists(p):
                messagebox.showerror('文件不存在', f'找不到文件：\n{p}')
                return
        self._ext_cleanup_temp()
        res = run_extract(paths)
        self.ext_res = res

        lines = ['【文件】']
        for src, n in res['per_file'].items():
            lines.append(f'  {src}：{n} 个码')
        lines.append('')
        lines.append('【分组统计】')
        for product, batch, count, _srcs in res['groups']:
            lines.append(f'  {product} ｜ 批号 {batch} ｜ {count} 件')
        lines.append(f'  合计：{res["total"]} 件（1码=1件，来源 {res["n_files"]} 个赋码表）')
        if res['duplicates']:
            lines.append('')
            lines.append(f'【重复码】{len(res["duplicates"])} 个已排除（保留首次出现）')
            for d in res['duplicates'][:30]:
                lines.append(f'  {d["code"]}：{d["first"]} 保留；{d["again"]} 排除')
            if len(res['duplicates']) > 30:
                lines.append(f'  ……其余 {len(res["duplicates"]) - 30} 个略')
        if res['warnings']:
            lines.append('')
            lines.append('【提醒（不拦截）】')
            lines.extend(clip_errors(res['warnings'], 15).split('\n'))
        if res['errors']:
            lines.append('')
            lines.append('【阻断问题】修正源表后重新点「① 提取并审核」（本次不生成文件）')
            lines.extend(clip_errors(res['errors'], 20).split('\n'))
            lines.append('')
            lines.append('【结论】× 未通过审核，不能生成文件')
            self.ext_hint.config(text='存在阻断问题：坏码/漏码需先修正源表，修正后重新提取')
        else:
            lines.append('')
            lines.append('【结论】✓ 审核通过：点下方按钮生成 统计汇总 + 新建导入 两个文件')
            self.ext_hint.config(text=f'合计 {res["total"]} 件，已通过审核——点下方按钮生成两个文件')
        self.ext_text.config(state='normal')
        self.ext_text.delete('1.0', 'end')
        self.ext_text.insert('1.0', '\n'.join(lines))
        self.ext_text.config(state='disabled')

        if res['errors']:
            messagebox.showwarning('提取完成，但有问题需处理',
                                   f'提取到 {res["total"]} 件，但存在 {len(res["errors"])} 个阻断问题：\n\n'
                                   + clip_errors(res['errors']) + '\n\n请修正源表后重新提取。')
        elif res['duplicates']:
            messagebox.showinfo('提取完成（重复码已排除）',
                                f'合计 {res["total"]} 件；重复码 {len(res["duplicates"])} 个已排除'
                                '（保留首次出现，明细见审核框）。可直接生成两个文件。')
        else:
            messagebox.showinfo('审核通过', f'合计 {res["total"]} 件，无重复、无坏码。'
                                '点下方按钮生成两个文件。')

    def ext_generate(self):
        res = getattr(self, 'ext_res', None)
        if not res or not res.get('dedup_rows'):
            messagebox.showerror('还没有审核结果', '请先点「① 提取并审核」，审核通过后再生成。')
            return
        if res['errors']:
            messagebox.showerror('审核未通过（未生成文件）',
                                 clip_errors(res['errors']) + '\n\n请修正源表后重新「① 提取并审核」。')
            return
        d = filedialog.askdirectory(title='选择保存目录（将生成 统计汇总 与 新建导入 两个文件）')
        if not d:
            return
        ts = datetime.now().strftime('%Y%m%d_%H%M')
        stat_path = os.path.join(d, f'提取汇总_统计_{ts}.xlsx')
        imp_path = os.path.join(d, f'新建导入_{res["total"]}码_{ts}.xlsx')
        try:
            write_extract_stats(res['groups'], res['total'], res['dedup_rows'],
                                res['duplicates'], res['n_files'], stat_path)
            write_extract_import(res['dedup_rows'], imp_path)
        except Exception as e:
            messagebox.showerror('错误', f'生成失败：{e}')
            return
        self._ext_cleanup_temp()
        dup_note = f'\n\n已排除重复码 {len(res["duplicates"])} 个（保留首次出现）。' if res['duplicates'] else ''
        if messagebox.askyesno('完成',
                               f'已生成 2 个文件（合计 {res["total"]} 件）：{dup_note}\n\n'
                               f'① 统计汇总：\n{stat_path}\n\n'
                               f'② 新建导入：\n{imp_path}\n\n'
                               '②拿到「新建」页点「导入Excel追溯码」即可，码序与统计一致，'
                               '不会打乱新建录入。\n要打开所在文件夹吗？'):
            os.startfile(d)

    # ---------- 通用：生成模板 / 导入 ----------
    def _pick_template_path(self, prefix):
        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        return filedialog.asksaveasfilename(
            title='保存追溯码模板', initialfile=f'{prefix}_追溯码填写模板.xlsx',
            initialdir=desktop if os.path.isdir(desktop) else None,
            defaultextension='.xlsx', filetypes=[('Excel 文件', '*.xlsx')])

    def new_make_template(self):
        p = self._pick_template_path('新建')
        if not p:
            return
        try:
            make_template(p)
            if messagebox.askyesno('完成', f'模板已生成：\n{p}\n\n'
                                   'A列已设为文本格式，从第2行起每行填一个20位码。\n'
                                   '码尾带标点符号没关系（如句号、逗号），导入时会自动去掉。\n'
                                   '现在打开模板看看吗？'):
                os.startfile(p)
        except Exception as e:
            messagebox.showerror('错误', f'生成模板失败：{e}')

    def _pick_excels(self):
        return filedialog.askopenfilenames(
            title='选择追溯码Excel（药厂赋码表J列 / 本工具模板A列 均可）',
            filetypes=[('Excel 文件', '*.xlsx *.xlsm'), ('所有文件', '*.*')])

    def _load_excel_to_text(self, widget):
        files = self._pick_excels()
        if not files:
            return
        codes, errors = read_codes_from_excel(list(files))
        if errors:
            messagebox.showwarning('导入提示（有问题行已跳过/待校验）', clip_errors(errors))
        if codes:
            widget.insert('end', '\n' + '\n'.join(codes) + '\n')
            self._update_count()
            messagebox.showinfo('导入成功', f'已导入 {len(codes)} 个追溯码')
        else:
            messagebox.showwarning('提示', '未读取到追溯码。\n'
                                   '药厂赋码表请放 J 列；本工具生成的模板请放 A 列。\n'
                                   '码尾带标点符号可自动识别；若码前后还有其他文字，请只保留码本身。')

    def new_import_excel(self):
        self._load_excel_to_text(self.new_text)

    def mod_import_excel(self):
        if self.mod_mode.get() == 'keep':
            messagebox.showinfo('提示', '当前是"不改码"模式。\n请先在上面选择"手动修改码"或"批量导入替换全部码"。')
            return
        self.mod_text.config(state='normal')
        self._load_excel_to_text(self.mod_text)

    # ---------- v2.5：官方替换模板 ----------
    def mod_make_official_template(self):
        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        p = filedialog.asksaveasfilename(
            title='保存官方替换模板', initialfile='追溯码批量替换模板.xlsx',
            initialdir=desktop if os.path.isdir(desktop) else None,
            defaultextension='.xlsx', filetypes=[('Excel 文件', '*.xlsx')])
        if not p:
            return
        try:
            make_replace_template(p)
            if messagebox.askyesno('完成', f'官方替换模板已生成：\n{p}\n\n'
                                   '严格按官方三栏：A序号｜B原追溯码｜C新追溯码\n'
                                   'B列填要换掉的旧码，C列填换上的新码（一格一码）。\n'
                                   '码尾带标点符号没关系，只读数字。\n'
                                   '现在打开模板看看吗？'):
                os.startfile(p)
        except Exception as e:
            messagebox.showerror('错误', f'生成模板失败：{e}')

    def mod_import_official(self):
        if self.mod_mode.get() != 'official':
            messagebox.showinfo('提示', '请先在上面选择「按官方替换模板改码」。')
            return
        p = self.mod_path.get().strip()
        if not p or not os.path.exists(p):
            messagebox.showerror('还没选XML', '请先在第1步选择要修改的XML文件——\n'
                                 '导入替换模板后要拿它和单内码做比对校验。')
            return
        files = filedialog.askopenfilenames(
            title='选择填好的替换模板（官方.xls 或 本工具.xlsx 均可）',
            filetypes=[('Excel 文件', '*.xls *.xlsx *.xlsm'), ('所有文件', '*.*')])
        if not files:
            return
        pairs, errors, row_errors = read_replace_pairs(list(files))
        # 导入即比对（v2.5）：原码是否在当前单据内，与格式错误合并提示/标注
        xml_codes = (getattr(self, 'mod_info_data', None) or {}).get('codes')
        xml_errors, xml_row_errors = [], {}
        if xml_codes is not None and pairs:
            _ok, xml_errors, _plan, xml_row_errors = validate_pairs_against_xml(pairs, xml_codes)
        all_errors = errors + xml_errors
        merged_row_errors = dict(row_errors)
        for rno, msgs in xml_row_errors.items():
            merged_row_errors.setdefault(rno, []).extend(msgs)
        self.mod_official_pairs = pairs
        self.mod_official_row_errors = merged_row_errors
        self.mod_official_files = list(files)
        if not pairs:
            messagebox.showwarning('没读到替换行', '模板里没有读到任何替换行。\n'
                                   '请在 B列填原码、C列填新码，从表头下一行开始。')
            return
        # 预览回填到码列表文本框
        lines = []
        for pr in pairs:
            mark = '⚠ ' if pr['row'] in merged_row_errors else ''
            lines.append(f"{mark}第{pr['row']}行: {pr['raw_old'] or '(空)'} → {pr['raw_new'] or '(空)'}")
        self.mod_text.config(state='normal')
        self.mod_text.delete('1.0', 'end')
        self.mod_text.insert('1.0', '\n'.join(lines))
        self._update_count()
        if all_errors:
            # 有问题：提供错误标注版模板
            if messagebox.askyesno('发现 %d 个问题' % len(all_errors),
                                   clip_errors(all_errors) +
                                   '\n\n是否生成「错误标注版模板」？\n'
                                   '（问题行黄色标注，D列写明原因；修正后重新导入即可）'):
                out = filedialog.asksaveasfilename(
                    title='保存错误标注版模板', initialfile='替换模板_错误标注.xlsx',
                    defaultextension='.xlsx', filetypes=[('Excel 文件', '*.xlsx')])
                if out:
                    try:
                        save_annotated_template(pairs, merged_row_errors, out, max(pr['row'] for pr in pairs))
                        if messagebox.askyesno('完成', f'错误标注版已生成：\n{out}\n\n'
                                               '黄色单元格为问题行，D列写明原因。\n'
                                               '修正后重新导入；也可直接点下方生成按钮选择"强制生成（跳过问题行）"。\n'
                                               '现在打开看看吗？'):
                            os.startfile(out)
                    except Exception as e:
                        messagebox.showerror('错误', f'生成标注版失败：{e}')
        else:
            messagebox.showinfo('校验通过', f'共 {len(pairs)} 条替换，全部与当前单据对得上。\n'
                                '点下方「生成 修改后 XML」即可执行替换。')

    # ---------- 新建：生成 ----------
    def new_generate(self):
        corp = self.new_corp.get().strip()
        date = self.new_date.get().strip()
        sn = self.new_sn.get().strip()
        actor = FIXED_ACTOR
        if not corp:
            messagebox.showerror('缺少信息', '企业订单号必填（如 TEST000001）')
            return
        if not DT_RE.match(date):
            messagebox.showerror('时间格式不对', '出库时间须为 YYYY-MM-DD HH:MM:SS 格式。\n'
                                 '可点"现在"按钮自动填入当前时间。')
            return
        if not SN_RE.match(sn):
            messagebox.showerror('终端号不对', f'终端号SN须为数字（当前："{sn}"）。\n'
                                 '一般保持默认值不变；换新设备时才需要修改。')
            return
        codes = parse_codes_from_text(self.new_text.get('1.0', 'end'))
        if not codes:
            messagebox.showerror('没有追溯码', '请先录入追溯码：手动粘贴，或导入Excel。')
            return
        ok, errs = validate_codes(codes)
        if not ok:
            messagebox.showerror('校验失败（未生成文件）', clip_errors(errs))
            return
        out = filedialog.asksaveasfilename(
            title='保存生成的新XML', initialfile=f'SalesWareHouseOut_{corp}.xml',
            defaultextension='.xml', filetypes=[('XML 文件', '*.xml')])
        if not out:
            return
        try:
            content = build_document_xml(sn, codes, corp, date, actor)
            write_xml(out, content)
        except Exception as e:
            messagebox.showerror('错误', f'生成失败：{e}')
            return
        # 保存 SN 配置（小口子：下次启动自动带上）
        if sn != self.cfg['sn']:
            self.cfg['sn'] = sn
            save_config(self.cfg)
        info = inspect_xml(out)
        if not info['ok'] or info['count'] != len(codes):
            messagebox.showerror('自检未通过', '生成的文件校验异常，请把此情况反馈给维护人员。\n'
                                 f'文件位置：{out}')
            return
        if messagebox.askyesno('成功',
                               f'已生成 {info["count"]} 条追溯码的XML：\n{out}\n\n'
                               f'自检：Data数={info["count"]}，单号={info["corps"][0]}，'
                               f'终端号SN={info["sn"]}，无重复，UTF-8带BOM\n\n'
                               '提示：若平台报"单据号重复"，多半是旧文件名占用了单号，'
                               '换一个新文件名再上传即可。\n\n要打开所在文件夹吗？'):
            os.startfile(os.path.dirname(os.path.abspath(out)))

    # ---------- 修改：浏览 / 生成 ----------
    def mod_browse(self):
        p = filedialog.askopenfilename(
            title='选择已有XML', filetypes=[('XML 文件', '*.xml'), ('所有文件', '*.*')])
        if not p:
            return
        info = inspect_xml(p)
        if not info['ok']:
            messagebox.showerror('打不开这个文件', f'{info["error"]}\n\n'
                                 '请选择扫码枪生成或本工具生成的出库XML。')
            return
        self.mod_path.delete(0, 'end')
        self.mod_path.insert(0, p)
        corps = '、'.join(info['corps']) or '（空）'
        self.mod_info.config(
            text=f'当前：{info["count"]} 条追溯码 ｜ 单号={corps} ｜ 时间={info["dates"][0] if info["dates"] else "（空）"}'
                 f' ｜ 终端号SN={info["sn"] or "（空）"} ｜ 操作员={info["actors"][0] if info["actors"] else "（空）"}'
                 f' ｜ 编码={"UTF-8带BOM✓" if info["has_bom"] else "无BOM"}')
        self.mod_info_data = info
        # 若处于手动改码模式，重新载入新文件的码
        if self.mod_mode.get() == 'manual':
            self._toggle_mod()

    def mod_generate(self):
        p = self.mod_path.get().strip()
        if not p or not os.path.exists(p):
            messagebox.showerror('还没选文件', '请先在第1步选择要修改的XML文件')
            return
        corp = self.mod_corp.get().strip() or None
        date = self.mod_date.get().strip() or None
        if date and not DT_RE.match(date):
            messagebox.showerror('时间格式不对', '出库时间须为 YYYY-MM-DD HH:MM:SS 格式，或留空保留原时间。')
            return
        mode = self.mod_mode.get()
        codes = None  # None=不改码
        replacements = None  # v2.5 官方替换模板的按位替换计划
        if mode in ('manual', 'batch'):
            codes = parse_codes_from_text(self.mod_text.get('1.0', 'end'))
            if not codes:
                messagebox.showerror('没有追溯码', '已选择改码模式，但码列表是空的。')
                return
            ok, errs = validate_codes(codes)
            if not ok:
                messagebox.showerror('校验失败（未生成文件）', clip_errors(errs))
                return
        elif mode == 'official':
            pairs = getattr(self, 'mod_official_pairs', None)
            if not pairs:
                messagebox.showerror('还没导入替换模板',
                                     '请先点「导入官方替换模板」导入填好的替换表。')
                return
            info_now0 = getattr(self, 'mod_info_data', None)
            xml_codes = info_now0.get('codes') if info_now0 else None
            if xml_codes is None:
                messagebox.showerror('需重新选择文件', '请重新在第1步浏览选择XML文件，再做替换。')
                return
            ok, errs, plan, _row_errs = validate_pairs_against_xml(pairs, xml_codes)
            n_rows = len(pairs)
            if not ok:
                # 二次选择：强制生成（跳过问题行）或去修正
                force = messagebox.askyesno(
                    '替换校验发现 %d 个问题' % len(errs),
                    clip_errors(errs) +
                    f'\n\n共 {n_rows} 条替换，可安全执行 {len(plan)} 条。\n\n'
                    '「是」= 强制生成（只执行无问题的替换，跳过上述行）\n'
                    '「否」= 我先去修正模板，不生成')
                if not force:
                    return
                if not plan:
                    messagebox.showerror('没有可执行的替换',
                                         '所有替换行都有问题，无可执行内容。')
                    return
            replacements = plan
        if not (corp or date or codes is not None or replacements is not None):
            messagebox.showerror('没有要改的内容', '至少要改一项：单号 / 时间 / 码。\n'
                                 '只想改操作员的话——操作员是固定的，不需要改。')
            return

        orig_count = getattr(self, 'mod_info_data', {}).get('count') if \
            getattr(self, 'mod_info_data', None) else None
        # 默认保存名（v2.4）：填了新单号 → SalesWareHouseOut_新单号.xml；
        # 未填或与原单号相同 → 直接用原单号原名，不加 _v2（同名保存前已自动备份）
        info_now = getattr(self, 'mod_info_data', None) or {}
        orig_corp = (info_now.get('corps') or [''])[0]
        corp_for_name = corp if corp else orig_corp
        if corp_for_name:
            out_default = os.path.join(os.path.dirname(p),
                                       f'SalesWareHouseOut_{corp_for_name}.xml')
        else:
            out_default = re.sub(r'\.xml$', '', p) + '_v2.xml'
        out = filedialog.asksaveasfilename(
            title='保存修改后的XML', initialfile=os.path.basename(out_default),
            initialdir=os.path.dirname(p), defaultextension='.xml',
            filetypes=[('XML 文件', '*.xml')])
        if not out:
            return
        # 确认输出后才备份原文件（取消保存不产生垃圾备份）
        try:
            bak = backup_file(p, orig_count)
        except Exception as e:
            messagebox.showerror('备份失败', f'无法备份原文件，已中止修改：{e}')
            return
        try:
            ok, errs = modify_xml(p, corp, date, None, codes, out,
                                  replacements=replacements)
            if not ok:
                messagebox.showerror('修改失败', clip_errors(errs or ['未知错误']))
                return
        except Exception as e:
            messagebox.showerror('修改失败', f'{e}\n（原文件备份在：{bak}）')
            return
        info = inspect_xml(out)
        expected = len(codes) if codes is not None else orig_count
        if not info['ok'] or (expected is not None and info['count'] != expected):
            messagebox.showerror('自检未通过', f'输出文件校验异常，请用备份还原：\n{bak}')
            return
        # official 模式额外自检：替换是否全部落实
        extra = ''
        if replacements:
            new_codes = info['codes']
            done = sum(1 for idx, nc in replacements if idx < len(new_codes) and new_codes[idx] == nc)
            if done != len(replacements):
                messagebox.showerror('自检未通过',
                                     f'替换落实 {done}/{len(replacements)} 条，异常，请用备份还原：\n{bak}')
                return
            extra = f' ｜ 替换落实={done}/{len(replacements)}条'
        if messagebox.askyesno('成功',
                               f'已生成修改后XML：\n{out}\n\n'
                               f'自检：Data数={info["count"]} ｜ 单号={info["corps"][0] if info["corps"] else "（空）"}'
                               f' ｜ 时间={info["dates"][0] if info["dates"] else "（空）"}{extra}\n'
                               f'原文件已备份：{bak}\n\n要打开所在文件夹吗？'):
            os.startfile(os.path.dirname(os.path.abspath(out)))




# ======================================================================
# 三、UI 样式层（v2.8 · 深蓝科技风：只改视觉，不碰逻辑）
# ======================================================================

# ---- 设计 token：色板 ----
C_PRIMARY       = '#1D4ED8'   # 码上放心深蓝（主按钮/选中态/焦点）
C_PRIMARY_HOVER = '#1E40AF'
C_PRIMARY_PRESS = '#1E3A8A'
C_PRIMARY_WASH  = '#E8EFFD'   # 主色浅晕（焦点外圈/选中底）
C_ACCENT_RED    = '#C0392B'   # 必填星号/警示（警示红点缀，小面积）
C_BG            = '#F3F5F7'   # 窗口底
C_CARD          = '#FFFFFF'   # 卡片底
C_BORDER        = '#E3E7EB'   # 卡片描边
C_BORDER_STRONG = '#CFD6DD'   # 输入框描边
C_TEXT          = '#1F2933'   # 主文字
C_TEXT_SOFT     = '#52606D'   # 次文字
C_TEXT_MUTE     = '#9AA5B1'   # 提示文字
C_TABBG         = '#E9EDF0'   # 胶囊分段槽底

# ---- 设计 token：字号与间距（8px 栅格） ----
F_TITLE   = ('Microsoft YaHei UI', 13, 'bold')        # 应用标题
F_CARD    = ('Microsoft YaHei UI', 10, 'bold')        # 卡片标题
F_LABEL   = ('Microsoft YaHei UI', 10)                # 字段标签
F_BODY    = ('Microsoft YaHei UI', 10)                # 正文
F_HINT    = ('Microsoft YaHei UI', 9)                 # 提示
F_MONO    = ('Consolas', 10)                          # 码列表
GAP_SEC   = 10     # 区块间距
GAP_CTL   = 6      # 控件间距
PAD_CARD  = 12     # 卡片内边距

_S = {}          # ttk Style 单例


def setup_style(root):
    """注册 clam 主题与全部自定义样式（按钮三态/胶囊Tab/输入框/卡片）。
    纯视觉层；失败时静默回退系统默认样式，功能不受影响。"""
    try:
        style = ttk.Style(root)
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        style.configure('.', background=C_BG, foreground=C_TEXT,
                        font=F_BODY, borderwidth=0, focusthickness=0)

        # 卡片式 LabelFrame：白底、描边、圆角感（clam 下以边框+底色表达）
        style.configure('Card.TLabelframe', background=C_CARD,
                        bordercolor=C_BORDER, relief='solid', borderwidth=1)
        style.configure('Card.TLabelframe.Label', background=C_CARD,
                        foreground=C_TEXT_SOFT, font=F_CARD, padding=(2, 0))
        # 卡片内文字底色统一为白
        style.configure('Card.TFrame', background=C_CARD)
        style.configure('Card.TLabel', background=C_CARD)
        style.configure('Card.TCheckbutton', background=C_CARD)
        style.configure('Card.TRadiobutton', background=C_CARD, font=F_BODY)
        style.map('Card.TRadiobutton',
                  background=[('active', C_CARD)],
                  indicatorcolor=[('selected', C_PRIMARY), ('!selected', '#FFFFFF')])
        # 卡片内输入框
        style.configure('Card.TEntry', fieldbackground='#FFFFFF',
                        background='#FFFFFF', bordercolor=C_BORDER_STRONG,
                        lightcolor=C_BORDER_STRONG, darkcolor=C_BORDER_STRONG,
                        insertcolor=C_TEXT, padding=3)
        style.map('Card.TEntry',
                  bordercolor=[('focus', C_PRIMARY)],
                  lightcolor=[('focus', C_PRIMARY)],
                  darkcolor=[('focus', C_PRIMARY)])

        # 主按钮：深蓝底白字圆角感（clam 下 focuscolor 去圈）
        style.configure('Primary.TButton', background=C_PRIMARY,
                        foreground='#FFFFFF', font=('Microsoft YaHei UI', 10, 'bold'),
                        bordercolor=C_PRIMARY, lightcolor=C_PRIMARY,
                        darkcolor=C_PRIMARY, relief='flat', focusthickness=0,
                        focuscolor=C_PRIMARY, padding=(18, 7))
        style.map('Primary.TButton',
                  background=[('pressed', C_PRIMARY_PRESS),
                              ('active', C_PRIMARY_HOVER),
                              ('disabled', '#A9B7D9')],
                  bordercolor=[('pressed', C_PRIMARY_PRESS),
                               ('active', C_PRIMARY_HOVER)],
                  foreground=[('disabled', '#EDF1F8')])

        # 次按钮：白底描边，hover 描边/文字转主色
        style.configure('Ghost.TButton', background='#FFFFFF',
                        foreground=C_TEXT, font=F_BODY,
                        bordercolor=C_BORDER_STRONG, lightcolor=C_BORDER_STRONG,
                        darkcolor=C_BORDER_STRONG, relief='flat', focusthickness=0,
                        focuscolor='#FFFFFF', padding=(12, 5))
        style.map('Ghost.TButton',
                  background=[('pressed', '#F0F4F3'), ('active', '#F0F4F3')],
                  bordercolor=[('active', C_PRIMARY)],
                  foreground=[('active', C_PRIMARY), ('disabled', C_TEXT_MUTE)])

        # 顶部说明文字
        style.configure('Hint.TLabel', background=C_BG, foreground=C_TEXT_MUTE, font=F_HINT)
        style.configure('Title.TLabel', background=C_BG, foreground=C_TEXT, font=F_TITLE)
        style.configure('CardHint.TLabel', background=C_CARD, foreground=C_TEXT_MUTE, font=F_HINT)
        style.configure('CardLabel.TLabel', background=C_CARD, foreground=C_TEXT_SOFT, font=F_LABEL)
        style.configure('Ok.TLabel', background=C_CARD, foreground=C_PRIMARY, font=F_LABEL)
        style.configure('Bad.TLabel', background=C_CARD, foreground=C_ACCENT_RED, font=F_LABEL)
        style.configure('Bg.TFrame', background=C_BG)
        _S['style'] = style
        return style
    except Exception:
        return None


def rounded_button(parent, text, command, kind='primary', fontsize=10, pad=(18, 7)):
    """圆角按钮（Canvas 绘制，纯视觉层）。kind: primary / ghost。
    返回内部 tk.Button 兼容对象不可用时，改用带 hover 的 Canvas+文本；
    任何异常自动降级为 ttk 按钮（样式层保底）。"""
    try:
        bg = C_BG if kind == 'primary' else C_CARD
        fg = '#FFFFFF' if kind == 'primary' else C_TEXT
        normal = C_PRIMARY if kind == 'primary' else '#FFFFFF'
        hover = C_PRIMARY_HOVER if kind == 'primary' else '#F0F4F3'
        press = C_PRIMARY_PRESS if kind == 'primary' else '#E3EAEE'
        line_c = C_PRIMARY if kind == 'primary' else C_BORDER_STRONG
        radius = 8
        fh = fontsize + 4
        w = len(text) * (fontsize + 5) + pad[0] * 2
        h = fh + pad[1] * 2

        cvs = tk.Canvas(parent, width=w, height=h, bg=bg, highlightthickness=0, bd=0)
        rid = None

        def _draw(fill, outline, fgcolor):
            nonlocal rid
            if rid:
                cvs.delete(rid)
            rid = _round_rect(cvs, 1, 1, w - 2, h - 2, radius,
                              fill=fill, outline=outline)
            cvs.create_text(w // 2, h // 2, text=text, fill=fgcolor,
                            font=('Microsoft YaHei UI', fontsize, 'bold' if kind == 'primary' else 'normal'))

        def _enter(_e):
            _draw(hover, C_PRIMARY if kind == 'primary' else C_PRIMARY, fg if kind != 'primary' else '#FFFFFF')
            cvs.config(cursor='hand2')

        def _leave(_e):
            _draw(normal, line_c, fg)

        def _down(_e):
            _draw(press, press, '#FFFFFF' if kind == 'primary' else fg)

        def _up(_e):
            _draw(hover, C_PRIMARY, '#FFFFFF' if kind == 'primary' else C_PRIMARY)
            command()

        _draw(normal, line_c, fg)
        cvs.bind('<Enter>', _enter)
        cvs.bind('<Leave>', _leave)
        cvs.bind('<ButtonPress-1>', _down)
        cvs.bind('<ButtonRelease-1>', _up)
        return cvs
    except Exception:
        kw = {'text': text, 'command': command}
        if kind == 'primary':
            return ttk.Button(parent, style='Primary.TButton', **kw)
        return ttk.Button(parent, style='Ghost.TButton', **kw)


def fit_to_workarea(root, default_geom, min_geom):
    """v3.2b：按 Windows 工作区（屏幕减任务栏）收敛默认窗口尺寸并居中。
    高 DPI 缩放下逻辑尺寸会被系统放大（如 150%），超出屏幕可视高度时
    窗口底部（生成按钮）被任务栏挡住。
    做法：先按工作区给窗口一个安全初始尺寸；等窗口完全渲染（含标题栏/
    边框真实占高）后，用 GetWindowRect 实测外框，循环校正高度与位置，
    直到整个窗口（含边框）完全落在工作区内。tkinter 进程未声明 DPI 感知，
    系统返回的坐标与 tkinter 在同一虚拟坐标系，可直接比较。
    非 Windows / API 异常时静默跳过，保持原几何。"""
    try:
        if sys.platform != 'win32':
            return
        import ctypes

        user32 = ctypes.windll.user32

        class RECT(ctypes.Structure):
            _fields_ = [('left', ctypes.c_long), ('top', ctypes.c_long),
                        ('right', ctypes.c_long), ('bottom', ctypes.c_long)]

        wa = RECT()
        # SPI_GETWORKAREA=48：主显示器工作区（已排除任务栏）
        if not user32.SystemParametersInfoW(48, 0, ctypes.byref(wa), 0):
            return
        wa_w = wa.right - wa.left
        wa_h = wa.bottom - wa.top

        dw, dh = (int(x) for x in default_geom.lower().split('x'))
        mw, mh = (int(x) for x in min_geom.lower().split('x'))

        # 初值：宽留 16、高留 64（估算标题栏+边框+底部留白），循环里再精修
        new_w = max(320, min(dw, wa_w - 16))
        new_h = max(300, min(dh, wa_h - 64))
        root.minsize(min(mw, new_w), min(mh, new_h))
        root.geometry(f'{new_w}x{new_h}')

        def _hwnd():
            # GA_ROOT=2：tk 内部窗口 → 真正带标题栏的顶层窗口句柄
            return user32.GetAncestor(root.winfo_id(), 2)

        def _frame_rect():
            fr = RECT()
            user32.GetWindowRect(_hwnd(), ctypes.byref(fr))
            return fr

        SWP_NOSIZE, SWP_NOZORDER = 0x0001, 0x0004
        for _ in range(5):  # 收敛循环：实测外框 → 修正尺寸/位置 → 复测
            root.update_idletasks()
            root.update()
            fr = _frame_rect()
            over_h = fr.bottom - (wa.bottom - 2)   # 外框允许压线 2px
            over_w = fr.right - (wa.right - 2)
            if over_h > 0:
                cur_h = root.winfo_height()
                new_h = max(300, cur_h - over_h - 6)
                root.minsize(min(mw, new_w), min(mh, new_h))
                root.geometry(f'{new_w}x{new_h}')
                root.update_idletasks()
                root.update()
                fr = _frame_rect()
            if over_w > 0:
                cur_w = root.winfo_width()
                new_w = max(320, cur_w - over_w - 6)
                root.minsize(min(mw, new_w), min(mh, new_h))
                root.geometry(f'{new_w}x{new_h}')
                root.update_idletasks()
                root.update()
                fr = _frame_rect()
            # 位置：优先在工作区内居中；放不下时贴左/上边缘
            fw, fh = fr.right - fr.left, fr.bottom - fr.top
            x = wa.left + max(0, (wa_w - fw) // 2)
            y = wa.top + max(0, (wa_h - fh) // 2)
            x = min(x, max(wa.left, wa.right - 2 - fw))
            y = min(y, max(wa.top, wa.bottom - 2 - fh))
            user32.SetWindowPos(_hwnd(), 0, int(x), int(y), 0, 0,
                                SWP_NOSIZE | SWP_NOZORDER)
            root.update_idletasks()
            root.update()
            fr = _frame_rect()
            if fr.bottom <= wa.bottom - 2 and fr.right <= wa.right - 2 \
                    and fr.top >= wa.top and fr.left >= wa.left:
                break  # 完全落入工作区，收敛完成
    except Exception:
        pass  # 任何环境异常都不影响程序启动


def enable_right_click_paste(widget):
    """v3.1：给输入框/码栏启用右键菜单（复制/粘贴/剪切/全选）。
    tkinter 默认不带右键菜单，本函数补齐 Windows 习惯操作。"""
    import tkinter as _tk_mod
    menu = _tk_mod.Menu(widget, tearoff=0)

    def _has_selection():
        try:
            return bool(widget.selection_get())
        except Exception:
            return False

    def _copy():
        try:
            widget.event_generate('<<Copy>>')
        except Exception:
            pass

    def _paste():
        try:
            widget.event_generate('<<Paste>>')
        except Exception:
            pass

    def _cut():
        try:
            widget.event_generate('<<Cut>>')
        except Exception:
            pass

    def _select_all():
        try:
            if isinstance(widget, tk.Text):
                widget.tag_add('sel', '1.0', 'end')
            else:
                widget.select_range(0, 'end')
        except Exception:
            pass

    menu.add_command(label='粘贴', command=_paste)
    menu.add_command(label='复制', command=_copy)
    menu.add_command(label='剪切', command=_cut)
    menu.add_separator()
    menu.add_command(label='全选', command=_select_all)

    def _popup(e):
        try:
            menu.tk_popup(e.x_root, e.y_root)
        finally:
            menu.grab_release()
        return 'break'

    widget.bind('<Button-3>', _popup)
    return menu


def _round_rect(cvs, x1, y1, x2, y2, r, **kw):
    """Canvas 圆角矩形（多段圆弧拼合）。"""
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r,
           x2, y2, x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r,
           x1, y1 + r, x1, y1]
    return cvs.create_polygon(pts, smooth=True, **kw)


class PillNotebook(ttk.Frame):
    """胶囊分段式页签（视觉替代 ttk.Notebook）。
    接口：add(frame, text=...)、select(frame)；选中态深蓝填充白字，
    未选中浅灰底深灰字；纯视觉层，页面容器仍是普通 Frame。"""

    def __init__(self, master, **kw):
        super().__init__(master, style='Bg.TFrame', **kw)
        self._frames = []
        self._buttons = []
        self._slot = tk.Frame(self, bg=C_TABBG)
        self._slot.pack(padx=0, pady=0)
        self._body = ttk.Frame(self, style='Bg.TFrame')
        self._body.pack(fill='both', expand=True)
        self._current = None

    def add(self, frame, text=''):
        frame.pack_forget()
        frame.master = self._body
        self._frames.append(frame)
        idx = len(self._frames) - 1
        b = tk.Label(self._slot, text=text, padx=22, pady=7,
                     bg=C_TABBG, fg=C_TEXT_SOFT, font=('Microsoft YaHei UI', 10),
                     cursor='hand2')
        b.pack(side='left', padx=(4 if idx == 0 else 2, 2), pady=4)
        b.bind('<Button-1>', lambda e: self.select(idx))
        self._buttons.append(b)
        if self._current is None:
            self._select_visual(idx)

    def _select_visual(self, idx):
        self._current = idx
        for i, b in enumerate(self._buttons):
            if i == idx:
                b.config(bg=C_PRIMARY, fg='#FFFFFF',
                         font=('Microsoft YaHei UI', 10, 'bold'))
            else:
                b.config(bg=C_TABBG, fg=C_TEXT_SOFT,
                         font=('Microsoft YaHei UI', 10))
        for i, fr in enumerate(self._frames):
            if i == idx:
                fr.pack(fill='both', expand=True)
            else:
                fr.pack_forget()

    def select(self, idx_or_frame):
        if isinstance(idx_or_frame, int):
            self._select_visual(idx_or_frame)
        else:
            for i, fr in enumerate(self._frames):
                if fr is idx_or_frame:
                    self._select_visual(i)


def _apply_tree_bg(widget, bg=C_CARD):
    """把 Card 容器内的直接子控件底色刷成卡片白（clam 下统一视觉）。"""
    for w in widget.winfo_children():
        try:
            cls = w.winfo_class()
            if cls in ('Frame', 'Labelframe', 'TFrame'):
                w.config(bg=bg)
        except Exception:
            pass


def main():
    root = tk.Tk()
    setup_style(root)
    root.configure(bg=C_BG)
    CodesafeApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()


# ======================================================================
# 打包说明（维护用）
# ======================================================================
# 本机 Windows 打包（推荐，一键出单文件 exe）：
#   pyinstaller --onefile --windowed --collect-all openpyxl --clean ^
#     --name CodesafeXmlTool codesafe_upload_gui.py
#   然后把 dist\CodesafeXmlTool.exe 改名为 码上放心出库XML工具.exe
# Nuitka 备选（启动更快、体积更小，源码零改动）：
#   python -m nuitka --standalone --enable-plugin=tk-inter ^
#     --windows-console-mode=disable codesafe_upload_gui.py
# 注意：Nuitka/PyInstaller 均不支持 Linux→Windows 交叉编译，须在 Windows 上打包。
# ======================================================================
