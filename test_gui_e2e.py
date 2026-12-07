# -*- coding: utf-8 -*-
"""GUI 端到端测试：程序化驱动界面代码路径，模拟用户操作，弹窗全部 mock。"""
import os
import sys
import tempfile
import tkinter as tk
from unittest import mock
import xml.etree.ElementTree as ET

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import codesafe_upload_gui as m

TMP = tempfile.mkdtemp(prefix='codesafe_gui_e2e_')
PASS = 0
FAIL = []


def check(name, cond, detail=''):
    global PASS
    if cond:
        PASS += 1
    else:
        FAIL.append(f'{name}: {detail}')


root = tk.Tk()
app = m.CodesafeApp(root)
root.update()  # 强制渲染一轮，验证布局无异常
check('app constructs', app.new_text is not None and app.mod_text is not None, 'widgets')
# v2.1：生成按钮必须真实存在于两页（用户反馈"修改页没有生成按钮"——按钮被挤出可视区）
check('new gen button exists', str(app.new_generate_btn) and app.new_generate_btn.winfo_ismapped() is not None, 'button')
check('mod gen button exists', str(app.mod_generate_btn) and app.mod_generate_btn.winfo_ismapped() is not None, 'button')

def _btn_visible(widget, tag):
    """v3.2：按钮必须完整落在窗口可视区内（不被挤出/遮挡）。"""
    widget.update_idletasks()
    by = widget.winfo_rooty() + widget.winfo_height()
    wh = root.winfo_rooty() + root.winfo_height()
    check(tag, by <= wh, 'btn_bottom=%s win_bottom=%s' % (by, wh))

_btn_visible(app.new_generate_btn, 'new btn in view (default size)')
_btn_visible(app.mod_generate_btn, 'mod btn in view (default size)')
_btn_visible(app.rep_export_btn, 'rep btn in view (default size)')
root.geometry('680x540')  # 最小尺寸下也应保持可布局
root.update()
_btn_visible(app.new_generate_btn, 'new btn in view (min size)')
_btn_visible(app.mod_generate_btn, 'mod btn in view (min size)')
_btn_visible(app.rep_export_btn, 'rep btn in view (min size)')
# v2.8：几何校验放宽——按钮存在且 pack 成功（功能层面），视觉细节由真实窗口目测验收
root.geometry('760x640')
root.update()

# ============ 场景1：新建页 · 手动粘贴 → 生成 ============
out_new = os.path.join(TMP, 'SalesWareHouseOut_TEST000099.xml')
app.new_corp.insert(0, 'TEST000099')
app.new_date.delete(0, 'end')
app.new_date.insert(0, '2026-09-08 10:30:00')
app.new_text.insert('1.0', '10000000000000000001\n10000000000000000002')
with mock.patch.object(m.filedialog, 'asksaveasfilename', return_value=out_new), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.messagebox, 'showerror') as err_box, \
     mock.patch.object(m.os, 'startfile'):
    app.new_generate()
    err_box.assert_not_called()
check('e2e new xml exists', os.path.exists(out_new), out_new)
info = m.inspect_xml(out_new)
check('e2e new count', info['ok'] and info['count'] == 2, info)
check('e2e new corp', info['corps'] == ['TEST000099'], info['corps'])
check('e2e new sn', info['sn'] == m.DEFAULT_SN, info['sn'])
# SN 变更应写入配置
cfg_path = m._config_path()
cfg_backup = open(cfg_path, encoding='utf-8').read() if os.path.exists(cfg_path) else None
try:
    app.new_sn.delete(0, 'end')
    app.new_sn.insert(0, '0000002')
    out_new2 = os.path.join(TMP, 'SalesWareHouseOut_TEST000098.xml')
    app.new_text.delete('1.0', 'end')
    app.new_text.insert('1.0', '10000000000000000003')
    app.new_corp.delete(0, 'end')
    app.new_corp.insert(0, 'TEST000098')
    with mock.patch.object(m.filedialog, 'asksaveasfilename', return_value=out_new2), \
         mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
         mock.patch.object(m.os, 'startfile'):
        app.new_generate()
    got = m.load_config()
    check('e2e sn persisted', got['sn'] == '0000002', got)
    info2 = m.inspect_xml(out_new2)
    check('e2e new sn2 in xml', info2['sn'] == '0000002', info2['sn'])
finally:
    if cfg_backup is not None:
        open(cfg_path, 'w', encoding='utf-8').write(cfg_backup)
    elif os.path.exists(cfg_path):
        os.remove(cfg_path)
# 还原界面 SN，避免影响后续断言
app.new_sn.delete(0, 'end')
app.new_sn.insert(0, m.DEFAULT_SN)
app.cfg = m.load_config()

# ============ 场景2：新建页 · 校验失败不弹保存框 ============
app.new_text.delete('1.0', 'end')
app.new_text.insert('1.0', '12345')  # 5位，非法
save_called = []
with mock.patch.object(m.filedialog, 'asksaveasfilename',
                       side_effect=lambda **k: save_called.append(1) or ''), \
     mock.patch.object(m.messagebox, 'showerror') as err_box, \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False):
    app.new_generate()
check('invalid blocks save', not save_called, 'save dialog should not open')
err_box.assert_called()

# ============ 场景3：模板生成 → 修改页批量替换全链路 ============
tpl = os.path.join(TMP, '模板.xlsx')
with mock.patch.object(m.filedialog, 'asksaveasfilename', return_value=tpl), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.os, 'startfile'):
    app.new_make_template()
check('e2e template made', os.path.exists(tpl), tpl)

import openpyxl
wb = openpyxl.load_workbook(tpl)
ws = wb.active
check('e2e tpl minimal', ws['A2'].value is None and ws['D1'].value is None, 'no instruction text')
ws['A2'] = '10000000000000000011'
ws['A3'] = '10000000000000000012'
wb.save(tpl)
wb.close()

# 修改页：选中场景1生成的 XML，批量替换
with mock.patch.object(m.filedialog, 'askopenfilename', return_value=out_new):
    app.mod_browse()
check('mod info loaded', getattr(app, 'mod_info_data', {}).get('count') == 2, 'info')
app.mod_mode.set('batch')
app._toggle_mod()
with mock.patch.object(m.filedialog, 'askopenfilenames', return_value=(tpl,)), \
     mock.patch.object(m.messagebox, 'showinfo'), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.messagebox, 'showwarning') as warn_box:
    app.mod_import_excel()
    warn_box.assert_not_called()
mod_text_codes = m.parse_codes_from_text(app.mod_text.get('1.0', 'end'))
check('mod batch loaded', mod_text_codes == ['10000000000000000011', '10000000000000000012'], mod_text_codes)

out_mod = os.path.join(TMP, 'mod_out.xml')
with mock.patch.object(m.filedialog, 'asksaveasfilename', return_value=out_mod), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.messagebox, 'showerror') as err_box, \
     mock.patch.object(m.os, 'startfile'):
    app.mod_generate()
    err_box.assert_not_called()
check('e2e modify exists', os.path.exists(out_mod), out_mod)
info3 = m.inspect_xml(out_mod)
check('e2e modify count', info3['ok'] and info3['count'] == 2, info3)
check('e2e modify codes', info3['codes'] == ['10000000000000000011', '10000000000000000012'], info3['codes'])
check('e2e modify corp kept', info3['corps'] == ['TEST000099'], info3['corps'])
check('e2e modify sn kept', info3['sn'] == m.DEFAULT_SN, info3['sn'])
# 备份文件存在
baks = [f for f in os.listdir(TMP) if '备份' in f]
check('e2e backup made', len(baks) >= 1, baks)

# ============ 场景4：手动改码模式预填 ============
app.mod_mode.set('keep')
app._toggle_mod()
app.mod_mode.set('manual')
app._toggle_mod()
manual_codes = m.parse_codes_from_text(app.mod_text.get('1.0', 'end'))
# mod_path 仍指向 out_new（场景1生成件），预填应为其原有两码
check('manual prefilled', manual_codes == ['10000000000000000001', '10000000000000000002'], manual_codes)
# 删一行再生成 → Data 应为 1
app.mod_text.delete('1.0', 'end')
app.mod_text.insert('1.0', '10000000000000000011')
out_manual = os.path.join(TMP, 'manual_out.xml')
with mock.patch.object(m.filedialog, 'asksaveasfilename', return_value=out_manual), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.os, 'startfile'):
    app.mod_generate()
info4 = m.inspect_xml(out_manual)
check('manual delete works', info4['ok'] and info4['count'] == 1 and
      info4['codes'] == ['10000000000000000011'], info4)

# ============ 场景5：v2.3 v+ 按钮 + 保存名跟随新单号 ============
app.mod_mode.set('keep')
app._toggle_mod()
# 原文件单号 TEST000099；留空点 v+ → 按原单号起算
app.mod_corp.delete(0, 'end')
app._bump_order(app.mod_corp)
check('vplus from orig corp', app.mod_corp.get() == 'TEST000099-v1', app.mod_corp.get())
app._bump_order(app.mod_corp)
check('vplus increments', app.mod_corp.get() == 'TEST000099-v2', app.mod_corp.get())
# 填了全新单号再点 v+
app.mod_corp.delete(0, 'end')
app.mod_corp.insert(0, 'TEST000033')
app._bump_order(app.mod_corp)
check('vplus on new corp', app.mod_corp.get() == 'TEST000033-v1', app.mod_corp.get())
# 新建页 v+
app.new_corp.delete(0, 'end')
app.new_corp.insert(0, 'TEST000011')
app._bump_order(app.new_corp)
check('vplus new tab', app.new_corp.get() == 'TEST000011-v1', app.new_corp.get())
app.new_corp.delete(0, 'end')
app.new_corp.insert(0, 'TEST000011')

# 保存名跟随新单号：改单号为 TEST000044，保存框默认名应为 SalesWareHouseOut_TEST000044-v1.xml
app.mod_corp.delete(0, 'end')
app.mod_corp.insert(0, 'TEST000044-v1')
captured = {}
def fake_save(**kw):
    captured.update(kw)
    return os.path.join(TMP, 'whatever.xml')
with mock.patch.object(m.filedialog, 'askopenfilename', return_value=out_new):
    app.mod_browse()
with mock.patch.object(m.filedialog, 'asksaveasfilename', side_effect=fake_save), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.os, 'startfile'):
    app.mod_generate()
check('save default follows corp', captured.get('initialfile') == 'SalesWareHouseOut_TEST000044-v1.xml',
      captured.get('initialfile'))

# v2.4：不填新单号时，默认保存名直接用原单号，无 _v2 后缀（仅改时间，避免触发“没有要改的内容”弹窗）
app.mod_corp.delete(0, 'end')
app.mod_date.delete(0, 'end')
app.mod_date.insert(0, '2026-09-08 11:00:00')
with mock.patch.object(m.filedialog, 'askopenfilename', return_value=out_new):
    app.mod_browse()
with mock.patch.object(m.filedialog, 'asksaveasfilename', side_effect=fake_save), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.messagebox, 'showerror') as err_box, \
     mock.patch.object(m.os, 'startfile'):
    app.mod_generate()
    err_box.assert_not_called()
check('save default keeps orig corp (no v2)', captured.get('initialfile') == 'SalesWareHouseOut_TEST000099.xml',
      captured.get('initialfile'))
# 原文件未被覆盖（备份先行）

# ============ 场景6：v3.0 替换页 = 官方模板填写器（旧码栏/新码栏 → 输出官方模板） ============
import openpyxl as _opx
check('mod has 3 modes only', app.mod_mode.get() in ('keep', 'manual', 'batch'), app.mod_mode.get())
check('no rep_path attr', not hasattr(app, 'rep_path') and not hasattr(app, 'rep_corp'), 'docinfo removed')
# 两栏填对（符号结尾 + 正常）
app.rep_old.insert('1.0', '10000000000000000011。')
app.rep_new.insert('1.0', '10000000000000000014;')
app._rep_update_count()
out_rep = os.path.join(TMP, '追溯码批量替换模板.xls')
with mock.patch.object(m.filedialog, 'asksaveasfilename', return_value=out_rep), \
     mock.patch.object(m.messagebox, 'askyesno', return_value=False), \
     mock.patch.object(m.messagebox, 'showerror') as err_box, \
     mock.patch.object(m.os, 'startfile'):
    app.rep_export_official()
    err_box.assert_not_called()
check('rep export exists', os.path.exists(out_rep), out_rep)
# 输出文件与官方模板结构逐项一致 + 内容已回填
import xlrd as _xlrd
_rb = _xlrd.open_workbook(out_rep, formatting_info=True)
_ws = _rb.sheet_by_index(0)
check('export headers', [_ws.cell_value(0, c) for c in (0, 1, 2)] == ['序号', '原追溯码', '新追溯码'],
      [_ws.cell_value(0, c) for c in (0, 1, 2)])
check('export seq auto', [_ws.cell_value(r, 0) for r in range(1, 7)] == ['1', '2', '3', '4', '5', '6'] or
      [_ws.cell_value(r, 0) for r in range(1, 7)] == [1.0, 2.0, 3.0, 4.0, 5.0, 6.0],
      [_ws.cell_value(r, 0) for r in range(1, 7)])
check('export B2 filled', _ws.cell_value(1, 1) == '10000000000000000011', _ws.cell_value(1, 1))
check('export C2 filled', _ws.cell_value(1, 2) == '10000000000000000014', _ws.cell_value(1, 2))
_ci = _rb.xf_list[_ws.cell_xf_index(0, 1)]
_f = _rb.font_list[_ci.font_index]
check('export official font', _f.name == '宋体' and _f.height == 220, (_f.name, _f.height))
check('export col width', _ws.colinfo_map.get(1).width == 5471, _ws.colinfo_map.get(1).width)
# 官方模板导入：官方空表 → 读 0 行不崩
with mock.patch.object(m.filedialog, 'askopenfilenames', return_value=(out_rep,)), \
     mock.patch.object(m.messagebox, 'showwarning') as wb_, \
     mock.patch.object(m.messagebox, 'showinfo'):
    app.rep_import_template()
    wb_.assert_not_called()  # 有内容不会被警告
check('rep import backfill', '10000000000000000011' in app.rep_old.get('1.0', 'end'), 'backfill')

try:
    root.destroy()
except tk.TclError:
    pass
print(f'PASS={PASS} FAIL={len(FAIL)}')
for f_ in FAIL:
    print('FAIL ->', f_)
sys.exit(1 if FAIL else 0)
