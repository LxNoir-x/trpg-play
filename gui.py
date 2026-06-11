# TRPG 跑团个人档案展示器 — 图形界面 (v1.0.0)

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
import sys
import subprocess
import tempfile

from database import Database, get_db_path
from parser import parse_st, generate_st, parse_st_to_list
from config import (
    BASE_ATTR_ORDER, BASE_ATTRS,
    BG_DARK, BG_MEDIUM, TEXT_GOLD, TEXT_LIGHT, TEXT_WHITE, BLACK, WHITE
)

FONT = ('Microsoft YaHei', 10)
FONT_BOLD = ('Microsoft YaHei', 10, 'bold')
FONT_HINT = ('Microsoft YaHei', 9)


# 全局样式
def setup_styles():
    style = ttk.Style()
    style.theme_use('clam')

    style.configure('.', background=BG_DARK, foreground=TEXT_GOLD)

    style.configure('TFrame', background=BG_DARK)
    style.configure('TLabel', background=BG_DARK, foreground=TEXT_GOLD, font=FONT)
    style.configure('TLight.TLabel', background=BG_DARK, foreground=TEXT_LIGHT, font=FONT)

    style.configure('TButton',
                    background=BG_MEDIUM, foreground=TEXT_GOLD,
                    borderwidth=1, relief='flat', font=FONT, padding=(8, 4))
    style.map('TButton',
              background=[('active', '#5A0D0F'), ('pressed', BG_DARK)],
              foreground=[('active', TEXT_WHITE)])

    style.configure('TEntry',
                    fieldbackground=BG_MEDIUM, foreground=TEXT_WHITE,
                    insertcolor=TEXT_GOLD, font=FONT)

    style.configure('Treeview',
                    background=BG_MEDIUM, foreground=TEXT_LIGHT,
                    fieldbackground=BG_MEDIUM, font=FONT, rowheight=24)
    style.configure('Treeview.Heading',
                    background=BG_DARK, foreground=TEXT_GOLD,
                    font=FONT_BOLD, relief='flat')
    style.map('Treeview',
              background=[('selected', '#5A0D0F')],
              foreground=[('selected', TEXT_WHITE)])

    style.configure('TNotebook', background=BG_DARK, borderwidth=0, tabmargins=[0, 0, 0, 0])
    style.configure('TNotebook.Tab',
                    background=BG_MEDIUM, foreground=TEXT_GOLD,
                    font=FONT, padding=[16, 6], borderwidth=0)
    style.map('TNotebook.Tab',
              background=[('selected', BG_DARK)],
              foreground=[('selected', TEXT_WHITE)],
              expand=[('selected', [0, 0, 0, 0])])

    style.configure('TSpinbox',
                    fieldbackground=BG_MEDIUM, foreground=TEXT_WHITE,
                    background=BG_MEDIUM, font=FONT, arrowcolor=TEXT_GOLD)

    style.configure('TSeparator', background=BG_MEDIUM)

    style.configure('Vertical.TScrollbar',
                    background=BG_DARK, troughcolor=BG_MEDIUM,
                    arrowcolor=TEXT_GOLD, bordercolor=BG_DARK)
    style.map('Vertical.TScrollbar',
              background=[('active', '#5A0D0F')])

    style.configure('TCombobox',
                    fieldbackground=BG_MEDIUM, background=BG_MEDIUM,
                    foreground=TEXT_WHITE, font=FONT)
    style.map('TCombobox',
              fieldbackground=[('readonly', BG_MEDIUM)],
              foreground=[('readonly', TEXT_WHITE)],
              selectbackground=[('readonly', '#5A0D0F')],
              selectforeground=[('readonly', TEXT_WHITE)])


# 辅助函数
def _hpx(value_str):
    try:
        if '/' in str(value_str):
            return int(str(value_str).split('/')[-1])
        return int(value_str)
    except (ValueError, TypeError):
        return 0


def _read_text_file(filepath):
    """读取 .txt 文件，自动检测编码。"""
    encodings = ['utf-8', 'gbk', 'gb2312', 'latin-1']
    for enc in encodings:
        try:
            with open(filepath, 'r', encoding=enc) as f:
                return f.read()
        except (UnicodeDecodeError, UnicodeError):
            continue
    with open(filepath, 'r', encoding='utf-8', errors='replace') as f:
        return f.read()


def _read_docx_file(filepath):
    """读取 .docx 文件文本。"""
    try:
        from docx import Document
        doc = Document(filepath)
        return '\n'.join(p.text for p in doc.paragraphs)
    except ImportError:
        raise ImportError('请先安装 python-docx: pip install python-docx')
    except Exception as e:
        raise RuntimeError(f'无法读取 .docx 文件: {e}')


def _read_log_file(filepath, file_type):
    """根据文件类型读取日志内容。"""
    if file_type == 'txt':
        return _read_text_file(filepath)
    elif file_type == 'docx':
        return _read_docx_file(filepath)
    elif file_type == 'doc':
        try:
            return _read_docx_file(filepath)
        except Exception:
            return _read_text_file(filepath)
    else:
        return _read_text_file(filepath)


# 导入 .st 对话框
class ImportSTDialog(tk.Toplevel):
    def __init__(self, parent, callback):
        super().__init__(parent)
        self.title('导入 .st 指令')
        self.geometry('620x420')
        self.resizable(True, True)
        self.configure(bg=BG_DARK)
        self.callback = callback
        self.transient(parent)
        self.grab_set()

        header = ttk.Label(self, text='请粘贴 .st 指令（可含 .st 前缀），粘贴后按回车导入：',
                           font=('Microsoft YaHei', 10, 'bold'))
        header.pack(anchor='w', padx=10, pady=(10, 0))

        text_frame = tk.Frame(self, bg=BG_DARK)
        text_frame.pack(fill='both', expand=True, padx=10, pady=5)

        self.text = tk.Text(text_frame, font=FONT, wrap='word',
                            bg=BG_MEDIUM, fg=TEXT_LIGHT,
                            insertbackground=TEXT_GOLD,
                            relief='flat', borderwidth=2,
                            selectbackground='#5A0D0F', selectforeground=TEXT_WHITE)
        scroll = ttk.Scrollbar(text_frame, orient='vertical', command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)
        self.text.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')

        # 绑定回车键：直接触发导入解析
        self.text.bind('<Return>', self._on_enter)
        # 允许 Shift+Enter 输入换行
        self.text.bind('<Shift-Return>', lambda e: self.text.insert('insert', '\n'))
        self.text.focus_set()

        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        self.hint = ttk.Label(btn_frame, text='提示: 直接回车 = 导入解析  |  Shift+回车 = 换行',
                              foreground=TEXT_LIGHT, font=FONT_HINT)
        self.hint.pack(side='left')
        ttk.Button(btn_frame, text='解析并导入', command=self._on_import).pack(side='right', padx=5)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='right')

    def _on_enter(self, event):
        """回车键触发导入。"""
        self._on_import()
        return 'break'

    def _on_import(self):
        content = self.text.get('1.0', 'end-1c').strip()
        if not content:
            messagebox.showwarning('提示', '请先粘贴 .st 指令内容。')
            return
        self.callback(content)
        self.destroy()


# 批量添加技能对话框（【技能名】点数；格式）
class SkillImportDialog(tk.Toplevel):
    def __init__(self, parent, callback):
        super().__init__(parent)
        self.title('添加属性 / 技能')
        self.geometry('620x470')
        self.resizable(True, True)
        self.configure(bg=BG_DARK)
        self.callback = callback
        self.transient(parent)
        self.grab_set()

        # 格式说明
        tutorial = (
            '格式说明：使用【属性名】数值 的格式，多条之间用中文分号；分隔。\n'
            '示例：【会计】5；【人类学】1；【力量】65；【取悦】60\n'
            '也支持减号分隔：【图书馆使用】-20；【聆听】-60；【侦查】-60\n'
            '批量或单条均可，导入后合并到当前属性表（同名属性会更新数值）。'
        )
        tutorial_label = tk.Label(self, text=tutorial, bg=BG_MEDIUM, fg=TEXT_LIGHT,
                                  font=FONT_HINT, justify='left', padx=10, pady=8,
                                  wraplength=580)
        tutorial_label.pack(fill='x', padx=10, pady=(10, 4))

        header = ttk.Label(self, text='请粘贴属性数据，粘贴后按回车导入：',
                           font=('Microsoft YaHei', 10, 'bold'))
        header.pack(anchor='w', padx=10, pady=(4, 0))

        text_frame = tk.Frame(self, bg=BG_DARK)
        text_frame.pack(fill='both', expand=True, padx=10, pady=5)

        self.text = tk.Text(text_frame, font=FONT, wrap='word',
                            bg=BG_MEDIUM, fg=TEXT_LIGHT,
                            insertbackground=TEXT_GOLD,
                            relief='flat', borderwidth=2,
                            selectbackground='#5A0D0F', selectforeground=TEXT_WHITE)
        scroll = ttk.Scrollbar(text_frame, orient='vertical', command=self.text.yview)
        self.text.configure(yscrollcommand=scroll.set)
        self.text.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')

        self.text.bind('<Return>', self._on_enter)
        self.text.bind('<Shift-Return>', lambda e: self.text.insert('insert', '\n'))
        self.text.focus_set()

        btn_frame = ttk.Frame(self)
        btn_frame.pack(fill='x', padx=10, pady=(0, 10))
        self.hint = ttk.Label(btn_frame, text='提示: 直接回车 = 导入解析  |  Shift+回车 = 换行',
                              foreground=TEXT_LIGHT, font=FONT_HINT)
        self.hint.pack(side='left')
        ttk.Button(btn_frame, text='解析并导入', command=self._on_import).pack(side='right', padx=5)
        ttk.Button(btn_frame, text='取消', command=self.destroy).pack(side='right')

    def _on_enter(self, event):
        self._on_import()
        return 'break'

    def _on_import(self):
        content = self.text.get('1.0', 'end-1c').strip()
        if not content:
            messagebox.showwarning('提示', '请先粘贴技能数据。')
            return
        # 解析 【技能名】点数 格式
        import re
        pattern = re.compile(r'【(.+?)】[-\s]*(\d+)')
        skills = pattern.findall(content)
        if not skills:
            messagebox.showwarning('提示', '未能解析出任何属性。\n请使用格式：【属性名】数值')
            return
        self.callback(skills)
        self.destroy()


# 编辑面板
class EditPanel(ttk.Frame):
    def __init__(self, parent, db, char_id, on_modified):
        super().__init__(parent)
        self.db = db
        self.char_id = char_id
        self.on_modified = on_modified
        self._editing_widget = None
        self._build_ui()
        self.reload()

    def _build_ui(self):
        # 角色名区域
        name_frame = tk.Frame(self, bg=BG_DARK)
        name_frame.pack(fill='x', padx=8, pady=(10, 4))

        ttk.Label(name_frame, text='角色名:', font=FONT_BOLD).pack(side='left')
        self.name_var = tk.StringVar()
        self.name_entry = ttk.Entry(name_frame, textvariable=self.name_var,
                                    font=('Microsoft YaHei', 11), width=22)
        self.name_entry.pack(side='left', padx=8)
        self.name_entry.bind('<FocusOut>', lambda e: self._save_name())

        # 属性表格
        tree_frame = tk.Frame(self, bg=BG_DARK)
        tree_frame.pack(fill='both', expand=True, padx=8, pady=4)

        columns = ('name', 'value')
        self.tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                 selectmode='browse', height=18)
        self.tree.heading('name', text='属性名称')
        self.tree.heading('value', text='数值')
        self.tree.column('name', width=180, minwidth=120)
        self.tree.column('value', width=120, minwidth=80)

        vsb = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)

        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.tree.bind('<Double-1>', self._on_double_click)
        self.tree.bind('<Delete>', lambda e: self._delete_selected())

        # 基础属性标签：金色粗体
        self.tree.tag_configure('base', font=('Microsoft YaHei', 9, 'bold'), foreground=TEXT_GOLD)
        self.tree.tag_configure('skill', font=FONT, foreground=TEXT_LIGHT)
        self.tree.tag_configure('custom', font=FONT, foreground=TEXT_WHITE)

        # 提示
        self.hint = ttk.Label(self,
                              text='双击"数值"列可编辑  |  选中行按 Delete 键删除  |  修改后请点击保存',
                              foreground=TEXT_LIGHT, font=FONT_HINT)
        self.hint.pack(anchor='w', padx=8)

        # 按钮栏
        btn_frame = tk.Frame(self, bg=BG_DARK)
        btn_frame.pack(fill='x', padx=8, pady=(2, 10))

        ttk.Button(btn_frame, text='添加属性', command=self._import_skills).pack(side='left', padx=3)
        ttk.Button(btn_frame, text='删除选中', command=self._delete_selected).pack(side='left', padx=3)
        ttk.Button(btn_frame, text='导入 .st', command=self._import_st).pack(side='left', padx=(15, 3))
        ttk.Button(btn_frame, text='导出 .st', command=self._export_st).pack(side='left', padx=3)

        save_btn = tk.Button(btn_frame, text='保存', font=FONT_BOLD,
                             bg=BG_MEDIUM, fg=TEXT_GOLD, relief='flat',
                             activebackground='#5A0D0F', activeforeground=TEXT_WHITE,
                             padx=16, pady=2, command=self._save)
        save_btn.pack(side='right', padx=3)

    def set_char_id(self, char_id):
        self.char_id = char_id
        self.reload()

    def reload(self):
        self._cancel_edit()
        self.tree.delete(*self.tree.get_children())
        if self.char_id is None:
            self.name_var.set('')
            return
        chars = self.db.get_all_characters()
        name = '未命名角色'
        for c in chars:
            if c['id'] == self.char_id:
                name = c['name']
                break
        self.name_var.set(name)
        attrs = self.db.get_attributes(self.char_id)
        for a in attrs:
            tag = 'base' if a['name'] in BASE_ATTRS else 'skill'
            if a['name'] not in BASE_ATTRS and a['name'] not in {'db'}:
                from config import ALIAS_TO_CANONICAL
                tag = 'skill' if a['name'] in ALIAS_TO_CANONICAL.values() else 'custom'
            self.tree.insert('', 'end', values=(a['name'], a['value']), tags=(tag,))

    def _get_tree_rows(self):
        rows = []
        for item in self.tree.get_children():
            vals = self.tree.item(item, 'values')
            if vals and len(vals) >= 2:
                rows.append((vals[0], vals[1]))
        return rows

    def _delete_selected(self):
        sel = self.tree.selection()
        if sel:
            self.tree.delete(sel[0])

    def _import_st(self):
        ImportSTDialog(self, self._do_import_st)

    def _import_skills(self):
        SkillImportDialog(self, self._do_import_skills)

    def _do_import_skills(self, skills):
        """skills: list of (skill_name, value) tuples from SkillImportDialog."""
        # 读取现有属性构建查找表
        existing = {}
        for item in self.tree.get_children():
            vals = self.tree.item(item, 'values')
            if vals and len(vals) >= 2:
                existing[vals[0]] = item
        for name, value in skills:
            tag = 'base' if name in BASE_ATTRS else 'skill'
            if name in existing:
                self.tree.item(existing[name], values=(name, value))
            else:
                self.tree.insert('', 'end', values=(name, value), tags=(tag,))
        # 若新增/更新了体质或体型，重算 HP
        if any(s[0] in ('体质', '体型') for s in skills):
            self._recalculate_hp()

    def _do_import_st(self, st_text):
        parsed = parse_st_to_list(st_text)
        if not parsed:
            messagebox.showwarning('提示', '未能从指令中解析出任何属性。')
            return
        self.tree.delete(*self.tree.get_children())
        for attr in parsed:
            name = attr['name']
            tag = 'base' if name in BASE_ATTRS else ('custom' if attr.get('category') == '自定义' else 'skill')
            self.tree.insert('', 'end', values=(name, attr['value']), tags=(tag,))
        self._recalculate_hp()

    def _export_st(self):
        rows = self._get_tree_rows()
        if not rows:
            messagebox.showwarning('提示', '没有可导出的属性。')
            return
        st_text = generate_st(rows)
        self.clipboard_clear()
        self.clipboard_append(st_text)

        dialog = tk.Toplevel(self)
        dialog.title('导出 .st')
        dialog.geometry('620x300')
        dialog.configure(bg=BG_DARK)
        dialog.transient(self)
        dialog.grab_set()

        ttk.Label(dialog, text='已复制到剪贴板，可直接粘贴使用：', font=FONT_BOLD).pack(anchor='w', padx=10, pady=(10, 0))
        text = tk.Text(dialog, font=FONT, wrap='word', height=10,
                       bg=BG_MEDIUM, fg=TEXT_LIGHT,
                       insertbackground=TEXT_GOLD, relief='flat')
        text.pack(fill='both', expand=True, padx=10, pady=5)
        text.insert('1.0', st_text)
        text.configure(state='disabled')
        ttk.Button(dialog, text='关闭', command=dialog.destroy).pack(pady=(0, 10))

    def _save(self):
        self._cancel_edit()
        if self.char_id is None:
            return
        self._save_name()
        rows = self._get_tree_rows()
        attrs = [{'name': r[0], 'value': r[1]} for r in rows]
        self.db.save_attributes(self.char_id, attrs)
        if self.on_modified:
            self.on_modified()

    def _save_name(self):
        if self.char_id is None:
            return
        name = self.name_var.get().strip()
        if name:
            self.db.rename_character(self.char_id, name)
            if self.on_modified:
                self.on_modified()

    def _on_double_click(self, event):
        self._cancel_edit()
        region = self.tree.identify_region(event.x, event.y)
        if region != 'cell':
            return
        column = self.tree.identify_column(event.x)
        item = self.tree.identify_row(event.y)
        if not item or column != '#2':
            return
        col_idx = int(column[1:]) - 1
        bbox = self.tree.bbox(item, column)
        if not bbox:
            return
        old_val = self.tree.item(item, 'values')[col_idx]

        entry = ttk.Entry(self.tree, font=FONT)
        entry.place(x=bbox[0], y=bbox[1], width=bbox[2], height=bbox[3])
        entry.insert(0, old_val)
        entry.select_range(0, 'end')
        entry.focus_set()

        def _commit(e=None):
            new_val = entry.get().strip()
            if new_val:
                vals = list(self.tree.item(item, 'values'))
                vals[col_idx] = new_val
                self.tree.item(item, values=vals)
                # 如果修改的是体质或体型，实时重算 HP
                if vals[0] in ('体质', '体型'):
                    self._recalculate_hp()
            entry.destroy()
            self._editing_widget = None

        entry.bind('<Return>', _commit)
        entry.bind('<FocusOut>', _commit)
        entry.bind('<Escape>', lambda e: (entry.destroy(), setattr(self, '_editing_widget', None)))
        self._editing_widget = entry

    def _cancel_edit(self):
        if self._editing_widget:
            try:
                self._editing_widget.destroy()
            except tk.TclError:
                pass
            self._editing_widget = None

    def save_if_needed(self):
        if self.char_id is not None and self.tree.get_children():
            self._save()

    def _recalculate_hp(self):
        """根据 体质+体型 实时计算并更新 HP 行。"""
        rows = self._get_tree_rows()
        row_dict = {name: value for name, value in rows}
        con_str = row_dict.get('体质', '')
        siz_str = row_dict.get('体型', '')
        if not con_str or not siz_str:
            return
        try:
            con = int(con_str.split('/')[0]) if '/' in con_str else int(con_str)
            siz = int(siz_str.split('/')[0]) if '/' in siz_str else int(siz_str)
        except (ValueError, TypeError):
            return
        hp = (con + siz) // 10
        hp_str = f'{hp}/{hp}'
        for item in self.tree.get_children():
            vals = self.tree.item(item, 'values')
            if vals and vals[0] == 'HP':
                self.tree.item(item, values=('HP', hp_str))
                return
        self.tree.insert('', 'end', values=('HP', hp_str), tags=('base',))


# 展示面板
class DisplayPanel(ttk.Frame):
    def __init__(self, parent, db, char_id):
        super().__init__(parent)
        self.db = db
        self.char_id = char_id
        self._check_vars = {}
        self._build_ui()

    def _build_ui(self):
        # 功能说明
        explain_frame = tk.Frame(self, bg=BG_MEDIUM)
        explain_frame.pack(fill='x', padx=8, pady=(8, 0))
        explain_text = (
            '选择展示：从左侧勾选想要展示的属性项，右侧以表格形式呈现，'
            '方便截图、打印或快速查看角色关键数据。'
            '可自由调整列数和字号以适应不同排版需求。'
        )
        tk.Label(explain_frame, text=explain_text, bg=BG_MEDIUM, fg=TEXT_LIGHT,
                 font=FONT_HINT, justify='left', wraplength=600).pack(padx=10, pady=6)

        # 控制栏
        ctrl = tk.Frame(self, bg=BG_DARK)
        ctrl.pack(fill='x', padx=8, pady=(6, 4))

        ttk.Label(ctrl, text='列数:', font=FONT_BOLD).pack(side='left')
        self.col_var = tk.IntVar(value=3)
        ttk.Spinbox(ctrl, from_=1, to=5, textvariable=self.col_var,
                    width=3, command=self._refresh_display).pack(side='left', padx=(2, 12))

        ttk.Label(ctrl, text='字号:', font=FONT_BOLD).pack(side='left')
        self.font_var = tk.IntVar(value=10)
        ttk.Spinbox(ctrl, from_=8, to=20, textvariable=self.font_var,
                    width=3, command=self._refresh_display).pack(side='left', padx=(2, 12))

        ttk.Button(ctrl, text='全选', command=self._select_all).pack(side='left', padx=2)
        ttk.Button(ctrl, text='取消全选', command=self._deselect_all).pack(side='left', padx=2)
        ttk.Button(ctrl, text='仅基础属性', command=self._select_base).pack(side='left', padx=2)
        ttk.Button(ctrl, text='刷新', command=self._refresh_display).pack(side='right', padx=2)

        # 主区域
        paned = ttk.PanedWindow(self, orient='horizontal')
        paned.pack(fill='both', expand=True, padx=8, pady=4)

        left_frame = tk.Frame(paned, bg=BG_DARK)
        paned.add(left_frame, weight=1)

        self.canvas = tk.Canvas(left_frame, highlightthickness=0, bg=BG_DARK)
        scrollbar = ttk.Scrollbar(left_frame, orient='vertical', command=self.canvas.yview)
        self.check_frame = tk.Frame(self.canvas, bg=BG_DARK)

        self.canvas.create_window((0, 0), window=self.check_frame, anchor='nw')
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.canvas.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')

        self.check_frame.bind('<Configure>',
                              lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))

        # 右侧：可滚动、可选中复制的文本展示区
        right_frame = tk.Frame(paned, bg=BG_DARK)
        paned.add(right_frame, weight=3)

        self.display_text = tk.Text(right_frame, font=FONT, wrap='none',
                                    bg=BG_MEDIUM, fg=TEXT_LIGHT,
                                    insertbackground=TEXT_GOLD,
                                    relief='flat', borderwidth=2,
                                    selectbackground='#5A0D0F', selectforeground=TEXT_WHITE,
                                    padx=12, pady=8,
                                    state='disabled')
        self.display_text.configure(tabs=[180, 360, 540, 720])

        y_scroll = ttk.Scrollbar(right_frame, orient='vertical', command=self.display_text.yview)
        x_scroll = ttk.Scrollbar(right_frame, orient='horizontal', command=self.display_text.xview)
        self.display_text.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)

        self.display_text.grid(row=0, column=0, sticky='nsew')
        y_scroll.grid(row=0, column=1, sticky='ns')
        x_scroll.grid(row=1, column=0, sticky='ew')
        right_frame.rowconfigure(0, weight=1)
        right_frame.columnconfigure(0, weight=1)

        # 右键菜单：全选、复制
        self._ctx_menu = tk.Menu(self.display_text, tearoff=0,
                                 bg=BG_MEDIUM, fg=TEXT_LIGHT,
                                 activebackground='#5A0D0F', activeforeground=TEXT_WHITE)
        self._ctx_menu.add_command(label='全选 (Ctrl+A)', command=self._select_all_text)
        self._ctx_menu.add_command(label='复制 (Ctrl+C)', command=self._copy_text)
        self.display_text.bind('<Button-3>',
                               lambda e: self._ctx_menu.tk_popup(e.x_root, e.y_root))

        # 统一滚轮处理：整面板范围内均可用滚轮，自动判断左右区域
        self.bind('<Enter>', lambda e: self._bind_mousewheel())
        self.bind('<Leave>', lambda e: self._unbind_mousewheel())

    def _select_all_text(self):
        self.display_text.tag_add('sel', '1.0', 'end')
        return 'break'

    def _copy_text(self):
        try:
            sel = self.display_text.get('sel.first', 'sel.last')
            self.clipboard_clear()
            self.clipboard_append(sel)
        except tk.TclError:
            pass
        return 'break'

    def _bind_mousewheel(self):
        self.bind_all('<MouseWheel>', self._on_mousewheel, add='+')

    def _unbind_mousewheel(self):
        self.unbind_all('<MouseWheel>')

    def _on_mousewheel(self, event):
        w = event.widget.winfo_containing(event.x_root, event.y_root)
        # 检查鼠标是否在 display_text 上方
        if w and self.display_text.winfo_exists():
            try:
                if str(w) == str(self.display_text) or self.display_text.winfo_containing(event.x_root, event.y_root):
                    self.display_text.yview_scroll(int(-1 * (event.delta / 120)), 'units')
                    return
            except tk.TclError:
                pass
        # 否则滚动左侧勾选区域
        self.canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')

    def set_char_id(self, char_id):
        self.char_id = char_id
        self.reload()

    def reload(self):
        self._check_vars.clear()
        for w in self.check_frame.winfo_children():
            w.destroy()
        self.display_text.configure(state='normal')
        self.display_text.delete('1.0', 'end')
        self.display_text.configure(state='disabled')
        if self.char_id is None:
            return
        attrs = self.db.get_attributes(self.char_id)
        if not attrs:
            tk.Label(self.check_frame, text='(无属性)', bg=BG_DARK,
                     fg=TEXT_LIGHT, font=FONT_HINT).pack(anchor='w', padx=8, pady=8)
            return
        for a in attrs:
            var = tk.BooleanVar(value=True)
            self._check_vars[a['name']] = var
            cb = tk.Checkbutton(self.check_frame, text=a['name'], variable=var,
                                bg=BG_DARK, fg=TEXT_LIGHT, font=FONT,
                                selectcolor=BG_MEDIUM, activebackground=BG_DARK,
                                activeforeground=TEXT_GOLD,
                                command=self._refresh_display)
            cb.pack(anchor='w', padx=8, pady=1)

        self.canvas.yview_moveto(0)
        self._refresh_display()

    def _refresh_display(self):
        if self.char_id is None:
            return

        attrs = self.db.get_attributes(self.char_id)
        attr_dict = {a['name']: a['value'] for a in attrs}

        from config import calculate_db
        str_val = _hpx(attr_dict.get('力量', '0'))
        siz_val = _hpx(attr_dict.get('体型', '0'))
        con_val = _hpx(attr_dict.get('体质', '0'))
        db_val = calculate_db(str_val, siz_val)

        # HP 公式：HP = (体质 + 体型) / 10，向下取整
        hp_formula = '0/0'
        if '体质' in attr_dict and '体型' in attr_dict:
            hp = (con_val + siz_val) // 10
            hp_formula = f'{hp}/{hp}'

        selected = []
        for a in attrs:
            name = a['name']
            if self._check_vars.get(name, tk.BooleanVar(value=True)).get():
                val = hp_formula if name == 'HP' else a['value']
                selected.append((name, val))
        if self._check_vars.get('db', tk.BooleanVar(value=False)).get():
            selected.append(('db', db_val))
        elif any(s[0] == 'db' for s in selected):
            selected = [(n, db_val if n == 'db' else v) for n, v in selected]

        cols = max(1, self.col_var.get())
        font_size = self.font_var.get()

        self.display_text.configure(font=('Microsoft YaHei', font_size), state='normal')
        self.display_text.delete('1.0', 'end')

        if not selected:
            self.display_text.insert('1.0', '(未勾选任何属性)')
            self.display_text.configure(state='disabled')
            return

        # 使用制表符对齐的表格格式
        lines = []
        for i, (name, value) in enumerate(selected):
            text = f'{name}: {value}'
            col = i % cols
            if col < cols - 1:
                lines.append(text + '\t')
            else:
                lines.append(text + '\n')
        self.display_text.insert('1.0', ''.join(lines))
        self.display_text.configure(state='disabled')

    def _select_all(self):
        for var in self._check_vars.values():
            var.set(True)
        self._refresh_display()

    def _deselect_all(self):
        for var in self._check_vars.values():
            var.set(False)
        self._refresh_display()

    def _select_base(self):
        for name, var in self._check_vars.items():
            var.set(name in BASE_ATTRS)
        self._refresh_display()


# 日志面板（新增）
class LogPanel(ttk.Frame):
    def __init__(self, parent, db, char_id):
        super().__init__(parent)
        self.db = db
        self.char_id = char_id
        self._build_ui()

    def _build_ui(self):
        # 标题行
        header = tk.Frame(self, bg=BG_DARK)
        header.pack(fill='x', padx=8, pady=(10, 6))
        tk.Label(header, text='跑团日志', font=('Microsoft YaHei', 11, 'bold'),
                 bg=BG_DARK, fg=TEXT_GOLD).pack(side='left')

        # 日志列表
        tree_frame = tk.Frame(self, bg=BG_DARK)
        tree_frame.pack(fill='both', expand=True, padx=8, pady=4)

        columns = ('filename', 'file_type', 'created_at')
        self.tree = ttk.Treeview(tree_frame, columns=columns, show='headings',
                                 selectmode='browse', height=14)
        self.tree.heading('filename', text='文件名')
        self.tree.heading('file_type', text='类型')
        self.tree.heading('created_at', text='导入时间')
        self.tree.column('filename', width=280, minwidth=160)
        self.tree.column('file_type', width=60, minwidth=50)
        self.tree.column('created_at', width=140, minwidth=100)

        vsb = ttk.Scrollbar(tree_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)

        self.tree.bind('<Double-1>', lambda e: self._view_log())

        # 按钮栏
        btn_frame = tk.Frame(self, bg=BG_DARK)
        btn_frame.pack(fill='x', padx=8, pady=(4, 10))

        ttk.Button(btn_frame, text='导入日志', command=self._import_log).pack(side='left', padx=3)
        ttk.Button(btn_frame, text='查看', command=self._view_log).pack(side='left', padx=3)
        ttk.Button(btn_frame, text='导出', command=self._export_log).pack(side='left', padx=3)
        ttk.Button(btn_frame, text='删除', command=self._delete_log).pack(side='left', padx=3)

        # 空状态提示
        self.empty_label = tk.Label(tree_frame, text='暂无日志记录\n点击"导入日志"添加跑团记录',
                                    bg=BG_DARK, fg=TEXT_LIGHT, font=FONT_HINT)
        self.empty_label.place(relx=0.5, rely=0.5, anchor='center')

    def set_char_id(self, char_id):
        self.char_id = char_id
        self.reload()

    def reload(self):
        self.tree.delete(*self.tree.get_children())
        self.empty_label.place_forget()
        if self.char_id is None:
            self.empty_label.place(relx=0.5, rely=0.5, anchor='center')
            return
        logs = self.db.get_logs(self.char_id)
        if not logs:
            self.empty_label.place(relx=0.5, rely=0.5, anchor='center')
            return
        self._log_ids = []
        for log in logs:
            self._log_ids.append(log['id'])
            ftype = log['file_type'].upper()
            self.tree.insert('', 'end', values=(log['filename'], ftype, log['created_at']))

    def _get_selected_log_id(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning('提示', '请先选择一个日志文件。')
            return None
        idx = self.tree.index(sel[0])
        if hasattr(self, '_log_ids') and idx < len(self._log_ids):
            return self._log_ids[idx]
        return None

    def _import_log(self):
        if self.char_id is None:
            messagebox.showwarning('提示', '请先选择一个角色。')
            return
        filepath = filedialog.askopenfilename(
            title='选择 LOG 文件',
            filetypes=[('日志文件', '*.txt;*.doc;*.docx'),
                       ('文本文档', '*.txt'),
                       ('Word 文档', '*.docx;*.doc'),
                       ('所有文件', '*.*')])
        if not filepath:
            return
        filename = os.path.basename(filepath)
        ext = os.path.splitext(filepath)[1].lower().lstrip('.')
        if ext not in ('txt', 'doc', 'docx'):
            messagebox.showerror('错误', f'不支持的文件格式: .{ext}')
            return
        try:
            content = _read_log_file(filepath, ext)
        except Exception as e:
            messagebox.showerror('导入失败', f'无法读取文件:\n{e}')
            return
        if not content.strip():
            messagebox.showwarning('提示', '文件内容为空。')
            return
        self.db.add_log(self.char_id, filename, ext, content)
        self.reload()

    def _view_log(self):
        log_id = self._get_selected_log_id()
        if log_id is None:
            return
        log = self.db.get_log(log_id)
        if log is None:
            return

        dialog = tk.Toplevel(self)
        dialog.title(f'查看日志 — {log["filename"]}')
        dialog.geometry('750x520')
        dialog.configure(bg=BG_DARK)
        dialog.transient(self)
        dialog.grab_set()

        info_line = f'{log["filename"]}  |  {log["file_type"].upper()}  |  {log["created_at"]}'
        tk.Label(dialog, text=info_line, bg=BG_DARK, fg=TEXT_LIGHT,
                 font=FONT_HINT).pack(anchor='w', padx=10, pady=(10, 0))

        text_frame = tk.Frame(dialog, bg=BG_DARK)
        text_frame.pack(fill='both', expand=True, padx=10, pady=5)

        text_widget = tk.Text(text_frame, font=FONT, wrap='word',
                              bg=BG_MEDIUM, fg=TEXT_LIGHT, relief='flat',
                              insertbackground=TEXT_GOLD,
                              selectbackground='#5A0D0F', selectforeground=TEXT_WHITE)
        scroll = ttk.Scrollbar(text_frame, orient='vertical', command=text_widget.yview)
        text_widget.configure(yscrollcommand=scroll.set)
        text_widget.pack(side='left', fill='both', expand=True)
        scroll.pack(side='right', fill='y')
        text_widget.insert('1.0', log['content'])
        text_widget.configure(state='disabled')

        ttk.Button(dialog, text='关闭', command=dialog.destroy).pack(pady=(0, 10))

    def _export_log(self):
        log_id = self._get_selected_log_id()
        if log_id is None:
            return
        log = self.db.get_log(log_id)
        if log is None:
            return
        default_name = os.path.splitext(log['filename'])[0] + '.txt'
        save_path = filedialog.asksaveasfilename(
            title='导出日志',
            defaultextension='.txt',
            initialfile=default_name,
            filetypes=[('文本文档', '*.txt'), ('所有文件', '*.*')])
        if not save_path:
            return
        try:
            with open(save_path, 'w', encoding='utf-8') as f:
                f.write(log['content'])
            messagebox.showinfo('成功', f'日志已导出到:\n{save_path}')
        except Exception as e:
            messagebox.showerror('导出失败', str(e))

    def _delete_log(self):
        log_id = self._get_selected_log_id()
        if log_id is None:
            return
        if not messagebox.askyesno('确认删除', '确定要删除该日志吗？\n\n此操作不可撤销！', icon='warning'):
            return
        self.db.delete_log(log_id)
        self.reload()


# 主窗口
class MainWindow:
    def __init__(self):
        self.db = Database()

        self.root = tk.Tk()
        self.root.title('调查员数据展示器v1.0.0/create by 楚如非')
        self.root.geometry('1050x720')
        self.root.minsize(860, 540)
        self.root.configure(bg=BG_DARK)

        setup_styles()
        self._build_ui()
        self._refresh_char_list()

        self.root.protocol('WM_DELETE_WINDOW', self._on_close)

    def _build_ui(self):
        main_paned = ttk.PanedWindow(self.root, orient='horizontal')
        main_paned.pack(fill='both', expand=True)

        # ===== 左侧：角色列表 =====
        left_panel = tk.Frame(main_paned, bg=BG_DARK)
        main_paned.add(left_panel, weight=1)

        tk.Label(left_panel, text='角色列表', font=('Microsoft YaHei', 11, 'bold'),
                 bg=BG_DARK, fg=TEXT_GOLD).pack(anchor='w', padx=10, pady=(12, 4))

        list_frame = tk.Frame(left_panel, bg=BG_DARK)
        list_frame.pack(fill='both', expand=True, padx=10, pady=4)

        self.char_listbox = tk.Listbox(list_frame, font=('Microsoft YaHei', 10),
                                       selectmode='single', activestyle='none',
                                       bg=BG_MEDIUM, fg=TEXT_LIGHT,
                                       selectbackground='#5A0D0F', selectforeground=TEXT_WHITE,
                                       relief='flat', borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_frame, orient='vertical', command=self.char_listbox.yview)
        self.char_listbox.configure(yscrollcommand=scrollbar.set)
        self.char_listbox.pack(side='left', fill='both', expand=True)
        scrollbar.pack(side='right', fill='y')
        self.char_listbox.bind('<<ListboxSelect>>', self._on_char_select)
        self.char_listbox.bind('<Double-1>', self._on_char_rename)

        btn_frame = tk.Frame(left_panel, bg=BG_DARK)
        btn_frame.pack(fill='x', padx=10, pady=6)
        ttk.Button(btn_frame, text='新建角色', command=self._new_character).pack(side='left', padx=2)
        ttk.Button(btn_frame, text='删除角色', command=self._delete_character).pack(side='left', padx=2)

        # 操作提示
        hint_text = ('操作提示:\n'
                     '  左侧双击角色名可重命名\n'
                     '  编辑面板双击数值可修改\n'
                     '  选中行按 Delete 键删除属性\n'
                     '  展示面板可调整列数和字号\n'
                     '  日志面板支持导入/查看/导出')
        tk.Label(left_panel, text=hint_text, bg=BG_DARK, fg=TEXT_LIGHT,
                 font=FONT_HINT, justify='left').pack(side='bottom', anchor='w', padx=10, pady=10)

        # 卸载
        ttk.Separator(left_panel, orient='horizontal').pack(fill='x', padx=10, pady=4)
        uninstall_btn = tk.Button(left_panel, text='卸载程序', font=FONT,
                                  bg=BG_MEDIUM, fg='#FF6666', relief='flat',
                                  activebackground='#5A0D0F', activeforeground='#FF6666',
                                  padx=8, pady=2, command=self._uninstall)
        uninstall_btn.pack(side='bottom', padx=10, pady=6)

        # ===== 右侧：标签页 =====
        right_panel = tk.Frame(main_paned, bg=BG_DARK)
        main_paned.add(right_panel, weight=4)

        self.notebook = ttk.Notebook(right_panel)
        self.notebook.pack(fill='both', expand=True)

        self.edit_panel = EditPanel(self.notebook, self.db, None,
                                    on_modified=self._on_data_modified)
        self.display_panel = DisplayPanel(self.notebook, self.db, None)
        self.log_panel = LogPanel(self.notebook, self.db, None)

        self.notebook.add(self.edit_panel, text='  录入编辑  ')
        self.notebook.add(self.display_panel, text='  选择展示  ')
        self.notebook.add(self.log_panel, text='  跑团日志  ')

        self.notebook.bind('<<NotebookTabChanged>>', self._on_tab_changed)

        self.current_char_id = None

    def _refresh_char_list(self):
        self.char_listbox.delete(0, 'end')
        chars = self.db.get_all_characters()
        self._char_ids = []
        for c in chars:
            self.char_listbox.insert('end', c['name'])
            self._char_ids.append(c['id'])
        if not chars:
            cid = self.db.create_character('示例角色')
            self._refresh_char_list()
            if self._char_ids:
                self.char_listbox.selection_set(0)
                self._on_char_select()
        else:
            if self.current_char_id and self.current_char_id in self._char_ids:
                idx = self._char_ids.index(self.current_char_id)
                self.char_listbox.selection_set(idx)
                self.char_listbox.activate(idx)

    def _on_char_select(self, event=None):
        sel = self.char_listbox.curselection()
        if not sel:
            return
        self.edit_panel.save_if_needed()
        idx = sel[0]
        if idx < len(self._char_ids):
            self.current_char_id = self._char_ids[idx]
            self.edit_panel.set_char_id(self.current_char_id)
            self.display_panel.set_char_id(self.current_char_id)
            self.log_panel.set_char_id(self.current_char_id)

    def _new_character(self):
        self.edit_panel.save_if_needed()
        cid = self.db.create_character('新角色')
        self._refresh_char_list()
        if cid in self._char_ids:
            idx = self._char_ids.index(cid)
            self.char_listbox.selection_clear(0, 'end')
            self.char_listbox.selection_set(idx)
            self.char_listbox.activate(idx)
            self._on_char_select()

    def _delete_character(self):
        if self.current_char_id is None:
            return
        if not messagebox.askyesno('删除角色', '确定要删除当前角色吗？\n\n此操作不可撤销！'):
            return
        self.db.delete_character(self.current_char_id)
        self.current_char_id = None
        self.edit_panel.set_char_id(None)
        self.display_panel.set_char_id(None)
        self.log_panel.set_char_id(None)
        self._refresh_char_list()

    def _on_char_rename(self, event=None):
        idx = self.char_listbox.nearest(event.y)
        if idx < 0 or idx >= len(self._char_ids):
            return
        char_id = self._char_ids[idx]
        old_name = self.char_listbox.get(idx)

        dialog = tk.Toplevel(self.root)
        dialog.title('重命名角色')
        dialog.geometry('300x120')
        dialog.configure(bg=BG_DARK)
        dialog.transient(self.root)
        dialog.grab_set()

        ttk.Label(dialog, text='新名称:').pack(padx=10, pady=(15, 5), anchor='w')
        name_var = tk.StringVar(value=old_name)
        entry = ttk.Entry(dialog, textvariable=name_var, font=('Microsoft YaHei', 10), width=25)
        entry.pack(padx=10, pady=5)
        entry.select_range(0, 'end')
        entry.focus_set()

        def _ok():
            new_name = name_var.get().strip()
            if new_name:
                self.db.rename_character(char_id, new_name)
                self._refresh_char_list()
            dialog.destroy()

        entry.bind('<Return>', lambda e: _ok())
        entry.bind('<Escape>', lambda e: dialog.destroy())

        btn_frame = tk.Frame(dialog, bg=BG_DARK)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text='确定', command=_ok).pack(side='left', padx=5)
        ttk.Button(btn_frame, text='取消', command=dialog.destroy).pack(side='left', padx=5)

    def _on_data_modified(self):
        self._refresh_char_list()

    def _on_tab_changed(self, event=None):
        tab_idx = self.notebook.index(self.notebook.select())
        if tab_idx == 1:  # 展示面板
            self.display_panel.reload()
        elif tab_idx == 2:  # 日志面板
            self.log_panel.reload()

    def _uninstall(self):
        if not messagebox.askyesno('确认卸载',
                                   '确定要卸载吗？\n\n所有角色数据将被永久删除！',
                                   icon='warning'):
            return
        if not messagebox.askyesno('最终确认',
                                   '此操作不可撤销！\n\n程序将删除自身及所有数据。\n确定继续吗？',
                                   icon='warning'):
            return
        self.db.delete_database()
        if getattr(sys, 'frozen', False):
            exe_path = sys.executable
            bat_path = os.path.join(tempfile.gettempdir(), '_trpg_uninstall.bat')
            with open(bat_path, 'w', encoding='utf-8') as f:
                f.write(f'''@echo off
chcp 65001 >nul
timeout /t 2 /nobreak >nul
del /f /q "{exe_path}"
del /f /q "%~f0"
''')
            subprocess.Popen(['cmd', '/c', bat_path],
                             creationflags=subprocess.CREATE_NO_WINDOW)
        self.root.destroy()

    def _on_close(self):
        self.edit_panel.save_if_needed()
        self.root.destroy()

    def run(self):
        self.root.mainloop()
