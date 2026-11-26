"""Small native desktop UI. All Tk calls stay on the main thread."""
import json
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from .backend import build
from .core import preflight, run, write_json
from .rules import CSV_ENCODINGS, DATE_FORMATS, Rules


def settings_dir():
    if sys.platform == 'darwin':
        return Path.home() / 'Library' / 'Application Support' / 'XlsxToAccess'
    return Path(os.environ.get('LOCALAPPDATA', str(Path.home()))) / 'XlsxToAccess'


def validate(source, output):
    if not source.strip() or not Path(source).is_dir():
        raise ValueError('请先选择存在的 Excel / CSV 文件夹。')
    if not output.strip():
        raise ValueError('请选择 Access 保存文件夹。')
    source, output = Path(source).resolve(), Path(output).resolve()
    if output == source or source in output.parents:
        raise ValueError('保存文件夹不能与 Excel / CSV 文件夹相同，也不能放在它里面。')
    return source, output


class QueueLog(logging.Handler):
    def __init__(self, events):
        super().__init__()
        self.events = events

    def emit(self, record):
        self.events.put(('log', self.format(record)))


class App:
    def __init__(self, root):
        self.root = root
        root.title('Excel / CSV 转 Access')
        root.geometry('820x710')
        root.minsize(720, 670)
        self.busy = False
        self.timer = None
        self.events = queue.Queue()
        self.home = settings_dir()
        self.home.mkdir(parents=True, exist_ok=True)
        self.config_path = self.home / 'settings.json'
        saved = {}
        try:
            if self.config_path.exists():
                saved = json.loads(self.config_path.read_text(encoding='utf-8'))
        except (OSError, ValueError):
            pass
        if not isinstance(saved, dict):
            saved = {}
        try:
            rules = Rules.from_dict(saved.get('rules', {}))
        except (ValueError, TypeError):
            rules = Rules()
        self.rule_values = {
            key: tk.StringVar(value=value) for key, value in rules.to_dict().items()
        }
        self.rule_values['csv_delimiter'].set({',': '逗号', ';': '分号', '\t': 'Tab'}[rules.csv_delimiter])
        self.source = tk.StringVar(value=saved.get('input_dir', ''))
        self.output = tk.StringVar(value=saved.get('output_dir', ''))
        self.auto = tk.BooleanVar(value=False)
        self.minutes = tk.StringVar(value=str(saved.get('interval_minutes', 15)))
        self.status = tk.StringVar(value='请选择两个文件夹，然后开始转换。')
        style = ttk.Style()
        if 'vista' in style.theme_names():
            style.theme_use('vista')
        style.configure('TLabel', font=('Microsoft YaHei UI', 10))
        style.configure('Title.TLabel', font=('Microsoft YaHei UI', 20, 'bold'))
        style.configure('TButton', padding=(12, 7))
        outer = ttk.Frame(root, padding=24)
        outer.pack(fill='both', expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(12, weight=1)
        ttk.Label(outer, text='Excel / CSV 转 Access', style='Title.TLabel').grid(row=0, sticky='w')
        ttk.Label(outer, text='批量生成 Access 数据库，首行列名原样保留。').grid(row=1, sticky='w', pady=(6, 12))
        self.controls = []
        for row, label, variable in [(2, 'Excel / CSV 文件夹', self.source), (4, 'Access 保存文件夹', self.output)]:
            ttk.Label(outer, text=label).grid(row=row, sticky='w', pady=(8, 4))
            line = ttk.Frame(outer)
            line.grid(row=row+1, sticky='ew')
            line.columnconfigure(0, weight=1)
            entry = ttk.Entry(line, textvariable=variable)
            entry.grid(row=0, column=0, sticky='ew', padx=(0, 8))
            button = ttk.Button(line, text='选择文件夹…', command=lambda v=variable: self.browse(v))
            button.grid(row=0, column=1)
            self.controls.extend([entry, button])
        templates = ttk.Frame(outer)
        templates.grid(row=6, sticky='ew', pady=(14, 8))
        self.rules_button = ttk.Button(templates, text='展开转换规则', command=self.toggle_rules)
        self.rules_button.pack(side='left')
        for label, action in [('保存模板…', self.save_template), ('载入模板…', self.load_template)]:
            button = ttk.Button(templates, text=label, command=action)
            button.pack(side='left', padx=(8, 0))
            self.controls.append(button)
        self.rule_frame = ttk.Frame(outer, padding=(0, 0, 0, 6))
        self.rule_frame.grid(row=7, sticky='ew')
        for col in (1, 3):
            self.rule_frame.columnconfigure(col, weight=1)
        specs = [
            ('表名前缀', 'table_prefix', None), ('日期格式', 'date_format', tuple(DATE_FORMATS)),
            ('主键列（留空自动）', 'key_column', None), ('日期列（留空自动）', 'date_column', None),
            ('CSV 编码', 'csv_encoding', CSV_ENCODINGS), ('CSV 分隔符', 'csv_delimiter', ('逗号', '分号', 'Tab')),
        ]
        self.readonly_controls = []
        for position, (label, field, choices) in enumerate(specs):
            row, pair = divmod(position, 2)
            col = pair * 2
            ttk.Label(self.rule_frame, text=label).grid(row=row, column=col, sticky='w', padx=(0, 6), pady=3)
            if choices:
                entry = ttk.Combobox(self.rule_frame, textvariable=self.rule_values[field], values=choices, state='readonly', width=13)
                self.readonly_controls.append(entry)
            else:
                entry = ttk.Entry(self.rule_frame, textvariable=self.rule_values[field], width=16)
                self.controls.append(entry)
            entry.grid(row=row, column=col + 1, sticky='ew', padx=(0, 12 if pair == 0 else 0), pady=3)
        self.rule_frame.grid_remove()

        options = ttk.Frame(outer)
        options.grid(row=8, sticky='ew', pady=(5, 9))
        ttk.Checkbutton(options, text='保持窗口打开时，自动重复转换', variable=self.auto, command=self.toggle_auto).pack(side='left')
        ttk.Label(options, text='每').pack(side='left', padx=(14, 4))
        ttk.Spinbox(options, from_=1, to=1440, width=5, textvariable=self.minutes).pack(side='left')
        ttk.Label(options, text='分钟').pack(side='left', padx=4)
        ttk.Label(outer, text='先检查可查看表名、行数和出错位置。转换后会更新结果文件。', wraplength=670).grid(row=9, sticky='w', pady=(0, 12))
        actions = ttk.Frame(outer)
        actions.grid(row=10, sticky='ew')
        self.start = ttk.Button(actions, text='开始转换', command=self.launch)
        self.start.pack(side='left')
        self.check = ttk.Button(actions, text='先检查', command=lambda: self.launch(preview=True))
        self.check.pack(side='left', padx=(8, 0))
        ttk.Button(actions, text='打开结果文件夹', command=lambda: self.open_folder(self.output.get())).pack(side='left', padx=8)
        ttk.Button(actions, text='查看日志', command=lambda: self.open_folder(str(self.home / 'logs'))).pack(side='left')
        ttk.Label(outer, textvariable=self.status, wraplength=670).grid(row=11, sticky='w', pady=(14, 8))
        self.details = tk.Text(outer, height=8, wrap='word', state='disabled', font=('Microsoft YaHei UI', 9))
        self.details.grid(row=12, sticky='nsew')
        handler = QueueLog(self.events)
        handler.setFormatter(logging.Formatter('%(levelname)s %(message)s'))
        log_dir = self.home / 'logs'
        log_dir.mkdir(exist_ok=True)
        disk = RotatingFileHandler(log_dir / 'converter.log', maxBytes=5_000_000, backupCount=5, encoding='utf-8')
        disk.setFormatter(logging.Formatter('%(asctime)s %(levelname)s %(message)s'))
        logging.basicConfig(level=logging.INFO, handlers=[handler, disk], force=True)
        root.protocol('WM_DELETE_WINDOW', self.close)
        root.after(100, self.poll)

    def browse(self, variable):
        selected = filedialog.askdirectory(parent=self.root)
        if selected:
            variable.set(selected)

    def open_folder(self, value):
        if value and Path(value).is_dir():
            try:
                if sys.platform == 'win32':
                    os.startfile(str(Path(value).resolve()))
                else:
                    subprocess.Popen(['open', str(Path(value).resolve())])
            except OSError as exc:
                messagebox.showerror('无法打开文件夹', str(exc), parent=self.root)
        else:
            messagebox.showinfo('文件夹尚未创建', '请先选择文件夹并完成一次转换。', parent=self.root)

    def toggle_auto(self):
        if self.timer:
            self.root.after_cancel(self.timer)
            self.timer = None
        if self.auto.get() and not self.busy:
            self.launch()

    def toggle_rules(self):
        if self.rule_frame.winfo_ismapped():
            self.rule_frame.grid_remove()
            self.rules_button.configure(text='展开转换规则')
        else:
            self.rule_frame.grid()
            self.rules_button.configure(text='收起转换规则')

    def current_rules(self):
        values = {key: variable.get() for key, variable in self.rule_values.items()}
        values['csv_delimiter'] = {'逗号': ',', '分号': ';', 'Tab': '\t'}[values['csv_delimiter']]
        return Rules.from_dict(values)

    def save_template(self):
        try:
            rules = self.current_rules()
            file = filedialog.asksaveasfilename(parent=self.root, defaultextension='.json',
                                               filetypes=[('转换模板', '*.json')])
            if file:
                write_json(Path(file), {'version': 1, 'rules': rules.to_dict()})
                self.status.set('已保存转换模板。')
        except (ValueError, OSError) as exc:
            messagebox.showerror('无法保存模板', str(exc), parent=self.root)

    def load_template(self):
        file = filedialog.askopenfilename(parent=self.root, filetypes=[('转换模板', '*.json')])
        if not file:
            return
        try:
            data = json.loads(Path(file).read_text(encoding='utf-8-sig'))
            if not isinstance(data, dict) or data.get('version') != 1 or 'rules' not in data:
                raise ValueError('请选择本工具保存的转换模板。')
            rules = Rules.from_dict(data['rules'])
            values = rules.to_dict()
            values['csv_delimiter'] = {',': '逗号', ';': '分号', '\t': 'Tab'}[rules.csv_delimiter]
            for field, value in values.items():
                self.rule_values[field].set(value)
            self.status.set(f'已载入模板 {Path(file).name}。可先检查输入文件。')
        except (ValueError, TypeError, OSError) as exc:
            messagebox.showerror('无法载入模板', str(exc), parent=self.root)

    def set_busy(self, busy):
        self.busy = busy
        for control in self.controls + [self.start, self.check]:
            control.configure(state='disabled' if busy else 'normal')
        for control in self.readonly_controls:
            control.configure(state='disabled' if busy else 'readonly')

    def launch(self, preview=False):
        if self.busy:
            return
        try:
            rules = self.current_rules()
            config = dict(recursive=True, include_hidden=False, settle_seconds=30, rules=rules.to_dict())
            if preview:
                if not self.source.get().strip() or not Path(self.source.get()).is_dir():
                    raise ValueError('请先选择存在的 Excel / CSV 文件夹。')
                config['input_dir'] = str(Path(self.source.get()).resolve())
            else:
                source, output = validate(self.source.get(), self.output.get())
                interval = int(self.minutes.get())
                if not 1 <= interval <= 1440:
                    raise ValueError('重复间隔应为 1 到 1440 分钟。')
                config.update(input_dir=str(source), output_dir=str(output), interval_minutes=interval)
                write_json(self.config_path, config)
        except (ValueError, OSError) as exc:
            if not preview:
                self.auto.set(False)
                if self.timer:
                    self.root.after_cancel(self.timer)
                    self.timer = None
            messagebox.showerror('请检查设置', str(exc), parent=self.root)
            return
        if self.timer:
            self.root.after_cancel(self.timer)
            self.timer = None
        self.set_busy(True)
        self.status.set('正在检查文件…' if preview else '正在转换，请勿关闭窗口…')
        threading.Thread(target=self.worker, args=(config, preview), daemon=False).start()

    def worker(self, config, preview):
        try:
            if preview:
                passed, failed = preflight(config)
                self.events.put(('checked', f'检查完成：{passed} 个文件通过，{failed} 个失败。'))
                return
            code = run(config, build)
        except Exception:
            logging.exception('运行失败')
            code = 2
        self.events.put(('done', code))

    def poll(self):
        try:
            while True:
                kind, value = self.events.get_nowait()
                if kind == 'log':
                    self.details.configure(state='normal')
                    self.details.insert('end', value + '\n')
                    if int(self.details.index('end-1c').split('.')[0]) > 1200:
                        self.details.delete('1.0', '200.0')
                    self.details.see('end')
                    self.details.configure(state='disabled')
                else:
                    self.set_busy(False)
                    messages = {0: '检查完成。未变化的文件会跳过；刚保存的文件需等待 30 秒再试。',
                                1: '部分文件转换失败。请查看下方记录；原有数据库已保留。',
                                2: '运行失败。请检查 Access、文件夹权限及下方记录。'}
                    message = value if kind == 'checked' else messages[value]
                    self.status.set(message)
                    if self.auto.get():
                        try:
                            minutes = int(self.minutes.get())
                            if not 1 <= minutes <= 1440:
                                raise ValueError()
                            self.timer = self.root.after(minutes * 60_000, self.launch)
                            self.status.set(message + f' {minutes} 分钟后自动转换。')
                        except ValueError:
                            self.auto.set(False)
                            self.status.set(message + ' 间隔无效，已停止自动运行。')
        except queue.Empty:
            pass
        self.root.after(100, self.poll)

    def close(self):
        if self.busy:
            messagebox.showinfo('正在转换', '请等待本次转换结束后关闭，以保护输出文件。', parent=self.root)
            return
        if self.timer:
            self.root.after_cancel(self.timer)
        self.root.destroy()


def main():
    root = tk.Tk()
    try:
        App(root)
    except Exception as exc:
        messagebox.showerror('无法启动', f'请检查本地用户文件夹权限。\n{exc}', parent=root)
        root.destroy()
        return
    root.mainloop()


if __name__ == '__main__':
    main()
