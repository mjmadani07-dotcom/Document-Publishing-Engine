"""Small offline file-picker launcher for the existing DPE CLI (Tk/Spyder)."""
from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile

ROOT = Path(__file__).resolve().parent
PROFILES = ('general', 'technical', 'formal', 'academic', 'tender')
IMAGE_SUFFIXES = {'.png', '.jpg', '.jpeg'}


def prepare_folders(root=ROOT):
    for name in ('input', 'output', 'logos'):
        (root / name).mkdir(parents=True, exist_ok=True)


def find_logo(folder, role):
    """Only exact role filenames, never guess which company a random image is."""
    matches = sorted(p for p in folder.iterdir() if p.is_file()
                     and p.stem.casefold() == role and p.suffix.casefold() in IMAGE_SUFFIXES)
    if len(matches) > 1:
        raise ValueError(f'چند لوگو برای {role} وجود دارد؛ یکی را دستی انتخاب کنید.')
    return matches[0].resolve() if matches else None


def validate_logo(value):
    if not value:
        return None
    path = Path(value).expanduser().resolve()
    if not path.is_file() or path.suffix.casefold() not in IMAGE_SUFFIXES:
        raise ValueError(f'لوگو باید فایل موجود PNG یا JPG باشد: {path}')
    from PIL import Image
    with Image.open(path) as image:
        if image.format not in ('PNG', 'JPEG') or image.width * image.height > 30_000_000:
            raise ValueError(f'قالب یا اندازه لوگو معتبر نیست: {path}')
        image.verify()
    return str(path)


def output_path(source, destination, root=ROOT):
    source = Path(source).expanduser().resolve()
    if not source.is_file() or source.suffix.casefold() not in ('.md', '.markdown'):
        raise ValueError('یک فایل Markdown موجود با پسوند md یا markdown انتخاب کنید.')
    if destination not in ('beside', 'output'):
        raise ValueError('محل خروجی نامعتبر است.')
    folder = source.parent if destination == 'beside' else root / 'output'
    folder.mkdir(parents=True, exist_ok=True)
    # Protect existing Word files, logs and QA sidecars. Do not overwrite them.
    for i in range(10000):
        stem = source.stem if i == 0 else f'{source.stem}-{i:02d}'
        if not any((folder / (stem + ext)).exists() for ext in
                   ('.docx', '.conversion.log', '.content-qa.json', '.diagram-report.json')):
            return folder / (stem + '.docx')
    raise ValueError('تعداد فایل‌های همنام بیش از حد است؛ پوشه خروجی را بررسی کنید.')


def session_config(root, profile, employer='', contractor=''):
    from document_settings import unique_json_pairs, validate_config
    config_path = root / 'document_config.json'
    raw = json.loads(config_path.read_text(encoding='utf-8'), object_pairs_hook=unique_json_pairs)
    validate_config(raw)
    if profile not in PROFILES:
        raise ValueError('پروفایل نامعتبر است.')
    # A session config is written in a temporary directory, so preserve any
    # original config-relative asset paths as absolute paths before passing it on.
    profiles = raw.setdefault('profiles', {})
    for settings in profiles.values():
        for section, keys in (('fonts', ('font_file',)), ('branding', ('employer_logo', 'contractor_logo'))):
            target = settings.get(section, {})
            for key in keys:
                if target.get(key):
                    path = Path(target[key]).expanduser()
                    target[key] = str((config_path.parent / path).resolve())
    settings = profiles.setdefault(profile, {})
    branding = settings.setdefault('branding', {})
    branding['employer_logo'] = validate_logo(employer)
    branding['contractor_logo'] = validate_logo(contractor)
    if branding['employer_logo'] or branding['contractor_logo']:
        settings.setdefault('header', {})['enabled'] = True
    validate_config(raw)
    return raw


def engine_command(source, output, config, profile, renderer, word_postprocess, root=ROOT):
    if renderer not in ('graphviz', 'svg') or profile not in PROFILES:
        raise ValueError('تنظیمات تبدیل نامعتبر است.')
    return [sys.executable, '-u', str(root / 'converter.py'), str(source),
            '--output', str(output), '--config', str(config), '--profile', profile,
            '--diagram-renderer', renderer, '--strict-math', '--strict-content',
            '--strict-diagrams', '--word-postprocess' if word_postprocess else '--no-word-postprocess']


def main():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    import shutil

    prepare_folders()
    window = tk.Tk()
    window.title('Document Publishing Engine | تبدیل Markdown به Word')
    window.geometry('780x490')
    window.minsize(650, 450)
    frame = ttk.Frame(window, padding=18)
    frame.pack(fill='both', expand=True)
    frame.columnconfigure(1, weight=1)
    source = tk.StringVar()
    destination = tk.StringVar(value='output')
    profile = tk.StringVar(value='technical')
    renderer = tk.StringVar(value='svg' if shutil.which('dot') and shutil.which('inkscape') else 'graphviz')
    word = tk.BooleanVar(value=sys.platform == 'win32')
    employer = tk.StringVar()
    contractor = tk.StringVar()
    status = tk.StringVar(value='فایل Markdown را انتخاب کنید. تنظیمات اصلی موتور تغییر نمی‌کند.')
    state = {'process': None, 'temp': None, 'output': None, 'log': None}

    ttk.Label(frame, text='تبدیل سند به Word', font=('TkDefaultFont', 15, 'bold')).grid(row=0, column=0, columnspan=3, sticky='e', pady=(0, 15))

    def pick_source():
        path = filedialog.askopenfilename(parent=window, initialdir=str(ROOT / 'input'),
                  title='انتخاب فایل Markdown', filetypes=[('Markdown', '*.md *.markdown'), ('All files', '*.*')])
        if path:
            source.set(path)
            # Files from the prepared input folder go to output; other files beside input.
            destination.set('output' if Path(path).resolve().is_relative_to((ROOT/'input').resolve()) else 'beside')

    def pick_logo(var):
        path = filedialog.askopenfilename(parent=window, initialdir=str(ROOT / 'logos'),
                  title='انتخاب لوگو (اختیاری)', filetypes=[('PNG/JPG', '*.png *.jpg *.jpeg'), ('All files', '*.*')])
        if path:
            var.set(path)

    def path_row(row, label, var, choose, optional=False):
        bar = ttk.Frame(frame)
        bar.grid(row=row, column=0, sticky='w', pady=4)
        ttk.Button(bar, text='انتخاب', command=choose).pack(side='left')
        if optional:
            ttk.Button(bar, text='حذف', width=5, command=lambda: var.set('')).pack(side='left', padx=4)
        ttk.Entry(frame, textvariable=var).grid(row=row, column=1, sticky='ew', padx=8, pady=4)
        ttk.Label(frame, text=label).grid(row=row, column=2, sticky='e')

    path_row(1, 'فایل ورودی', source, pick_source)
    dest = ttk.Frame(frame); dest.grid(row=2, column=0, columnspan=2, sticky='e', pady=6)
    ttk.Radiobutton(dest, text='پوشه output', variable=destination, value='output').pack(side='left', padx=8)
    ttk.Radiobutton(dest, text='کنار فایل ورودی', variable=destination, value='beside').pack(side='left', padx=8)
    ttk.Label(frame, text='محل خروجی').grid(row=2, column=2, sticky='e')
    ttk.Combobox(frame, values=PROFILES, state='readonly', textvariable=profile, width=20).grid(row=3, column=1, sticky='e', pady=4)
    ttk.Label(frame, text='پروفایل سند').grid(row=3, column=2, sticky='e')
    ttk.Combobox(frame, values=('graphviz', 'svg'), state='readonly', textvariable=renderer, width=20).grid(row=4, column=1, sticky='e', pady=4)
    ttk.Label(frame, text='موتور نمودار').grid(row=4, column=2, sticky='e')
    path_row(5, 'لوگو کارفرما', employer, lambda: pick_logo(employer), True)
    path_row(6, 'لوگو پیمانکار', contractor, lambda: pick_logo(contractor), True)
    for role, var in [('employer', employer), ('contractor', contractor)]:
        try:
            path = find_logo(ROOT/'logos', role)
            if path: var.set(str(path))
        except ValueError as exc:
            messagebox.showwarning('لوگو', str(exc), parent=window)
    ttk.Checkbutton(frame, text='پس‌پردازش با Microsoft Word (ویندوز)', variable=word,
                    state='normal' if sys.platform == 'win32' else 'disabled').grid(row=7, column=0, columnspan=3, sticky='e', pady=8)
    ttk.Label(frame, textvariable=status, wraplength=660, justify='right').grid(row=8, column=0, columnspan=3, sticky='e', pady=10)
    actions = ttk.Frame(frame); actions.grid(row=9, column=0, columnspan=3, sticky='ew')

    def open_folder():
        if state['output'] is not None:
            path = state['output'].parent
            try:
                if sys.platform == 'win32': os.startfile(str(path))
                else: subprocess.Popen(['xdg-open', str(path)])
            except OSError as exc:
                messagebox.showerror('خطا', str(exc), parent=window)

    def poll():
        proc = state['process']
        code = proc.poll()
        if code is None:
            window.after(300, poll)
            return
        state['process'] = None
        state['temp'].cleanup(); state['temp'] = None
        run_button.configure(state='normal')
        folder_button.configure(state='normal')
        out = state['output']; log = state['log']
        if code == 0 and out.is_file() and out.stat().st_size:
            status.set(f'تبدیل موفق بود: {out.name}')
            messagebox.showinfo('تبدیل موفق', f'فایل Word:\n{out}\n\nگزارش اجرا:\n{log}', parent=window)
        else:
            status.set(f'تبدیل ناموفق بود. گزارش: {log.name}')
            messagebox.showerror('تبدیل ناموفق', f'کد خروج: {code}\nگزارش کامل:\n{log}', parent=window)

    def run():
        tmp = None
        try:
            if not source.get().strip():
                raise ValueError('ابتدا فایل Markdown را انتخاب کنید.')
            src = Path(source.get()).expanduser().resolve()
            out = output_path(src, destination.get())
            config = session_config(ROOT, profile.get(), employer.get(), contractor.get())
            tmp = tempfile.TemporaryDirectory(prefix='dpe-launch-')
            cfg = Path(tmp.name)/'document_config.json'
            cfg.write_text(json.dumps(config, ensure_ascii=False, indent=2), encoding='utf-8')
            cmd = engine_command(src, out, cfg, profile.get(), renderer.get(), word.get())
            log = out.with_suffix('.conversion.log')
            env = dict(os.environ, PYTHONIOENCODING='utf-8', PYTHONUTF8='1')
            # An exclusive log creation also protects against concurrent launcher runs.
            with log.open('xb') as handle:
                proc = subprocess.Popen(cmd, cwd=ROOT, stdout=handle, stderr=subprocess.STDOUT, env=env,
                                        creationflags=getattr(subprocess, 'CREATE_NO_WINDOW', 0) if sys.platform=='win32' else 0)
            state.update(process=proc, temp=tmp, output=out, log=log)
            run_button.configure(state='disabled'); folder_button.configure(state='disabled')
            status.set(f'در حال تبدیل: {src.name} — گزارش اجرا در پوشه خروجی ذخیره می‌شود.')
            window.after(300, poll)
        except Exception as exc:
            if tmp is not None: tmp.cleanup()
            messagebox.showerror('خطا', str(exc), parent=window)

    run_button = ttk.Button(actions, text='تولید Word', command=run)
    run_button.pack(side='right')
    folder_button = ttk.Button(actions, text='باز کردن پوشه خروجی', command=open_folder, state='disabled')
    folder_button.pack(side='right', padx=8)
    def close():
        if state['process'] is not None:
            messagebox.showinfo('تبدیل در حال اجرا', 'پس از پایان تبدیل پنجره را ببندید.', parent=window)
        else:
            window.destroy()
    window.protocol('WM_DELETE_WINDOW', close)
    window.mainloop()


if __name__ == '__main__':
    main()
