import logging
import logging.config
import sys
from tkinter.colorchooser import askcolor
import pandas as pd
from docx import Document
from tkinter import *
from tkinter import messagebox, simpledialog, scrolledtext
import xlwings  # 打开excel / app
import subprocess
import os
import webbrowser
import get_machine_id
from openpyxl.reader.excel import load_workbook

"""============系统日志============"""
logger = logging.getLogger(__name__)
LOG_DIR = os.path.join(os.getcwd(), "logs")
LOG_FILE = os.path.join(LOG_DIR, "app.log")
LOGGING_CONFIG = {
    "version": 1,
    "disable_existing_loggers": False,
    "formatters": {
        "default": {
            "format": "%(asctime)s | %(levelname)-8s | %(name)s | "
                      "%(filename)s:%(lineno)d | %(message)s",
            "datefmt": "%Y-%m-%d %H:%M:%S",
        },
    },
    "handlers": {
        "console": {
            "class": "logging.StreamHandler",
            "level": "DEBUG",
            "formatter": "default",
            "stream": "ext://sys.stdout",
        },
        "file": {
            "class": "logging.handlers.RotatingFileHandler",
            "level": "INFO",
            "formatter": "default",
            "filename": str(LOG_FILE),
            "maxBytes": 10 * 1024 * 1024,  # 10MB
            "backupCount": 5,
            "encoding": "utf-8",
        },
    },
    "root": {
        "level": "DEBUG",
        "handlers": ["console", "file"],
    },
}

def setup_logging():
    # 自动创建 logs 文件夹
    os.makedirs(LOG_DIR, exist_ok=True)
    logging.config.dictConfig(LOGGING_CONFIG)


"""=============已适配============="""

user_explain = """【集成处理系统 软件说明】

温馨提示：
    ·软件以往版本（即1.9.4之前版本）在处理新学期的校平台中需要删除excel文件中的置顶单元格，防止软件不工作
    ·软件以往版本（即1.9.4之前版本）并不处理非高三校平台
    ·软件不支持处理excel 中 xls为后缀的excel文件
    ·使用过程中请时刻注意文件是否与app在同一文件夹下
    ·如出现程序不运作请重启程序
    ·软件无连接互联网，属于本地单机处理系统
    ·请不要多次点击主窗口中的对应文件处理系统，多次点击会弹出较多窗口会卡顿
    ·软件为公益性质开发不纯在任何商业牟利活动，完全免费使用
    ·禁止使用app导出违反法律的内容，否者出现任何问题与开发者无关
    ·软件会提取 machine_id 作为程序uuid[软件为单机app，不会联网上传uuid]

一、功能介绍
    本软件用于辅助处理校平台"综合素质评价"数据，支持：
    · 筛选校平台导出的 Excel 活动记录；
    · 批量生成个性化 Word 文档；
    · 统计各类活动总时长；
    · 快捷打开校平台 / 省平台 / DeepSeek 网页。

二、基本流程
    第一步：输入 Excel 文件名（不含后缀）→ 生成"需要的材料.xlsx"
    第二步：在 content 列填写感悟 → 生成独立 Word 文档
    第三步：查询各类活动总时长

三、使用注意事项
    · 所有文件必须与程序位于同一文件夹
    · 原始 Excel 必须是校平台导出的标准 .xlsx 格式
    · 模板文件 材料.docx 必须存在，并包含占位符：
        time、project、activity、content
    · 图标 logo.ico 若缺失不影响功能
~~~~~~~~~~~~~~~~~~~免责声明~~~~~~~~~~~~~~~~~~~~~~~
请您在使用本软件（集成处理系统）前，仔细阅读以下条款。
一旦点击“同意”或继续使用，即视为您已理解并接受全部内容。

一、软件性质
1. 本软件为免费、非商业性的辅助工具，仅供个人学习参考使用。
2. 本软件按“原样”提供，不提供任何明示或暗示的保证，包括但不限于对适销性、特定用途适用性、准确性、无病毒或无错误的保证。
3. 开发者保留随时更新、修改或停止维护本软件的权利，恕不另行通知。

二、使用风险
1. 您理解并同意：使用本软件的全部风险由您自行承担。
2. 因使用或无法使用本软件而导致的任何直接、间接、偶然、特殊或后果性损失（包括但不限于数据丢失、文件损坏、工作延误、成绩或评价信息错误等），开发者不承担任何责任。
3. 请务必在操作前自行备份原始 Excel、Word 及生成文件，避免因误操作造成不可恢复的数据丢失。

三、数据与隐私
1. 本软件仅在本地运行，不会主动上传、收集或向第三方传输您的任何数据。
2. 您应确保所处理的数据（如学生姓名、班级、活动记录、综合素质评价等）来源合法，并遵守学校规定及《个人信息保护法》等相关法律法规。
3. 因您不当使用、泄露或非法处理数据所产生的一切后果，由您自行承担。

四、禁止事项
1. 严禁将本软件用于任何商业用途、牟利行为或二次分发。
2. 严禁使用本软件处理非校平台导出的数据，或用于伪造、篡改综合素质评价等违规用途。
3. 严禁删除、修改软件依赖文件（如 logo.ico、材料.docx、manual.txt 等）后仍强行运行。
4. 严禁在无写入权限的目录下运行，或同时运行多个实例导致文件冲突。

五、责任限制
1. 开发者已尽力保证软件功能正常，但不对因软件缺陷、兼容性问题、系统环境差异等造成的后果负责。
2. 若您不同意本声明任何内容，请立即点击“拒绝”并停止使用本软件。

六、其他
1. 本声明的最终解释权归开发者所有。
2. 如有疑问，可联系开发者邮箱：gyqx-33@qq.com。

版本：V-2.0
开发者：By-Sinc_33
感谢使用此软件，和对软件的支持
"""


# ============================================================
#  UI 主题（只负责界面外观，不参与任何业务逻辑）
# ============================================================
UI = {
    'font': '微软雅黑',
    'bg': '#EEF2FA',
    'surface': '#FFFFFF',
    'soft': '#F6F8FC',
    'ink': '#0F1C2E',
    'sub': '#5F7089',
    'muted': '#94A3B8',
    'line': '#E3E9F4',
    'navy': '#0A1A31',
    'navy_soft': '#14294A',
    'accent': '#2563EB',
    'accent_dark': '#1D4ED8',
    'accent_soft': '#E9F0FF',
    'teal': '#0D8F80',
    'teal_soft': '#E5F6F2',
    'teal_hover': '#D2F0E9',
    'warning': '#D92D20',
    'warning_soft': '#FEF3F2',
    'chip': '#1B3457',
    'white': '#FFFFFF',
}
WIN_W = 1000
WIN_H = 640
# 程序名称（新 UI 版本）
APP_NAME = '集成处理系统 · 新UI'
APP_NAME_EN = 'INTEGRATED PROCESSING SYSTEM  ·  NEW UI'


def ui_font(size, weight='normal'):
    return (UI['font'], size, weight)


def ui_apply_icon(window, icon_path):
    try:
        window.iconbitmap(icon_path)
    except (TclError, OSError):
        pass
    return window


def ui_bind_enter(widget, command):
    widget.bind('<Return>', lambda event: command())
    return widget


def ui_hover(widget, normal_bg, hover_bg):
    widget.bind('<Enter>', lambda event: widget.configure(bg=hover_bg), add='+')
    widget.bind('<Leave>', lambda event: widget.configure(bg=normal_bg), add='+')


def ui_click_tree(widget, command):
    try:
        widget.configure(cursor='hand2')
    except TclError:
        pass
    widget.bind('<Button-1>', lambda event: command(), add='+')
    for child in widget.winfo_children():
        ui_click_tree(child, command)


def ui_button(parent, text, command, kind='primary', font_size=10, bold=True,
              padx=16, pady=8, anchor='center', justify='center'):
    palettes = {
        'primary': (UI['accent'], UI['accent_dark'], '#FFFFFF', '#FFFFFF'),
        'secondary': (UI['accent_soft'], '#D8E5FF', UI['accent_dark'], UI['accent_dark']),
        'ghost': (UI['surface'], UI['soft'], UI['ink'], UI['accent_dark']),
        'link': (UI['teal_soft'], UI['teal_hover'], UI['teal'], UI['teal']),
        'danger': (UI['warning'], '#B42318', '#FFFFFF', '#FFFFFF'),
    }
    bg, hover_bg, fg, active_fg = palettes[kind]
    btn = Button(parent, text=text, command=command, relief='flat', bd=0,
                 highlightthickness=0, bg=bg, fg=fg,
                 activebackground=hover_bg, activeforeground=active_fg,
                 disabledforeground=UI['muted'],
                 font=ui_font(font_size, 'bold' if bold else 'normal'),
                 cursor='hand2', padx=padx, pady=pady,
                 anchor=anchor, justify=justify)
    ui_hover(btn, bg, hover_bg)
    return btn


def ui_nav_button(parent, text, command):
    btn = Button(parent, text=text, command=command, relief='flat', bd=0,
                 highlightthickness=0, bg=UI['navy'], fg='#C7D5E8',
                 activebackground=UI['navy_soft'], activeforeground='#FFFFFF',
                 font=ui_font(9), cursor='hand2', padx=12, pady=7)
    ui_hover(btn, UI['navy'], UI['navy_soft'])
    return btn


def ui_dark_button(parent, text, command):
    btn = Button(parent, text=text, command=command, relief='flat', bd=0,
                 highlightthickness=1, highlightbackground='#24405F',
                 bg=UI['navy'], fg='#A9BCD6',
                 activebackground=UI['navy_soft'], activeforeground='#FFFFFF',
                 font=ui_font(9, 'bold'), cursor='hand2', padx=18, pady=8)
    ui_hover(btn, UI['navy'], UI['navy_soft'])
    return btn


def ui_link_button(parent, text, command):
    btn = Button(parent, text=text + '    →', command=command, anchor='w',
                 relief='flat', bd=0, highlightthickness=0,
                 bg=UI['teal_soft'], fg=UI['teal'],
                 activebackground=UI['teal_hover'], activeforeground=UI['teal'],
                 font=ui_font(9, 'bold'), cursor='hand2', padx=12, pady=8)
    ui_hover(btn, UI['teal_soft'], UI['teal_hover'])
    return btn


def ui_logo(parent, size=36):
    background = parent.cget('bg')
    canvas = Canvas(parent, width=size, height=size, bg=background,
                    highlightthickness=0, bd=0)
    radius = size / 2.0
    canvas.create_oval(1, 1, size - 1, size - 1, fill=UI['accent'], outline='')
    canvas.create_text(radius, radius, text='集', fill='#FFFFFF',
                       font=(UI['font'], max(9, int(size * 0.4)), 'bold'))
    return canvas


def ui_entry_box(parent, textvariable, on_enter=None):
    border = Frame(parent, bg=UI['line'], bd=0, highlightthickness=0)
    inner = Frame(border, bg=UI['soft'], bd=0, highlightthickness=0)
    inner.pack(fill=X, padx=1, pady=1)
    entry = Entry(inner, textvariable=textvariable, relief='flat', bd=0,
                  highlightthickness=0, bg=UI['soft'], fg=UI['ink'],
                  insertbackground=UI['accent'], font=ui_font(12))
    entry.pack(fill=X, ipady=9, padx=12)
    entry.bind('<FocusIn>', lambda event: border.configure(bg=UI['accent']))
    entry.bind('<FocusOut>', lambda event: border.configure(bg=UI['line']))
    if on_enter is not None:
        ui_bind_enter(entry, on_enter)
    return border, entry


def ui_page_header(page, title, subtitle):
    header = Frame(page, bg=UI['navy'])
    header.grid(row=0, column=0, sticky=EW)
    left = Frame(header, bg=UI['navy'])
    left.pack(side=LEFT, padx=26, pady=14)
    ui_logo(left, 34).pack(side=LEFT)
    text_box = Frame(left, bg=UI['navy'])
    text_box.pack(side=LEFT, padx=(10, 0))
    Label(text_box, text=title, font=ui_font(14, 'bold'), fg='#FFFFFF',
          bg=UI['navy']).pack(anchor='w')
    Label(text_box, text=subtitle, font=ui_font(7), fg='#7E96B8',
          bg=UI['navy']).pack(anchor='w')
    return header


def ui_dialog(parent, title, width, height, icon_path):
    win = Toplevel(parent)
    win.title(title)
    win.configure(bg=UI['surface'])
    win.resizable(False, False)
    screen_w = win.winfo_screenwidth()
    screen_h = win.winfo_screenheight()
    win.geometry('%dx%d+%d+%d' % (width, height,
                                  max(0, (screen_w - width) // 2),
                                  max(0, (screen_h - height) // 2)))
    ui_apply_icon(win, icon_path)
    return win


def ui_dialog_header(win, title, tag):
    bar = Frame(win, bg=UI['navy'])
    bar.pack(fill=X)
    ui_logo(bar, 30).pack(side=LEFT, padx=(22, 10), pady=14)
    Label(bar, text=title, font=ui_font(13, 'bold'), fg='#FFFFFF',
          bg=UI['navy']).pack(side=LEFT)
    Label(bar, text=tag, font=ui_font(8, 'bold'), fg='#A9BFDD',
          bg=UI['chip'], padx=10, pady=4).pack(side=RIGHT, padx=22)
    return bar


def ui_setting_card(parent, title, description, command):
    card = Frame(parent, bg=UI['surface'], bd=0,
                 highlightbackground=UI['line'], highlightthickness=1)
    card.grid_columnconfigure(0, weight=1)

    title_label = Label(card, text=title, font=ui_font(12, 'bold'), fg=UI['ink'],
                        bg=UI['surface'], cursor='hand2', anchor='w')
    title_label.grid(row=0, column=0, sticky=W, padx=16, pady=(9, 0))

    desc_label = Label(card, text=description, font=ui_font(8), fg=UI['sub'],
                       bg=UI['surface'], cursor='hand2', anchor='w')
    desc_label.grid(row=1, column=0, sticky=W, padx=16, pady=(1, 9))

    arrow = Label(card, text='→', font=ui_font(13, 'bold'), fg=UI['accent'],
                  bg=UI['surface'], cursor='hand2')
    arrow.grid(row=0, column=1, rowspan=2, padx=(0, 16))

    paintables = [card, title_label, desc_label, arrow]

    def paint(bg, border):
        card.configure(highlightbackground=border)
        for widget in paintables:
            widget.configure(bg=bg)

    for widget in paintables:
        widget.bind('<Enter>', lambda event: paint(UI['accent_soft'], UI['accent']), add='+')
        widget.bind('<Leave>', lambda event: paint(UI['surface'], UI['line']), add='+')
        widget.bind('<Button-1>', lambda event: command(), add='+')
        try:
            widget.configure(cursor='hand2')
        except TclError:
            pass
    return card


def ui_grade_card(parent, number, title, subtitle, command):
    card = Frame(parent, bg=UI['surface'], bd=0,
                 highlightbackground=UI['line'], highlightthickness=1)
    inner = Frame(card, bg=UI['surface'])
    inner.pack(fill=BOTH, expand=True, padx=22, pady=20)

    head = Frame(inner, bg=UI['surface'])
    head.pack(fill=X)
    Label(head, text=number, font=ui_font(9, 'bold'), fg=UI['accent'],
          bg=UI['surface']).pack(side=LEFT)
    Label(head, text='→', font=ui_font(14, 'bold'), fg=UI['line'],
          bg=UI['surface']).pack(side=RIGHT)

    Label(inner, text=title, font=ui_font(26, 'bold'), fg=UI['ink'],
          bg=UI['surface']).pack(anchor='w', pady=(16, 4))
    Frame(inner, bg=UI['accent'], width=34, height=3).pack(anchor='w')
    Label(inner, text=subtitle, font=ui_font(9), fg=UI['sub'],
          bg=UI['surface']).pack(anchor='w', pady=(10, 0))

    features = Frame(inner, bg=UI['surface'])
    features.pack(anchor='w', pady=(22, 0))
    for feature in ('生成《需要的材料.xlsx》', '批量生成 Word 文档', '统计各类活动时长'):
        row = Frame(features, bg=UI['surface'])
        row.pack(anchor='w', pady=2)
        Label(row, text='•', font=ui_font(9, 'bold'), fg=UI['accent'],
              bg=UI['surface']).pack(side=LEFT)
        Label(row, text=feature, font=ui_font(8), fg=UI['sub'],
              bg=UI['surface']).pack(side=LEFT, padx=(6, 0))

    bottom = Frame(inner, bg=UI['surface'])
    bottom.pack(side=BOTTOM, fill=X)
    Label(bottom, text='进入系统  →', font=ui_font(9, 'bold'), fg=UI['accent'],
          bg=UI['surface']).pack(anchor='w')

    all_widgets = []

    def collect(widget):
        all_widgets.append(widget)
        for child in widget.winfo_children():
            collect(child)

    collect(card)
    paintable = [widget for widget in all_widgets
                 if isinstance(widget, (Frame, Label))
                 and str(widget.cget('bg')) == UI['surface']]

    def paint(bg, border):
        card.configure(highlightbackground=border)
        for widget in paintable:
            widget.configure(bg=bg)

    for widget in all_widgets:
        widget.bind('<Enter>', lambda event: paint(UI['accent_soft'], UI['accent']), add='+')
        widget.bind('<Leave>', lambda event: paint(UI['surface'], UI['line']), add='+')
    ui_click_tree(card, command)
    return card


def ui_build_grade_page(page, grade_label):
    page.configure(bg=UI['bg'])

    header = Frame(page, bg=UI['navy'])
    header.grid(row=0, column=0, sticky=EW)
    header.grid_columnconfigure(1, weight=1)

    back_box = Frame(header, bg=UI['navy'])
    back_box.grid(row=0, column=0, sticky=W, padx=(22, 10), pady=14)
    page.label_return = ui_nav_button(back_box, '←  返回主菜单',
                                      lambda: page.app.show_frame(HomeFrame))
    page.label_return.pack()

    brand = Frame(header, bg=UI['navy'])
    brand.grid(row=0, column=1, sticky=W, padx=6)
    ui_logo(brand, 32).pack(side=LEFT, padx=(0, 10))
    brand_text = Frame(brand, bg=UI['navy'])
    brand_text.pack(side=LEFT)
    Label(brand_text, text='%s · 文件处理系统' % grade_label,
          font=ui_font(14, 'bold'), fg='#FFFFFF', bg=UI['navy']).pack(anchor='w')
    Label(brand_text, text='STUDENT EVALUATION TOOLKIT', font=ui_font(7),
          fg='#7E96B8', bg=UI['navy']).pack(anchor='w')

    right = Frame(header, bg=UI['navy'])
    right.grid(row=0, column=2, sticky=E, padx=22)
    Label(right, text='新UI', font=ui_font(8, 'bold'), fg='#0A1A31',
          bg='#7DD3FC', padx=10, pady=4).pack(side=RIGHT, padx=(8, 0))
    page.btn_set = ui_nav_button(right, '设置', lambda: page.app.show_frame(SetFrame))
    page.btn_set.pack(side=RIGHT)

    body = Frame(page, bg=UI['bg'])
    body.grid(row=1, column=0, sticky=NSEW, padx=26, pady=(18, 22))
    body.grid_columnconfigure(0, weight=3, uniform='grade-body')
    body.grid_columnconfigure(1, weight=2, uniform='grade-body')
    body.grid_rowconfigure(0, weight=1)

    flow = Frame(body, bg=UI['bg'])
    flow.grid(row=0, column=0, sticky=NSEW, padx=(0, 14))
    flow.grid_columnconfigure(0, weight=1)
    Label(flow, text='处理流程', font=ui_font(17, 'bold'), fg=UI['ink'],
          bg=UI['bg']).grid(row=0, column=0, sticky=W)
    Label(flow, text='按顺序完成以下三步，即可批量生成所需材料', font=ui_font(9),
          fg=UI['sub'], bg=UI['bg']).grid(row=1, column=0, sticky=W, pady=(2, 12))

    steps = [
        ('第一步', 1, '输入 Excel 文件',
         '读取校平台导出的 .xlsx 文件，按年段筛选并生成《需要的材料.xlsx》',
         '选择文件', page.ask_file),
        ('第二步', 2, '生成 Word 文档',
         '确认 content 已填写完成，批量生成个性化 Word 文档',
         '生成文档', page.ask_docx),
        ('第三步', 3, '查询活动时长',
         '按活动项目统计总时长，快速核对各类活动填写情况',
         '查询时长', page.ask_excel),
    ]
    for index, (eyebrow_text, number, title, desc, button_text, command) in enumerate(steps):
        card = Frame(flow, bg=UI['surface'], bd=0,
                     highlightbackground=UI['line'], highlightthickness=1)
        card.grid(row=index + 2, column=0, sticky=EW, pady=(0, 10))
        card.grid_columnconfigure(1, weight=1)

        badge = Canvas(card, width=42, height=42, bg=UI['surface'],
                       highlightthickness=0, bd=0)
        badge.grid(row=0, column=0, rowspan=3, padx=(14, 12), pady=14)
        badge.create_oval(2, 2, 40, 40, fill=UI['accent_soft'], outline='')
        badge.create_text(21, 21, text=str(number), fill=UI['accent'],
                          font=ui_font(13, 'bold'))

        eyebrow = Label(card, text=eyebrow_text, font=ui_font(8, 'bold'),
                        fg=UI['accent'], bg=UI['surface'])
        eyebrow.grid(row=0, column=1, sticky=W, pady=(16, 0))
        setattr(page, 'label%d' % (index + 2), eyebrow)

        Label(card, text=title, font=ui_font(12, 'bold'), fg=UI['ink'],
              bg=UI['surface']).grid(row=1, column=1, sticky=W)
        Label(card, text=desc, font=ui_font(8), fg=UI['sub'], bg=UI['surface'],
              wraplength=280, justify='left', height=2).grid(row=2, column=1,
                                                             sticky=W, pady=(1, 14))

        button = ui_button(card, button_text, command, kind='primary',
                           font_size=9, padx=14, pady=8)
        button.grid(row=0, column=2, rowspan=3, padx=14, pady=14, sticky=E)
        setattr(page, 'btin%d' % number, button)

    side = Frame(body, bg=UI['bg'])
    side.grid(row=0, column=1, sticky=NSEW)
    side.grid_columnconfigure(0, weight=1)

    links_card = Frame(side, bg=UI['surface'], bd=0,
                       highlightbackground=UI['line'], highlightthickness=1)
    links_card.grid(row=0, column=0, sticky=EW)
    links = Frame(links_card, bg=UI['surface'])
    links.pack(fill=BOTH, expand=True, padx=14, pady=14)
    page.label_web = Label(links, text='快捷入口', font=ui_font(12, 'bold'),
                           fg=UI['ink'], bg=UI['surface'])
    page.label_web.pack(anchor='w')
    Label(links, text='常用平台一键打开', font=ui_font(8), fg=UI['sub'],
          bg=UI['surface']).pack(anchor='w', pady=(1, 8))

    page.btn_open_web = ui_link_button(links, '打开校平台网页',
                                       lambda: Web.open_web(page))
    page.btn_open_web.pack(fill=X, pady=(0, 6))
    page.btn_open_web_deepseek = ui_link_button(links, '打开 DeepSeek 网页',
                                                lambda: Web.open_web_deepseek(page))
    page.btn_open_web_deepseek.pack(fill=X, pady=(0, 6))
    page.btn_open_web_deepseek = ui_link_button(links, '打开省平台网页',
                                                lambda: Web.open_web_Province(page))
    page.btn_open_web_deepseek.pack(fill=X)

    about_card = Frame(side, bg=UI['surface'], bd=0,
                       highlightbackground=UI['line'], highlightthickness=1)
    about_card.grid(row=1, column=0, sticky=EW, pady=(12, 0))
    about = Frame(about_card, bg=UI['surface'])
    about.pack(fill=BOTH, expand=True, padx=14, pady=14)
    about_head = Frame(about, bg=UI['surface'])
    about_head.pack(fill=X)
    Label(about_head, text='关于软件', font=ui_font(12, 'bold'), fg=UI['ink'],
          bg=UI['surface']).pack(side=LEFT)
    page.label6 = Label(about_head, text=page.version, font=ui_font(8, 'bold'),
                        fg=UI['accent'], bg=UI['accent_soft'], padx=8, pady=3)
    page.label6.pack(side=RIGHT)
    page.label1 = Label(about, text='By-Sinc_33 · 免费公益软件', font=ui_font(9, 'bold'),
                        fg=UI['ink'], bg=UI['surface'])
    page.label1.pack(anchor='w', pady=(8, 2))
    page.label_error = Label(about,
                             text='如运行中任何有问题/BUG可联系开发者\n联系邮箱：gyqx-33@qq.com',
                             font=ui_font(8), fg=UI['sub'], bg=UI['surface'],
                             justify='left')
    page.label_error.pack(anchor='w')
    warning_box = Frame(about, bg=UI['warning_soft'])
    warning_box.pack(fill=X, pady=(10, 0))
    page.label5 = Label(warning_box,
                        text='本软件仅适用于辅助完成校平台填写\n严禁用于任何商业用途或牟利行为',
                        font=ui_font(8), fg=UI['warning'], bg=UI['warning_soft'],
                        justify='left', padx=10, pady=8)
    page.label5.pack(anchor='w')

    tips = Frame(side, bg=UI['surface'], bd=0,
                 highlightbackground=UI['line'], highlightthickness=1)
    tips.grid(row=2, column=0, sticky=EW, pady=(12, 0))
    Label(tips, text='小提示', font=ui_font(9, 'bold'), fg=UI['accent_dark'],
          bg=UI['surface']).pack(anchor='w', padx=14, pady=(10, 2))
    Label(tips, text='请勿重复点击处理按钮，以免弹出多个窗口；\n原始文件请提前备份。',
          font=ui_font(8), fg=UI['sub'], bg=UI['surface'],
          justify='left').pack(anchor='w', padx=14, pady=(0, 10))


def ui_build_ask_file(page):
    win = ui_dialog(page.master, '集成处理系统 - Excel 处理子系统',
                    640, 370, page.ICO)
    ui_dialog_header(win, 'Excel 处理子系统', 'STEP 01')

    footer = Frame(win, bg=UI['soft'])
    footer.pack(side=BOTTOM, fill=X)
    page.Laber_ex2 = Label(footer, text='请填写 excel 文件后再确认', font=ui_font(8),
                           fg=UI['warning'], bg=UI['soft'])
    page.Laber_ex2.pack(side=LEFT, padx=24, pady=9)
    page.label_ex5 = Label(footer, text=page.version, font=ui_font(8),
                           fg=UI['sub'], bg=UI['soft'])
    page.label_ex5.pack(side=RIGHT, padx=(0, 24), pady=9)
    page.label_ex4 = Label(footer, text='by-Sinc', font=ui_font(8),
                           fg=UI['sub'], bg=UI['soft'])
    page.label_ex4.pack(side=RIGHT, padx=(0, 12), pady=9)

    body = Frame(win, bg=UI['surface'])
    body.pack(fill=BOTH, expand=True)
    inner = Frame(body, bg=UI['surface'])
    inner.pack(fill=BOTH, expand=True, padx=26, pady=18)

    Label(inner, text='输入要处理的 Excel 文件名', font=ui_font(16, 'bold'),
          fg=UI['ink'], bg=UI['surface']).pack(anchor='w')
    Label(inner, text='读取校平台导出的 .xlsx，筛选后生成《需要的材料.xlsx》',
          font=ui_font(8), fg=UI['sub'], bg=UI['surface']).pack(anchor='w', pady=(3, 12))

    page.laber_ex = Label(inner, text='请输入文件名', font=ui_font(9, 'bold'),
                          fg=UI['ink'], bg=UI['surface'])
    page.laber_ex.pack(anchor='w')
    page.laber_ex1 = Label(inner, text='（不包含文件后缀【例如.xlsx, .docx ···】）',
                           font=ui_font(8), fg=UI['warning'], bg=UI['surface'])
    page.laber_ex1.pack(anchor='w', pady=(0, 8))

    v_ex = StringVar(win)
    wrap, page.entry_ex = ui_entry_box(inner, v_ex, on_enter=page.address_excel)
    wrap.pack(fill=X)
    page.btin_ex = ui_button(inner, '确认并生成材料', page.address_excel,
                             kind='primary', font_size=10)
    page.btin_ex.pack(fill=X, pady=(12, 0))
    page.entry_ex.focus_set()


def ui_build_ask_docx(page):
    win = ui_dialog(page.master, '集成处理系统 - Word 处理子系统',
                    600, 340, page.ICO)
    ui_dialog_header(win, 'Word 处理子系统', 'STEP 02')

    footer = Frame(win, bg=UI['soft'])
    footer.pack(side=BOTTOM, fill=X)
    page.label_dc2 = Label(footer, text='by-Sinc', font=ui_font(8),
                           fg=UI['sub'], bg=UI['soft'])
    page.label_dc2.pack(side=LEFT, padx=24, pady=9)
    page.label_dc3 = Label(footer, text=page.version, font=ui_font(8),
                           fg=UI['sub'], bg=UI['soft'])
    page.label_dc3.pack(side=RIGHT, padx=(0, 24), pady=9)

    body = Frame(win, bg=UI['surface'])
    body.pack(fill=BOTH, expand=True)
    inner = Frame(body, bg=UI['surface'])
    inner.pack(fill=BOTH, expand=True, padx=26, pady=20)

    page.label_dc = Label(inner, text='你真的确定填写完 excel 文件吗',
                          font=ui_font(16, 'bold'), fg=UI['ink'], bg=UI['surface'])
    page.label_dc.pack(anchor='w')
    Label(inner, text='确认后将读取《需要的材料.xlsx》，按模板批量生成 Word 文档',
          font=ui_font(8), fg=UI['sub'], bg=UI['surface']).pack(anchor='w', pady=(3, 14))
    page.Laber_dc1 = Label(inner, text='请确认《需要的材料.xlsx》已填写完成',
                           font=ui_font(9), fg=UI['warning'], bg=UI['surface'])
    page.Laber_dc1.pack(anchor='w', pady=(0, 18))

    buttons = Frame(inner, bg=UI['surface'])
    buttons.pack(fill=X)
    page.btin_dc = ui_button(buttons, '是，开始生成', page.address_docx,
                             kind='primary', font_size=10)
    page.btin_dc.pack(side=LEFT, fill=X, expand=True)
    page.btin_dc1 = ui_button(buttons, '否，先去填写', page.open_excel,
                              kind='secondary', font_size=10)
    page.btin_dc1.pack(side=LEFT, fill=X, expand=True, padx=(10, 0))


def ui_build_ask_excel(page):
    win = ui_dialog(page.master, '集成处理系统 - Excel 处理子系统',
                    640, 350, page.ICO)
    ui_dialog_header(win, '活动时长统计', 'STEP 03')

    footer = Frame(win, bg=UI['soft'])
    footer.pack(side=BOTTOM, fill=X)
    page.label_ask2 = Label(footer, text='by-Sinc', font=ui_font(8),
                            fg=UI['sub'], bg=UI['soft'])
    page.label_ask2.pack(side=LEFT, padx=24, pady=9)
    page.label_ask3 = Label(footer, text=page.version, font=ui_font(8),
                            fg=UI['sub'], bg=UI['soft'])
    page.label_ask3.pack(side=RIGHT, padx=(0, 24), pady=9)

    body = Frame(win, bg=UI['surface'])
    body.pack(fill=BOTH, expand=True)
    inner = Frame(body, bg=UI['surface'])
    inner.pack(fill=BOTH, expand=True, padx=26, pady=18)

    page.label_ask = Label(inner, text='输入要查询填写时长的文件名',
                           font=ui_font(16, 'bold'), fg=UI['ink'], bg=UI['surface'])
    page.label_ask.pack(anchor='w')
    Label(inner, text='按活动项目统计总时长，结果仅供参考',
          font=ui_font(8), fg=UI['sub'], bg=UI['surface']).pack(anchor='w', pady=(3, 12))

    page.Laber_ask1 = Label(inner, text='（不包含文件后缀【例如.xlsx, .docx ···】）',
                            font=ui_font(8), fg=UI['warning'], bg=UI['surface'])
    page.Laber_ask1.pack(anchor='w', pady=(0, 8))

    v_ask = StringVar(win)
    wrap, page.entry_ask = ui_entry_box(inner, v_ask, on_enter=page.time_excel)
    wrap.pack(fill=X)
    ui_button(inner, '查询活动时长', page.time_excel, kind='primary',
              font_size=10).pack(fill=X, pady=(12, 0))
    page.entry_ask.focus_set()

def text_scroller(self):
    text_scroller = Toplevel(self)
    text_scroller.title('使用说明 - ' + APP_NAME)
    screen_w = text_scroller.winfo_screenwidth()
    screen_h = text_scroller.winfo_screenheight()
    text_scroller.geometry('920x660+%d+%d' % (max(0, (screen_w - 920) // 2),
                                              max(0, (screen_h - 660) // 2)))
    ui_apply_icon(text_scroller, ShowInformation.ICO)
    text_scroller.resizable(False, False)
    text_scroller.configure(bg=UI['surface'])

    header = Frame(text_scroller, bg=UI['navy'])
    header.pack(fill=X)
    ui_logo(header, 36).pack(side=LEFT, padx=(24, 10), pady=16)
    header_text = Frame(header, bg=UI['navy'])
    header_text.pack(side=LEFT)
    Label(header_text, text='使用说明与免责声明', font=ui_font(14, 'bold'),
          fg='#FFFFFF', bg=UI['navy']).pack(anchor='w')
    Label(header_text, text='请阅读后选择“同意”或“拒绝”', font=ui_font(8),
          fg='#87A0C2', bg=UI['navy']).pack(anchor='w')
    Label(header, text=ShowInformation.version, font=ui_font(8, 'bold'),
          fg='#A9BFDD', bg=UI['chip'], padx=12, pady=4).pack(side=RIGHT, padx=24)

    result = {"ok": False}

    def agree():
        result["ok"] = True
        text_scroller.destroy()

    def reject():
        result["ok"] = False
        text_scroller.destroy()

    footer = Frame(text_scroller, bg=UI['soft'])
    footer.pack(side=BOTTOM, fill=X)
    Label(footer, text='请阅读以上条款后再选择', font=ui_font(8), fg=UI['sub'],
          bg=UI['soft']).pack(side=LEFT, padx=24, pady=14)
    Button(footer, text='同意', width=12, command=agree, relief='flat', bd=0,
           highlightthickness=0, bg=UI['accent'], fg='#FFFFFF',
           activebackground=UI['accent_dark'], activeforeground='#FFFFFF',
           font=ui_font(9, 'bold'), cursor='hand2', padx=10, pady=8).pack(side=RIGHT, padx=(0, 20), pady=10)
    Button(footer, text='拒绝', width=12, command=reject, relief='flat', bd=0,
           highlightthickness=0, bg=UI['surface'], fg=UI['ink'],
           activebackground=UI['soft'], activeforeground=UI['ink'],
           font=ui_font(9), cursor='hand2', padx=10, pady=8).pack(side=RIGHT, padx=8, pady=10)

    body = Frame(text_scroller, bg=UI['surface'])
    body.pack(fill=BOTH, expand=True, padx=16, pady=14)
    frame = Frame(body, bg=UI['surface'])
    frame.pack(fill=BOTH, expand=True)
    text = Text(frame, wrap=WORD, font=ui_font(10), bg='#FBFCFE', fg=UI['ink'],
                relief='flat', bd=0, highlightthickness=1,
                highlightbackground=UI['line'], padx=16, pady=12,
                spacing1=2, spacing3=4)
    vbar = Scrollbar(frame, orient=VERTICAL, command=text.yview,
                     bg=UI['soft'], troughcolor=UI['soft'],
                     activebackground=UI['line'], bd=0, highlightthickness=0)
    text.configure(yscrollcommand=vbar.set)
    vbar.pack(side=RIGHT, fill=Y)
    text.pack(side=LEFT, fill=BOTH, expand=True)
    text.insert('1.0', user_explain)
    text.config(state=DISABLED)

    text_scroller.protocol("WM_DELETE_WINDOW", reject)
    text_scroller.focus_force()
    self.wait_window(text_scroller)
    return result["ok"]


"""
def resource_path(relative):
    if hasattr(sys, "_MEIPASS"):
        base = sys._MEIPASS
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative)
"""


class ShowInformation:
    uuid = get_machine_id.get_machine_id()
    version = '版本 V-2.0'
    ICO = './集成处理系统/logo.ico'
    version_set = 'Version-2.0'
    GaoYi = ['高一', '高一、高二', '三个年段', '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
             '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
             '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片',
             '如有参加志愿者服务活动，可以填写', '如有参加中草药种植基地劳动，可以填写']
    GaoYi_str = '高一|高一、高二|高一、高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写'
    GaoEr = ['高二', '高一、高二', '三个年段', '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
             '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
             '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片',
             '如有参加志愿者服务活动，可以填写', '如有参加中草药种植基地劳动，可以填写']
    GaoEr_str = '高二|高一、高二|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写'
    GaoSan = ['高三', '三个年段', '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
              '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
              '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片',
              '如有参加志愿者服务活动，可以填写', '如有参加中草药种植基地劳动，可以填写']
    GaoSan_str = '高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写'


class HomeFrame(Frame):
    def __init__(self, app, master=None):
        super().__init__(master)
        self.app = app
        self.configure(bg=UI['navy'])

        top = Frame(self, bg=UI['navy'])
        top.pack(fill=X, padx=40, pady=(26, 0))
        ui_logo(top, 42).pack(side=LEFT)
        title_box = Frame(top, bg=UI['navy'])
        title_box.pack(side=LEFT, padx=(12, 0))
        Label(title_box, text='集成处理系统', font=ui_font(16, 'bold'),
              fg='#FFFFFF', bg=UI['navy']).pack(anchor='w')
        Label(title_box, text=APP_NAME_EN, font=ui_font(7),
              fg='#7E96B8', bg=UI['navy']).pack(anchor='w')

        top_right = Frame(top, bg=UI['navy'])
        top_right.pack(side=RIGHT)
        Label(top_right, text='新UI', font=ui_font(9, 'bold'), fg='#0A1A31',
              bg='#7DD3FC', padx=12, pady=5).pack(side=RIGHT, padx=(8, 0))
        Label(top_right, text=ShowInformation.version, font=ui_font(9, 'bold'),
              fg='#C3D4EC', bg=UI['chip'], padx=14, pady=6).pack(side=RIGHT)
        ui_nav_button(top_right, '设置',
                      lambda: app.show_frame(SetFrame)).pack(side=RIGHT, padx=(0, 8))

        hero = Frame(self, bg=UI['navy'])
        hero.pack(fill=X, padx=40, pady=(30, 20))
        Label(hero, text='请选择需要年级', font=ui_font(27, 'bold'),
              fg='#FFFFFF', bg=UI['navy']).pack(anchor='w')
        Label(hero, text='进入对应文件处理系统  ·  所有文件需与程序位于同一文件夹',
              font=ui_font(10), fg='#9DB2CE', bg=UI['navy']).pack(anchor='w', pady=(6, 0))

        card_area = Frame(self, bg=UI['navy'])
        card_area.pack(fill=BOTH, expand=True, padx=32)
        for column in range(3):
            card_area.grid_columnconfigure(column, weight=1, uniform='grade')
        card_area.grid_rowconfigure(0, weight=1)
        grades = [
            ('01', '高一', '高一年级 · 文件处理', lambda: app.show_frame(GaoYi)),
            ('02', '高二', '高二年级 · 文件处理', lambda: app.show_frame(GaoEr)),
            ('03', '高三', '高三年级 · 文件处理', lambda: app.show_frame(GaoSan)),
        ]
        for column, (number, title, subtitle, command) in enumerate(grades):
            card = ui_grade_card(card_area, number, title, subtitle, command)
            card.grid(row=0, column=column, sticky=NSEW, padx=9, pady=(0, 4))

        footer = Frame(self, bg=UI['navy'])
        footer.pack(fill=X, padx=40, pady=(18, 22))
        ui_dark_button(footer, '退出程序', app.destroy).pack(side=LEFT)
        Label(footer, text='本软件仅用于辅助完成校平台填写 · 严禁商用',
              font=ui_font(8), fg='#6F87A8', bg=UI['navy']).pack(side=RIGHT)


class GaoYi(Frame):
    def __init__(self, app, master=None):
        logger.info('进入高一处理系统')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.create_widget()
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0)

    def create_widget(self):
        messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内')
        ui_build_grade_page(self, '高一')
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

    def ask_file(self):
        logger.info('进入高一EXCEl处理子系统')
        ui_build_ask_file(self)
        logger.info(f'==高一== ask_file-输入内容{self.entry_ex.get()}')

    def address_excel(self):
        if not self.entry_ex.get().strip():
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题',
                                   parent=self.master)
            messagebox.showinfo('提示', '请输入内容', parent=self.master)  # parent=self.master 防止被主窗口覆盖
        logger.info('==高一== address_excel-address excel file（.xlsx）')
        file = str(self.entry_ex.get()).replace('\n', ' ')
        try:
            df = pd.read_excel('./' + file + '.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./{file}.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高一== address_excel-文件找不到{e}）')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高一== address_excel-权限被拒{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高一== address_excel-文件格式不对{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.error(f'==高一== address_excel-其它错误{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        wb = load_workbook(file + '.xlsx')
        logger.info(f'==高一== address_excel-读取文件{wb}')
        ws = wb.active
        # 假设表头在第3行（Excel行号3），数据从第4行开始
        # 遍历所有合并单元格
        for rng in list(ws.merged_cells.ranges):
            min_col, min_row, max_col, max_row = rng.bounds

            # 只处理竖向合并（同一列，多行）
            if min_col == max_col and max_row > min_row:
                value = ws.cell(row=min_row, column=min_col).value

                # 拆开合并
                ws.unmerge_cells(str(rng))

                # 把值填入合并区域的每一行
                for r in range(min_row, max_row + 1):
                    ws.cell(row=r, column=min_col).value = value
        wb.save(file + '.xlsx')
        logger.info('==高一== address_excel-处理合并单元格')
        df = pd.read_excel('./' + file + '.xlsx')
        logger.info(f'==高一== address_excel-读取{df}文件')
        excel_columns = df.columns[1]
        if str(excel_columns) in df.columns:
            df.columns = ["_".join(str(c) for c in col).strip() for col in df.columns]  # 拍平列名
            df.columns = df.iloc[1]
            df.drop(index=0, inplace=True)
            df.drop(index=1, inplace=True)
            df.reset_index(drop=True, inplace=True)
        df_index_lab = df[df['活动项目'] == '实践项目：日常生活劳动'].index
        df.loc[df_index_lab, '活动课程名称'] = '日常生活劳动'
        df_index_lab_service = df[df['活动项目'] == '实践项目：服务性劳动'].index
        df.loc[df_index_lab_service, '活动课程名称'] = '服务性劳动'
        df_index_lab_produce = df[df['活动项目'] == '实践项目：生产劳动'].index
        df.loc[df_index_lab_produce, '活动课程名称'] = '生产劳动'
        need = []
        list_1 = ShowInformation.GaoYi
        for i in df['填写年段']:
            if i in list_1:
                need.append(i)
        num = len(need)
        df['填写年段'] = (df['填写年段'].str.contains(ShowInformation.GaoYi_str, na=False))
        # xx.str.contains('内容', na = False),筛选要的值
        drop_index = df[df['填写年段'] == 0].index  # 筛选对应值的索引值
        df.drop(drop_index, axis=0, inplace=True)
        df.drop(labels=['维度', '承担角色', '活动地点', '次数', '活动课时/小时'], axis=1, inplace=True)
        df.rename(columns={'活动课程名称': 'activities'}, inplace=True)

        df['content'] = ' '
        activity = []
        for i in df['activities']:
            activity.append(i)
        simpledialog.askstring("信息", '请复制下面文本:', initialvalue='请分别生成关于' + str(activity) + '的感悟200字')
        logger.info(f'==高一== address_excel-复制内容{str(activity)}')
        df.to_excel('./需要的材料.xlsx', index=False)
        logger.info('==高一== address_excel-生成文件{需要的材料.xlsx}')
        messagebox.showinfo('集成处理系统-Excel处理子系统', '复制所有文本后，可同时按住win+v键查看复制内容')
        messagebox.showinfo('集成处理系统-Excel处理子系统', '你需要填写' + str(num) + '个校平台\n仅供参考')
        logger.info('生成需要的材料.xlsx，共 %d 条，需填 %d 个校平台\n数据参考', len(df), num)
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info('==高一== address_excel-open excel file')

    def ask_docx(self):
        logger.info('==高一== ask_docx-进入word处理子系统')
        ui_build_ask_docx(self)

    def open_excel(self):
        logger.info('==高一== ask_docx-点击-否-')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info('==高一== ask_docx-open excel')

    def ask_excel(self):
        logger.info('==高一== ask_excel-进入excel处理子系统')
        ui_build_ask_excel(self)

    def time_excel(self):
        logger.info(f'==高一== time_excel-开始处理excel文件')
        file_excel = self.entry_ask.get()
        try:
            df = pd.read_excel('./' + file_excel + '.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./{file_excel}.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高一== time_excel-excel文件找不到--报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高一== time_excel-读取 Excel 权限被拒 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高一== time_excel-读取 Excel 文件格式不对 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.error(f'==高一== time_excel-读取 Excel 未知异常 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        excel_columns = df.columns[1]
        if str(excel_columns) in df.columns:
            df.columns = ["_".join(str(c) for c in col).strip() for col in df.columns]  # 拍平列名
            df.columns = df.iloc[1]
            df.drop(index=0, inplace=True)
            df.drop(index=1, inplace=True)
            df.reset_index(drop=True, inplace=True)
        df.drop(labels=['序号', '活动起止', '维度', '承担角色', '活动课程名称', '活动地点'], axis=1, inplace=True)
        df['填写年段'] = (df['填写年段'].str.contains(ShowInformation.GaoYi_str, na=False))
        # xx.str.contains('内容', na = False),筛选要的值
        drop_index = df[df['填写年段'] == 0].index  # 筛选对应值的索引值
        df.drop(drop_index, axis=0, inplace=True)
        df['填写年段'] = df['填写年段'].fillna('').astype(str)
        df['活动项目'] = df['活动项目'].fillna('').astype(str)
        project_list = {'主题班会': '主题班会', '集体活动': '集体活动',
                        '实践项目：日常生活劳动': '日常生活劳动', '爱党爱国教育': '爱党爱国教育',
                        '党团活动': '党团活动',
                        '实践项目：服务性劳动': '服务性劳动', '实践项目：生产劳动': '生产劳动'}
        results = {}
        time_hour = []

        for kw, label in project_list.items():
            mask = (df['活动项目'].str.contains(kw, na=False))
            drop_index_project = df[mask == 1].index
            results[label] = df.loc[drop_index_project, '活动课时/小时'].sum()
        for label, total in results.items():
            if not total:
                time_hour.append(f'{label}：本次无填写')
            else:
                time_hour.append(f'{label}：{total}小时')
        messagebox.showinfo('集成处理系统-Excel处理子系统',
                            '\n'.join(time_hour) + '\n仅供参考',
                            parent=self.master)
        logger.info(f'==高一== time_excel-{time_hour}')
        messagebox.showinfo('提示', '日常生活劳动填写过可以忽视')

    def address_docx(self):
        logger.info('==高一== ask_docx-点击-是-')
        logger.info(f'==高一== address_docx-star address docx file')
        try:
            df = pd.read_excel('./需要的材料.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./需要的材料.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高一== address_docx-读取 Excel 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高一== address_docx-读取 Excel 异常 =权限被拒= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高一== address_docx-读取 Excel 异常 =文件格式不对= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.error(f'==高一== address_docx-读取 Excel 异常 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        try:
            doc = Document('./集成处理系统/材料.docx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./集成处理系统/材料.docx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高一== address_docx-读取 word 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高一== address_docx-读取 word 异常 =权限被拒= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .doc，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高一== address_docx-读取 docx 异常 =文件格式不对= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.error(f'==高一== address_docx-读取 word 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        pd.set_option('display.max_columns', 5)
        pd.set_option('display.max_rows', 50)
        df.drop(labels='填写年段', axis=1, inplace=True)
        drop_index = df[df['活动起止'] == '注意：其他个性项目，如有填写，班主任需要审核。'].index
        df.drop(drop_index, axis=0, inplace=True)
        df.rename(columns={'活动起止': 'time', '活动项目': 'project', 'activities': 'activity', 'content': 'content'},
                  inplace=True)
        df['activity'] = df['activity'].str.replace('\n', ' ', regex=False)
        df['time'] = df['time'].astype(str)
        # print(df)
        for i in range(len(df)):
            doc = Document('./集成处理系统/材料.docx')
            all_paragraphs = doc.paragraphs
            for j in df.columns:
                for paragraph in all_paragraphs:
                    for run in paragraph.runs:
                        run_text = run.text.replace(j, str(df.loc[i, j]))
                        run.text = run_text
            doc.save(f'./{str(df.loc[i, "time"]) + str(df.loc[i, "activity"])}.docx')
            logger.info(f'==高一== address_docx- 生成word文件，文件个数%d', len(df))
        messagebox.showinfo('集成处理系统-Word处理子系统', '文档已生成请勿重复点击', parent=self.master)

        folder_path = os.getcwd()  # 换成你的路径
        # 跨平台写法（自动识别系统）
        if os.name == 'nt':  # Windows
            subprocess.run(['explorer', folder_path])
        elif os.name == 'posix':  # Mac 或 Linux
            # Mac 用 open，Linux 用 xdg-open
            subprocess.run(['open' if os.uname().sysname == 'Darwin' else 'xdg-open', folder_path])
        logger.info(f'==高一== address_docx-打开文件夹')


class GaoEr(Frame):
    def __init__(self, app, master=None):
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.create_widget()
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0)

    def create_widget(self):
        messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内')
        ui_build_grade_page(self, '高二')
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

    def ask_file(self):
        logger.info('进入高二excel处理子系统')
        ui_build_ask_file(self)
        logger.info(f'==高二== ask_file-输入内容{self.entry_ex.get()}')

    def address_excel(self):
        if not self.entry_ex.get().strip():
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题',
                                   parent=self.master)
            messagebox.showinfo('提示', '请输入内容', parent=self.master)  # parent=self.master 防止被主窗口覆盖
        logger.info('==高二== address_excel-address excel file（.xlsx）')
        file = str(self.entry_ex.get()).replace('\n', ' ')
        try:
            df = pd.read_excel('./' + file + '.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./{file}.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高二== address_excel-文件找不到{e}）')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高二== address_excel-权限被拒{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高二== address_excel-文件格式不对{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.error(f'==高二== address_excel-其它错误{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        wb = load_workbook(file + '.xlsx')
        logger.info(f'==高二= address_excel-读取文件{wb}')
        ws = wb.active
        # 假设表头在第3行（Excel行号3），数据从第4行开始
        # 遍历所有合并单元格
        for rng in list(ws.merged_cells.ranges):
            min_col, min_row, max_col, max_row = rng.bounds

            # 只处理竖向合并（同一列，多行）
            if min_col == max_col and max_row > min_row:
                value = ws.cell(row=min_row, column=min_col).value

                # 拆开合并
                ws.unmerge_cells(str(rng))

                # 把值填入合并区域的每一行
                for r in range(min_row, max_row + 1):
                    ws.cell(row=r, column=min_col).value = value
        wb.save(file + '.xlsx')
        df = pd.read_excel('./' + file + '.xlsx')
        logger.info(f'==高二= address_excel-读取文件{df}')
        excel_columns = df.columns[1]
        if str(excel_columns) in df.columns:
            df.columns = ["_".join(str(c) for c in col).strip() for col in df.columns]  # 拍平列名
            df.columns = df.iloc[1]
            df.drop(index=0, inplace=True)
            df.drop(index=1, inplace=True)
            df.reset_index(drop=True, inplace=True)
        df_index_lab = df[df['活动项目'] == '实践项目：日常生活劳动'].index
        df.loc[df_index_lab, '活动课程名称'] = '日常生活劳动'
        df_index_lab_service = df[df['活动项目'] == '实践项目：服务性劳动'].index
        df.loc[df_index_lab_service, '活动课程名称'] = '服务性劳动'
        df_index_lab_produce = df[df['活动项目'] == '实践项目：生产劳动'].index
        df.loc[df_index_lab_produce, '活动课程名称'] = '生产劳动'
        need = []
        list_1 = ShowInformation.GaoEr
        for i in df['填写年段']:
            if i in list_1:
                need.append(i)
        num = len(need)
        df['填写年段'] = (df['填写年段'].str.contains(ShowInformation.GaoEr_str, na=False))
        # xx.str.contains('内容', na = False),筛选要的值
        drop_index = df[df['填写年段'] == 0].index  # 筛选对应值的索引值
        df.drop(drop_index, axis=0, inplace=True)
        df.drop(labels=['维度', '承担角色', '活动地点', '次数', '活动课时/小时'], axis=1, inplace=True)
        df.rename(columns={'活动课程名称': 'activities'}, inplace=True)

        df['content'] = ' '
        activity = []
        for i in df['activities']:
            activity.append(i)
        simpledialog.askstring("信息", '请复制下面文本:', initialvalue='请分别生成关于' + str(activity) + '的感悟200字')
        logger.info(f'==高二= address_excel-复制内容{str(activity)}')
        df.to_excel('./需要的材料.xlsx', index=False)
        logger.info(f'==高二= address_excel-生成文件[需要的材料.xlsx]')
        messagebox.showinfo('集成处理系统-Excel处理子系统', '复制所有文本后，可同时按住win+v键查看复制内容')
        messagebox.showinfo('集成处理系统-Excel处理子系统', '你需要填写' + str(num) + '个校平台\n仅供参考')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info(f'==高二= address_excel-open excel file')

    def ask_docx(self):
        logger.info(f'==高二= ask_docx-进入word处理子系统')
        ui_build_ask_docx(self)

    def open_excel(self):
        logger.info(f'==高二= ask_docx-选择-否-')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info(f'==高二= open_excel- open excel file')

    def ask_excel(self):
        logger.info(f'==高二= ask_excel-进入excel处理子系统')
        ui_build_ask_excel(self)
        logger.info(f'==高二= ask_excel-输入内容{self.entry_ask.get()}')

    def time_excel(self):
        logger.info(f'==高二== time_excel-开始处理excel文件')
        file_excel = self.entry_ask.get()
        try:
            df = pd.read_excel('./' + file_excel + '.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./{file_excel}.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高二== time_excel-excel文件找不到--报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高二== time_excel-读取 Excel 权限被拒 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高二== time_excel-读取 Excel 文件格式不对 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.exception(f'==高er== time_excel-读取 Excel 未知异常 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        excel_columns = df.columns[1]
        if str(excel_columns) in df.columns:
            df.columns = ["_".join(str(c) for c in col).strip() for col in df.columns]  # 拍平列名
            df.columns = df.iloc[1]
            df.drop(index=0, inplace=True)
            df.drop(index=1, inplace=True)
            df.reset_index(drop=True, inplace=True)
        df.drop(labels=['序号', '活动起止', '维度', '承担角色', '活动课程名称', '活动地点'], axis=1, inplace=True)
        df['填写年段'] = (df['填写年段'].str.contains(ShowInformation.GaoEr_str, na=False))
        # xx.str.contains('内容', na = False),筛选要的值
        drop_index = df[df['填写年段'] == 0].index  # 筛选对应值的索引值
        df.drop(drop_index, axis=0, inplace=True)
        df['填写年段'] = df['填写年段'].fillna('').astype(str)
        df['活动项目'] = df['活动项目'].fillna('').astype(str)
        project_list = {'主题班会': '主题班会', '集体活动': '集体活动',
                        '实践项目：日常生活劳动': '日常生活劳动', '爱党爱国教育': '爱党爱国教育',
                        '党团活动': '党团活动',
                        '实践项目：服务性劳动': '服务性劳动', '实践项目：生产劳动': '生产劳动'}
        results = {}
        time_hour = []

        for kw, label in project_list.items():
            mask = (df['活动项目'].str.contains(kw, na=False))
            drop_index_project = df[mask == 1].index
            results[label] = df.loc[drop_index_project, '活动课时/小时'].sum()
        for label, total in results.items():
            if not total:
                time_hour.append(f'{label}：本次无填写')
            else:
                time_hour.append(f'{label}：{total}小时')
        messagebox.showinfo('集成处理系统-Excel处理子系统',
                            '\n'.join(time_hour) + '\n仅供参考',
                            parent=self.master)
        logger.info(f'==高二== time_excel-查询时间结果{time_hour}')
        messagebox.showinfo('提示', '日常生活劳动填写过可以忽视')

    def address_docx(self):
        logger.info('==高二== ask_docx-点击-是-')
        logger.exception(f'==高二== address_docx-star address docx file')
        try:
            df = pd.read_excel('./需要的材料.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./需要的材料.xlsx')}\n" + f"   系统报错：{e}")
            logger.exception(f'==高二== address_docx-读取 Excel 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.exception(f'==高二== address_docx-读取 Excel 异常 =权限被拒= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.exception(f'==高二== address_docx-读取 Excel 异常 =文件格式不对= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.exception(f'==高二== address_docx-读取 Excel 异常 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        try:
            doc = Document('./集成处理系统/材料.docx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./集成处理系统/材料.docx')}\n" + f"   系统报错：{e}")
            logger.exception(f'==高二== address_docx-读取 word 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.exception(f'==高二== address_docx-读取 word 异常 =权限被拒= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .doc，或已损坏）\n" + f"   报错：{e}")
            logger.exception(f'==高二== address_docx-读取 docx 异常 =文件格式不对= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.exception(f'==高二== address_docx-读取 word 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        pd.set_option('display.max_columns', 5)
        pd.set_option('display.max_rows', 50)
        df.drop(labels='填写年段', axis=1, inplace=True)
        drop_index = df[df['活动起止'] == '注意：其他个性项目，如有填写，班主任需要审核。'].index
        df.drop(drop_index, axis=0, inplace=True)
        df.rename(columns={'活动起止': 'time', '活动项目': 'project', 'activities': 'activity', 'content': 'content'},
                  inplace=True)
        df['activity'] = df['activity'].str.replace('\n', ' ', regex=False)
        df['time'] = df['time'].astype(str)
        # print(df)
        for i in range(len(df)):
            doc = Document('./集成处理系统/材料.docx')
            all_paragraphs = doc.paragraphs
            for j in df.columns:
                for paragraph in all_paragraphs:
                    for run in paragraph.runs:
                        run_text = run.text.replace(j, str(df.loc[i, j]))
                        run.text = run_text
            doc.save(f'./{str(df.loc[i, "time"]) + str(df.loc[i, "activity"])}.docx')
            logger.info('==高二== address_docx-生成word文件%d个', len(df))
        messagebox.showinfo('集成处理系统-Word处理子系统', '文档已生成请勿重复点击', parent=self.master)

        folder_path = os.getcwd()  # 换成你的路径
        # 跨平台写法（自动识别系统）
        if os.name == 'nt':  # Windows
            subprocess.run(['explorer', folder_path])
        elif os.name == 'posix':  # Mac 或 Linux
            # Mac 用 open，Linux 用 xdg-open
            subprocess.run(['open' if os.uname().sysname == 'Darwin' else 'xdg-open', folder_path])
        logger.info('==高二== address_docx- 打开文件夹')


class GaoSan(Frame):
    def __init__(self, app, master=None):
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.create_widget()
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0)

    def create_widget(self):
        messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内')
        ui_build_grade_page(self, '高三')
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

    def ask_file(self):
        logger.info('==高三== ask_file-进入excel处理子系统')
        ui_build_ask_file(self)
        logger.info(f'==高三== ask_file-输入内容{self.entry_ex.get()}')

    def address_excel(self):
        if not self.entry_ex.get().strip():
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题',
                                   parent=self.master)
            messagebox.showinfo('提示', '请输入内容', parent=self.master)  # parent=self.master 防止被主窗口覆盖
        logger.info('==高三== address_excel-address excel file（.xlsx）')
        file = str(self.entry_ex.get()).replace('\n', ' ')
        try:
            df = pd.read_excel('./' + file + '.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./{file}.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高三== address_excel-文件找不到{e}）')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高三== address_excel-权限被拒{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高三== address_excel-文件格式不对{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.error(f'==高三== address_excel-其它错误{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        wb = load_workbook(file + '.xlsx')
        logger.info(f'==高三== address_excel-读取文件{wb}')
        ws = wb.active
        # 假设表头在第3行（Excel行号3），数据从第4行开始
        # 遍历所有合并单元格
        for rng in list(ws.merged_cells.ranges):
            min_col, min_row, max_col, max_row = rng.bounds

            # 只处理竖向合并（同一列，多行）
            if min_col == max_col and max_row > min_row:
                value = ws.cell(row=min_row, column=min_col).value

                # 拆开合并
                ws.unmerge_cells(str(rng))

                # 把值填入合并区域的每一行
                for r in range(min_row, max_row + 1):
                    ws.cell(row=r, column=min_col).value = value
        wb.save(file + '.xlsx')
        df = pd.read_excel('./' + file + '.xlsx')
        excel_columns = df.columns[1]
        if str(excel_columns) in df.columns:
            df.columns = ["_".join(str(c) for c in col).strip() for col in df.columns]  # 拍平列名
            df.columns = df.iloc[1]
            df.drop(index=0, inplace=True)
            df.drop(index=1, inplace=True)
            df.reset_index(drop=True, inplace=True)
        df_index_lab = df[df['活动项目'] == '实践项目：日常生活劳动'].index
        df.loc[df_index_lab, '活动课程名称'] = '日常生活劳动'
        df_index_lab_service = df[df['活动项目'] == '实践项目：服务性劳动'].index
        df.loc[df_index_lab_service, '活动课程名称'] = '服务性劳动'
        df_index_lab_produce = df[df['活动项目'] == '实践项目：生产劳动'].index
        df.loc[df_index_lab_produce, '活动课程名称'] = '生产劳动'
        need = []
        list_1 = ShowInformation.GaoSan
        for i in df['填写年段']:
            if i in list_1:
                need.append(i)
        num = len(need)
        df['填写年段'] = (df['填写年段'].str.contains(ShowInformation.GaoSan_str, na=False))
        # xx.str.contains('内容', na = False),筛选要的值
        drop_index = df[df['填写年段'] == 0].index  # 筛选对应值的索引值
        df.drop(drop_index, axis=0, inplace=True)
        df.drop(labels=['维度', '承担角色', '活动地点', '次数', '活动课时/小时'], axis=1, inplace=True)
        df.rename(columns={'活动课程名称': 'activities'}, inplace=True)

        df['content'] = ' '
        activity = []
        for i in df['activities']:
            activity.append(i)
        simpledialog.askstring("信息", '请复制下面文本:', initialvalue='请分别生成关于' + str(activity) + '的感悟200字')
        logger.info(f'==高三== adddress_excel-复制内容{str(activity)}')
        df.to_excel('./需要的材料.xlsx', index=False)
        logger.info('==高三== address_excel-生成文件[需要的材料.xlsx]')
        messagebox.showinfo('集成处理系统-Excel处理子系统', '复制所有文本后，可同时按住win+v键查看复制内容')
        messagebox.showinfo('集成处理系统-Excel处理子系统', '你需要填写' + str(num) + '个校平台\n仅供参考')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info('==高三== address_excel-open excel file ')

    def ask_docx(self):
        logger.info('==高三== ask_docx-进入word处理子系统')
        ui_build_ask_docx(self)

    def open_excel(self):
        logger.info('==高三== ask_docx-选择-否-')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info('==高三== open_excel-open excel file')

    def ask_excel(self):
        logger.info('==高三== ask_excel-进入excel处理子系统')
        ui_build_ask_excel(self)
        logger.info(f'==高三== ask_excel-输入内容{self.entry_ask.get()}')

    def time_excel(self):
        logger.info(f'==高三== time_excel-开始处理excel文件')
        file_excel = self.entry_ask.get()
        try:
            df = pd.read_excel('./' + file_excel + '.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./{file_excel}.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高三== time_excel-excel文件找不到--报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高三== time_excel-读取 Excel 权限被拒 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高三== time_excel-读取 Excel 文件格式不对 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.exception(f'==高三== time_excel-读取 Excel 未知异常 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        excel_columns = df.columns[1]
        if str(excel_columns) in df.columns:
            df.columns = ["_".join(str(c) for c in col).strip() for col in df.columns]  # 拍平列名
            df.columns = df.iloc[1]
            df.drop(index=0, inplace=True)
            df.drop(index=1, inplace=True)
            df.reset_index(drop=True, inplace=True)
        df.drop(labels=['序号', '活动起止', '维度', '承担角色', '活动课程名称', '活动地点'], axis=1, inplace=True)
        df['填写年段'] = (df['填写年段'].str.contains(ShowInformation.GaoSan_str, na=False))
        # xx.str.contains('内容', na = False),筛选要的值
        drop_index = df[df['填写年段'] == 0].index  # 筛选对应值的索引值
        df.drop(drop_index, axis=0, inplace=True)
        df['填写年段'] = df['填写年段'].fillna('').astype(str)
        df['活动项目'] = df['活动项目'].fillna('').astype(str)
        project_list = {'主题班会': '主题班会', '集体活动': '集体活动',
                        '实践项目：日常生活劳动': '日常生活劳动', '爱党爱国教育': '爱党爱国教育',
                        '党团活动': '党团活动',
                        '实践项目：服务性劳动': '服务性劳动', '实践项目：生产劳动': '生产劳动'}
        results = {}
        time_hour = []

        for kw, label in project_list.items():
            mask = (df['活动项目'].str.contains(kw, na=False))
            drop_index_project = df[mask == 1].index
            results[label] = df.loc[drop_index_project, '活动课时/小时'].sum()
        for label, total in results.items():
            if not total:
                time_hour.append(f'{label}：本次无填写')
            else:
                time_hour.append(f'{label}：{total}小时')
        messagebox.showinfo('集成处理系统-Excel处理子系统',
                            '\n'.join(time_hour) + '\n仅供参考',
                            parent=self.master)
        logger.info(f'==高三== time_excel-查询时间{time_hour}')
        messagebox.showinfo('提示', '日常生活劳动填写过可以忽视')

    def address_docx(self):
        logger.info('==高三== ask_docx-点击-是-')
        logger.info(f'==高三== address_docx-star address docx file')
        try:
            df = pd.read_excel('./需要的材料.xlsx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./需要的材料.xlsx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高三== address_docx-读取 Excel 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高三== address_docx-读取 Excel 异常 =权限被拒= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .xlsx，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高三== address_docx-读取 Excel 异常 =文件格式不对= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.exception(f'==高三== address_docx-读取 Excel 异常 --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        try:
            doc = Document('./集成处理系统/材料.docx')
        except FileNotFoundError as e:
            messagebox.showwarning('提醒', f"❌ 错误类型：文件找不到\n" + f"   当前程序运行目录是：{os.getcwd()}\n"
                                   + f"   尝试读取的完整路径：{os.path.abspath(f'./集成处理系统/材料.docx')}\n" + f"   系统报错：{e}")
            logger.error(f'==高三== address_docx-读取 word 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except PermissionError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：权限被拒绝（文件可能被其他软件打开锁定了）\n" + f"   报错：{e}")
            logger.error(f'==高三== address_docx-读取 word 异常 =权限被拒= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except ValueError as e:
            messagebox.showwarning('提醒',
                                   f"❌ 错误类型：文件格式不对（可能不是真正的 .doc，或已损坏）\n" + f"   报错：{e}")
            logger.error(f'==高三== address_docx-读取 docx 异常 =文件格式不对= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        except Exception as e:
            messagebox.showwarning('提醒', f"❌ 其他未知错误：{type(e).__name__}, 内容：{e}")
            logger.exception(f'==高三== address_docx-读取 word 异常 =文件找不到= --报错{e}')
            messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内\n并且文件名输入没有问题')
            return
        pd.set_option('display.max_columns', 5)
        pd.set_option('display.max_rows', 50)
        df.drop(labels='填写年段', axis=1, inplace=True)
        drop_index = df[df['活动起止'] == '注意：其他个性项目，如有填写，班主任需要审核。'].index
        df.drop(drop_index, axis=0, inplace=True)
        df.rename(columns={'活动起止': 'time', '活动项目': 'project', 'activities': 'activity', 'content': 'content'},
                  inplace=True)
        df['activity'] = df['activity'].str.replace('\n', ' ', regex=False)
        df['time'] = df['time'].astype(str)
        # print(df)
        for i in range(len(df)):
            doc = Document('./集成处理系统/材料.docx')
            all_paragraphs = doc.paragraphs
            for j in df.columns:
                for paragraph in all_paragraphs:
                    for run in paragraph.runs:
                        run_text = run.text.replace(j, str(df.loc[i, j]))
                        run.text = run_text
            doc.save(f'./{str(df.loc[i, "time"]) + str(df.loc[i, "activity"])}.docx')
            logger.info('==高三== address_docx-生成word文件%d个', len(df))
        messagebox.showinfo('集成处理系统-Word处理子系统', '文档已生成请勿重复点击', parent=self.master)

        folder_path = os.getcwd()  # 换成你的路径
        # 跨平台写法（自动识别系统）
        if os.name == 'nt':  # Windows
            subprocess.run(['explorer', folder_path])
        elif os.name == 'posix':  # Mac 或 Linux
            # Mac 用 open，Linux 用 xdg-open
            subprocess.run(['open' if os.uname().sysname == 'Darwin' else 'xdg-open', folder_path])
        logger.info('==高三== address_docx-打开文件夹')


class App(Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_NAME)
        self.configure(bg=UI['bg'])
        ui_apply_icon(self, ShowInformation.ICO)
        self.withdraw()
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        self.geometry('%dx%d+%d+%d' % (WIN_W, WIN_H,
                                       max(0, (screen_w - WIN_W) // 2),
                                       max(0, (screen_h - WIN_H) // 2 - 20)))
        self.minsize(900, 600)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)
        # 容器
        self.container = Frame(self, bg=UI['bg'])
        self.container.grid(row=0, column=0, sticky=NSEW)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)
        self.current_frame = None
        self.show_frame(HomeFrame)

    def show_frame(self, frame_class):
        """销毁当前界面，创建并显示新的界面"""
        if self.current_frame is not None:
            self.current_frame.destroy()
            # 注意：把 app 自己传进去，子界面才能回调 show_frame
        self.current_frame = frame_class(self, self.container)
        self.current_frame.grid(row=0, column=0, sticky=NSEW)


class SetFrame(Frame):
    def __init__(self, app, master):
        logger.info('setframe-进入设置界面')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.configure(bg=UI['bg'])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        ui_page_header(self, '设置', 'SETTINGS')

        panel = Frame(self, bg=UI['bg'])
        panel.grid(row=1, column=0, sticky=NSEW, padx=120, pady=(24, 0))
        panel.grid_columnconfigure(0, weight=1)

        self.label_title = Label(panel, text='系统设置', font=ui_font(20, 'bold'),
                                 fg=UI['ink'], bg=UI['bg'])
        self.label_title.grid(row=0, column=0, sticky=W)
        Label(panel, text='管理界面外观、版本信息与帮助入口', font=ui_font(9),
              fg=UI['sub'], bg=UI['bg']).grid(row=1, column=0, sticky=W, pady=(3, 14))

        items = [
            ('背景设置', '修改主界面背景颜色与透明度', SetColor, 'color_btn'),
            ('版本信息', '查看当前版本、开发者与机器 uuid', VersionInformation, 'version_btn'),
            ('问题上报', '联系开发者反馈使用中遇到的问题', AskQuestion, 'system_btn_question'),
            ('软件说明', '阅读完整功能说明与使用注意事项', AppExplain, 'app_explain'),
            ('更新', '通过官网或 GitHub 获取最新版本', ApplicationUpdate, 'app_update'),
        ]
        for index, (title, desc, target, attr) in enumerate(items):
            card = ui_setting_card(panel, title, desc,
                                   lambda target=target: app.show_frame(target))
            card.grid(row=index + 2, column=0, sticky=EW, pady=(0, 8))
            setattr(self, attr, card)

        self.return_button = ui_button(self, '返回主菜单',
                                       lambda: app.show_frame(HomeFrame),
                                       kind='ghost', font_size=10)
        self.return_button.grid(row=2, column=0, pady=(8, 18))


class SetColor(Frame):
    def __init__(self, app, master):
        logger.info('set color-进入背景设置')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.configure(bg=UI['bg'])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        ui_page_header(self, '背景设置', 'APPEARANCE')

        panel = Frame(self, bg=UI['bg'])
        panel.grid(row=1, column=0, sticky=NSEW, padx=190, pady=(30, 40))
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(0, weight=1)

        card = Frame(panel, bg=UI['surface'], bd=0,
                     highlightbackground=UI['line'], highlightthickness=1)
        card.grid(row=0, column=0, sticky=EW)
        card.grid_columnconfigure(1, weight=1)

        self.set_color = Label(card, text='颜色设置', font=ui_font(14, 'bold'),
                               fg=UI['ink'], bg=UI['surface'])
        self.set_color.grid(row=0, column=0, columnspan=3, sticky=W,
                            padx=18, pady=(16, 12))

        self.bg_label = Label(card, text='设置主界面背景颜色', font=ui_font(9),
                              fg=UI['sub'], bg=UI['surface'])
        self.bg_label.grid(row=1, column=0, sticky=W, padx=18, pady=10)

        self.bg_btn_color = ui_button(card, '选择颜色', self.change_color,
                                      kind='secondary', font_size=9)
        self.bg_btn_color.grid(row=1, column=1, sticky=EW, padx=10, pady=10)

        self.bg_btn_reset = ui_button(card, '重置', self.reset_color,
                                      kind='secondary', font_size=9)
        self.bg_btn_reset.grid(row=1, column=2, sticky=E, padx=(6, 18), pady=10)

        self.bg_label_1 = Label(card, text='设置主界面背景透明度（0.3 → 1.0，透明 → 不透明）',
                                font=ui_font(9), fg=UI['sub'], bg=UI['surface'])
        self.bg_label_1.grid(row=2, column=0, columnspan=3, sticky=W,
                             padx=18, pady=(8, 0))

        # 下限设为 0.3，避免把窗口调到几乎不可见后无法再操作
        self.scale = Scale(card, from_=0.3, to=1.0, resolution=0.05,
                           orient=HORIZONTAL, length=10,
                           command=self.change_bg_alpha, bg=UI['surface'],
                           fg=UI['ink'], troughcolor=UI['line'],
                           activebackground=UI['accent'], highlightthickness=0,
                           bd=0, relief='flat', sliderrelief='raised',
                           sliderlength=22, width=8, showvalue=0,
                           font=ui_font(8))
        self.scale.set(1.0)
        self.scale.grid(row=3, column=0, columnspan=3, sticky=EW,
                        padx=18, pady=(8, 18))

        self.return_button = ui_button(card, '返回上一级',
                                       lambda: app.show_frame(SetFrame),
                                       kind='primary', font_size=10)
        self.return_button.grid(row=4, column=0, columnspan=3, sticky=EW,
                                padx=18, pady=(0, 18))

    def change_color(self):
        logger.info('修改颜色')
        picked = askcolor(color=UI['bg'], title='选择主界面背景色')
        if not picked or not picked[1]:
            logger.info('取消选择颜色')
            return
        self.color = picked
        self.config(bg=self.color[1])

    def change_bg_alpha(self, value):
        logger.info('更改程序透明度')
        try:
            self.app.attributes('-alpha', max(0.3, float(value)))
        except (TclError, ValueError):
            pass

    def reset_color(self):
        logger.info('重置颜色')
        self.config(bg=UI['bg'])
        try:
            self.app.attributes('-alpha', 1.0)
        except TclError:
            pass


class AskQuestion(Frame):
    def __init__(self, app, master):
        logger.info('进入询问界面')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.configure(bg=UI['bg'])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        ui_page_header(self, '问题上报', 'FEEDBACK')

        panel = Frame(self, bg=UI['bg'])
        panel.grid(row=1, column=0, sticky=NSEW, padx=190, pady=(30, 40))
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(0, weight=1)

        card = Frame(panel, bg=UI['surface'], bd=0,
                     highlightbackground=UI['line'], highlightthickness=1)
        card.grid(row=0, column=0, sticky=EW)
        Label(card, text='遇到问题？', font=ui_font(18, 'bold'), fg=UI['ink'],
              bg=UI['surface']).pack(anchor='w', padx=20, pady=(20, 4))
        Label(card, text='如运行中任何有问题/BUG可联系开发者', font=ui_font(9),
              fg=UI['sub'], bg=UI['surface']).pack(anchor='w', padx=20)
        Label(card, text='gyqx-33@qq.com', font=ui_font(16, 'bold'),
              fg=UI['accent'], bg=UI['surface']).pack(anchor='w', padx=20, pady=(8, 4))
        Label(card, text='建议附上报错截图与操作步骤，方便快速定位问题。',
              font=ui_font(8), fg=UI['muted'], bg=UI['surface'],
              justify='left').pack(anchor='w', padx=20)
        self.return_button = ui_button(card, '返回上一级',
                                       lambda: app.show_frame(SetFrame),
                                       kind='secondary', font_size=9)
        self.return_button.pack(fill=X, padx=20, pady=(18, 20))


class VersionInformation(Frame):
    def __init__(self, app, master):
        logger.info('查看版本')
        super().__init__(master)
        self.app = app
        self.version_set = ShowInformation.version_set
        self.configure(bg=UI['bg'])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        ui_page_header(self, '版本信息', 'VERSION & DEVICE')

        panel = Frame(self, bg=UI['bg'])
        panel.grid(row=1, column=0, sticky=NSEW, padx=170, pady=(30, 40))
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(0, weight=1)

        card = Frame(panel, bg=UI['surface'], bd=0,
                     highlightbackground=UI['line'], highlightthickness=1)
        card.grid(row=0, column=0, sticky=EW)
        card.grid_columnconfigure(1, weight=1)

        Label(card, text='本机信息', font=ui_font(14, 'bold'), fg=UI['ink'],
              bg=UI['surface']).grid(row=0, column=0, columnspan=2, sticky=W,
                                     padx=20, pady=(16, 14))

        self.vision_label = Label(card, text='版本', font=ui_font(10),
                                  fg=UI['sub'], bg=UI['surface'])
        self.vision_label.grid(row=1, column=0, sticky=W, padx=20, pady=7)

        self.vision_label_1 = Label(card, text=self.version_set,
                                    font=ui_font(11, 'bold'), fg=UI['ink'],
                                    bg=UI['surface'])
        self.vision_label_1.grid(row=1, column=1, sticky=W, padx=(0, 20), pady=7)

        self.vision_label_2 = Label(card, text='开发者', font=ui_font(10),
                                    fg=UI['sub'], bg=UI['surface'])
        self.vision_label_2.grid(row=2, column=0, sticky=W, padx=20, pady=7)

        self.vision_label_3 = Label(card, text='By-Sinc_33',
                                    font=ui_font(11, 'bold'), fg=UI['ink'],
                                    bg=UI['surface'])
        self.vision_label_3.grid(row=2, column=1, sticky=W, padx=(0, 20), pady=7)

        self.uuid = Label(card, text='uuid', font=ui_font(10), fg=UI['sub'],
                          bg=UI['surface'])
        self.uuid.grid(row=3, column=0, sticky=W, padx=20, pady=7)

        self.uuid_label = Label(card, text=ShowInformation.uuid, font=ui_font(9),
                                fg=UI['ink'], bg=UI['surface'], wraplength=430,
                                justify='left')
        self.uuid_label.grid(row=3, column=1, sticky=W, padx=(0, 20), pady=7)

        self.return_button = ui_button(card, '返回上一级',
                                       lambda: app.show_frame(SetFrame),
                                       kind='primary', font_size=9)
        self.return_button.grid(row=4, column=0, columnspan=2, sticky=EW,
                                padx=20, pady=(14, 20))


class AppExplain(Frame):
    def __init__(self, app, master):
        super().__init__(master)
        logger.info('进入程序说明')
        self.app = app
        self.configure(bg=UI['bg'])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        ui_page_header(self, '软件说明', 'USER MANUAL')

        body = Frame(self, bg=UI['bg'])
        body.grid(row=1, column=0, sticky=NSEW, padx=26, pady=18)
        body.grid_rowconfigure(0, weight=1)
        body.grid_columnconfigure(0, weight=1)

        text_area = scrolledtext.ScrolledText(
            body, wrap='word', font=ui_font(10), bg=UI['surface'],
            fg=UI['ink'], relief='flat', bd=0, padx=16, pady=14,
            highlightthickness=1, highlightbackground=UI['line'],
            insertbackground=UI['accent'])
        text_area.grid(row=0, column=0, sticky=NSEW)
        try:
            text_area.vbar.configure(bg=UI['soft'], troughcolor=UI['soft'],
                                     activebackground=UI['line'], bd=0,
                                     highlightthickness=0)
        except (AttributeError, TclError):
            pass
        # 从文件中读取
        try:
            with open('./集成处理系统/manual.txt', 'r', encoding='utf-8') as f:
                content = f.read()
        except FileNotFoundError:
            content = '说明文件 manual.txt 未找到，请检查。'
        text_area.insert('1.0', content)
        text_area.config(state='disabled')

        Button(self, text='返回上一级', width=12,
               command=lambda: app.show_frame(SetFrame),
               relief='flat', bd=0, highlightthickness=0,
               bg=UI['accent'], fg='#FFFFFF', activebackground=UI['accent_dark'],
               activeforeground='#FFFFFF', font=ui_font(9, 'bold'),
               cursor='hand2', padx=12, pady=8).grid(row=2, column=0,
                                                     pady=(0, 16))


class ApplicationUpdate(Frame):
    def __init__(self, app, master):
        super().__init__(master)
        logger.info('进入设置-更新')
        self.app = app
        self.configure(bg=UI['bg'])
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        ui_page_header(self, '更新', 'UPDATE')

        panel = Frame(self, bg=UI['bg'])
        panel.grid(row=1, column=0, sticky=NSEW, padx=190, pady=(30, 40))
        panel.grid_columnconfigure(0, weight=1)
        panel.grid_rowconfigure(0, weight=1)

        card = Frame(panel, bg=UI['surface'], bd=0,
                     highlightbackground=UI['line'], highlightthickness=1)
        card.grid(row=0, column=0, sticky=EW)

        Label(card, text='获取最新版本', font=ui_font(18, 'bold'), fg=UI['ink'],
              bg=UI['surface']).pack(anchor='w', padx=20, pady=(20, 4))
        Label(card, text='可以通过官网 / GitHub 获取更新，下载后覆盖原程序即可',
              font=ui_font(9), fg=UI['sub'], bg=UI['surface']).pack(anchor='w', padx=20)
        Label(card, text='当前版本：' + ShowInformation.version_set,
              font=ui_font(9, 'bold'), fg=UI['accent'], bg=UI['accent_soft'],
              padx=10, pady=4).pack(anchor='w', padx=20, pady=(12, 0))

        buttons = Frame(card, bg=UI['surface'])
        buttons.pack(fill=X, padx=20, pady=(16, 0))
        ui_button(buttons, '前往官网', lambda: Web.open_web_official_web(), kind='primary',
                  font_size=9).pack(side=LEFT, fill=X, expand=True)
        ui_button(buttons, '前往 GitHub', lambda: Web.open_github_io(), kind='secondary',
                  font_size=9).pack(side=LEFT, fill=X, expand=True, padx=(10, 0))

        self.return_button = ui_button(card, '返回上一级',
                                       lambda: app.show_frame(SetFrame),
                                       kind='ghost', font_size=9)
        self.return_button.pack(fill=X, padx=20, pady=(14, 20))


class Web:
    def open_web(self):
        logger.info('打开校平台')
        webbrowser.open('https://fzmhezjx.ceedu.cn/default.aspx')

    def open_web_deepseek(self):
        logger.info('打开deepseek')
        webbrowser.open('https://chat.deepseek.com/')

    def open_web_Province(self):
        logger.info('打开省平台')
        webbrowser.open('http://112.111.2.107/eedu_pro_fj/r_login.do')

    def open_web_official_web(self):
        logger.info('打开官网')
        webbrowser.open('https://gyqx-sinc.github.io/-')

    def open_github_io(self):
        logger.info('打开GitHub仓库')
        webbrowser.open('https://github.com/gyqx-sinc/address-file-system')


if __name__ == '__main__':
    setup_logging()
    logger.info('========== 程序启动 ==========')
    logger.info('程序名称：%s（界面：纯 tkinter，无额外 DLL 依赖）', APP_NAME)
    logger.info('uuid:%s', ShowInformation.uuid)
    app = App()
    if not text_scroller(app.container):
        logger.info('用户拒绝免责声明，退出程序')
        app.destroy()
        sys.exit(0)  # 拒绝则退出
    logger.info('用户同意免责声明，进入主界面')
    app.deiconify()  # 显示主窗口
    app.mainloop()
    logger.info('========== 程序退出 ==========')
