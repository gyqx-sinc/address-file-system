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

def text_scroller(self):
    text_scroller = Toplevel(self)
    text_scroller.title('使用说明')
    text_scroller.geometry('900x500+500+200')
    text_scroller.iconbitmap('./集成处理系统/logo.ico')
    text_scroller.resizable(False, False)  # 调整窗口状态

    frame = Frame(text_scroller)  # 创建容器
    frame.pack(fill=BOTH, expand=True, padx=12, pady=12)  # 容器分布
    text = Text(frame, wrap=WORD, font=('宋体', 12))  # 设置多文本控件
    vbar = Scrollbar(frame, orient=VERTICAL, command=text.yview)  # vbar 绑定滚动条
    text.configure(yscrollcommand=vbar.set)  # 文本框滚动时，同步更新滚动条的位置
    vbar.pack(side=RIGHT, fill=Y)
    text.pack(side=LEFT, fill=BOTH, expand=True)
    text.insert('1.0', user_explain)  # 插入str{文本内容}
    text.config(state=DISABLED)  # 禁止用户编辑

    result = {"ok": False}  # 回调里先默认设置成“失败”，成功后改为成功

    def agree():
        result["ok"] = True
        text_scroller.destroy()  # 改变值

    def reject():
        result["ok"] = False
        text_scroller.destroy()

    btn_frame = Frame(text_scroller)  # 创建新容器——>button
    btn_frame.pack(fill=X, padx=12, pady=(0, 12))  # 布局底部--生成按钮区域容器

    Button(btn_frame, text="同意", width=12, command=agree).pack(side=RIGHT)
    Button(btn_frame, text="拒绝", width=12, command=reject).pack(side=RIGHT, padx=8)

    text_scroller.protocol("WM_DELETE_WINDOW", reject)  # WM_DELETE_WINDOW 是窗口管理器协议之一，对应点击窗口右上角的 × 关闭按钮
    text_scroller.focus_force()  # 模态，阻止操作主窗口
    self.wait_window(text_scroller)  # 等窗口关闭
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
             '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片', '照片班主任自行提供',
             '如有参加志愿者服务活动，可以填写', '如有参加中草药种植基地劳动，可以填写']
    GaoYi_str = '高一|高一、高二|高一、高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供'
    GaoEr = ['高二', '高一、高二', '三个年段', '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
             '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）', '照片班主任自行提供',
             '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片',
             '如有参加志愿者服务活动，可以填写', '如有参加中草药种植基地劳动，可以填写']
    GaoEr_str = '高二|高一、高二|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供'
    GaoSan = ['高三', '三个年段', '所有学生（本月有值周的班级填写，未轮到的班级等后续再补充）（一学期填写一次）',
              '所有学生（学生自行提供家务劳动照片，3月份已经填写的，不用再填写）（一学期填写一次）',
              '所有学生', '所有团员学生', '主题班会根据各班开展的情况填写', '学生提供自己做家务照片', '照片班主任自行提供',
              '如有参加志愿者服务活动，可以填写', '如有参加中草药种植基地劳动，可以填写']
    GaoSan_str = '高三|所有学生|所有团员学生|三个年段|主题班会|学生提供自己做家务照片|如有参加志愿者服务活动，可以填写|如有参加中草药种植基地劳动，可以填写|照片班主任自行提供'


class HomeFrame(Frame):
    def __init__(self, app, master=None):
        super().__init__(master)
        self.app = app
        Label(self, text="请选择需要年级\n进入对应文件处理系统", font=("微软雅黑", 20)).grid(row=0, column=2, sticky=NSEW, padx=125, pady=15)
        Button(self, text="高一", width=50, command=lambda: app.show_frame(GaoYi)).grid(row=1, column=2, sticky=NSEW, padx=125, pady=15)
        Button(self, text="高二", width=50, command=lambda: app.show_frame(GaoEr)).grid(row=2, column=2, sticky=NSEW, padx=125, pady=15)
        Button(self, text="高三", width=50, command=lambda: app.show_frame(GaoSan)).grid(row=3, column=2, sticky=NSEW, padx=125, pady=15)
        Button(self, text="退出", width=50, command=app.destroy).grid(row=4, column=2, sticky=NSEW, padx=125, pady=15)


class GaoYi(Frame):
    def __init__(self, app, master=None):
        logger.info('进入高一处理系统')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.create_widget()
        self.grid_columnconfigure((0, 3), weight=1)
        self.grid_rowconfigure((0, 9), weight=1)

    def create_widget(self):
        messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内')
        self.btin1 = Button(self, text='点击输入要处理的excel文件', width=40, height=2, command=self.ask_file)
        self.btin1.grid(row=1, column=1, sticky=NSEW)

        self.btin2 = Button(self, text='点击开始生成所需word文档', width=40, height=2, command=self.ask_docx)
        self.btin2.grid(row=2, column=1, sticky=NSEW)

        self.btin3 = Button(self, text='点击输入要查询的文件项目时间', width=40, height=2, command=self.ask_excel)
        self.btin3.grid(row=3, column=1, sticky=NSEW)

        self.btn_open_web = Button(self, text='打开校平台网页', width=35, height=2, command=lambda: Web.open_web(self),
                                   fg='green',
                                   font='宋体')
        self.btn_open_web.grid(row=4, column=1, sticky=NSEW)

        self.btn_open_web_deepseek = Button(self, text='打开deepseek网页', width=35, height=2,
                                            command=lambda: Web.open_web_deepseek(self), fg='green', font='宋体')
        self.btn_open_web_deepseek.grid(row=5, column=1, sticky=NSEW)

        self.btn_open_web_deepseek = Button(self, text='打开省平台网页', width=35, height=2,
                                            command=lambda: Web.open_web_Province(self), fg='green', font='宋体')
        self.btn_open_web_deepseek.grid(row=6, column=1, sticky=NSEW)

        self.label1 = Label(self, text='By-sinc', fg='red', font='黑体')
        self.label1.grid(row=7, column=0, sticky=EW)

        self.label5 = Label(self, text='本软件仅适用于辅助完成校平台填写\n严禁用于任何商业用途或牟利行为', fg='red',
                            font=('黑体', 10))
        self.label5.grid(row=7, column=1, sticky=EW)

        self.label6 = Label(self, text=self.version, fg='red', font='黑体')
        self.label6.grid(row=7, column=2, sticky=EW)

        self.label2 = Label(self, text='第一步:', width=20, font='宋体')
        self.label2.grid(row=1, sticky=NSEW)

        self.label3 = Label(self, text='第二步:', width=20, font='宋体')
        self.label3.grid(row=2, sticky=NSEW)

        self.label4 = Label(self, text='第三步:', width=20, font='宋体')
        self.label4.grid(row=3, sticky=NSEW)

        self.label_web = Label(self, text='友情连接', width=20, font='宋体')
        self.label_web.grid(row=5, column=0, sticky=NSEW)

        self.label_error = Label(self, text='如运行中任何有问题/BUG可联系开发者\n联系邮箱：gyqx-33@qq.com', fg='red',
                                 font=('微软雅黑', 10))
        self.label_error.grid(row=8, column=1, sticky=EW)

        menu_frame = Frame(self, width=400, height=10)
        menu_frame.grid(row=0)

        self.btn_set = Button(menu_frame, text='设置', command=lambda: app.show_frame(SetFrame), fg='red',
                              font=('微软雅黑', 10))
        self.btn_set.grid(row=0, column=0, sticky=NSEW)

        self.label_return = Button(menu_frame, text="返回主菜单", command=lambda: app.show_frame(HomeFrame))
        self.label_return.grid(row=0, column=3, sticky=NSEW)

    def ask_file(self):
        logger.info('进入高一EXCEl处理子系统')
        root1 = Toplevel(self.master)  # root子系统，不要填加mainloop，添加后导致主页组件混乱
        root1.geometry('450x100+200+200')
        root1.title('集成处理系统-Excel处理子系统')
        root1.iconbitmap(self.ICO)
        root1.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root1.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)
        v_ex = StringVar(root1)
        self.laber_ex = Label(root1, text='请输入文件名')
        self.laber_ex.grid(row=0, column=0, sticky=EW)
        self.laber_ex1 = Label(root1, text="（不包含文件后缀【例如.xlsx, .docx ···】）", fg='red')
        self.laber_ex1.grid(row=1, column=0, sticky=EW)
        self.entry_ex = Entry(root1, textvariable=v_ex)
        self.entry_ex.grid(row=0, column=1, columnspan=2, sticky=EW)
        logger.info(f'==高一== ask_file-输入内容{self.entry_ex.get()}')
        self.btin_ex = Button(root1, text='确认', command=self.address_excel)
        self.btin_ex.grid(row=1, column=1, columnspan=2, sticky=EW)
        self.Laber_ex2 = Label(root1, text='请填入excel文件', fg='red', font=('宋体', 15))
        self.Laber_ex2.grid(row=4, column=0, sticky=EW)
        self.label_ex4 = Label(root1, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_ex4.grid(row=4, column=1, sticky=EW)
        self.label_ex5 = Label(root1, text=self.version, fg='red', font=('黑体', 10))
        self.label_ex5.grid(row=4, column=2, sticky=EW)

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
        root2 = Toplevel(self.master)
        root2.title('集成处理系统-Word处理子系统')
        root2.geometry('350x150+200+200')
        root2.iconbitmap(self.ICO)
        root2.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root2.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)

        self.label_dc = Label(root2, text='你真的确定填写完excel文件吗', font=('宋体', 15))
        self.label_dc.grid(row=0, column=0, columnspan=3, sticky=EW)

        self.btin_dc = Button(root2, text='是', command=self.address_docx, width=20, height=2)
        self.btin_dc.grid(row=2, column=0, sticky=E, padx=10, pady=10)

        self.btin_dc1 = Button(root2, text='否', command=self.open_excel, width=20, height=2)
        self.btin_dc1.grid(row=2, column=2, sticky=W, padx=10, pady=10)

        self.Laber_dc1 = Label(root2, text='需要填写{需要的材料.xlsx}', fg='red', font=('黑体', 10))
        self.Laber_dc1.grid(row=1, column=0, columnspan=3, sticky=EW)

        self.label_dc2 = Label(root2, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_dc2.grid(row=4, column=0, sticky=EW)

        self.label_dc3 = Label(root2, text=self.version, fg='red', font=('黑体', 10))
        self.label_dc3.grid(row=4, column=2, sticky=EW)

    def open_excel(self):
        logger.info('==高一== ask_docx-点击-否-')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info('==高一== ask_docx-open excel')

    def ask_excel(self):
        logger.info('==高一== ask_excel-进入excel处理子系统')
        root3 = Toplevel(self.master)
        root3.title('集成处理系统-Excel处理子系统')
        root3.geometry('450x100+400+400')
        root3.iconbitmap(self.ICO)
        root3.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root3.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)
        self.label_ask = Label(root3, text='输入要查询填写时长的文件名')
        self.label_ask.grid(row=0, column=0, sticky=EW)

        self.Laber_ask1 = Label(root3, text='（不包含文件后缀【例如.xlsx, .docx ···】）', fg='red')
        self.Laber_ask1.grid(row=1, column=0, sticky=EW)

        v_ask = StringVar(root3)

        self.entry_ask = Entry(root3, textvariable=v_ask)
        self.entry_ask.grid(row=0, column=1, columnspan=2, sticky=EW)

        Button(root3, text='确定', command=self.time_excel).grid(row=1, column=1, columnspan=2, sticky=EW)

        self.label_ask2 = Label(root3, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_ask2.grid(row=4, column=1, sticky=EW)

        self.label_ask3 = Label(root3, text=self.version, fg='red', font=('黑体', 10))
        self.label_ask3.grid(row=4, column=2, sticky=EW)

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
        self.grid_columnconfigure((0, 3), weight=1)
        self.grid_rowconfigure((0, 9), weight=1)

    def create_widget(self):
        messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内')
        self.btin1 = Button(self, text='点击输入要处理的excel文件', width=40, height=2, command=self.ask_file)
        self.btin1.grid(row=1, column=1, sticky=NSEW)

        self.btin2 = Button(self, text='点击开始生成所需word文档', width=40, height=2, command=self.ask_docx)
        self.btin2.grid(row=2, column=1, sticky=NSEW)

        self.btin3 = Button(self, text='点击输入要查询的文件项目时间', width=40, height=2, command=self.ask_excel)
        self.btin3.grid(row=3, column=1, sticky=NSEW)

        self.btn_open_web = Button(self, text='打开校平台网页', width=35, height=2, command=lambda: Web.open_web(self), fg='green', font='宋体')
        self.btn_open_web.grid(row=4, column=1, sticky=NSEW)

        self.btn_open_web_deepseek = Button(self, text='打开deepseek网页', width=35, height=2, command=lambda: Web.open_web_deepseek(self), fg='green', font='宋体')
        self.btn_open_web_deepseek.grid(row=5, column=1, sticky=NSEW)

        self.btn_open_web_deepseek = Button(self, text='打开省平台网页', width=35, height=2, command=lambda: Web.open_web_Province(self), fg='green', font='宋体')
        self.btn_open_web_deepseek.grid(row=6, column=1, sticky=NSEW)

        self.label1 = Label(self, text='By-sinc', fg='red', font='黑体')
        self.label1.grid(row=7, column=0, sticky=EW)

        self.label5 = Label(self, text='本软件仅适用于辅助完成校平台填写\n严禁用于任何商业用途或牟利行为', fg='red',
                            font=('黑体', 10))
        self.label5.grid(row=7, column=1, sticky=EW)

        self.label6 = Label(self, text=self.version, fg='red', font='黑体')
        self.label6.grid(row=7, column=2, sticky=EW)

        self.label2 = Label(self, text='第一步:', width=20, font='宋体')
        self.label2.grid(row=1, sticky=NSEW)

        self.label3 = Label(self, text='第二步:', width=20, font='宋体')
        self.label3.grid(row=2, sticky=NSEW)

        self.label4 = Label(self, text='第三步:', width=20, font='宋体')
        self.label4.grid(row=3, sticky=NSEW)

        self.label_web = Label(self, text='友情连接', width=20, font='宋体')
        self.label_web.grid(row=5, column=0, sticky=NSEW)

        self.label_error = Label(self, text='如运行中任何有问题/BUG可联系开发者\n联系邮箱：gyqx-33@qq.com', fg='red',
                                 font=('微软雅黑', 10))
        self.label_error.grid(row=8, column=1, sticky=EW)

        menu_frame = Frame(self, width=400, height=10)
        menu_frame.grid(row=0)

        self.btn_set = Button(menu_frame, text='设置', command=lambda: app.show_frame(SetFrame), fg='red',
                              font=('微软雅黑', 10))
        self.btn_set.grid(row=0, column=0, sticky=NSEW)

        self.label_return = Button(menu_frame, text="返回主菜单", command=lambda: app.show_frame(HomeFrame))
        self.label_return.grid(row=0, column=3, sticky=NSEW)

    def ask_file(self):
        logger.info('进入高二excel处理子系统')
        root1 = Toplevel(self.master)  # root子系统，不要填加mainloop，添加后导致主页组件混乱
        root1.geometry('450x100+200+200')
        root1.title('集成处理系统-Excel处理子系统')
        root1.iconbitmap(self.ICO)
        root1.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root1.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)
        v_ex = StringVar(root1)
        self.laber_ex = Label(root1, text='请输入文件名')
        self.laber_ex.grid(row=0, column=0, sticky=EW)
        self.laber_ex1 = Label(root1, text="（不包含文件后缀【例如.xlsx, .docx ···】）", fg='red')
        self.laber_ex1.grid(row=1, column=0, sticky=EW)
        self.entry_ex = Entry(root1, textvariable=v_ex)
        self.entry_ex.grid(row=0, column=1, columnspan=2, sticky=EW)
        logger.info(f'==高二== ask_file-输入内容{self.entry_ex.get()}')
        self.btin_ex = Button(root1, text='确认', command=self.address_excel)
        self.btin_ex.grid(row=1, column=1, columnspan=2, sticky=EW)
        self.Laber_ex2 = Label(root1, text='请填入excel文件', fg='red', font=('宋体', 15))
        self.Laber_ex2.grid(row=4, column=0, sticky=EW)
        self.label_ex4 = Label(root1, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_ex4.grid(row=4, column=1, sticky=EW)
        self.label_ex5 = Label(root1, text=self.version, fg='red', font=('黑体', 10))
        self.label_ex5.grid(row=4, column=2, sticky=EW)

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
        root2 = Toplevel(self.master)
        root2.title('集成处理系统-Word处理子系统')
        root2.geometry('350x150+200+200')
        root2.iconbitmap(self.ICO)
        root2.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root2.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)

        self.label_dc = Label(root2, text='你真的确定填写完excel文件吗', font=('宋体', 15))
        self.label_dc.grid(row=0, column=0, columnspan=3, sticky=EW)

        self.btin_dc = Button(root2, text='是', command=self.address_docx, width=20, height=2)
        self.btin_dc.grid(row=2, column=0, sticky=E, padx=10, pady=10)

        self.btin_dc1 = Button(root2, text='否', command=self.open_excel, width=20, height=2)
        self.btin_dc1.grid(row=2, column=2, sticky=W, padx=10, pady=10)

        self.Laber_dc1 = Label(root2, text='需要填写{需要的材料.xlsx}', fg='red', font=('黑体', 10))
        self.Laber_dc1.grid(row=1, column=0, columnspan=3, sticky=EW)

        self.label_dc2 = Label(root2, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_dc2.grid(row=4, column=0, sticky=EW)

        self.label_dc3 = Label(root2, text=self.version, fg='red', font=('黑体', 10))
        self.label_dc3.grid(row=4, column=2, sticky=EW)

    def open_excel(self):
        logger.info(f'==高二= ask_docx-选择-否-')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info(f'==高二= open_excel- open excel file')

    def ask_excel(self):
        logger.info(f'==高二= ask_excel-进入excel处理子系统')
        root3 = Toplevel(self.master)
        root3.title('集成处理系统-Excel处理子系统')
        root3.geometry('450x100+400+400')
        root3.iconbitmap(self.ICO)
        root3.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root3.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)
        self.label_ask = Label(root3, text='输入要查询填写时长的文件名')
        self.label_ask.grid(row=0, column=0, sticky=EW)

        self.Laber_ask1 = Label(root3, text='（不包含文件后缀【例如.xlsx, .docx ···】）', fg='red')
        self.Laber_ask1.grid(row=1, column=0, sticky=EW)

        v_ask = StringVar(root3)

        self.entry_ask = Entry(root3, textvariable=v_ask)
        self.entry_ask.grid(row=0, column=1, columnspan=2, sticky=EW)
        logger.info(f'==高二= ask_excel-输入内容{self.entry_ask.get()}')

        Button(root3, text='确定', command=self.time_excel).grid(row=1, column=1, columnspan=2, sticky=EW)

        self.label_ask2 = Label(root3, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_ask2.grid(row=4, column=1, sticky=EW)

        self.label_ask3 = Label(root3, text=self.version, fg='red', font=('黑体', 10))
        self.label_ask3.grid(row=4, column=2, sticky=EW)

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
        self.grid_columnconfigure((0, 3), weight=1)
        self.grid_rowconfigure((0, 9), weight=1)

    def create_widget(self):
        messagebox.showwarning('提醒', '请确保处理文件与所需文件都与程序在同一文件夹内')
        self.btin1 = Button(self, text='点击输入要处理的excel文件', width=40, height=2, command=self.ask_file)
        self.btin1.grid(row=1, column=1, sticky=NSEW)

        self.btin2 = Button(self, text='点击开始生成所需word文档', width=40, height=2, command=self.ask_docx)
        self.btin2.grid(row=2, column=1, sticky=NSEW)

        self.btin3 = Button(self, text='点击输入要查询的文件项目时间', width=40, height=2, command=self.ask_excel)
        self.btin3.grid(row=3, column=1, sticky=NSEW)

        self.btn_open_web = Button(self, text='打开校平台网页', width=35, height=2, command=lambda: Web.open_web(self), fg='green', font='宋体')
        self.btn_open_web.grid(row=4, column=1, sticky=NSEW)

        self.btn_open_web_deepseek = Button(self, text='打开deepseek网页', width=35, height=2,
                                            command=lambda: Web.open_web_deepseek(self), fg='green', font='宋体')
        self.btn_open_web_deepseek.grid(row=5, column=1, sticky=NSEW)

        self.btn_open_web_deepseek = Button(self, text='打开省平台网页', width=35, height=2,
                                            command=lambda: Web.open_web_Province(self), fg='green', font='宋体')
        self.btn_open_web_deepseek.grid(row=6, column=1, sticky=NSEW)

        self.label1 = Label(self, text='By-sinc', fg='red', font='黑体')
        self.label1.grid(row=7, column=0, sticky=EW)

        self.label5 = Label(self, text='本软件仅适用于辅助完成校平台填写\n严禁用于任何商业用途或牟利行为', fg='red',
                            font=('黑体', 10))
        self.label5.grid(row=7, column=1, sticky=EW)

        self.label6 = Label(self, text=self.version, fg='red', font='黑体')
        self.label6.grid(row=7, column=2, sticky=EW)

        self.label2 = Label(self, text='第一步:', width=20, font='宋体')
        self.label2.grid(row=1, sticky=NSEW)

        self.label3 = Label(self, text='第二步:', width=20, font='宋体')
        self.label3.grid(row=2, sticky=NSEW)

        self.label4 = Label(self, text='第三步:', width=20, font='宋体')
        self.label4.grid(row=3, sticky=NSEW)

        self.label_web = Label(self, text='友情连接', width=20, font='宋体')
        self.label_web.grid(row=5, column=0, sticky=NSEW)

        self.label_error = Label(self, text='如运行中任何有问题/BUG可联系开发者\n联系邮箱：gyqx-33@qq.com', fg='red',
                                 font=('微软雅黑', 10))
        self.label_error.grid(row=8, column=1, sticky=EW)

        menu_frame = Frame(self, width=400, height=10)
        menu_frame.grid(row=0)

        self.btn_set = Button(menu_frame, text='设置', command=lambda: app.show_frame(SetFrame), fg='red', font=('微软雅黑', 10))
        self.btn_set.grid(row=0, column=0, sticky=NSEW)

        self.label_return = Button(menu_frame, text="返回主菜单", command=lambda: app.show_frame(HomeFrame))
        self.label_return.grid(row=0, column=3, sticky=NSEW)

    def ask_file(self):
        logger.info('==高三== ask_file-进入excel处理子系统')
        root1 = Toplevel(self.master)  # root子系统，不要填加mainloop，添加后导致主页组件混乱
        root1.geometry('450x100+200+200')
        root1.title('集成处理系统-Excel处理子系统')
        root1.iconbitmap(self.ICO)
        root1.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root1.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)
        v_ex = StringVar(root1)
        self.laber_ex = Label(root1, text='请输入文件名')
        self.laber_ex.grid(row=0, column=0, sticky=EW)
        self.laber_ex1 = Label(root1, text="（不包含文件后缀【例如.xlsx, .docx ···】）", fg='red')
        self.laber_ex1.grid(row=1, column=0, sticky=EW)
        self.entry_ex = Entry(root1, textvariable=v_ex)
        self.entry_ex.grid(row=0, column=1, columnspan=2, sticky=EW)
        logger.info(f'==高三== ask_file-输入内容{self.entry_ex.get()}')
        self.btin_ex = Button(root1, text='确认', command=self.address_excel)
        self.btin_ex.grid(row=1, column=1, columnspan=2, sticky=EW)
        self.Laber_ex2 = Label(root1, text='请填入excel文件', fg='red', font=('宋体', 15))
        self.Laber_ex2.grid(row=4, column=0, sticky=EW)
        self.label_ex4 = Label(root1, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_ex4.grid(row=4, column=1, sticky=EW)
        self.label_ex5 = Label(root1, text=self.version, fg='red', font=('黑体', 10))
        self.label_ex5.grid(row=4, column=2, sticky=EW)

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
        root2 = Toplevel(self.master)
        root2.title('集成处理系统-Word处理子系统')
        root2.geometry('350x150+200+200')
        root2.iconbitmap(self.ICO)
        root2.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root2.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)

        self.label_dc = Label(root2, text='你真的确定填写完excel文件吗', font=('宋体', 15))
        self.label_dc.grid(row=0, column=0, columnspan=3, sticky=EW)

        self.btin_dc = Button(root2, text='是', command=self.address_docx, width=20, height=2)
        self.btin_dc.grid(row=2, column=0, sticky=E, padx=10, pady=10)

        self.btin_dc1 = Button(root2, text='否', command=self.open_excel, width=20, height=2)
        self.btin_dc1.grid(row=2, column=2, sticky=W, padx=10, pady=10)

        self.Laber_dc1 = Label(root2, text='需要填写{需要的材料.xlsx}', fg='red', font=('黑体', 10))
        self.Laber_dc1.grid(row=1, column=0, columnspan=3, sticky=EW)

        self.label_dc2 = Label(root2, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_dc2.grid(row=4, column=0, sticky=EW)

        self.label_dc3 = Label(root2, text=self.version, fg='red', font=('黑体', 10))
        self.label_dc3.grid(row=4, column=2, sticky=EW)

    def open_excel(self):
        logger.info('==高三== ask_docx-选择-否-')
        app = xlwings.App(visible=True)
        file_place = os.getcwd()
        wb = app.books.open(file_place + '/需要的材料.xlsx')
        messagebox.showwarning('提示', '请将内容填入对应content', parent=self.master)
        logger.info('==高三== open_excel-open excel file')

    def ask_excel(self):
        logger.info('==高三== ask_excel-进入excel处理子系统')
        root3 = Toplevel(self.master)
        root3.title('集成处理系统-Excel处理子系统')
        root3.geometry('450x100+400+400')
        root3.iconbitmap(self.ICO)
        root3.grid_columnconfigure((0, 1, 2, 3), weight=1)
        root3.grid_rowconfigure((0, 1, 2, 3, 4, 5), weight=1)
        self.label_ask = Label(root3, text='输入要查询填写时长的文件名')
        self.label_ask.grid(row=0, column=0, sticky=EW)

        self.Laber_ask1 = Label(root3, text='（不包含文件后缀【例如.xlsx, .docx ···】）', fg='red')
        self.Laber_ask1.grid(row=1, column=0, sticky=EW)

        v_ask = StringVar(root3)

        self.entry_ask = Entry(root3, textvariable=v_ask)
        self.entry_ask.grid(row=0, column=1, columnspan=2, sticky=EW)
        logger.info(f'==高三== ask_excel-输入内容{self.entry_ask.get()}')

        Button(root3, text='确定', command=self.time_excel).grid(row=1, column=1, columnspan=2, sticky=EW)

        self.label_ask2 = Label(root3, text='by-Sinc', fg='red', font=('黑体', 10))
        self.label_ask2.grid(row=4, column=1, sticky=EW)

        self.label_ask3 = Label(root3, text=self.version, fg='red', font=('黑体', 10))
        self.label_ask3.grid(row=4, column=2, sticky=EW)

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
        self.title('集成处理系统')
        self.geometry('600x400+540+400')
        self.iconbitmap(ShowInformation.ICO)
        self.withdraw()
        self.grid_columnconfigure((0, 3), weight=1)
        self.grid_rowconfigure((0, 9), weight=1)
        # 容器
        self.container = Frame(self)
        self.current_frame = None
        self.container.grid(row=0, column=0, sticky=NSEW)
        self.show_frame(HomeFrame)
        self.grid_propagate(False)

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

        self.app.geometry('600x400+540+400')

        self.grid_rowconfigure((0, 5), weight=1)
        self.grid_columnconfigure((0, 3), weight=1)

        self.label_title = Label(self, text='系统设置', font=('微软雅黑', 20))
        self.label_title.grid(row=0, column=0, sticky=NSEW)

        self.color_btn = Button(self, text='背景设置', command=lambda: app.show_frame(SetColor), width=30, height=2)
        self.color_btn.grid(row=1, column=0, sticky=NSEW)

        self.version_btn = Button(self, text='版本信息', command=lambda: app.show_frame(VersionInformation), width=30, height=2)
        self.version_btn.grid(row=2, column=0, sticky=NSEW)

        self.system_btn_question = Button(self, text='问题上报', command=lambda: app.show_frame(AskQuestion), width=30, height=2)
        self.system_btn_question.grid(row=3, column=0, sticky=NSEW)

        self.app_explain = Button(self, text='软件说明', command=lambda: app.show_frame(AppExplain), width=30, height=2)
        self.app_explain.grid(row=4, column=0, sticky=NSEW)

        self.app_update = Button(self, text='更新', command=lambda: app.show_frame(ApplicationUpdate),width=30, height=2)
        self.app_update.grid(row=5, column=0, sticky=NSEW)

        self.return_button = Button(self, text="返回上一级", width=30, height=2, command=lambda: app.show_frame(HomeFrame))
        self.return_button.grid(row=6, column=0, sticky=NSEW)


class SetColor(Frame):
    def __init__(self, app, master):
        logger.info('set color-进入背景设置')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        self.grid_rowconfigure((0, 5), weight=1)
        self.grid_columnconfigure((0, 3), weight=1)

        self.set_color = Label(self, text='颜色设置', font=('微软雅黑', 20))
        self.bg_label = Label(self, text='设置主界面背景颜色')
        self.bg_label.grid(row=1, column=0, sticky=NSEW)

        self.bg_btn_color = Button(self, text='选择颜色', width=20, command=self.change_color)
        self.bg_btn_color.grid(row=1, column=1, sticky=NSEW)

        self.bg_btn_reset = Button(self, text='重置', command=self.reset_color)
        self.bg_btn_reset.grid(row=1, column=3, sticky=NSEW)

        self.bg_label_1 = Label(self, text='设置主界面背景透明度(由0.0->1.0,透明->不透明)')
        self.bg_label_1.grid(row=2, column=0, sticky=NSEW)

        self.scale = Scale(self, from_=0.0, to=1.0, resolution=0.1, tickinterval=0.2, orient=HORIZONTAL,
                           length=10,
                           command=self.change_bg_alpha)
        self.scale.grid(row=2, column=1, sticky=NSEW)

        self.return_button = Button(self, text="返回上一级", width=20, height=2,
                                    command=lambda: app.show_frame(SetFrame))
        self.return_button.grid(row=5, column=0, columnspan=3, sticky=NSEW)

    def change_color(self):
        logger.info('修改颜色')
        self.color = askcolor(color='red', title='选择主界面背景色')
        self.config(bg=self.color[1])
        """ self.label1.config(bg=self.color[1])
        self.label2.config(bg=self.color[1])
        self.label3.config(bg=self.color[1])
        self.label4.config(bg=self.color[1])
        self.label5.config(bg=self.color[1])
        self.label6.config(bg=self.color[1])
        self.label_web.config(bg=self.color[1])
        self.label_error.config(bg=self.color[1])"""

    def change_bg_alpha(self, value):
        logger.info('更改程序透明度')
        new_alpha = float(value)
        app.attributes('-alpha', new_alpha)

    def reset_color(self):
        logger.info('重置颜色')
        app.config(bg='SystemButtonFace')
        """self.label1.config(bg='SystemButtonFace')
        self.label2.config(bg='SystemButtonFace')
        self.label3.config(bg='SystemButtonFace')
        self.label4.config(bg='SystemButtonFace')
        self.label5.config(bg='SystemButtonFace')
        self.label6.config(bg='SystemButtonFace')
        self.label_web.config(bg='SystemButtonFace')
        self.label_error.config(bg='SystemButtonFace')"""


class AskQuestion(Frame):
    def __init__(self, app, master):
        logger.info('进入询问界面')
        super().__init__(master)
        self.app = app
        self.version = ShowInformation.version
        self.ICO = ShowInformation.ICO
        self.version_set = ShowInformation.version_set
        Label(self, text='如运行中任何有问题/BUG可联系开发者', font=('微软雅黑', 10)).grid(row=0, column=0, sticky=EW, padx=10)
        Label(self, text='联系邮箱：gyqx-33@qq.com', font=('微软雅黑', 10)).grid(row=1, column=0, sticky=EW)
        self.return_button = Button(self, text="返回上一级", width=20, height=2,
                                    command=lambda: app.show_frame(SetFrame))
        self.return_button.grid(row=5, column=0, sticky=NSEW)


class VersionInformation(Frame):
    def __init__(self, app, master):
        logger.info('查看版本')
        super().__init__(master)
        self.app = app
        self.version_set = ShowInformation.version_set

        self.vision_label = Label(self, text='版本：', font=('微软雅黑', 15))
        self.vision_label.grid(row=0, column=0, sticky=EW)

        self.vision_label_1 = Label(self, text=self.version_set, font=('微软雅黑', 15))
        self.vision_label_1.grid(row=0, column=1, sticky=EW)

        self.vision_label_2 = Label(self, text='开发者：', font=('微软雅黑', 15))
        self.vision_label_2.grid(row=1, column=0, sticky=EW)

        self.vision_label_3 = Label(self, text='By-Sinc_33', font=('微软雅黑', 15))
        self.vision_label_3.grid(row=1, column=1, sticky=EW)

        self.uuid = Label(self, text='uuid:', font=('微软雅黑', 15))
        self.uuid.grid(row=2, column=0, sticky=EW)

        self.uuid_label = Label(self, text=ShowInformation.uuid, font=('微软雅黑', 15))
        self.uuid_label.grid(row=2, column=1, sticky=EW)

        self.return_button = Button(self, text="返回上一级", width=20, height=2,
                                    command=lambda: app.show_frame(SetFrame))
        self.return_button.grid(row=5, column=0, columnspan=2, sticky=NSEW)


class AppExplain(Frame):
    def __init__(self, app, master):
        super().__init__(master)
        logger.info('进入程序说明')
        self.app = app
        self.app.geometry('700x580')

        text_area = scrolledtext.ScrolledText(self, wrap='word', font=('微软雅黑', 10))
        text_area.grid(row=0, column=0, padx=10, pady=10)
        # 从文件中读取
        try:
            with open('./集成处理系统/manual.txt', 'r', encoding='utf-8') as f:
                content = f.read()
        except FileNotFoundError:
            content = '说明文件 manual.txt 未找到，请检查。'
        text_area.insert('1.0', content)
        text_area.config(state='disabled')

        Button(self, text="返回上一级", width=12, command=lambda: app.show_frame(SetFrame)).grid(row=1, column=0, sticky=NSEW)


class ApplicationUpdate(Frame):
    def __init__(self, app, master):
        super().__init__(master)
        logger.info('进入设置-更新')
        self.app = app
        self.frame = (Frame(self, width=600, height=400))
        self.frame.grid(row=0, column=0, sticky=NSEW)
        Label(self.frame, text='前往官网获取更新', font=('微软雅黑', 10), width=30).grid(row=0, column=0, sticky=NSEW, padx=10, pady=10)
        Button(self.frame, text="前往官网", width=30, command=lambda: Web.open_web_official_web(self), font=('微软雅黑', 10)).grid(row=1, column=0, sticky=NSEW, padx=10, pady=10)
        self.return_button = Button(self.frame, text="返回上一级", width=30, command=lambda: app.show_frame(HomeFrame))
        self.return_button.grid(row=2, column=0, sticky=NSEW, padx=10, pady=10)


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


if __name__ == '__main__':
    setup_logging()
    logger.info('========== 程序启动 ==========')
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
