import sys
import os
import time
import openpyxl
from PySide6.QtCore import Qt, QThread, Signal, QSize
from PySide6.QtGui import QIcon, QColor
from PySide6.QtWidgets import QApplication, QFileDialog, QVBoxLayout, QHBoxLayout, QWidget, QFrame, QLabel
from qfluentwidgets import (FluentWindow, NavigationItemPosition, SubtitleLabel, setTheme, Theme, 
                            PushButton, PrimaryPushButton, LineEdit, TextEdit, 
                            CardWidget, StrongBodyLabel, CaptionLabel, BodyLabel,
                            FluentIcon as FIF, InfoBar, MessageBoxBase)
from playwright.sync_api import sync_playwright

# ==========================================================
# 1. 网易 163 邮箱自动化引擎 (新增加)
# ==========================================================
class AutomationWorker163(QThread):
    log_signal = Signal(str)
    finished_signal = Signal()

    def __init__(self, excel_path, file_path):
        super().__init__()
        self.excel_path = excel_path
        self.file_path = file_path

    def run(self):
        # 163 专用持久化目录
        user_data_dir = os.path.join(os.getcwd(), "user_data_163")
        try:
            # 提取附件名作为主题
            file_name = os.path.basename(self.file_path)
            
            wb = openpyxl.load_workbook(self.excel_path)
            sheet = wb.active
            accounts = []
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if row[0]: accounts.append({"user": str(row[0]), "pwd": str(row[1]), "to": str(row[2])})
            
            self.log_signal.emit(f"读取完毕，共 {len(accounts)} 条任务。")

            with sync_playwright() as p:
                self.log_signal.emit("开启网易 163 调试浏览器...")
                context = p.chromium.launch_persistent_context(
                    user_data_dir, headless=False,
                    args=["--disable-blink-features=AutomationControlled"],
                    viewport={'width': 1280, 'height': 800}
                )
                page = context.pages[0]
                page.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

                for info in accounts:
                    try:
                        self.log_signal.emit(f"--- 正在处理：{info['user']} ---")
                        page.goto("https://mail.163.com/")
                        time.sleep(2)

                        # --- 登录逻辑 (带清空功能) ---
                        login_frame = page.frame_locator('iframe[id^="x-URS-iframe"]')
                        
                        # 清空并输入账号
                        u_input = login_frame.locator('input[name="email"]')
                        u_input.click()
                        page.keyboard.press("Control+A")
                        page.keyboard.press("Backspace")
                        u_input.fill(info['user'])
                        
                        # 清空并输入密码
                        p_input = login_frame.locator('input[name="password"]')
                        p_input.click()
                        page.keyboard.press("Control+A")
                        page.keyboard.press("Backspace")
                        p_input.fill(info['pwd'])
                        
                        login_frame.locator('#dologin').click()
                        self.log_signal.emit("等待登录... 若有滑块请手动操作。")

                        # 进入首页
                        page.wait_for_selector("text=写 信", timeout=60000)
                        page.get_by_text("写 信").first.click()
                        time.sleep(2)

                        # 填写收件人
                        page.locator(".nui-editableAddr-ipt").fill(info['to'])
                        page.keyboard.press("Enter")

                        # --- 填写主题 (使用你提供的 XPath 结构优化版) ---
                        # 模糊匹配 ID 包含 _subjectInput 的输入框
                        subject_xpath = '//input[contains(@id, "_subjectInput")]'
                        page.locator(f"xpath={subject_xpath}").fill(file_name)
                        self.log_signal.emit(f"设置主题: {file_name}")

                        # --- 上传附件 (使用你提供的 XPath 结构优化版) ---
                        # 模糊匹配 ID 包含 _attachBrowser 的上传组件
                        attach_xpath = '//div[contains(@id, "_attachBrowser")]/input'
                        page.locator(f"xpath={attach_xpath}").set_input_files(self.file_path)
                        self.log_signal.emit("附件上传中...")
                        time.sleep(10) 

                        # --- 点击发送 (使用你提供的 XPath 结构优化版) ---
                        # 你提供的路径末尾是 span[2]，我们将 ID 部分改为模糊匹配
                        # 这样即使数字 6_326 改变，只要是 mail_button 下的第二个 span 就能点中
                        print("执行发送点击...")
                        send_xpath = '//*[contains(@id, "_mail_button_")]//span[contains(text(), "发送")]'
                        
                        try:
                            # 优先尝试点击包含“发送”文字的按钮
                            page.locator(f"xpath={send_xpath}").first.click(timeout=5000)
                        except:
                            # 备选：直接点击你提供的结构位置
                            page.locator('//span[contains(@id, "_mail_button_")]/span[2]').first.click()
                        
                        # 验证发送成功
                        page.wait_for_selector("text=发送成功", timeout=15000)
                        self.log_signal.emit(f"【成功】账号 {info['user']} 发送完成")

                        # 登出
                        page.get_by_text("退出").click()
                        time.sleep(3)

                    except Exception as e:
                        self.log_signal.emit(f"局部出错: {e}")
                        page.goto("https://mail.163.com/")

                context.close()
        except Exception as e:
            self.log_signal.emit(f"系统错误: {e}")
        self.finished_signal.emit()

# ==========================================================
# 2. 之前的 QQ 邮箱引擎 (保持不变)
# ==========================================================
class AutomationWorkerQQ(QThread):
    log_signal = Signal(str)
    finished_signal = Signal()
    def __init__(self, excel_path, file_path):
        super().__init__(); self.excel_path = excel_path; self.file_path = file_path
    def run(self):
        # ... 这里是你之前调通的 QQ 邮箱全部代码 ...
        self.log_signal.emit("（此处运行 QQ 邮箱自动化逻辑...）")
        time.sleep(3) # 模拟
        self.finished_signal.emit()

# ==========================================================
# 3. 通用任务弹窗
# ==========================================================
class TaskConfigDialog(MessageBoxBase):
    def __init__(self, title, worker_class, parent=None):
        super().__init__(parent)
        self.worker_class = worker_class
        self.title_label = SubtitleLabel(f"程序详情 - {title}")
        self.viewLayout.addWidget(self.title_label)

        self.form_card = CardWidget()
        self.form_layout = QVBoxLayout(self.form_card)
        self.form_layout.addWidget(StrongBodyLabel("* excel表格"))
        self.row1 = QHBoxLayout(); self.excel_edit = LineEdit(); self.excel_btn = PushButton("文件")
        self.row1.addWidget(self.excel_edit); self.row1.addWidget(self.excel_btn); self.form_layout.addLayout(self.row1)

        self.form_layout.addWidget(StrongBodyLabel("* 附件"))
        self.row2 = QHBoxLayout(); self.file_edit = LineEdit(); self.file_btn = PushButton("文件")
        self.row2.addWidget(self.file_edit); self.row2.addWidget(self.file_btn); self.form_layout.addLayout(self.row2)
        self.viewLayout.addWidget(self.form_card)

        self.log_text = TextEdit(); self.log_text.setReadOnly(True); self.log_text.setFixedHeight(300)
        self.viewLayout.addWidget(CaptionLabel("运行日志"))
        self.viewLayout.addWidget(self.log_text)

        self.start_btn = PrimaryPushButton(FIF.PLAY, " 启动自动化流程")
        self.viewLayout.addWidget(self.start_btn)
        self.widget.setFixedWidth(900)
        self.yesButton.hide(); self.cancelButton.setText("关闭窗口")

        self.excel_btn.clicked.connect(self.select_excel)
        self.file_btn.clicked.connect(self.select_file)
        self.start_btn.clicked.connect(self.start_run)

    def select_excel(self):
        p, _ = QFileDialog.getOpenFileName(self, "选择Excel", "", "*.xlsx")
        if p: self.excel_edit.setText(p)

    def select_file(self):
        p, _ = QFileDialog.getOpenFileName(self, "选择附件", "", "*.*")
        if p: self.file_edit.setText(p)

    def start_run(self):
        if not self.excel_edit.text(): return
        self.start_btn.setEnabled(False)
        self.worker = self.worker_class(self.excel_edit.text(), self.file_edit.text())
        self.worker.log_signal.connect(lambda t: self.log_text.append(f"[{time.strftime('%H:%M:%S')}] {t}"))
        self.worker.finished_signal.connect(lambda: self.start_btn.setEnabled(True))
        self.worker.start()

# ==========================================================
# 4. 脚本长条项 (ScriptBar)
# ==========================================================
class ScriptBar(CardWidget):
    play_clicked = Signal()
    def __init__(self, icon_text, title, parent=None):
        super().__init__(parent)
        self.setFixedHeight(90)
        self.layout = QHBoxLayout(self)
        self.layout.setContentsMargins(15, 0, 15, 0)

        self.icon = QLabel(icon_text)
        self.icon.setFixedSize(45, 45); self.icon.setAlignment(Qt.AlignCenter)
        self.icon.setStyleSheet("background:#e5f1ff; color:#0078d4; border-radius:8px; font-weight:bold; font-size:18px;")
        
        self.txt = QVBoxLayout(); self.txt.addWidget(StrongBodyLabel(title)); self.txt.addWidget(CaptionLabel("版本: 1.0.1 | 状态: 正常"))
        self.run_btn = PushButton(FIF.PLAY, ""); self.run_btn.setFixedSize(40, 40); self.run_btn.setStyleSheet("border-radius: 20px;")

        self.layout.addWidget(self.icon); self.layout.addLayout(self.txt); self.layout.addStretch(1); self.layout.addWidget(self.run_btn)
        self.run_btn.clicked.connect(self.play_clicked.emit)

# ==========================================================
# 5. 主页面
# ==========================================================
class ScriptListPage(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent=parent)
        self.layout = QVBoxLayout(self)
        self.layout.setContentsMargins(30, 40, 30, 30); self.layout.setSpacing(15)

        self.layout.addWidget(SubtitleLabel("我的程序清单"))
        
        # 脚本 1: QQ 邮箱
        self.qq_item = ScriptBar("Q", "QQ邮箱邮件发送助手", self)
        self.layout.addWidget(self.qq_item)
        self.qq_item.play_clicked.connect(lambda: self.open_dialog("QQ邮箱助手", AutomationWorkerQQ))

        # 脚本 2: 163 邮箱 (新增)
        self.wy_item = ScriptBar("网", "网易163邮箱邮件发送助手", self)
        self.layout.addWidget(self.wy_item)
        self.wy_item.play_clicked.connect(lambda: self.open_dialog("网易163助手", AutomationWorker163))

        self.layout.addStretch(1)

    def open_dialog(self, title, worker_class):
        d = TaskConfigDialog(title, worker_class, self.window())
        d.exec()

# ==========================================================
# 6. 主窗口
# ==========================================================
class Window(FluentWindow):
    def __init__(self):
        super().__init__()
        setTheme(Theme.LIGHT)
        self.list_page = ScriptListPage(self)
        self.list_page.setObjectName("list_page")
        self.addSubInterface(self.list_page, FIF.APPLICATION, "我的程序")
        self.resize(1100, 850)

if __name__ == '__main__':
    app = QApplication(sys.argv)
    w = Window()
    w.show()
    sys.exit(app.exec())