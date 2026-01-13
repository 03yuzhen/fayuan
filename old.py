import sys
import os
import time
import openpyxl
from PySide6.QtCore import Qt, QThread, Signal, QSize
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication, QFileDialog, QVBoxLayout, QHBoxLayout, QWidget, QFrame
from qfluentwidgets import (FluentWindow, NavigationItemPosition, SubtitleLabel, setTheme, Theme, 
                            PushButton, PrimaryPushButton, LineEdit, TextEdit, 
                            CardWidget, StrongBodyLabel, CaptionLabel, 
                            FluentIcon as FIF, InfoBar)
from playwright.sync_api import sync_playwright

# ==========================================================
# 1. 核心自动化引擎（原 qq.py 的逻辑全部移植到这里）
# ==========================================================
class AutomationWorker(QThread):
    log_signal = Signal(str)      # 信号：发送日志到界面
    finished_signal = Signal()    # 信号：任务结束

    def __init__(self, excel_path, file_path):
        super().__init__()
        self.excel_path = excel_path
        self.file_path = file_path

    def run(self):
        user_data_dir = os.path.join(os.getcwd(), "user_data")
        
        try:
            # 读取 Excel
            self.log_signal.emit("正在读取 Excel 数据...")
            wb = openpyxl.load_workbook(self.excel_path)
            sheet = wb.active
            accounts = []
            for row in sheet.iter_rows(min_row=2, values_only=True):
                if row[0]: accounts.append({"qq": str(row[0]), "pwd": str(row[1]), "to": str(row[2])})
            self.log_signal.emit(f"读取完毕，共有 {len(accounts)} 条任务。")

            with sync_playwright() as p:
                self.log_signal.emit("正在启动浏览器...")
                context = p.chromium.launch_persistent_context(
                    user_data_dir,
                    headless=False,
                    args=["--disable-blink-features=AutomationControlled"]
                )
                page = context.pages[0]
                # 抹除特征
                page.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

                for info in accounts:
                    try:
                        self.log_signal.emit(f"--- 正在处理账号：{info['qq']} ---")
                        page.goto("https://mail.qq.com/")
                        time.sleep(2)

                        # --- 登录逻辑 (来自 qq.py 的双层框架定位) ---
                        login_layer = page.frame_locator("#login_frame").frame_locator("#ptlogin_iframe")
                        switcher = login_layer.locator("#switcher_plogin")
                        
                        if switcher.is_visible(timeout=5000):
                            self.log_signal.emit("正在切换至密码登录模式...")
                            switcher.click()
                            # 账号
                            u_input = login_layer.locator("#u")
                            u_input.click()
                            u_input.fill(info['qq'])
                            # 密码
                            p_input = login_layer.locator("#p")
                            p_input.click()
                            p_input.fill(info['pwd'])
                            # 协议
                            if login_layer.locator("#low_login_enable").is_visible():
                                login_layer.locator("#low_login_enable").click()
                            # 登录
                            login_layer.locator("#login_button").click()
                            self.log_signal.emit("已点登录，如遇滑块请手动操作！")

                        # 等待进入首页
                        page.wait_for_selector("text=写信", timeout=60000)
                        self.log_signal.emit("成功进入首页！")

                        # --- 写信部分 (来自 qq.py 的新版适配) ---
                        page.get_by_text("写信").first.click()
                        time.sleep(2)
                        
                        # 夺回焦点
                        page.mouse.click(640, 400) 
                        
                        # 填写收件人 (坐标点击法)
                        label = page.get_by_text("收件人")
                        box = label.bounding_box()
                        page.mouse.click(box['x'] + 100, box['y'] + box['height'] / 2)
                        page.keyboard.type(info['to'], delay=50)
                        page.keyboard.press("Enter")
                        
                        # 主题
                        page.keyboard.press("Tab")
                        page.keyboard.type("附件邮件自动发送 (来自RPA工具)", delay=50)

                        # 上传附件
                        self.log_signal.emit("正在上传附件...")
                        page.locator("input[type='file']").first.set_input_files(self.file_path)
                        time.sleep(10) # 给足上传时间

                        # 发送 (使用你的必杀 XPath)
                        target_xpath = '//*[@id="mailMainApp"]/div[4]/div[2]/div/div/div/div[1]/div[1]/div[1]/div[1]/div[1]'
                        try:
                            page.locator(f"xpath={target_xpath}").click(timeout=8000)
                        except:
                            page.get_by_text("发送").first.click()

                        # 校验结果
                        page.wait_for_selector("text=已发送", timeout=15000)
                        self.log_signal.emit(f"【成功】{info['qq']} 邮件发送完毕！")

                        # 退出登录
                        self.log_signal.emit("正在退出账号...")
                        try:
                            page.locator(".frame_header_main_user_info").click()
                            page.get_by_text("退出").click(timeout=5000)
                            time.sleep(4)
                        except:
                            pass

                    except Exception as e:
                        self.log_signal.emit(f"账号 {info['qq']} 处理出错: {e}")
                        try: page.goto("https://mail.qq.com/") 
                        except: pass

                context.close()
        except Exception as e:
            self.log_signal.emit(f"系统严重错误: {e}")
        
        self.finished_signal.emit()

# ==========================================================
# 2. 界面显示类
# ==========================================================
class ConfigPage(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent=parent)
        self.main_layout = QVBoxLayout(self)
        self.main_layout.setContentsMargins(30, 20, 30, 20)
        self.main_layout.setSpacing(20)
        
        # --- 1. 顶部栏 (标题 + 启动按钮) ---
        self.header = QHBoxLayout()
        self.title = SubtitleLabel("QQ邮箱发信程序 - 程序详情")
        self.title.setStyleSheet("font-size: 18px; font-weight: bold;")
        self.start_btn = PrimaryPushButton(FIF.PLAY, " 启动")
        self.start_btn.setFixedSize(120, 40)
        
        self.header.addWidget(self.title)
        self.header.addStretch(1)
        self.header.addWidget(self.start_btn)
        self.main_layout.addLayout(self.header)

        # --- 2. 核心配置区 (左侧表单) ---
        self.content = QHBoxLayout()
        
        self.form_card = CardWidget()
        self.form_layout = QVBoxLayout(self.form_card)
        
        # Excel 表格项
        self.form_layout.addWidget(StrongBodyLabel("* excel表格"))
        self.row1 = QHBoxLayout()
        self.excel_edit = LineEdit()
        self.excel_edit.setPlaceholderText("请选择账号 Excel...")
        self.excel_btn = PushButton("文件")
        self.row1.addWidget(self.excel_edit)
        self.row1.addWidget(self.excel_btn)
        self.form_layout.addLayout(self.row1)

        # 附件项
        self.form_layout.addWidget(StrongBodyLabel("* 附件"))
        self.row2 = QHBoxLayout()
        self.file_edit = LineEdit()
        self.file_edit.setPlaceholderText("请选择要发送的附件...")
        self.file_btn = PushButton("文件")
        self.row2.addWidget(self.file_edit)
        self.row2.addWidget(self.file_btn)
        self.form_layout.addLayout(self.row2)
        
        self.form_layout.addStretch(1)
        self.content.addWidget(self.form_card, 2)
        
        # 右侧占位
        self.right_placeholder = CardWidget()
        self.right_placeholder.setStyleSheet("background: #fcfcfc;")
        self.content.addWidget(self.right_placeholder, 3)
        
        self.main_layout.addLayout(self.content)

        # --- 3. 底部日志区 ---
        self.log_card = CardWidget()
        self.log_card.setFixedHeight(250)
        self.log_layout = QVBoxLayout(self.log_card)
        self.log_layout.addWidget(CaptionLabel("运行日志"))
        self.log_text = TextEdit()
        self.log_text.setReadOnly(True)
        self.log_layout.addWidget(self.log_text)
        self.main_layout.addWidget(self.log_card)

        # 事件绑定
        self.excel_btn.clicked.connect(self.select_excel)
        self.file_btn.clicked.connect(self.select_file)
        self.start_btn.clicked.connect(self.start_task)

    def select_excel(self):
        p, _ = QFileDialog.getOpenFileName(self, "选择Excel", "", "*.xlsx")
        if p: self.excel_edit.setText(p)

    def select_file(self):
        p, _ = QFileDialog.getOpenFileName(self, "选择附件", "", "*.*")
        if p: self.file_edit.setText(p)

    def start_task(self):
        e = self.excel_edit.text()
        f = self.file_edit.text()
        if not e or not f:
            InfoBar.error("提示", "请完整填写文件路径！", parent=self.window())
            return
            
        self.log_text.clear()
        self.start_btn.setEnabled(False)
        self.worker = AutomationWorker(e, f)
        self.worker.log_signal.connect(lambda t: self.log_text.append(f"[{time.strftime('%H:%M:%S')}] {t}"))
        self.worker.finished_signal.connect(lambda: self.start_btn.setEnabled(True))
        self.worker.start()

class RPAWindow(FluentWindow):
    def __init__(self):
        super().__init__()
        setTheme(Theme.LIGHT)
        
        # 页面初始化
        self.main_page = ConfigPage(self)
        self.main_page.setObjectName("main_page")
        
        # 添加侧边栏
        self.addSubInterface(self.main_page, FIF.APPLICATION, "我的程序")
        
        self.setWindowTitle("RPA 自动化发信助手")
        self.resize(1100, 850)

if __name__ == "__main__":
    app = QApplication(sys.argv)
    w = RPAWindow()
    w.show()
    sys.exit(app.exec())