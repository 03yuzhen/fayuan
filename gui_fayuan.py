
import sys
import os
import time
import openpyxl
import ddddocr
from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QIcon
from PySide6.QtWidgets import QApplication, QFileDialog, QVBoxLayout, QHBoxLayout, QWidget, QFrame, QLabel
from qfluentwidgets import (FluentWindow, NavigationItemPosition, SubtitleLabel, setTheme, Theme,
PushButton, PrimaryPushButton, LineEdit, TextEdit, ComboBox,
CardWidget, StrongBodyLabel, CaptionLabel,
FluentIcon as FIF, InfoBar, MessageBoxBase)
from playwright.sync_api import sync_playwright
# ==========================================================
# 0. 资产配置库
# ==========================================================
USER_ASSETS = {
    "黎志": {"user": "13983677164", "pwd": "lizhi123456"}
}

# ==========================================================
# 1. 自动化引擎 (法院登录逻辑)
# ==========================================================
class AutomationWorkerCourt(QThread):
    log_signal = Signal(str)
    finished_signal = Signal()
    def __init__(self, login_info, excel_path, file_path):
        super().__init__()
        self.login_info = login_info
        self.excel_path = excel_path
        self.file_path = file_path

    def run(self):
        user_data_dir = os.path.join(os.getcwd(), "user_data_court")
        ocr = ddddocr.DdddOcr(show_ad=False)
        
        # 定义登录用的 XPath（登录页相对固定，可以保留）
        LOGIN_XP = {
            "律师用户": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[1]/uni-view[2]",
            "密码登录": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[2]/uni-view[2]",
            "账号框": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[3]/uni-view[1]/uni-view/uni-view/uni-input/div/input",
            "密码框": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[3]/uni-view[2]/uni-view/uni-view/uni-input/div/input",
            "验证码图": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[3]/uni-view[3]/uni-view[2]/uni-image/img",
            "验证码框": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[3]/uni-view[3]/uni-view[1]/uni-view/uni-input/div/input",
            "登录按钮": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view[1]/uni-view[4]",
            # 立案流程相关
            "在线立案": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-left-window/div/uni-view/uni-view/uni-view[2]",
            "民事一审": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[1]/uni-view[2]/uni-view[3]/uni-view[2]/uni-view[1]",
            "选择省份": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[2]/uni-view[1]/uni-view/uni-view/uni-view/uni-view[1]",
            "广东省": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[2]/uni-view[1]/uni-view/uni-view/uni-view/uni-view[3]/uni-scroll-view/div/div/div/uni-view[19]/uni-text/span",
            "广州市": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[3]/uni-view[2]/uni-view[2]",
            "黄埔法院": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[3]/uni-view[3]/uni-view/uni-radio-group/uni-label[6]/uni-view/uni-text/span",
            "关闭弹出": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[5]/uni-view/uni-view/uni-view[2]/uni-view/uni-view[2]/uni-view/uni-view/uni-button[2]",
            "为他人申请": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[3]/uni-view[5]/uni-view/uni-radio-group/uni-label[2]/uni-view/uni-text/span",
            "下一步": "xpath=/html/body/uni-app/uni-layout/uni-content/uni-main/uni-page/uni-page-wrapper/uni-page-body/uni-view/uni-view[2]/uni-view[2]/uni-view/uni-view[4]/uni-button"
        }

        try:
            with sync_playwright() as p:
                self.log_signal.emit("启动浏览器...")
                context = p.chromium.launch_persistent_context(
                    user_data_dir, headless=False,
                    args=["--disable-blink-features=AutomationControlled"]
                )
                page = context.pages[0]
                page.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

                page.goto("https://zxfw.court.gov.cn/zxfw/#/pagesGrxx/pc/login/index")
                
                # --- 登录过程 ---
                page.locator(LOGIN_XP["律师用户"]).click()
                time.sleep(1)
                page.locator(LOGIN_XP["密码登录"]).click()
                time.sleep(1)

                for attempt in range(5):
                    self.log_signal.emit(f"登录尝试 {attempt+1}...")
                    page.locator(LOGIN_XP["账号框"]).fill(self.login_info['user'])
                    page.locator(LOGIN_XP["密码框"]).fill(self.login_info['pwd'])
                    
                    captcha_img = page.locator(LOGIN_XP["验证码图"])
                    captcha_img.wait_for(state="visible", timeout=5000)
                    res = ocr.classification(captcha_img.screenshot())
                    
                    c_input = page.locator(LOGIN_XP["验证码框"])
                    c_input.fill(res)
                    c_input.evaluate("(el) => el.dispatchEvent(new Event('input', { bubbles: true }))")
                    # 点击登录按钮
                    page.locator(LOGIN_XP["登录按钮"]).click()

                    # 等待页面跳转完成（最多等待10秒）
                    try:
                        page.wait_for_url("**/login", timeout=3000)
                        # URL还是login，说明登录失败
                        captcha_img.click()
                        time.sleep(1)
                    except:
                        # URL已经变化（不再是login页面），说明登录成功
                        self.log_signal.emit("【成功】登录完成，进入主页！")
                        break

                # --- 登录成功后的跳转逻辑 ---
                self.log_signal.emit("正在定位功能菜单...")

                # 1. 点击左侧“在线立案”
                # 使用 text= 定位，它会寻找包含该文字的元素。增加 force=True 应对 uni-app 的遮挡
                try:
                    self.log_signal.emit("尝试点击【在线立案】菜单...")
                    page.wait_for_selector("text=在线立案", timeout=15000)
                    page.get_by_text("在线立案").click(force=True)
                    time.sleep(3)
                except Exception as e:
                    self.log_signal.emit(f"点击【在线立案】失败，尝试辅助方案: {e}")
                    # 备选方案：通过类名定位 (看你截图，类名是 fd-menu-zxla)
                    page.locator(".fd-menu-zxla").click(force=True)

                # 2. 点击页面中间的“民事一审”
                self.log_signal.emit("尝试点击【民事一审】...")
                page.get_by_text("民事一审").wait_for(state="visible", timeout=10000)
                page.get_by_text("民事一审").click(force=True)
                time.sleep(2)

                # 3. 点击选择省份
                self.log_signal.emit("准备选择法院...")
                try:
                    # 等待元素可见
                    page.locator(LOGIN_XP["选择省份"]).wait_for(state="visible", timeout=10000)
                    page.locator(LOGIN_XP["选择省份"]).click()
                    self.log_signal.emit("成功点击选择省份下拉框")
                except Exception as e:
                    self.log_signal.emit(f"选择省份下拉框点击失败: {e}")
                    page.screenshot(path="debug_select_province.png")
                    # 尝试备用方案：点击"请选择"文字
                    try:
                        page.get_by_text("请选择").first.click()
                        self.log_signal.emit("使用备用方案成功")
                    except:
                        self.log_signal.emit("备用方案也失败")
                time.sleep(1.5)

                # 4. 选择广东省
                self.log_signal.emit("选择广东省...")
                page.locator(LOGIN_XP["广东省"]).click(force=True)
                time.sleep(1.5)

                # 5. 选择广州市
                self.log_signal.emit("选择广州市...")
                page.locator(LOGIN_XP["广州市"]).click(force=True)
                time.sleep(1)

                # 6. 选择黄埔法院
                self.log_signal.emit("选择黄埔区法院...")
                page.locator(LOGIN_XP["黄埔法院"]).click(force=True)
                time.sleep(1)

                # 7. 点击下一步
                self.log_signal.emit("点击下一步...")
                page.locator(LOGIN_XP["下一步"]).click()

                self.log_signal.emit("流程已进入下一步。")
                time.sleep(10)

                context.close()
        except Exception as e:
            self.log_signal.emit(f"运行出错: {e}")
            # 自动截图方便调试
            if 'page' in locals():
                page.screenshot(path="debug_error.png")
        self.finished_signal.emit()
# ==========================================================
# 2. 详情弹窗 (修正了下拉框联动逻辑)
# ==========================================================
class TaskConfigDialog(MessageBoxBase):
    def __init__(self, title, worker_class, parent=None):
        super().__init__(parent)
        self.worker_class = worker_class
        self.title_label = SubtitleLabel(f"程序详情 - {title}")
        self.viewLayout.addWidget(self.title_label)

        self.form_card = CardWidget()
        self.form_layout = QVBoxLayout(self.form_card)
        self.form_layout.setContentsMargins(20, 20, 20, 20)
        self.form_layout.setSpacing(15)

        # 1. 资产选择下拉框
        self.form_layout.addWidget(StrongBodyLabel("* 资产"))
        self.asset_combo = ComboBox()
        # 将人名填入下拉菜单
        names = list(USER_ASSETS.keys())
        self.asset_combo.addItems(names)
        
        # 重点：设置默认占位文字
        self.asset_combo.setPlaceholderText("请选择") 
        # 确保初始状态没有默认选中第一个，这样才会显示“请选择”
        self.asset_combo.setCurrentIndex(-1) 

        self.form_layout.addWidget(self.asset_combo)

        # 2. Excel 业务数据
        self.form_layout.addWidget(StrongBodyLabel("* excel表格"))
        self.row1 = QHBoxLayout()
        self.excel_edit = LineEdit()
        self.excel_btn = PushButton("文件")
        self.row1.addWidget(self.excel_edit); self.row1.addWidget(self.excel_btn)
        self.form_layout.addLayout(self.row1)

        # 3. 附件
        self.form_layout.addWidget(StrongBodyLabel("* 附件 (可选)"))
        self.row2 = QHBoxLayout()
        self.file_edit = LineEdit()
        self.file_btn = PushButton("文件")
        self.row2.addWidget(self.file_edit); self.row2.addWidget(self.file_btn)
        self.form_layout.addLayout(self.row2)
        
        self.viewLayout.addWidget(self.form_card)

        # 4. 日志
        self.log_text = TextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setFixedHeight(300)
        self.viewLayout.addWidget(CaptionLabel("运行日志"))
        self.viewLayout.addWidget(self.log_text)

        # 5. 启动按钮
        self.start_btn = PrimaryPushButton(FIF.PLAY, " 启动自动化流程")
        self.start_btn.setFixedHeight(45)
        self.viewLayout.addWidget(self.start_btn)

        self.widget.setFixedWidth(900)
        self.yesButton.hide()
        self.cancelButton.setText("关闭窗口")

        # 绑定按钮事件
        self.excel_btn.clicked.connect(self.select_excel)
        self.file_btn.clicked.connect(self.select_file)
        self.start_btn.clicked.connect(self.start_run)

    def select_excel(self):
        p, _ = QFileDialog.getOpenFileName(self, "选择Excel", "", "*.xlsx")
        if p: self.excel_edit.setText(p)

    def select_file(self):
        p, _ = QFileDialog.getOpenFileName(self, "选择文件", "", "*.*")
        if p: self.file_edit.setText(p)

    def start_run(self):
        # 获取 ComboBox 当前显示的文字（即选中的人名）
        selected_name = self.asset_combo.text() 
        
        if not selected_name or selected_name == "请选择":
            InfoBar.error("错误", "请先选择一个资产登录人！", parent=self)
            return
        
        if not self.excel_edit.text():
            InfoBar.error("错误", "请选择 Excel 数据文件！", parent=self)
            return

        # 匹配账号密码
        login_info = USER_ASSETS[selected_name]
        self.start_btn.setEnabled(False)
        
        self.worker = self.worker_class(login_info, self.excel_edit.text(), self.file_edit.text())
        self.worker.log_signal.connect(lambda t: self.log_text.append(f"[{time.strftime('%H:%M:%S')}] {t}"))
        self.worker.finished_signal.connect(lambda: self.start_btn.setEnabled(True))
        self.worker.start()

# ==========================================================
# 3. 主界面
# ==========================================================
class ScriptListPage(QFrame):
    def __init__(self, parent=None):
        super().__init__(parent=parent)
        self.layout = QVBoxLayout(self); self.layout.setContentsMargins(30, 40, 30, 30); self.layout.setSpacing(15)
        self.layout.addWidget(SubtitleLabel("我的程序清单"))
        
        card = CardWidget(self)
        l = QHBoxLayout(card)
        btn = PushButton(FIF.PLAY, "")
        l.addWidget(StrongBodyLabel("法院政务登录(资产版)"))
        l.addStretch(1)
        l.addWidget(btn)
        self.layout.addWidget(card)
        btn.clicked.connect(lambda: TaskConfigDialog("法院登录", AutomationWorkerCourt, self.window()).exec())
        self.layout.addStretch(1)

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
    app.exec()