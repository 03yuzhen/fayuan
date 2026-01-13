import sys
import time
from PySide6.QtWidgets import QApplication, QWidget, QVBoxLayout
from qfluentwidgets import PushButton, setTheme, Theme, InfoBar, InfoBarPosition
from playwright.sync_api import sync_playwright

class MyWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("我的 RPA 自动化测试")
        self.resize(400, 200)
        
        # 设置布局
        self.layout = QVBoxLayout(self)
        
        # 创建一个漂亮的按钮
        self.btn = PushButton("点击启动：自动打开百度并搜索")
        self.layout.addWidget(self.btn)
        
        # 绑定按钮点击事件
        self.btn.clicked.connect(self.start_automation)

    def start_automation(self):
        # 在界面上方弹出一个通知
        InfoBar.success(
            title='正在启动',
            content="正在调用 Playwright 驱动浏览器...",
            orient=Qt.Horizontal,
            isClosable=True,
            position=InfoBarPosition.TOP,
            duration=2000,
            parent=self
        )
        
        # 核心自动化逻辑
        with sync_playwright() as p:
            # 启动浏览器，headless=False 让你能看到它在动
            browser = p.chromium.launch(headless=False)
            page = browser.new_page()
            
            # 访问网站
            page.goto("https://www.baidu.com")
            
            # 填入文字
            page.fill("#kw", "我学会用 Python 做自动化啦！")
            
            # 点击搜索按钮
            page.click("#su")
            
            # 停留 5 秒钟让你观察结果
            time.sleep(5)
            browser.close()

if __name__ == "__main__":
    from PySide6.QtCore import Qt
    # 设置深色皮肤，更有科技感
    setTheme(Theme.DARK)
    
    app = QApplication(sys.argv)
    window = MyWindow()
    window.show()
    sys.exit(app.exec())