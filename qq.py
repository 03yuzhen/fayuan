import os
import time
import openpyxl
from playwright.sync_api import sync_playwright

def run_task():
    desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
    excel_path = os.path.join(desktop_path, "账号.xlsx")
    attachment_path = os.path.join(desktop_path, "测试.docx")
    user_data_dir = os.path.join(os.getcwd(), "user_data")

    wb = openpyxl.load_workbook(excel_path)
    sheet = wb.active
    accounts = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[0]: accounts.append({"qq": str(row[0]), "pwd": str(row[1]), "to": str(row[2])})

    with sync_playwright() as p:
        context = p.chromium.launch_persistent_context(
            user_data_dir, headless=False,
            args=["--disable-blink-features=AutomationControlled"],
            viewport={'width': 1280, 'height': 800}
        )
        page = context.pages[0]
        page.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

        for info in accounts:
            try:
                print(f"\n--- 正在处理：{info['qq']} ---")
                page.goto("https://mail.qq.com/")
                page.wait_for_selector("text=写信", timeout=60000)
                
                page.get_by_text("写信").first.click()
                time.sleep(3)
                page.mouse.click(640, 400) 

                # 填收件人
                recipient_label = page.get_by_text("收件人")
                box = recipient_label.bounding_box()
                page.mouse.click(box['x'] + 100, box['y'] + box['height'] / 2)
                page.keyboard.type(info['to'], delay=50)
                page.keyboard.press("Enter")
                
                # 填主题
                page.keyboard.press("Tab")
                page.keyboard.type("自动发货测试", delay=50)

                # 上传附件
                page.locator("input[type='file']").first.set_input_files(attachment_path)
                print("等待上传...")
                time.sleep(10)

                # --- 发送（使用你的路径优化） ---
                # 注意：这里我们点的是按钮容器，而不是里面的 svg 图标
                target_xpath = '//*[@id="mailMainApp"]/div[4]/div[2]/div/div/div/div[1]/div[1]/div[1]/div[1]/div[1]'
                
                try:
                    page.locator(f"xpath={target_xpath}").click(timeout=5000)
                    print("已通过 XPath 点击发送")
                except:
                    page.get_by_role("button", name="发送").click()
                    print("XPath 失效，改用文字点击发送")

                # 必须验证成功！
                print("验证发送状态...")
                page.wait_for_selector("text=已发送", timeout=15000)
                print("【发送成功】")

                # 退出
                page.locator(".frame_header_main_user_info").click()
                page.get_by_text("退出").click()
                time.sleep(5)

            except Exception as e:
                print(f"账号 {info['qq']} 出错: {e}")
                page.screenshot(path=f"error_{info['qq']}.png")
                page.goto("https://mail.qq.com/") # 强制回首页重试

        context.close()

if __name__ == "__main__":
    run_task()