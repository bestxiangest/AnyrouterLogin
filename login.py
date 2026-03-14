import os
import time
import random
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
import openpyxl
from openpyxl.styles import PatternFill

# 配置常量
EXCEL_FILE = "accounts.xlsx"
BASE_URL = "https://anyrouter.top"

# 定义 Excel 的填充颜色（柔和的绿色和红色，看着不刺眼）
FILL_GREEN = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
FILL_RED = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

def init_excel():
    """初始化 Excel 表格。如果不存在则创建，并写入初始的两个账号"""
    if not os.path.exists(EXCEL_FILE):
        print(f"[提示] 未找到 {EXCEL_FILE}，正在自动创建并写入初始模板数据...")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Accounts"
        # 写入表头
        ws.append(["Username", "Password", "Status"])
        
        # 写入你提供的默认账号作为种子数据
        ws.append(["xxx@school.edu.cn", "password", "未执行"])
        
        # 稍微调整一下列宽，让表格好看点
        ws.column_dimensions['A'].width = 35
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 15
        
        wb.save(EXCEL_FILE)
    
    # 返回加载好的工作簿对象
    return openpyxl.load_workbook(EXCEL_FILE)

def run_automation():
    # 1. 加载 Excel 数据
    wb = init_excel()
    ws = wb.active

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100) 
        
        # 从第二行开始遍历（跳过表头）
        for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
            username_cell = row[0]
            password_cell = row[1]
            status_cell = row[2]
            
            username = username_cell.value
            password = password_cell.value
            
            # 如果这行是空的，跳过
            if not username or not password:
                continue

            print(f"\n========== 开始处理账号: {username} ==========")
            
            context = browser.new_context(
                viewport={'width': 1280, 'height': 720},
                user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
            )
            page = context.new_page()

            try:
                # 第一步：打开登录页面
                print("[1/4] 正在打开登录页面...")
                page.goto(f"{BASE_URL}/login")
                page.wait_for_load_state("networkidle")

                # 第二步：处理系统公告弹窗
                try:
                    page.wait_for_selector('h5:has-text("系统公告")', timeout=5000)
                    print("  -> 检测到系统公告弹窗，准备关闭...")
                    page.locator('button', has_text="关闭公告").click()
                    page.wait_for_timeout(1000)
                except Exception:
                    print("  -> 未检测到或无需关闭系统公告弹窗。")

                # 第三步：智能模拟登录操作
                print("[2/4] 正在输入账号密码...")
                try:
                    page.locator('button', has_text="邮箱或用户名").click(timeout=500)
                    print("  -> 点击了“邮箱或用户名”切换按钮。")
                    page.wait_for_timeout(500)
                except Exception:
                    print("  -> 未检测到切换按钮（输入框可能已直接显示），继续下一步。")

                username_input = page.locator('input[type="text"]').first
                username_input.wait_for(state="visible", timeout=10000)
                
                username_input.fill(username)
                page.locator('input[type="password"]').first.fill(password)
                page.wait_for_timeout(500)

                # 回车提交
                page.keyboard.press('Enter')

                # 第四步：进入控制台并等待自动签到 (包含封号判定逻辑)
                print("[3/4] 正在尝试进入控制台...")
                try:
                    # 如果 15 秒内网页 URL 没有变成包含 /console，会触发 PlaywrightTimeoutError
                    page.wait_for_url(f"**/console**", timeout=15000)
                except PlaywrightTimeoutError:
                    print("  -> [警告] 超时未进入控制台！判定为封号或登录失败。")
                    
                    # 修改 Excel 状态为红色封号
                    for cell in row:
                        cell.fill = FILL_RED
                    status_cell.value = "封号/失败"
                    wb.save(EXCEL_FILE) # 实时保存
                    
                    # 直接 continue 进入 finally 关闭网页，然后处理下一个账号
                    continue 

                print("  -> 登录成功，已进入控制台！")
                
                page.wait_for_load_state("networkidle")
                page.wait_for_timeout(4000) 
                print("  -> 签到/活跃度检测已完成！")

                # 第五步：执行退出操作
                print("[4/4] 正在退出账号...")
                page.locator('header button[aria-haspopup="true"]').last.click()
                page.wait_for_timeout(1000)
                
                page.locator('text=退出').click()
                page.wait_for_timeout(2000)
                
                # 到这里说明一切顺利，将 Excel 行标绿
                for cell in row:
                    cell.fill = FILL_GREEN
                status_cell.value = "签到成功"
                wb.save(EXCEL_FILE) # 实时保存
                
                print(f"[成功] 账号 {username} 处理完毕并已安全退出！")

            except Exception as e:
                print(f"[错误] 操作过程中发生未预料的异常: {e}")
                status_cell.value = "执行异常"
                wb.save(EXCEL_FILE)
            
            finally:
                context.close()
                
            sleep_time = random.uniform(1, 1)
            print(f"等待 1 秒后切换下一个账号...")
            time.sleep(sleep_time)

        browser.close()
        print(f"\n========== 所有任务已完成，结果已保存至 {EXCEL_FILE} ==========")

if __name__ == "__main__":
    run_automation()