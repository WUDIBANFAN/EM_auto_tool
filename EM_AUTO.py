"""
================================================================================
【整合版】EM自动化脚本 - Grafana下载 + KPM自动操作
整合来源：
  - grafana_auto_download2.0.py (Grafana All Ticket 数据自动下载工具 v2.0)
  - kpm_auto_download3.1.py (KPM自动下载工具 v3.1)
  - edge.bat (Edge浏览器调试模式启动)

整合时间: 2026-05-21
核心改进：单浏览器进程 + 双标签页架构，解决两个程序无法同时控制浏览器的问题
================================================================================
"""

# ==================== 【整合新增】导入模块 ====================
import subprocess
import sys

# ==================== 原有导入（来自 grafana_auto_download2.0.py）====================
from playwright.sync_api import sync_playwright
import time
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from datetime import datetime
import shutil
import schedule

# ==================== 原有导入（来自 kpm_auto_download3.1.py）====================
import threading
import pyautogui
import pygetwindow as gw
from PIL import ImageGrab

# 尝试导入 openpyxl（用于XLSX操作）
try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.utils.exceptions import InvalidFileException
    _has_openpyxl = True  # type: ignore[reportConstantRedefinition]
except ImportError:
    _has_openpyxl = False  # type: ignore[reportConstantRedefinition]
    print("⚠️ openpyxl 未安装，XLSX相关功能将不可用。请执行: pip install openpyxl")


# ============================================================================
# 【整合新增】全局变量 - 统一浏览器实例和双标签页管理
# ============================================================================
playwright_instance = None   # Playwright 实例（统一）
browser = None               # 浏览器实例（统一）
grafana_page = None          # Grafana专用标签页（原 grafana_auto_download2.0.py 的 page）
kpm_page = None              # KPM专用标签页（原 kpm_auto_download3.1.py 的 page）



def keep_awake():
    """每隔5分钟轻微移动鼠标，避免系统判定空闲"""
    while True:
        pyautogui.moveRel(1, 0)  # 移动1像素
        pyautogui.moveRel(-1, 0) # 移回原位置
        time.sleep(300)  # 5分钟执行一次



# ==================== 【整合新增】Edge 浏览器启动函数（原 edge.bat 功能整合）====================
def start_edge_debug_mode():
    """
    启动 Edge 浏览器调试模式（整合自 edge.bat）
    功能：关闭已有Edge进程，以远程调试端口9222重新启动
    """
    print("🌐 【整合新增】正在启动 Edge 调试模式...")
    
    try:
        # 关闭已有的 msedge 进程（对应 edge.bat: taskkill /f /im msedge.exe）
        subprocess.run(["taskkill", "/f", "/im", "msedge.exe"], 
                      capture_output=True, timeout=10)
        print("   ✅ 已关闭已有 Edge 进程")
    except Exception as e:
        print(f"   ⚠️ 关闭Edge进程时出错（可忽略）: {e}")
    
    # 以调试模式启动 Edge（对应 edge.bat 的核心命令）
    # 注意：保持与 edge.bat 一致的调用方式
    edge_path = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
    debug_args = ["--remote-debugging-port=9222"]
    
    try:
        # 使用简单的方式启动 Edge（与 edge.bat 行为一致）
        subprocess.Popen(
            [edge_path] + debug_args,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL
        )
        print("   ✅ Edge 已以调试模式启动 (端口: 9222)")
        
        # 等待浏览器就绪
        time.sleep(3)
        return True
    except Exception as e:
        print(f"   ❌ 启动Edge失败: {e}")
        print("   请手动运行: msedge.exe --remote-debugging-port=9222")
        return False


# ==================== 【整合新增】统一初始化函数 ====================
def init_unified_browser():
    """
    【整合新增】统一浏览器初始化：创建单个浏览器实例 + 双标签页
    - 标签页1: grafana_page → 用于 Grafana 自动下载
    - 标签页2: kpm_page → 用于 KPM 自动操作
    """
    global playwright_instance, browser, grafana_page, kpm_page
    
    print("\n" + "="*70)
    print("【整合新增】正在初始化统一浏览器环境...")
    print("="*70)
    
    # Step 1: 启动 Playwright 并连接到 Edge CDP
    playwright_instance = sync_playwright().start()
    browser = playwright_instance.chromium.connect_over_cdp("http://localhost:9222")
    context = browser.contexts[0]
    
    print("✅ 已连接到 Edge 调试模式")
    
    # Step 2: 创建 Grafana 专用标签页
    grafana_page = context.new_page()
    print("✅ 已创建 Grafana 专用标签页")
    
    # Step 3: 创建 KPM 专用标签页
    kpm_page = context.new_page()
    print("✅ 已创建 KPM 专用标签页")
    
    print("\n📋 标签页分配:")
    print("   • 标签页1 [Grafana] → grafana_auto_download 所有操作")
    print("   • 标签页2 [KPM]      → kpm_auto_download 所有操作")
    print("="*70 + "\n")


# ==================== 【整合新增】标签页切换辅助函数 ====================
def switch_to_grafana_page():
    """【整合新增】切换到 Grafana 标签页（激活该标签页窗口）"""
    if grafana_page:
        grafana_page.bring_to_front()
        time.sleep(0.3)

def switch_to_kpm_page():
    """【整合新增】切换到 KPM 标签页（激活该标签页窗口）"""
    if kpm_page:
        kpm_page.bring_to_front()
        time.sleep(0.3)


# ================================================================================
# 以下为 grafana_auto_download2.0.py 的全部原有代码（保留所有功能和注释）
# 仅将 'page' 变量替换为 'grafana_page'
# ================================================================================

"""
Grafana All Ticket 数据自动下载工具 v2.0
功能：
- 每日定时下载（9:00 / 12:00 / 16:00）
- 自动转换为 XLSX 格式
- 16:00 下载数据同步到 PBI 文件
"""

# ==================== 配置区域 ====================
DOWNLOAD_DIR = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\Grafana_Download\download_files"
PBI_FILE = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\PATEO PBI\WS 4.10 afternoon.xlsx"
GRAFANA_URL = "http://10.83.36.130:3000/d/afh20o6fbhvcwb/sinan-gq?orgId=1&from=now-6h&to=now&timezone=browser"

# ⭐️⭐️⭐️ 方式1：直接指定 CSS 选择器（最可靠）⭐️⭐️⭐️
# 如果你知道目标面板的选择器，直接填在这里，会优先使用这个
# 留空 "" 则使用方式2（文本搜索）
DIRECT_CSS_SELECTOR = r"#\32 6 > div.css-1f8sh1y > div > section"  # ← 表格的CSS选择器（你确认的目标）

# ⭐️⭐️⭐️ 方式2：文本搜索时的索引（从1开始数）⭐️⭐️⭐️
# 仅在 DIRECT_CSS_SELECTOR 为空时使用
ALL_TICKET_INDEX = 2  # ← 找到多个时选第几个

# ⭐️⭐️⭐️ PBI 测试模式 ⭐️⭐️⭐️
# True = 每次下载都执行 PBI 同步（忽略时间限制）
# False = 只有 15:00-17:59 才执行 PBI 同步
TEST_PBI_MODE = True  # ← 测试完改回 False
# ==================================================

# 全局变量（在main()中初始化）
# 【整合说明】原有的 page 变量已替换为 grafana_page，定义见上方全局区域


def init_browser():
    """启动时初始化浏览器并打开 Grafana 页面"""
    # 【整合修改】不再单独初始化浏览器，改为使用统一的 grafana_page
    global grafana_page
    
    print("🌐 正在初始化 Grafana 页面...")
    
    # 切换到 Grafana 标签页
    switch_to_grafana_page()
    
    # 访问 Grafana 仪表盘（程序启动时就进入）
    print(f"📍 正在打开 Grafana: {GRAFANA_URL}")
    grafana_page.goto(GRAFANA_URL)
    grafana_page.wait_for_load_state("networkidle")
    grafana_page.wait_for_timeout(3000)
    
    # 滚动页面确保所有面板都渲染
    grafana_page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
    grafana_page.wait_for_timeout(2000)
    grafana_page.evaluate('window.scrollTo(0, 0)')
    grafana_page.wait_for_timeout(1000)
    
    print(f"✅ Grafana 页面已就绪 | {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")


def refresh_page():
    """刷新 Grafana 页面以获取最新数据"""
    if not grafana_page:
        return
    
    switch_to_grafana_page()
    
    print("🔄 正在刷新 Grafana 页面...")
    grafana_page.goto(GRAFANA_URL)
    grafana_page.wait_for_load_state("networkidle")
    grafana_page.wait_for_timeout(3000)
    
    grafana_page.evaluate('window.scrollTo(0, document.body.scrollHeight)')
    grafana_page.wait_for_timeout(2000)
    grafana_page.evaluate('window.scrollTo(0, 0)')
    grafana_page.wait_for_timeout(1000)
    
    print("✅ 页面刷新完成")


def get_time_folder():
    """根据当前时间返回时段文件夹名称"""
    hour = datetime.now().hour
    if 8 <= hour < 11:
        return "morning"
    elif 11 <= hour < 14:
        return "noon"
    else:
        return "afternoon"


def create_download_path():
    """创建下载路径：日期文件夹/时段文件夹"""
    date_folder = datetime.now().strftime("%m%d")  # 如：0519
    time_folder = get_time_folder()
    
    full_path = os.path.join(DOWNLOAD_DIR, date_folder, time_folder)
    os.makedirs(full_path, exist_ok=True)
    
    return full_path


def csv_to_xlsx(csv_file, xlsx_file):
    """将CSV文件转换为XLSX格式并删除原CSV文件"""
    try:
        df = pd.read_csv(csv_file, encoding='utf-8-sig')
        df.to_excel(xlsx_file, index=False, engine='openpyxl')
        os.remove(csv_file)
        print(f"✅ 已转换并删除CSV: {os.path.basename(xlsx_file)}")
        return True
    except Exception as e:
        print(f"❌ CSV转XLSX失败: {str(e)}")
        return False


def append_to_pbi(xlsx_file, pbi_target_file):
    """将XLSX数据（除第一行表头）追加到PBI目标文件"""
    try:
        source_df = pd.read_excel(xlsx_file)
        target_wb = load_workbook(pbi_target_file)
        target_ws = target_wb.active
        last_row = target_ws.max_row
        
        for idx, row in source_df.iterrows():
            if idx == 0:
                continue
            last_row += 1
            for col_idx, value in enumerate(row.values, start=1):
                if pd.isna(value):
                    value = ""
                target_ws.cell(row=last_row, column=col_idx, value=value)
        
        target_wb.save(pbi_target_file)
        print(f"✅ 已将数据追加到PBI文件: {pbi_target_file}")
        return True
    except Exception as e:
        print(f"❌ 追加数据到PBI失败: {str(e)}")
        return False


def download_grafana_kpm_csv():
    """主下载函数：执行 Grafana 数据下载的完整流程（复用已打开的页面）"""
    global grafana_page
    
    # 【整合修改】确保当前操作的是 Grafana 标签页
    switch_to_grafana_page()
    
    start_time = datetime.now()
    timestamp_str = start_time.strftime("%Y-%m-%d %H_%M_%S")
    current_hour = start_time.hour
    
    print(f"\n{'='*60}")
    print(f"🚀 开始执行下载任务 | 时间: {timestamp_str}")
    print(f"{'='*60}")

    try:
        if not grafana_page:
            raise Exception("浏览器未初始化，请检查启动流程")
        
        refresh_page()
        
        current_url = grafana_page.url
        print(f"   当前URL: {current_url}")
        
        all_ticket_panel = None
        
        # ========== 方式1：直接用 CSS 选择器（最可靠） ==========
        if DIRECT_CSS_SELECTOR and DIRECT_CSS_SELECTOR.strip():
            print(f"\n   🔍 方式1: 使用直接 CSS 选择器")
            print(f"   选择器: {DIRECT_CSS_SELECTOR}")
            
            try:
                element = grafana_page.query_selector(DIRECT_CSS_SELECTOR)
                if element:
                    all_ticket_panel = grafana_page.locator(DIRECT_CSS_SELECTOR)
                    panel_text = all_ticket_panel.text_content() or ""
                    text_preview = panel_text[:150].replace('\n', ' | ').strip()
                    print(f"\n   ✅✅ 找到目标面板！内容预览:")
                    print(f"      {text_preview}...")
                    print(f"\n   ✅ 使用直接 CSS 选择器成功定位！")
                else:
                    print(f"   ⚠️ 直接选择器未找到元素，尝试滚动后再找...")
                    grafana_page.wait_for_timeout(2000)
                    element = grafana_page.query_selector(DIRECT_CSS_SELECTOR)
                    if element:
                        all_ticket_panel = grafana_page.locator(DIRECT_CSS_SELECTOR)
                        panel_text = all_ticket_panel.text_content() or ""
                        print(f"   ✅ 重试后成功！内容: {panel_text[:100]}...")
                    else:
                        print(f"   ❌ 直接选择器仍然失败，切换到方式2")
            except Exception as e:
                print(f"   ❌ 直接选择器错误: {str(e)[:80]}, 切换到方式2")
            
            # ========== 方式2：文本搜索（备选方案） ==========
            if not all_ticket_panel or all_ticket_panel.count() == 0:
                print(f"\n   🔍 方式2: 文本搜索所有包含 'All ticket' 的元素...")
                grafana_page.wait_for_timeout(2000)
                
                all_tickets = grafana_page.locator('text="All ticket"')
                total_found = all_tickets.count()
                
                if total_found == 0:
                    print("   ⚠️ 精确匹配未找到，尝试模糊匹配...")
                    all_tickets = grafana_page.locator('text=/All.?ticket/i')
                    total_found = all_tickets.count()
                    
                if total_found == 0:
                    print("   ⚠️ 模糊匹配也未找到，尝试 has-text 方式...")
                    all_tickets = grafana_page.locator(':has-text("All ticket")')
                    total_found = all_tickets.count()
                
                if total_found == 0:
                    print("   ⚠️ CSS选择器未找到，尝试 JavaScript 搜索...")
                    found_elements = grafana_page.evaluate('''() => {
                        const walker = document.createTreeWalker(
                            document.body,
                            NodeFilter.SHOW_TEXT,
                            {
                                acceptNode: function(node) {
                                    if (node.textContent && node.textContent.toLowerCase().includes('all ticket')) {
                                        return NodeFilter.FILTER_ACCEPT;
                                    }
                                    return NodeFilter.FILTER_REJECT;
                                }
                            }
                        );
                        const results = [];
                        let node;
                        while (node = walker.nextNode()) {
                            const parent = node.parentElement;
                            const text = node.textContent.trim();
                            let container = parent;
                            for (let i = 0; i < 10; i++) {
                                if (!container) break;
                                if (container.tagName === 'SECTION' || 
                                    container.className.includes('panel') ||
                                    container.getAttribute('data-testid')) {
                                    break;
                                }
                                container = container.parentElement;
                            }
                            results.push({
                                text: text,
                                tag: parent ? parent.tagName : 'unknown',
                                className: parent ? parent.className : '',
                                containerTag: container ? container.tagName : 'none',
                                containerClass: container ? container.className : ''
                            });
                        }
                        return results;
                    }''')
                    
                    total_found = len(found_elements)
                    print(f"\n   📋 JavaScript 找到 {total_found} 个包含 'All ticket' 的文本节点:")
                    print(f"   {'='*70}")
                    
                    for i, elem in enumerate(found_elements):
                        marker = " 👈 当前选择" if (i + 1) == ALL_TICKET_INDEX else ""
                        print(f"   第{i+1}个: {elem['text'][:100]}")
                        print(f"           标签: <{elem['tag']}>, class: {str(elem['className'])[:60]}")
                        print(f"           容器: <{elem['containerTag']}>, class: {str(elem['containerClass'])[:60]}{marker}")
                        print(f"   {'─'*66}")
                    
                    print(f"\n   ⚙️ 配置: ALL_TICKET_INDEX = {ALL_TICKET_INDEX}")
                    
                    if ALL_TICKET_INDEX < 1 or ALL_TICKET_INDEX > total_found:
                        print(f"\n❌ 错误！ALL_TICKET_INDEX={ALL_TICKET_INDEX} 超出范围 (共{total_found}个)")
                        raise Exception(f"ALL_TICKET_INDEX={ALL_TICKET_INDEX} 超出范围")
                    
                    target_info = found_elements[ALL_TICKET_INDEX - 1]
                    print(f"\n✅ 已选择第 {ALL_TICKET_INDEX} 个 'All ticket'")
                    
                    try:
                        if target_info['containerTag'] == 'SECTION':
                            all_ticket_panel = grafana_page.locator(f'section:has-text("{target_info["text"]}")').first
                        else:
                            all_ticket_panel = grafana_page.locator(f'text="{target_info["text"]}"').first
                        
                        if all_ticket_panel.count() == 0:
                            raise Exception("Playwright locator failed")
                    except:
                        all_ticket_panel = grafana_page.locator(f'text={target_info["text"]}')
                
                else:
                    print(f"\n   📋 共找到 {total_found} 个包含 'All ticket' 的元素:\n")
                    print(f"   {'='*60}")
                    
                    for i in range(total_found):
                        elem = all_tickets.nth(i)
                        try:
                            parent_panel = elem.locator('xpath=ancestor::section').first
                            if parent_panel.count() > 0:
                                panel_text = parent_panel.text_content()
                                text_preview = panel_text[:200].replace('\n', ' | ').strip()
                            else:
                                text_preview = elem.text_content()[:150].replace('\n', ' | ').strip()
                            
                            marker = " 👈 当前选择" if (i + 1) == ALL_TICKET_INDEX else ""
                            print(f"   第{i+1}个: {text_preview}{marker}")
                        except Exception as e:
                            print(f"   第{i+1}个: (获取内容失败: {str(e)[:40]})")
                        
                        print(f"   {'─'*58}")
                    
                    print(f"\n   ⚙️ 配置: ALL_TICKET_INDEX = {ALL_TICKET_INDEX}")
                    
                    if ALL_TICKET_INDEX < 1 or ALL_TICKET_INDEX > total_found:
                        print(f"\n❌ 错误！ALL_TICKET_INDEX={ALL_TICKET_INDEX} 超出范围 (共{total_found}个)")
                        raise Exception(f"ALL_TICKET_INDEX={ALL_TICKET_INDEX} 超出范围")
                    
                    target_elem = all_tickets.nth(ALL_TICKET_INDEX - 1)
                    all_ticket_panel = target_elem.locator('xpath=ancestor::section').first
                    
                    if all_ticket_panel.count() == 0:
                        all_ticket_panel = target_elem
                    
                    print(f"\n✅ 已选择第 {ALL_TICKET_INDEX} 个 'All ticket' 元素")
            
            # 最终检查
            if not all_ticket_panel or all_ticket_panel.count() == 0:
                raise Exception("所有定位方式都失败了！无法找到 All ticket 面板")
            print(f"\n🎯 成功定位面板！")
            
            # 验证：显示选中面板的关键信息
            try:
                panel_text = all_ticket_panel.text_content()
                print(f"📋 面板内容预览 (前200字符):")
                print(f"   {panel_text[:200]}...")
                
                if "comment" in panel_text and "ticket_number" in panel_text:
                    print("✅✅ 确认：这是正确的 All ticket 数据表格！")
                elif "All Tickets" in panel_text or "Value" in panel_text or "Percent" in panel_text:
                    print("⚠️ 警告：这可能是饼图面板（包含 Value/Percent）")
                else:
                    print("ℹ️ 面板类型未知，继续执行...")
            except Exception as e:
                print(f"   (无法获取面板预览: {str(e)[:50]})")
            
            # 定位面板头部（包含三点菜单按钮）
            try:
                panel_header = all_ticket_panel.locator('xpath=ancestor::div[contains(@class, "panel-header")]').first
                if panel_header.count() > 0 and panel_header.is_visible():
                    print("✅ 找到 panel-header")
                else:
                    panel_header = all_ticket_panel.locator("..").locator("..")
                    print("✅ 使用父级容器作为操作区域")
            except Exception as e:
                print(f"⚠️ header定位异常: {str(e)[:50]}")
                panel_header = all_ticket_panel
            
            panel_header.hover()
            grafana_page.wait_for_timeout(800)
            print("✅ 已悬停，等待菜单按钮出现")
            
            menu_button_found = False
            menu_selectors = [
                "button[aria-label*='menu' i]",
                "button[class*='menu']",
                "button:has(svg path[d*='M12,7'])",
                "button:has(svg[aria-hidden='true'])",
            ]
            
            for menu_sel in menu_selectors:
                try:
                    menu_btn = all_ticket_panel.locator(menu_sel)
                    if menu_btn.count() > 0 and menu_btn.first.is_visible():
                        menu_btn.first.click()
                        menu_button_found = True
                        print(f"✅ 已点击三点菜单 ({menu_sel})")
                        break
                except:
                    continue
            
            if not menu_button_found:
                buttons = all_ticket_panel.locator("button:visible")
                if buttons.count() > 0:
                    buttons.last.click()
                    menu_button_found = True
                    print("✅ 点击了面板内的最后可见按钮")
                else:
                    raise Exception("找不到菜单按钮！")
            
            grafana_page.wait_for_timeout(500)

            # ===== 步骤2：点击 Inspect =====
            print("📍 步骤2: 点击 Inspect...")
            
            inspect_button = grafana_page.locator("#grafana-portal-container > div > div > div > div > div > div:nth-child(3) > div > span")
            inspect_button.wait_for(state="visible", timeout=5000)
            inspect_button.click()
            grafana_page.wait_for_timeout(800)
            print("✅ 已点击 Inspect")

            # ===== 步骤3：点击展开按钮 ">" =====
            print("📍 步骤3: 点击展开按钮...")
            
            expand_button = grafana_page.locator("#grafana-portal-container > div > div > div > div > div > div.css-1mque3k > div > div > div.css-12hvgat > svg")
            expand_button.wait_for(state="visible", timeout=5000)
            expand_button.click()
            grafana_page.wait_for_timeout(1000)
            print("✅ 已点击展开按钮")

            # ===== 步骤4：等待导航栏出现，验证URL变化 =====
            print("📍 步骤4: 等待Inspect导航栏...")
            
            try:
                grafana_page.wait_for_url("**/sinan-gq?**inspect=panel-11**", timeout=10000)
                print("✅ URL已更新为Inspect页面")
            except Exception as e:
                print(f"⚠️ URL未自动更新，当前URL: {grafana_page.url}")
                grafana_page.wait_for_timeout(2000)

            # ===== 步骤5：点击 Download CSV 按钮 =====
            print("📍 步骤5: 点击 Download CSV...")
            
            download_csv_btn = grafana_page.locator("#reactRoot > div > div.main-view > div.rc-drawer.rc-drawer-right.css-el6sfw.rc-drawer-open > div.rc-drawer-content-wrapper.css-cifegn-drawer-content-wrapper-md > div > div > div.css-1xwmgv3 > div > div.css-hduqwi > div.css-1vqrxqx > div > div.css-j8j6q7 > div > div > div > div.css-9drh4b > button")
            
            download_csv_btn.wait_for(state="visible", timeout=8000)
            download_csv_btn.scroll_into_view_if_needed()
            grafana_page.wait_for_timeout(300)
            
            # 创建保存路径
            save_dir = create_download_path()
            csv_filename = f"All ticket-data-{timestamp_str}.csv"
            csv_path = os.path.join(save_dir, csv_filename)
            
            # 开始下载
            with grafana_page.expect_download() as download_info:
                download_csv_btn.click()
            
            # 保存文件到指定目录（Playwright自动从Temp移动）
            download = download_info.value
            download.save_as(csv_path)
            print(f"✅ CSV已下载至: {csv_path}")

            # 关闭页面 - 不再关闭！保持页面打开供下次使用

            # ===== 后处理：转换格式 & 特殊逻辑 =====
            xlsx_filename = csv_filename.replace(".csv", ".xlsx")
            xlsx_path = os.path.join(save_dir, xlsx_filename)
            
            # 转换为XLSX
            if csv_to_xlsx(csv_path, xlsx_path):
                # 判断是否需要同步到PBI文件
                should_sync_pbi = False
                
                if TEST_PBI_MODE:
                    should_sync_pbi = True
                    print(f"\n📍 🧪 测试模式：强制执行PBI同步 (TEST_PBI_MODE=True)")
                elif current_hour >= 15 and current_hour < 18:
                    should_sync_pbi = True
                    print(f"\n📍 时间符合条件({current_hour}:00)，执行PBI同步...")
                
                if should_sync_pbi:
                    print(f"   目标文件: {PBI_FILE}")
                    append_to_pbi(xlsx_path, PBI_FILE)

            end_time = datetime.now()
            duration = (end_time - start_time).total_seconds()
            
            print(f"\n{'='*60}")
            print(f"🎉 任务完成！耗时: {duration:.1f}秒")
            print(f"📁 最终文件: {xlsx_path}")
            print(f"{'='*60}\n")

            return True

    except Exception as e:
        error_msg = f"{str(e)}"
        print(f"\n❌ 自动化执行失败: {error_msg}")
        
        import traceback
        traceback.print_exc()
        
        # 记录错误日志（保存到脚本所在目录）
        script_dir = os.path.dirname(os.path.abspath(__file__))
        error_log_dir = os.path.join(script_dir, "error_logs")
        os.makedirs(error_log_dir, exist_ok=True)
        error_log_file = os.path.join(error_log_dir, f"error_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        with open(error_log_file, "w", encoding="utf-8") as f:
            f.write(f"错误时间: {datetime.now()}\n")
            f.write(f"错误信息: {error_msg}\n\n")
            f.write(traceback.format_exc())
        
        print(f"\n⚠️ 错误日志已保存至: {error_log_file}")
        
        return False


def run_scheduled_task():
    """执行定时任务的包装函数（供schedule调用）"""
    print("\n" + "="*70)
    print(f"⏰ [定时触发] {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*70)
    
    download_grafana_kpm_csv()


# ================================================================================
# 以下为 kpm_auto_download3.1.py 的全部原有代码（保留所有功能和注释）
# 仅将 'page' 变量替换为 'kpm_page'
# ================================================================================

# 全局指定下载目录（KPM专用）
KPM_DOWNLOAD_DIR = r"c:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Sinan_ Infotainment@MLBevo China - 09_Error Management\CSV"

# 全屏截图的保存目录
SAVE_DIR = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\KPM_DOWNLOAD\Screenshots"


# 新增：通用运行状态记录函数（成功/失败都记录+截图）
def record_run_status(page, task_name, status, msg=""):
    """
    记录任务运行状态（成功/失败）并生成页面截图
    :param page: playwright的page对象
    :param task_name: 任务名称（如"功能一"）
    :param status: 运行状态（"成功"/"失败"）
    :param msg: 附加信息（报错信息/成功描述）
    """
    time_str = time.strftime('%Y%m%d_%H%M%S')
    log_time = time.strftime('%Y-%m-%d %H:%M:%S')

    # 创建日志/截图目录（不存在则自动创建，统一保存到脚本所在目录）
    script_dir = os.path.dirname(os.path.abspath(__file__))
    log_folder = os.path.join(script_dir, "run_stability_logs")
    os.makedirs(log_folder, exist_ok=True)

    # 1. 记录运行日志（追加模式）
    log_file_path = os.path.join(log_folder, "run_status_log.txt")
    with open(log_file_path, "a", encoding="utf-8") as f:
        f.write(f"[{log_time}] [{task_name}] 执行{status}\n")
        if msg:
            f.write(f"附加信息: {msg}\n")
        f.write("-" * 50 + "\n")

    # 2. 生成页面截图（full_page=True 截取完整页面，更利于测试分析）
    screenshot_path = os.path.join(log_folder, f"{status}_{task_name}_{time_str}.png")
    try:
        page.screenshot(path=screenshot_path, full_page=True)
        print(f"📸 【RECORD】已生成{status}截图: {screenshot_path}")
    except Exception as e:
        print(f"⚠️ 【RECORD】日志记录成功，但截图失败: {e}")


#新增函数，添加记录报错和截图的功能，并新增全屏截图功能
def handle_error_and_screenshot(page, task_name, error_msg):
    """
    处理异常：保存截图并记录错误日志
    """
    time_str = time.strftime('%Y%m%d_%H%M%S')
    log_time = time.strftime('%Y-%m-%d %H:%M:%S')
    
    # 创建存放错误日志和截图的目录（防报错，统一保存到脚本所在目录）
    script_dir = os.path.dirname(os.path.abspath(__file__))
    log_folder = os.path.join(script_dir, "error_logs")
    os.makedirs(log_folder, exist_ok=True)
    
    # 创建全屏截图子目录
    screenshot_folder = os.path.join(log_folder, "error_logs_screenshot")
    os.makedirs(screenshot_folder, exist_ok=True)
    
    # 1. 记录错误日志
    log_file_path = os.path.join(log_folder, "error_log.txt")
    with open(log_file_path, "a", encoding="utf-8") as f:
        f.write(f"[{log_time}] [{task_name}] 执行失败\n")
        f.write(f"报错原因: {error_msg}\n")
        f.write("-" * 50 + "\n")
        
    # 2. 页面截图
    screenshot_path = os.path.join(log_folder, f"error_{task_name}_{time_str}.png")
    try:
        page.screenshot(path=screenshot_path)
        print(f"📸 已生成错误日志及当前页面截图: {screenshot_path}")
    except Exception as e:
        print(f"⚠️ 记录错误日志成功，但截图失败: {e}")
        
    # 3. 全屏截图
    full_screenshot_path = os.path.join(screenshot_folder, f"error_{task_name}_{time_str}_screenshot.png")
    try:
        img = ImageGrab.grab()
        img.save(full_screenshot_path)
        print(f"📸 已生成错误日志的全屏截图: {full_screenshot_path}")
    except Exception as e:
        print(f"⚠️ 全屏截图失败: {e}")


def auto_handle_session_expiry(page):
    KPM_SAVE_DIR = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\KPM_DOWNLOAD\Screenshots"

    try:
        page.locator('[id="divWhite"]').wait_for(state="visible", timeout=3000)
    except Exception:
        return

    try:
        # 如果当前页面可能已经触发了 Edge 的证书认证弹窗，先尝试关闭它
        if "idp.cloud.vwgroup.com" in page.url or "f5Login.do" in page.url:
            try:
                print("⚠️ 检测到可能的证书认证弹窗，尝试按 Esc 关闭")
                page.keyboard.press("Escape")
                page.wait_for_timeout(1500)
                os.makedirs(KPM_SAVE_DIR, exist_ok=True)
                ImageGrab.grab().save(os.path.join(KPM_SAVE_DIR, time.strftime('%Y%m%d_%H%M%S') + "_cert_close.png"))
            except Exception as e:
                print(f"⚠️ 关闭证书认证弹窗失败: {e}")

        # i. 点击Login按钮并截图
        page.locator('[id="buttonZurAnmeldung"]').click()
        page.wait_for_timeout(3000)
        os.makedirs(KPM_SAVE_DIR, exist_ok=True)
        ImageGrab.grab().save(os.path.join(KPM_SAVE_DIR, time.strftime('%Y%m%d_%H%M%S') + ".png"))

        # ii. & iii. 监听并点击"here"链接，随后截图
        page.locator('text="here"').wait_for(state="visible", timeout=10000)
        page.locator('text="here"').click()
        page.wait_for_timeout(3000)
        ImageGrab.grab().save(os.path.join(KPM_SAVE_DIR, time.strftime('%Y%m%d_%H%M%S') + ".png"))

        # iv. & v. 监听页面跳转，等待元素可见，点击并截图
        page.wait_for_url("**/f5Login.do*", timeout=10000)
        page.locator('[id="problem_middle"]').wait_for(state="visible", timeout=10000)
        page.locator('[id="problem_middle"]').click()
        page.wait_for_timeout(3000)
        ImageGrab.grab().save(os.path.join(KPM_SAVE_DIR, time.strftime('%Y%m%d_%H%M%S') + ".png"))

        url = "https://kpmweb.vw.vwg/kpmweb/problemModular.xhtml?id=10884894"
        page.goto(url, timeout=60000)  #跳转到problem页面

    except Exception:
        pass


#  XLSX 处理工具函数 

def kpm_csv_to_xlsx(csv_path, xlsx_path=None, skiprows=0):  # 【整合修改】函数名加前缀避免冲突
    """将CSV文件转换为XLSX格式，返回xlsx文件路径。如果xlsx_path为None，则同目录同名.xlsx"""
    if xlsx_path is None:
        xlsx_path = os.path.splitext(csv_path)[0] + ".xlsx"

    # 尝试的编码列表（优先 utf-8-sig，兼容 BOM）
    encodings = ["utf-8-sig", "utf-8", "latin-1", "cp1252", "gbk", "iso-8859-1"]
    # 尝试的分隔符（分号优先，因为KPM导出为欧洲格式）
    delimiters = [";", ","]

    try:
        df = None
        used_enc = None
        used_sep = None

        for sep in delimiters:
            for enc in encodings:
                try:
                    df = pd.read_csv(
                        csv_path,
                        encoding=enc,
                        sep=sep,
                        quotechar='"',
                        skiprows=skiprows,
                        on_bad_lines="skip",
                        dtype=str,
                        keep_default_na=False,
                    )
                    used_enc = enc
                    used_sep = sep
                    print(f"📖 检测到CSV: 编码={enc}, 分隔符='{sep}', 跳过前{skiprows}行")
                    break
                except (UnicodeDecodeError, UnicodeError):
                    continue
                except pd.errors.ParserError:
                    continue
            if df is not None:
                break

        if df is None:
            print(f"❌ 无法解析CSV文件: {csv_path}")
            return None

        df.to_excel(xlsx_path, index=False, engine='openpyxl')
        print(f"✅ CSV → XLSX 转换完成: {csv_path} → {xlsx_path}")
        return xlsx_path

    except Exception as e:
        print(f"❌ CSV→XLSX 转换失败: {e}")
        return None


def insert_column1_in_xlsx(xlsx_path, column_n=None):
    """
    在 XLSX 文件的第N列位置插入一个名为 "Column1" 的空列。
    :param xlsx_path: xlsx文件路径
    :param column_n: 插入列的位置（1-based）。如果为None，则自动使用总列数+1（即末尾追加）
    """
    if not _has_openpyxl or not os.path.exists(xlsx_path):
        return False

    try:
        from openpyxl import load_workbook
        wb = load_workbook(xlsx_path)
        ws = wb.active

        if column_n is None:
            column_n = ws.max_column + 1

        ws.insert_cols(column_n)
        ws.cell(row=1, column=column_n, value="Column1")

        wb.save(xlsx_path)
        print(f"✅ 已在第 {column_n} 列插入 Column1: {xlsx_path}")
        return True

    except Exception as e:
        print(f"❌ 插入 Column1 列失败: {e}")
        return False


def append_xlsx_to_target(source_xlsx_path, target_xlsx_path):
    """
    将 source_xlsx 中除第一行（表头）外的所有数据行，追加复制到 target_xlsx 的对应位置。
    :param source_xlsx_path: 源XLSX路径（转换后的文件）
    :param target_xlsx_path: 目标XLSX路径（full data.xlsx 或 slave list.xlsx）
    """
    if not _has_openpyxl:
        return False

    if not os.path.exists(source_xlsx_path):
        print(f"❌ 源文件不存在: {source_xlsx_path}")
        return False

    try:
        from openpyxl import load_workbook, Workbook
        source_wb = load_workbook(source_xlsx_path)
        source_ws = source_wb.active

        if os.path.exists(target_xlsx_path):
            target_wb = load_workbook(target_xlsx_path)
        else:
            target_wb = Workbook()
            target_ws = target_wb.active
            for col_idx in range(1, source_ws.max_column + 1):
                target_ws.cell(row=1, column=col_idx, value=source_ws.cell(row=1, column=col_idx).value)
            target_wb.save(target_xlsx_path)
            target_wb = load_workbook(target_xlsx_path)

        target_ws = target_wb.active

        target_start_row = target_ws.max_row + 1 if target_ws.max_row > 1 else 2

        copied_rows = 0
        for src_row in range(2, source_ws.max_row + 1):
            for col_idx in range(1, source_ws.max_column + 1):
                val = source_ws.cell(row=src_row, column=col_idx).value
                target_ws.cell(row=target_start_row + (src_row - 2), column=col_idx, value=val)
            copied_rows += 1

        target_wb.save(target_xlsx_path)
        print(f"✅ 已将 {copied_rows} 行数据从 {os.path.basename(source_xlsx_path)} 追加到 {target_xlsx_path}")

        source_wb.close()
        target_wb.close()
        return True

    except PermissionError:
        print(f"❌ 权限错误：请关闭目标文件后重试: {target_xlsx_path}")
        return False
    except InvalidFileException:
        print(f"❌ 目标文件格式无效或损坏: {target_xlsx_path}")
        return False
    except Exception as e:
        print(f"❌ 数据复制失败: {e}")
        return False


def process_downloaded_csv_to_target(csv_file_path, target_xlsx_path, cache_dir=None, column_n=None):
    """
    完整流程：CSV → XLSX → 插入Column1 → 追加到目标文件
    :param csv_file_path: 下载的CSV文件完整路径
    :param target_xlsx_path: 目标汇总XLSX路径
    :param cache_dir: 缓存目录，转换后的xlsx放在此目录。如果为None则与CSV同目录
    :param column_n: Column1插入的列号
    """
    if not _has_openpyxl:
        print("❌ openpyxl 未安装，无法处理XLSX")
        return False

    base_name = os.path.splitext(os.path.basename(csv_file_path))[0]
    if cache_dir:
        os.makedirs(cache_dir, exist_ok=True)
        xlsx_path = os.path.join(cache_dir, base_name + ".xlsx")
    else:
        xlsx_path = os.path.splitext(csv_file_path)[0] + ".xlsx"

    result_xlsx = kpm_csv_to_xlsx(csv_file_path, xlsx_path, skiprows=3)
    if not result_xlsx:
        return False

    insert_column1_in_xlsx(result_xlsx, column_n=column_n)

    success = append_xlsx_to_target(result_xlsx, target_xlsx_path)

    if success:
        print(f"🎉 CSV 后处理全流程完成！最终目标: {target_xlsx_path}")

    return success


def task_one_loop(page):
    """功能一：执行一次KPM号输入并回车，等待10分钟"""
    # 【整合修改】确保操作 KPM 标签页
    switch_to_kpm_page()
    
    print(">>> 开始执行功能一：提交KPM号")
    url = "https://kpmweb.vw.vwg/kpmweb/problemModular.xhtml?id=10884894"

    try:
        print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] 正在访问网址...")
        page.goto(url, timeout=60000)

        input_selector = '[id="erfassenForm:erfassenForm:prNummer"]'
        page.locator(input_selector).wait_for(state="visible", timeout=20000)
        page.locator(input_selector).fill("10884894")
        
        page.wait_for_timeout(3000)
       
       #加一个全屏截图以记录状态，检查Bug
        page.wait_for_timeout(3000)
        ImageGrab.grab().save(os.path.join(SAVE_DIR, time.strftime('%Y%m%d_%H%M%S') + ".png"))

        # 模拟回车
        page.locator(input_selector).press("Enter")
        print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] 回车已执行...")

        page.wait_for_timeout(3000)
       
       #加一个全屏截图以记录状态，检查Bug
        page.wait_for_timeout(3000)
        ImageGrab.grab().save(os.path.join(SAVE_DIR, time.strftime('%Y%m%d_%H%M%S') + ".png"))

        # 延时20分钟(120万毫秒)，这里可以更改，只要在28分钟之内就可以
        #page.wait_for_timeout(1200000)

        # 新增：功能一执行成功 - 记录状态+截图
        record_run_status(page, "功能一", "成功", "KPM号提交并进入KPM系统")

    except Exception as e:
        print(f"❌ 功能一执行异常: {e}，1分钟后重试...")
        handle_error_and_screenshot(page, "功能一", str(e))
        time.sleep(60)


def task_two_sequence(page):
    """功能二：一系列点击与导出操作（Sinan ABC Bugs list）"""
    # 【整合修改】确保操作 KPM 标签页
    switch_to_kpm_page()
    
    print("=" * 50)
    print(">>> 开始执行功能二：搜索与导出操作 [定时任务: 4点、13点、16点]")
    print("=" * 50)

    FULL_DATA_XLSX = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\PATEO PBI\full data.xlsx"

    url = "https://kpmweb.vw.vwg/kpmweb/Recherche.action"

    try:
        page.goto(url, timeout=60000)
        page.on("dialog", lambda dialog: dialog.accept())

        print("正在点击 Sinan ABC Bugs...")
        page.locator('[id="PS53696e616e204142432042756773"]').wait_for(state="visible", timeout=15000)
        page.locator('[id="PS53696e616e204142432042756773"]').click()
        page.wait_for_timeout(1000)

        print("正在点击 Search and Export...")
        page.locator('[id="buttonMiddle_Recherche_kpm_recherche_button_suchen_exportieren"]').click()
        page.wait_for_timeout(3000)

        print("正在点击 Overview...")
        page.locator('[id="overview_new_middle"]').click()
        page.wait_for_timeout(1500)

        print("正在点击 Joblist...")
        joblist_selector = '[id="briefkasten_tree_form:briefkasten_tree:0"] > span > span.ui-treenode-label.ui-corner-all'
        page.locator(joblist_selector).click()
        page.wait_for_timeout(1500)

        print("正在勾选左侧复选框...")
        checkbox_selector = '[id="problemForm:jobListe_data"] > tr:nth-child(1) td.ui-selection-column .ui-chkbox-box'
        page.locator(checkbox_selector).click()
        page.wait_for_timeout(1000)

        page.reload()

        print("正在点击下载按钮并启动下载...")
        download_selector = '[id="problemForm:jobListe:0:dokumentDownload"]'

        with page.expect_download(timeout=180000) as download_info:
            page.locator(download_selector).click()

        download = download_info.value

        os.makedirs(KPM_DOWNLOAD_DIR, exist_ok=True)
        final_file_path = os.path.join(KPM_DOWNLOAD_DIR, download.suggested_filename)
        download.save_as(final_file_path)
        print(f"📥 CSV文件已成功下载至目标目录: {final_file_path}")

        print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] 🔄 开始后处理流程...")
        process_downloaded_csv_to_target(
            csv_file_path=final_file_path,
            target_xlsx_path=FULL_DATA_XLSX,
            cache_dir=None,
            column_n=None
        )

        print("=" * 50)
        print(">>> ✅ 功能二执行完毕！")
        print("=" * 50)
        record_run_status(page, "功能二", "成功", f"文件下载并处理后完成，路径：{final_file_path}")

    except Exception as e:
        print(f"❌ 功能二执行失败: {e}")
        handle_error_and_screenshot(page, "功能二", str(e))

def task_three_sequence(page):
    """
    功能三：每天16:00 从KPM下载 Slave CSV 并处理
    """
    # 【整合修改】确保操作 KPM 标签页
    switch_to_kpm_page()
    
    print("=" * 50)
    print(">>> 开始执行功能三：下载 Sinan Slave Tickets [定时任务: 16:00]")
    print("=" * 50)

    SLAVE_DOWNLOAD_DIR = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\slave"
    SLAVE_CACHE_DIR = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\slave"
    SLAVE_LIST_XLSX = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\PATEO PBI\slave list.xlsx"

    url = "https://kpmweb.vw.vwg/kpmweb/Recherche.action"

    try:
        page.goto(url, timeout=60000)
        page.on("dialog", lambda dialog: dialog.accept())

        print("正在点击 Sinan Slave Tickets (Sinan ABC Bugs)...")
        page.locator('[id="PS53696e616e20536c617665205469636b657473"]').wait_for(state="visible", timeout=15000)
        page.locator('[id="PS53696e616e20536c617665205469636b657473"]').click()
        page.wait_for_timeout(1000)

        print("正在点击 Search and Export...")
        page.locator('[id="buttonMiddle_Recherche_kpm_recherche_button_suchen_exportieren"]').click()
        page.wait_for_timeout(3000)

        print("正在点击 Overview...")
        page.locator('[id="overview_new_middle"]').click()
        page.wait_for_timeout(1500)

        print("正在点击 Joblist...")
        joblist_selector = '#briefkasten_tree_form\\:briefkasten_tree\\:0 > span > span.ui-treenode-label.ui-corner-all'
        page.locator(joblist_selector).click()
        page.wait_for_timeout(1500)

        print("正在勾选第一行复选框...")
        checkbox_selector = '#problemForm\\:jobListe_data > tr:nth-child(1) > td.ui-selection-column > div > div.ui-chkbox-box.ui-widget.ui-corner-all.ui-state-default'
        page.locator(checkbox_selector).click()
        page.wait_for_timeout(1000)

        print("⏳ 等待导出准备就绪...")
        page.wait_for_timeout(600000)

        page.reload()

        print("正在点击下载按钮并启动下载...")
        download_selector = '#problemForm\\:jobListe\\:0\\:dokumentDownload'

        with page.expect_download(timeout=180000) as download_info:
            page.locator(download_selector).click()

        download = download_info.value

        os.makedirs(SLAVE_DOWNLOAD_DIR, exist_ok=True)
        final_file_path = os.path.join(SLAVE_DOWNLOAD_DIR, download.suggested_filename)
        download.save_as(final_file_path)
        print(f"📥 Slave CSV 文件已成功下载至目标目录: {final_file_path}")

        print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] 🔄 开始后处理流程...")
        process_downloaded_csv_to_target(
            csv_file_path=final_file_path,
            target_xlsx_path=SLAVE_LIST_XLSX,
            cache_dir=SLAVE_CACHE_DIR,
            column_n=None
        )

        print("=" * 50)
        print(">>> ✅ 功能三执行完毕！")
        print("=" * 50)
        record_run_status(page, "功能三", "成功", f"Slave CSV下载并处理后完成，路径：{final_file_path}")
        return True

    except Exception as e:
        print(f"❌ 功能三执行失败: {e}")
        handle_error_and_screenshot(page, "功能三", str(e))
        return False


def close_smartcard_popup_forever():
    """
    后台线程：每隔 3 秒扫描窗口标题为 'Windows Security' 的弹窗，
    一旦发现，立即关闭它（模拟点击右上角 X）并按下 ESC 键。
    
    注意：程序启动后等待 15 分钟再开始监控，避免影响首次登录
    """
    # 等待 15 分钟后再开始监控（首次登录期间不干扰）
    print("[监控线程] 已启动，等待 15 分钟后开始监控 'Windows Security' 弹窗...")
    time.sleep(15 * 60)  # 15 分钟 = 900 秒
    print("[监控线程] 15 分钟已过，开始监控 'Windows Security' 弹窗...")
    
    while True:
        try:
            windows = gw.getWindowsWithTitle("Windows Security")
            for win in windows:
                if win.visible:
                    win.close()
                    print(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] 🚫 已关闭智能卡弹窗 (标题: {win.title})")
                    pyautogui.press('esc')
                    time.sleep(1)
        except Exception as e:
            print(f"[监控线程] 内部异常（已忽略）: {e}", file=sys.stderr)
        time.sleep(3)

# 【新增】独立监控线程，专门处理会在任何时候弹出的 session 过期问题
def session_expiry_monitor(page):
    """
    独立后台线程：永不停止监控会话过期弹窗
    完全不受定时任务阻塞！
    """
    print("✅ 【独立线程】会话过期监控已启动 → 永久后台运行")
    while True:
        try:
            auto_handle_session_expiry(page)
        except Exception as e:
            print(f"⚠️  监控线程异常，继续运行: {str(e)}")
        time.sleep(2)


# ================================================================================
# 【整合新增】统一主函数 - 整合两个程序的主循环
# ================================================================================
def main():
    """
    【整合版】主函数：统一管理 Grafana 和 KPM 的自动化任务
    
    整合说明：
    - 原 grafana_auto_download2.0.py 使用 schedule 库管理定时任务 (9:00/12:00/16:00)
    - 原 kpm_auto_download3.1.py 使用 while 循环 + hour 判断管理定时任务 (4:00/13:00/16:00)
    - 整合后保留两套定时机制，通过统一的浏览器实例协调运行
    """
    # ==================== 启动 Edge 浏览器（原 edge.bat 功能）====================
    print("""
╔══════════════════════════════════════════════════════════════════╗
║     【整合版】EM自动化脚本 v1.0                                   ║
║     Grafana下载 + KPM自动操作 - 单浏览器双标签页架构              ║
╠══════════════════════════════════════════════════════════════════╣
║  标签页分配:                                                     ║
║   • [Grafana] → All Ticket 数据下载 (09:00/12:00/16:00)         ║
║   • [KPM]      → KPM号提交 + 导出 (04:00/13:00/16:00)           ║
║                                                                  ║
║  按 Ctrl+C 停止程序                                              ║
╚══════════════════════════════════════════════════════════════════╝
    """)
    
    # Step 1: 启动 Edge 调试模式（整合自 edge.bat）
    start_edge_debug_mode()
    
    # Step 2: 统一初始化浏览器 + 双标签页
    init_unified_browser()
    
    # Step 3: 初始化 Grafana 页面
    init_browser()
    
    # Step 4: 启动后台监控线程（来自 kpm_auto_download3.1.py）
    monitor_thread = threading.Thread(target=close_smartcard_popup_forever, daemon=True)
    monitor_thread.start()

    # Step 5: 启动保持唤醒线程（来自 keep_awake 函数）
    keep_awake_thread = threading.Thread(target=keep_awake, daemon=True)
    keep_awake_thread.start()
    
    # 【注意】session 过期检测已整合到主循环中（每轮循环调用 auto_handle_session_expiry）
    # 不再使用独立后台线程，避免 Playwright 跨线程冲突 (greenlet error)
    # 原线程代码: session_expiry_thread = threading.Thread(target=session_expiry_monitor, args=(kpm_page,), daemon=True)

    # ==================== 配置 Grafana 定时任务（来自 grafana_auto_download2.0.py）====================
    schedule.every().day.at("09:00").do(run_scheduled_task).tag('morning-download')
    schedule.every().day.at("12:00").do(run_scheduled_task).tag('noon-download')
    schedule.every().day.at("16:00").do(run_scheduled_task).tag('afternoon-download')

    print("\n✅ 定时任务已配置:")
    print("   📅 [Grafana] 09:00 → morning/")
    print("   📅 [Grafana] 12:00 → noon/")
    print("   📅 [Grafana] 16:00 → afternoon/ + PBI同步")
    print("   📅 [KPM]      04:00 → ABC Bugs导出")
    print("   📅 [KPM]      13:00 → ABC Bugs导出")
    print("   📅 [KPM]      16:00 → ABC Bugs导出 + Slave Tickets导出\n")
    
    # ==================== 先执行 KPM 功能一（进入系统）====================
    print(">>> 【KPM】先执行功能一：进入KPM系统...")
    task_one_loop(kpm_page)
    
    # ==================== 可选：立即执行一次 Grafana 测试下载 ====================
    print("🔍 正在执行首次测试下载...\n")
    run_scheduled_task()
    
    # ==================== 主循环：同时处理两套定时任务 ====================
    # 【整合说明】使用一个统一的 while 循环同时检查：
    #   1. schedule 库的 Grafana 定时任务
    #   2. KPM 的 hour 判断定时任务
    
    executed_hours = set()
    current_date = datetime.now().date()
    
    shortcut_path = r"C:\Users\DWJ5CS3\OneDrive - Dr. Ing. h.c. F. Porsche AG\Desktop\KPM_DOWNLOAD\sinan_uplaod.lnk"
    
    try:
        while True:
            # --- Grafana 定时任务检查 ---
            schedule.run_pending()
            
            # --- KPM 定时任务检查（原 kpm_auto_download3.1.py 逻辑）---
            auto_handle_session_expiry(kpm_page)
            now = datetime.now()

            # 新的一天，清空执行记录
            if now.date() != current_date:
                executed_hours.clear()
                current_date = now.date()

            # 功能二的执行时间点列表（ABC Bugs list 导出）
            task_two_hours = [4, 13, 16]
            # 功能三的执行时间点（Slave Tickets 导出）
            task_three_hours = [16]

            if now.hour in task_two_hours and now.hour not in executed_hours:
                try:
                    # ===== 功能二：ABC Bugs List 下载 =====
                    task_two_sequence(kpm_page)

                    # ===== 功能三：Slave Tickets 下载（仅在16:00执行）=====
                    if now.hour in task_three_hours:
                        print(f"\n[{time.strftime('%Y-%m-%d %H:%M:%S')}] 🔄 16:00 触发功能三：开始下载 Slave Tickets...")
                        task_three_sequence(kpm_page)

                    # 运行上传工具
                    print("等待后将最新下载的csv文件上传grafana...")
                    time.sleep(1)
                    os.startfile(shortcut_path)
                    print("sinan_uploadexe 已启动")

                    executed_hours.add(now.hour)
                except Exception as e:
                    print(f"KPM定时任务执行出错: {e}")
                    handle_error_and_screenshot(kpm_page, "定时任务调用器", str(e))
            
            time.sleep(60)  # 每分钟检查一次
            
    except KeyboardInterrupt:
        print("\n\n👋 程序已停止")
        if playwright_instance:
            playwright_instance.stop()


if __name__ == "__main__":
    main()