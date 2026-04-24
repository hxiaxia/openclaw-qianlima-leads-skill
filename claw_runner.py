import os
import sys
import time
import glob
import logging
import pandas as pd
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(levelname)s - %(message)s")
logger = logging.getLogger(__name__)

BASE_URL = "https://qiye.qianlima.com/new_qd_yfbsite/#/infoCenter/SearchNew"
QR_CODE_FILE = "qrcode.png"
SUCCESS_SIGNAL_FILE = "login_success.txt"

REGIONS = {
    "华北": ["北京", "天津", "河北", "山西", "内蒙古", "辽宁", "吉林", "黑龙江", "山东", "河南", "陕西", "甘肃", "青海", "宁夏", "新疆", "西藏", "四川"],
    "华东": ["上海", "江苏", "浙江", "安徽", "福建", "江西", "湖北", "湖南", "重庆", "贵州", "云南"],
    "华南": ["广东", "广西", "海南"]
}

def get_province_region(province_name):
    for region, provinces in REGIONS.items():
        for p in provinces:
            if p in str(province_name):
                return region
    return "未知"

def wait_for_login(page):
    logger.info("正在验证乙方宝系统登录态...")
    page.goto(BASE_URL)
    page.wait_for_load_state("domcontentloaded")
    time.sleep(3)
    
    if "login" in page.url.lower():
        logger.info("[ACTION_REQUIRED] 登录已失效或未登录，准备截图二维码...")
        time.sleep(2)
        page.screenshot(path=QR_CODE_FILE)
        
        # 专门针对 OpenClaw Agent 的标准输出，方便 Agent 捕获
        print("\n=======================================================")
        print(f"🚨 登录需要交互 🚨")
        print(f"已生成二维码截图：{QR_CODE_FILE}")
        print(f"请将此二维码展示给用户。在用户使用微信扫码确认后，请创建一个名为 '{SUCCESS_SIGNAL_FILE}' 的空文件，我将继续执行。")
        print("=======================================================\n")
        
        while not os.path.exists(SUCCESS_SIGNAL_FILE):
            time.sleep(1)
            
        logger.info("检测到成功信号，继续执行操作...")
        os.remove(SUCCESS_SIGNAL_FILE)
        page.goto(BASE_URL)
        time.sleep(3)
    else:
        logger.info("系统已登录，准备开始抓取！")

def download_leads(page, search_terms):
    logger.info(f"正在全自动提取并下载商机数据: {search_terms}")
    if BASE_URL not in page.url:
        page.goto(BASE_URL)
        time.sleep(3)
    
    page.fill(".el-input__inner[placeholder='请输入要搜索的内容']", search_terms)
    
    try:
        page.evaluate('''() => {
            const spans = document.querySelectorAll("span.single-item");
            for(let s of spans) {
                if(s.innerText.includes("近 7 天") || s.innerText.includes("近7天")) {
                    s.click();
                    break;
                }
            }
        }''')
    except Exception as e:
        logger.warning(f"选择近7天失败: {e}")
        
    try:
        page.evaluate('''() => {
            const inputs = document.querySelectorAll("input[placeholder='检索位置']");
            if(inputs.length > 0) inputs[0].click();
        }''')
        time.sleep(1)
        page.evaluate('''() => {
            const spans = document.querySelectorAll("li span");
            for(let s of spans) {
                if(s.innerText.includes("标题检索")) {
                    s.click();
                    break;
                }
            }
        }''')
        time.sleep(1)
    except Exception as e:
        logger.warning(f"选择标题检索失败: {e}")
        
    page.keyboard.press("Enter")
    time.sleep(3)
    
    try:
        with page.expect_download(timeout=45000) as download_info:
            page.evaluate('''() => {
                const btns = document.querySelectorAll("div.export_btn");
                for(let b of btns) {
                    if(b.innerText.includes("批量导出")) {
                        b.click();
                        return;
                    }
                }
                if(btns.length > 0) btns[0].click();
            }''')
            time.sleep(2)
            page.evaluate('''() => {
                const btns = document.querySelectorAll("div.export-btn-text");
                for(let b of btns) {
                    if(b.innerText.includes("立即导出")) {
                        b.click();
                        return;
                    }
                }
                if(btns.length > 0) btns[0].click();
            }''')
            
        download = download_info.value
        filename = f"raw_data_{int(time.time())}.xlsx"
        download.save_as(filename)
        logger.info(f"✅ 成功截获导出文件: {filename}")
        return filename
    except Exception as e:
        logger.error(f"❌ 截获下载异常: {e}")
        return None

def process_and_beautify(seal_file, contract_file):
    logger.info("开始数据清洗、大区合并与格式美化...")
    try:
        df_seal = pd.read_excel(seal_file, engine='xlrd').head(30)
        df_contract = pd.read_excel(contract_file, engine='xlrd').head(30)
    except Exception as e:
        logger.error(f"解析原始 Excel (.xls) 失败: {e}")
        return
        
    def find_region_col(df):
        for col in df.columns:
            if any(x in col for x in ['省', '地', '区域', '项目属地', '位置']):
                return col
        return df.columns[0]
        
    seal_col = find_region_col(df_seal)
    contract_col = find_region_col(df_contract)
    
    df_seal['大区'] = df_seal[seal_col].apply(get_province_region)
    df_contract['大区'] = df_contract[contract_col].apply(get_province_region)
    
    # Beautify styles
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    alt_row_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin', color="BFBFBF"), right=Side(style='thin', color="BFBFBF"),
        top=Side(style='thin', color="BFBFBF"), bottom=Side(style='thin', color="BFBFBF")
    )
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center', wrap_text=True)

    generated_files = []
    
    for region in REGIONS.keys():
        region_seal = df_seal[df_seal['大区'] == region]
        region_contract = df_contract[df_contract['大区'] == region]
        
        filename = f"销售线索_{region}.xlsx"
        try:
            with pd.ExcelWriter(filename, engine='openpyxl') as writer:
                region_seal.to_excel(writer, sheet_name='电子印章', index=False)
                region_contract.to_excel(writer, sheet_name='电子合同', index=False)
                
            # Now apply beautification
            wb = load_workbook(filename)
            for sheet_name in wb.sheetnames:
                ws = wb[sheet_name]
                col_widths = {}
                
                for row_idx, row in enumerate(ws.iter_rows()):
                    is_header = (row_idx == 0)
                    for cell in row:
                        if cell.value:
                            val_str = str(cell.value)
                            char_width = sum([2 if ord(c) > 127 else 1 for c in val_str])
                            optimal_width = min(char_width + 4, 45)
                            
                            if cell.column not in col_widths: col_widths[cell.column] = optimal_width
                            elif optimal_width > col_widths[cell.column]: col_widths[cell.column] = optimal_width

                        cell.border = thin_border
                        if is_header:
                            cell.fill = header_fill
                            cell.font = header_font
                            cell.alignment = align_center
                        else:
                            if row_idx % 2 == 0: cell.fill = alt_row_fill
                            if cell.value and len(str(cell.value)) > 15: cell.alignment = align_left
                            else: cell.alignment = align_center
                                
                for col_idx, width in col_widths.items():
                    ws.column_dimensions[get_column_letter(col_idx)].width = width
            wb.save(filename)
            logger.info(f"✨ 成功生成高品质格式化报表: {filename}")
            generated_files.append(filename)
        except Exception as e:
            logger.error(f"❌ 报表生成失败 {filename}: {e}")
            
    # Cleanup raw files
    try:
        os.remove(seal_file)
        os.remove(contract_file)
    except: pass
    
    print("\n=======================================================")
    print("🎉 Qianlima Sales Leads Extractor 任务完美结束！")
    print(f"生成的最终交付物：{', '.join(generated_files)}")
    print("=======================================================\n")

def run():
    if os.path.exists(SUCCESS_SIGNAL_FILE):
        os.remove(SUCCESS_SIGNAL_FILE)
        
    seal_terms = "电子印章,电子签章,智能印章柜,印章保管柜,电子签,电子合同"
    contract_terms = "合同比对,合同生命周期管理,合同管理,合同审核,合同生成"
    
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context(
            storage_state="playwright_profile" if os.path.exists("playwright_profile") else None,
            accept_downloads=True
        )
        page = context.new_page()
        
        wait_for_login(page)
        
        # Save session context
        context.storage_state(path="playwright_profile")
        
        seal_file = download_leads(page, seal_terms)
        if not seal_file:
            sys.exit("提取电子印章数据失败，终止后续流程。")
            
        contract_file = download_leads(page, contract_terms)
        if not contract_file:
            sys.exit("提取电子合同数据失败，终止后续流程。")
            
        browser.close()
        
    process_and_beautify(seal_file, contract_file)

if __name__ == "__main__":
    run()
