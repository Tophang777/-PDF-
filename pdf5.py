import pdfplumber
import re
import tkinter as tk
from tkinter import filedialog
import os
import pandas as pd
import openpyxl
import subprocess
from pathlib import Path

# 全局自定义税种列表
custom_tax_types = []

def set_custom_tax_types(tax_types):
    """设置自定义税种"""
    global custom_tax_types
    if isinstance(tax_types, list):
        custom_tax_types = tax_types
    elif isinstance(tax_types, str):
        custom_tax_types = [tax_types]
    else:
        custom_tax_types = []

def add_custom_tax_type(tax_type):
    """添加单个自定义税种"""
    global custom_tax_types
    if tax_type and tax_type not in custom_tax_types:
        custom_tax_types.append(tax_type)

def get_tax_patterns():
    """获取税种模式，自定义税种优先"""
    # 基础税种列表
    base_tax_patterns = {
        # 滞纳金税种
        '企业所得税(滞纳金)': r'企业所得税\s*\(\s*滞纳金\s*\)',
        '增值税(滞纳金)': r'增值税\s*\(\s*滞纳金\s*\)',
        '个人所得税(滞纳金)': r'个人所得税\s*\(\s*滞纳金\s*\)',
        '消费税(滞纳金)': r'消费税\s*\(\s*滞纳金\s*\)',
        '房产税(滞纳金)': r'房产税\s*\(\s*滞纳金\s*\)',
        '城镇土地使用税(滞纳金)': r'城镇土地使用税\s*\(\s*滞纳金\s*\)',
        '印花税(滞纳金)': r'印花税\s*\(\s*滞纳金\s*\)',
        '城市维护建设税(滞纳金)': r'城市维护建设税\s*\(\s*滞纳金\s*\)',
        '教育费附加(滞纳金)': r'教育费附加\s*\(\s*滞纳金\s*\)',
        '地方教育附加(滞纳金)': r'地方教育附加\s*\(\s*滞纳金\s*\)',
        '土地增值税(滞纳金)': r'土地增值税\s*\(\s*滞纳金\s*\)',
        '契税(滞纳金)': r'契税\s*\(\s*滞纳金\s*\)',
        '资源税(滞纳金)': r'资源税\s*\(\s*滞纳金\s*\)',
        '环境保护税(滞纳金)': r'环境保护税\s*\(\s*滞纳金\s*\)',
        
        # 正常税种
        '企业所得税': r'企业所得税',
        '增值税': r'(?<!土地)增值税',
        '个人所得税': r'个人所得税',
        '消费税': r'消费税',
        '房产税': r'房产税',
        '城镇土地使用税': r'城镇土地使用税',
        '印花税': r'印花税',
        '城市维护建设税': r'城市维护建设税',
        '教育费附加': r'教育费附加',
        '地方教育附加': r'地方教育附加',
        '土地增值税': r'土地增值税',
        '契税': r'契税',
        '资源税': r'资源税',
        '环境保护税': r'环境保护税',
        
        # 其他收入
        '税务部门罚没收入': r'税务部门罚没收入',
        '水土保持补偿费收入': r'水土保持补偿费收入'
    }
    
    # 创建包含自定义税种的模式字典
    all_tax_patterns = {}
    
    # 先添加自定义税种
    for tax_type in custom_tax_types:
        # 转义正则特殊字符
        escaped_tax = re.escape(tax_type)
        all_tax_patterns[tax_type] = escaped_tax
    
    # 再添加基础税种
    all_tax_patterns.update(base_tax_patterns)
    
    return all_tax_patterns

def select_folder():
    """手动选择文件夹"""
    root = tk.Tk()
    root.withdraw()  # 隐藏主窗口
    folder_path = filedialog.askdirectory(
        title="选择包含PDF文件的文件夹"
    )
    return folder_path

def get_pdf_files(folder_path):
    """获取文件夹内所有PDF文件"""
    pdf_files = []
    folder = Path(folder_path)
    
    # 查找所有PDF文件
    for pdf_file in folder.glob("*.pdf"):
        pdf_files.append(pdf_file)
    
    # 递归查找子文件夹中的PDF文件
    for pdf_file in folder.rglob("*.pdf"):
        if pdf_file not in pdf_files:
            pdf_files.append(pdf_file)
    
    print(f"在文件夹中找到 {len(pdf_files)} 个PDF文件:")
    for i, pdf_file in enumerate(pdf_files, 1):
        print(f"  {i}. {pdf_file.name}")
    
    return pdf_files

def extract_dates_info(text):
    """提取所有日期信息，包括完整的税款所属时期和单个日期"""
    # 首先检查是否已经有完整的"xxxx-xx-xx至xxxx-xx-xx"格式
    tax_period_pattern = r'(\d{4}-\d{2}-\d{2})至(\d{4}-\d{2}-\d{2})'
    existing_tax_periods = re.findall(tax_period_pattern, text)
    
    # 提取所有单个日期
    date_pattern = r'\d{4}-\d{2}-\d{2}'
    all_dates = re.findall(date_pattern, text)
    
    print(f"提取到的所有单个日期: {all_dates}")
    
    if existing_tax_periods:
        print("发现完整的税款所属时期格式:")
        for period in existing_tax_periods:
            print(f"  {period[0]}至{period[1]}")
        
        # 当存在完整格式时，将每组的第四条时间数据作为入库日期
        entry_dates = []
        for i in range(3, len(all_dates), 4):  # 从第4个日期开始，每4个一组
            if i < len(all_dates):
                entry_dates.append(all_dates[i])
                print(f"  入库日期组 {len(entry_dates)}: {all_dates[i]} (第{i+1}个日期)")
        
        # 如果按规则没有找到入库日期，使用最后一个日期作为备选
        if not entry_dates and all_dates:
            entry_dates.append(all_dates[-1])
            print(f"  使用备选入库日期: {all_dates[-1]}")
        
        return {
            'tax_periods': existing_tax_periods,
            'entry_dates': entry_dates,
            'has_complete_format': True
        }
    else:
        # 如果没有完整的格式，则按原来的方式处理
        print("未发现完整的税款所属时期格式，按三个一组处理")
        
        # 按三个日期为一组进行处理
        tax_periods = []
        entry_dates = []
        
        for i in range(0, len(all_dates), 3):
            if i + 2 < len(all_dates):  # 确保有完整的三个日期
                tax_period = (all_dates[i], all_dates[i + 2])  # 第一个和第三个日期作为税款所属时期
                entry_date = all_dates[i + 1]  # 第二个日期作为入库日期
                tax_periods.append(tax_period)
                entry_dates.append(entry_date)
                print(f"日期组 {len(tax_periods)}: {tax_period[0]}至{tax_period[1]}, 入库日期: {entry_date}")
            else:
                print(f"剩余日期不足三个: {all_dates[i:]}")
        
        return {
            'tax_periods': tax_periods,
            'entry_dates': entry_dates,
            'has_complete_format': False
        }

def extract_tax_types_with_amounts(text):
    """提取税种信息及其对应的金额 - 修复匹配逻辑"""
    # 使用包含自定义税种的模式
    tax_patterns = get_tax_patterns()
    
    tax_amount_mapping = []
    lines = text.split('\n')
    
    # 显示使用的税种模式
    if custom_tax_types:
        print(f"使用自定义税种: {', '.join(custom_tax_types)}")
    
    # 提取所有金额
    all_amounts = []
    for line_num, line in enumerate(lines):
        # 匹配各种金额格式
        amount_patterns = [
            r'￥\s*(\d{1,3}(?:,\d{3})*\.\d{2})',  # 带￥的千分位金额
            r'￥\s*(\d+\.\d{2})',  # 带￥的普通金额
            r'(\d{1,3}(?:,\d{3})*\.\d{2})',  # 千分位金额
            r'(\d+\.\d{2})'  # 普通金额
        ]
        
        for pattern in amount_patterns:
            matches = list(re.finditer(pattern, line))
            for match in matches:
                try:
                    amount_str = match.group(1)
                    amount = float(amount_str.replace(',', ''))
                    
                    # 检查金额是否合理
                    if 0.01 <= amount <= 100000000:
                        # 检查是否已存在相同金额（在相同位置）
                        exists = False
                        for existing in all_amounts:
                            if (existing['line_number'] == line_num and 
                                abs(existing['position'] - match.start()) < 5):
                                exists = True
                                break
                        
                        if not exists:
                            all_amounts.append({
                                'amount': amount,
                                'line_number': line_num,
                                'position': match.start(),
                                'line_text': line.strip(),
                                'matched': False,
                                'amount_str': amount_str
                            })
                            print(f"  发现金额: {amount_str} -> {amount:,.2f} (行{line_num})")
                            
                except ValueError:
                    continue
    
    # 按行号和位置排序金额
    all_amounts.sort(key=lambda x: (x['line_number'], x['position']))
    print(f"提取到的有效金额数量: {len(all_amounts)}")
    
    # 提取所有税种及其位置
    all_taxes = []
    for line_num, line in enumerate(lines):
        for tax_name, tax_pattern in tax_patterns.items():
            matches = list(re.finditer(tax_pattern, line))
            for match in matches:
                all_taxes.append({
                    'tax_type': tax_name,
                    'line_number': line_num,
                    'position': match.start(),
                    'line_text': line.strip(),
                    'matched': False
                })
    
    # 按行号和位置排序税种
    all_taxes.sort(key=lambda x: (x['line_number'], x['position']))
    print(f"提取到的税种数量: {len(all_taxes)}")
    
    # 一对一匹配税种和金额
    for tax_info in all_taxes:
        if tax_info['matched']:
            continue
            
        best_match = None
        min_distance = float('inf')
        
        for amount_info in all_amounts:
            if amount_info['matched']:
                continue
                
            # 计算距离（考虑行差和位置差）
            line_diff = abs(amount_info['line_number'] - tax_info['line_number'])
            position_diff = abs(amount_info['position'] - tax_info['position'])
            distance = line_diff * 100 + position_diff
            
            # 限制匹配范围（最多相差2行，距离不超过300）
            if line_diff <= 2 and distance < 300 and distance < min_distance:
                min_distance = distance
                best_match = amount_info
        
        if best_match:
            # 标记为已匹配
            tax_info['matched'] = True
            best_match['matched'] = True
            
            tax_amount_mapping.append({
                'tax_type': tax_info['tax_type'],
                'amount': best_match['amount'],
                'line_number': tax_info['line_number'],
                'position': tax_info['position'],
                'line_text': tax_info['line_text'],
                'amount_line': best_match['line_number'],
                'amount_position': best_match['position'],
                'distance': min_distance
            })
            print(f"  ✓ 匹配: '{tax_info['tax_type']}' -> {best_match['amount_str']} (距离: {min_distance})")
    
    # 按行号和位置排序最终结果
    tax_amount_mapping.sort(key=lambda x: (x['line_number'], x['position']))
    
    print(f"最终匹配到的税种-金额对数量: {len(tax_amount_mapping)}")
    for i, tax in enumerate(tax_amount_mapping, 1):
        print(f"  {i}. {tax['tax_type']}: {tax['amount']:,.2f}")
    
    return tax_amount_mapping

def match_tax_with_amounts(tax_amount_mapping, dates_info):
    """将税种与金额进行匹配 - 修复重复数据问题"""
    results = []
    
    tax_periods = dates_info['tax_periods']
    entry_dates = dates_info['entry_dates']
    
    print(f"匹配信息: 税款所属时期数量={len(tax_periods)}, 入库日期数量={len(entry_dates)}")
    print(f"税种金额映射数量: {len(tax_amount_mapping)}")
    
    # 确保每个日期组都有对应的税种和金额
    for i, tax_period in enumerate(tax_periods):
        # 按顺序获取税种和金额
        tax_type = '未知'
        amount = 0
        
        if i < len(tax_amount_mapping):
            # 按顺序使用不同的税种-金额对
            tax_type = tax_amount_mapping[i]['tax_type']
            amount = tax_amount_mapping[i]['amount']
        else:
            # 如果税种数量不足，标记为未知
            tax_type = '未知'
            amount = 0
        
        # 查找对应的入库日期
        entry_date = None
        if i < len(entry_dates):
            entry_date = entry_dates[i]
        elif entry_dates:
            entry_date = entry_dates[-1]
        
        # 处理税款所属时期
        if isinstance(tax_period, tuple) and len(tax_period) == 2:
            tax_period_str = f"{tax_period[0]}至{tax_period[1]}"
            tax_period_start = tax_period[0]
            tax_period_end = tax_period[1]
        else:
            tax_period_str = f"{tax_period[0]}至{tax_period[1]}"
            tax_period_start = tax_period[0]
            tax_period_end = tax_period[1]
        
        result = {
            '税种': tax_type,
            '税款所属时期': tax_period_str,
            '税款所属时期起': tax_period_start,
            '税款所属时期止': tax_period_end,
            '入库日期': entry_date,
            '实缴金额': amount
        }
        results.append(result)
        
        # print(f"匹配结果 {i+1}: 税种={tax_type}, 税款所属时期={tax_period_str}, 入库日期={entry_date}, 金额={amount:,.2f}")
    
    return results

def extract_tax_info_from_pdf(pdf_path):
    """从单个PDF中提取税务信息"""
    try:
        with pdfplumber.open(pdf_path) as pdf:
            text = ""
            for page in pdf.pages:
                text += page.extract_text() + "\n"
        
        print(f"\n{'='*60}")
        print(f"处理文件: {os.path.basename(pdf_path)}")
        print(f"{'='*60}")
        
        # 第一步：提取日期信息
        dates_info = extract_dates_info(text)
        
        # 第二步：提取税种及其对应的金额
        tax_amount_mapping = extract_tax_types_with_amounts(text)
        
        # 第三步：匹配税种和金额
        results = match_tax_with_amounts(tax_amount_mapping, dates_info)
        
        return results
        
    except Exception as e:
        print(f"处理PDF文件时出错: {e}")
        import traceback
        traceback.print_exc()
        return []

def save_all_to_excel(all_results, folder_path):
    """将所有结果保存到一个Excel文件中"""
    try:
        output_file = os.path.join(folder_path, "所有PDF税务信息汇总.xlsx")
        
        # 创建DataFrame，包含所有文件的汇总数据
        all_data = []
        
        for pdf_file, results in all_results.items():
            file_name = os.path.basename(pdf_file)
            for result in results:
                row = {
                    '文件名': file_name,
                    '税种': result['税种'],
                    '税款所属时期': result['税款所属时期'],
                    '税款所属时期起': result['税款所属时期起'],
                    '税款所属时期止': result['税款所属时期止'],
                    '入库日期': result['入库日期'],
                    '实缴金额': result['实缴金额'] if result['实缴金额'] else 0
                }
                all_data.append(row)
        
        df = pd.DataFrame(all_data)
        
        # 创建Excel写入器
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # 写入汇总数据
            df.to_excel(writer, sheet_name='汇总数据', index=False)
            
            # 按税种创建工作表（自定义税种排在前面）
            tax_types = df['税种'].unique()
            
            # 排序：自定义税种在前，其他税种在后
            sorted_tax_types = []
            # 先添加自定义税种
            for custom_tax in custom_tax_types:
                if custom_tax in tax_types:
                    sorted_tax_types.append(custom_tax)
            # 再添加其他税种
            for tax_type in tax_types:
                if tax_type not in sorted_tax_types:
                    sorted_tax_types.append(tax_type)
            
            for tax_type in sorted_tax_types:
                if tax_type and tax_type != '未知':
                    tax_df = df[df['税种'] == tax_type]
                    sheet_name = str(tax_type)[:31]  # Excel工作表名最大31字符
                    tax_df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            # 获取工作表对象进行格式设置
            workbook = writer.book
            worksheet = writer.sheets['汇总数据']
            
            # 设置列宽
            worksheet.column_dimensions['A'].width = 30  # 文件名
            worksheet.column_dimensions['B'].width = 20  # 税种
            worksheet.column_dimensions['C'].width = 25  # 税款所属时期
            worksheet.column_dimensions['D'].width = 15  # 税款所属时期起
            worksheet.column_dimensions['E'].width = 15  # 税款所属时期止
            worksheet.column_dimensions['F'].width = 15  # 入库日期
            worksheet.column_dimensions['G'].width = 15  # 实缴金额
            
            # 设置标题行样式
            header_font = openpyxl.styles.Font(bold=True, color="FFFFFF")
            header_fill = openpyxl.styles.PatternFill(start_color="366092", end_color="366092", fill_type="solid")
            alignment = openpyxl.styles.Alignment(horizontal='center', vertical='center')
            
            for cell in worksheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = alignment
            
            # 设置金额列的数字格式
            for row in range(2, worksheet.max_row + 1):
                worksheet[f'G{row}'].number_format = '#,##0.00'
        
        print(f"\n所有结果已保存到Excel文件: {output_file}")
        return output_file
        
    except Exception as e:
        print(f"保存Excel文件时出错: {e}")
        return None

def open_file(file_path):
    """自动打开文件"""
    try:
        if os.name == 'nt':  # Windows
            os.startfile(file_path)
        elif os.name == 'posix':  # macOS or Linux
            if os.uname().sysname == 'Darwin':  # macOS
                subprocess.run(['open', file_path])
            else:  # Linux
                subprocess.run(['xdg-open', file_path])
        print(f"已自动打开文件: {file_path}")
    except Exception as e:
        print(f"无法自动打开文件: {e}")

def main():
    """主函数"""
    print("=== PDF税务信息批量提取工具 ===")
    
    print("请选择包含PDF文件的文件夹...")
    
    # 选择文件夹
    folder_path = select_folder()
    
    if not folder_path:
        print("未选择文件夹，程序退出。")
        return
    
    print(f"已选择文件夹: {folder_path}")
    
    # 获取所有PDF文件
    pdf_files = get_pdf_files(folder_path)
    
    if not pdf_files:
        print("文件夹中没有找到PDF文件")
        return
    
    # 处理所有PDF文件
    all_results = {}
    total_records = 0
    
    for pdf_file in pdf_files:
        print(f"\n{'='*80}")
        print(f"正在处理: {pdf_file.name}")
        print(f"{'='*80}")
        
        # 提取税务信息
        tax_info = extract_tax_info_from_pdf(pdf_file)
        
        if tax_info:
            all_results[str(pdf_file)] = tax_info
            total_records += len(tax_info)
            print(f"✅ 成功提取 {len(tax_info)} 条记录")
        else:
            print(f"❌ 未提取到税务信息")
    
    # 显示总体结果
    print(f"\n{'='*80}")
    print("批量处理完成!")
    print(f"{'='*80}")
    print(f"处理文件数量: {len(all_results)}")
    print(f"提取记录总数: {total_records}")
    
    # 显示自定义税种统计
    if custom_tax_types:
        custom_tax_count = 0
        for results in all_results.values():
            for result in results:
                if result['税种'] in custom_tax_types:
                    custom_tax_count += 1
        print(f"其中自定义税种记录: {custom_tax_count} 条")
    
    # 保存所有结果到Excel
    if all_results:
        print("\n正在保存所有结果到Excel文件...")
        excel_file = save_all_to_excel(all_results, folder_path)
        
        if excel_file:
            print(f"✅ 所有数据已成功保存到: {excel_file}")
            # 自动打开Excel文件
            open_file(excel_file)
        else:
            print("❌ 保存Excel文件失败")
    else:
        print("❌ 没有提取到任何有效数据")
        

if __name__ == "__main__":
    # 检查依赖库
    try:
        import pandas as pd
        import openpyxl
    except ImportError as e:
        print("缺少必要的依赖库，请安装：")
        print("pip install pandas openpyxl")
        exit(1)
    
    main()