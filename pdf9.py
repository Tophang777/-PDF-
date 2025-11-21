import os
import re
import pdfplumber
import pandas as pd
from datetime import datetime


class PDFTaxExtractorModule:
    """
    PDF税务信息提取模块
    功能：从PDF文件中提取税务信息，支持负数金额识别和自定义税种
    """
    
    def __init__(self):
        """初始化提取器"""
        self.extracted_data = []
        self.custom_tax_types = []  # 存储自定义税种
    
    def set_custom_tax_types(self, tax_types):
        """设置自定义税种"""
        if isinstance(tax_types, list):
            self.custom_tax_types = tax_types
        elif isinstance(tax_types, str):
            self.custom_tax_types = [tax_types]
        else:
            self.custom_tax_types = []
    
    def add_custom_tax_type(self, tax_type):
        """添加单个自定义税种"""
        if tax_type and tax_type not in self.custom_tax_types:
            self.custom_tax_types.append(tax_type)
    
    def get_tax_type_pattern(self):
        """获取税种匹配模式，自定义税种优先"""
        # 基础税种列表
        base_tax_types = [
            "企业所得税\(滞纳金\)", "增值税\(滞纳金\)", "个人所得税\(滞纳金\)", "消费税\(滞纳金\)", 
            "房产税\(滞纳金\)", "城镇土地使用税\(滞纳金\)", "印花税\(滞纳金\)", "城市维护建设税\(滞纳金\)", 
            "教育费附加\(滞纳金\)", "地方教育附加\(滞纳金\)", "土地增值税\(滞纳金\)", "契税\(滞纳金\)", 
            "资源税\(滞纳金\)", "环境保护税\(滞纳金\)", "增值税", "企业所得税", "个人所得税", 
            "消费税", "房产税", "城镇土地使用税", "印花税", "城市维护建设税", "教育费附加", 
            "地方教育附加", "土地增值税", "契税", "资源税", "环境保护税", "税务部门罚没收入", 
            "水土保持补偿费收入"
        ]
        
        # 自定义税种排在前面（需要转义特殊字符）
        custom_patterns = []
        for tax_type in self.custom_tax_types:
            # 转义正则特殊字符
            escaped_tax = re.escape(tax_type)
            custom_patterns.append(escaped_tax)
        
        # 合并模式：自定义税种 + 基础税种
        all_patterns = custom_patterns + base_tax_types
        
        # 创建正则模式
        pattern = r'(' + '|'.join(all_patterns) + r')'
        return pattern
    
    def get_pdf_files(self, folder_path):
        """获取文件夹内所有PDF文件"""
        pdf_files = []
        try:
            for file in os.listdir(folder_path):
                if file.lower().endswith(".pdf"):
                    pdf_files.append(os.path.join(folder_path, file))
            return pdf_files
        except Exception as e:
            print(f"获取PDF文件列表失败: {e}")
            return []
    
    def extract_from_folder(self, folder_path):
        """从文件夹中提取所有PDF文件的税务信息"""
        self.extracted_data = []
        
        # 获取PDF文件
        pdf_files = self.get_pdf_files(folder_path)
        if not pdf_files:
            print("所选文件夹中没有PDF文件")
            return []
        
        print(f"找到 {len(pdf_files)} 个PDF文件")
        if self.custom_tax_types:
            print(f"自定义税种: {', '.join(self.custom_tax_types)}")
        
        # 处理每个PDF文件
        for i, file_path in enumerate(pdf_files):
            file_name = os.path.basename(file_path)
            print(f"处理中 ({i+1}/{len(pdf_files)}): {file_name}")
            
            try:
                # 提取PDF中的税务信息
                tax_records = self.extract_tax_info(file_path, file_name)
                if tax_records:
                    self.extracted_data.extend(tax_records)
                    print(f"  ✓ 提取到 {len(tax_records)} 条记录")
                else:
                    print(f"  ⚠ 未提取到任何记录")
            except Exception as e:
                print(f"  ✗ 处理失败: {str(e)}")
        
        print(f"处理完成！共提取 {len(self.extracted_data)} 条税务信息")
        return self.extracted_data
    
    def extract_tax_info(self, file_path, file_name):
        """从PDF文件中提取税务信息（支持提取多个条目）"""
        tax_records = []
        extract_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        
        try:
            with pdfplumber.open(file_path) as pdf:
                all_text = ""
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        all_text += text + "\n"
            
            # 首先尝试提取表格数据（如果PDF包含表格）
            table_records = self.extract_from_table(file_path, file_name, extract_time)
            if table_records:
                tax_records.extend(table_records)
            
            # 如果表格中没有提取到数据，尝试从文本中提取
            if not tax_records:
                # 尝试基于税种分割文本，每个税种对应一条记录
                tax_records = self.extract_multiple_records_from_text(all_text, file_name, extract_time)
            
            return tax_records
        
        except Exception as e:
            print(f"提取 {file_name} 时出错: {str(e)}")
            return []
    
    def extract_multiple_records_from_text(self, all_text, file_name, extract_time):
        """从文本中提取多条税务记录"""
        tax_records = []
        
        # 使用包含自定义税种的模式
        tax_type_pattern = self.get_tax_type_pattern()
        tax_type_matches = list(re.finditer(tax_type_pattern, all_text, re.IGNORECASE))
        
        if tax_type_matches and len(tax_type_matches) > 1:
            # 分割文本为多个税务记录块
            for i in range(len(tax_type_matches)):
                start_idx = tax_type_matches[i].start()
                if i < len(tax_type_matches) - 1:
                    end_idx = tax_type_matches[i + 1].start()
                else:
                    end_idx = len(all_text)
                
                record_block = all_text[start_idx:end_idx]
                record = self.extract_from_text_block(record_block, file_name, extract_time)
                if record:
                    tax_records.append(record)
        
        # 方法2：如果基于税种分割没有找到多条记录，尝试基于金额分割
        if not tax_records:
            # 修改金额模式以支持负数
            amount_pattern = r'[¥￥]?\s*(-?\d+\.\d{2})'
            amount_matches = list(re.finditer(amount_pattern, all_text))
            
            if amount_matches and len(amount_matches) > 1:
                # 分割文本为多个税务记录块
                for i in range(len(amount_matches)):
                    # 向前查找税种信息的起始位置
                    start_idx = max(0, amount_matches[i].start() - 300)
                    if i < len(amount_matches) - 1:
                        end_idx = amount_matches[i + 1].start()
                    else:
                        end_idx = len(all_text)
                    
                    record_block = all_text[start_idx:end_idx]
                    record = self.extract_from_text_block(record_block, file_name, extract_time)
                    if record:
                        tax_records.append(record)
        
        # 方法3：如果以上方法都没有找到多条记录，尝试提取单条记录
        if not tax_records:
            record = self.extract_from_text_block(all_text, file_name, extract_time)
            if record:
                tax_records.append(record)
        
        return tax_records
    
    def extract_from_table(self, file_path, file_name, extract_time):
        """从PDF表格中提取税务信息"""
        try:
            records = []
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    tables = page.extract_tables()
                    for table in tables:
                        if table and len(table) > 1:
                            # 假设第一行是表头
                            headers = [cell.strip() if cell else "" for cell in table[0]]
                            
                            # 查找关键列的索引
                            tax_type_col = -1
                            period_col = -1
                            date_col = -1
                            amount_col = -1
                            
                            for i, header in enumerate(headers):
                                header_lower = header.lower()
                                if any(keyword in header_lower for keyword in ["税种", "税目", "项目"]):
                                    tax_type_col = i
                                elif any(keyword in header_lower for keyword in ["所属时期", "税款所属", "期间", "所属期"]):
                                    period_col = i
                                elif any(keyword in header_lower for keyword in ["入库日期", "缴纳日期", "日期", "入退库日期"]):
                                    date_col = i
                                elif any(keyword in header_lower for keyword in ["金额", "实缴", "合计", "税额", "实缴金额"]):
                                    amount_col = i
                            
                            # 如果找到了足够的关键列，提取数据
                            if tax_type_col != -1 and amount_col != -1:
                                for row in table[1:]:
                                    if not row or all(not cell for cell in row):
                                        continue
                                    
                                    # 确保行有足够的列
                                    if max(tax_type_col, period_col, date_col, amount_col) < len(row):
                                        record = {
                                            "文件名": file_name,
                                            "税种": row[tax_type_col].strip() if tax_type_col < len(row) and row[tax_type_col] else "",
                                            "税款所属时期": row[period_col].strip() if period_col != -1 and period_col < len(row) and row[period_col] else "",
                                            "入(退)库日期": row[date_col].strip() if date_col != -1 and date_col < len(row) and row[date_col] else "",
                                            "实缴(退)金额": row[amount_col].strip() if amount_col < len(row) and row[amount_col] else "",
                                            "提取时间": extract_time
                                        }
                                        
                                        # 验证记录是否有效
                                        if record["税种"] and record["实缴(退)金额"]:
                                            records.append(record)
            return records
        except Exception as e:
            print(f"从表格提取 {file_name} 时出错: {str(e)}")
            return []
    
    def extract_from_text_block(self, text_block, file_name, extract_time):
        """从文本块中提取单条税务记录"""
        record = {
            "文件名": file_name,
            "税种": "",
            "税款所属时期": "",
            "入(退)库日期": "",
            "实缴(退)金额": "",
            "提取时间": extract_time
        }
        
        # 提取税种（使用包含自定义税种的模式）
        tax_type_pattern = self.get_tax_type_pattern()
        match = re.search(tax_type_pattern, text_block, re.IGNORECASE)
        if match:
            record["税种"] = match.group(1).strip()
        
        # 提取税款所属时期
        period_patterns = [
            r'\d{4}-\d{1,2}-\d{1,2}\s*至\s*\d{4}-\d{1,2}-\d{1,2}',
            r'\d{4}-\d{1,2}-\d{1,2}至\d{4}-\d{1,2}-\d{1,2}',
            r'\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日\s*至\s*\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日',
            r'(\d{4}-\d{1,2}-\d{1,2}\s*至\s*\d{4}-\d{1,2}-\d{1,2})',
            r'(\d{4}-\d{1,2}-\d{1,2}\s*至\s*\d{4}-\d{1,2}-\d{1,2})'
        ]
        
        for pattern in period_patterns:
            match = re.search(pattern, text_block)
            if match:
                period_text = match.group(1) if len(match.groups()) > 0 else match.group(0)
                record["税款所属时期"] = period_text.strip()
                break
        
        # 如果未找到完整期间，尝试查找单月期间
        if not record["税款所属时期"]:
            single_period_patterns = [
                r'\d{4}-\d{1,2}-\d{1,2}',
                r'\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日',
                r'(\d{4}-\d{1,2}-\d{1,2})',
                r'所属时期[：:\s]*(\d{4}-\d{1,2}-\d{1,2})'
            ]
            
            for pattern in single_period_patterns:
                match = re.search(pattern, text_block)
                if match:
                    period_text = match.group(1) if len(match.groups()) > 0 else match.group(0)
                    record["税款所属时期"] = period_text.strip()
                    break
        
        # 提取入(退)库日期
        date_patterns = [
            r'入\(退\)库日期[：:\s]*(\d{4}-\d{1,2}-\d{1,2})',
            r'入库日期[：:\s]*(\d{4}-\d{1,2}-\d{1,2})',
            r'缴纳日期[：:\s]*(\d{4}-\d{1,2}-\d{1,2})',
            r'(\d{4}-\d{1,2}-\d{1,2})(?![^至]*至)'
        ]
        
        found_date = False
        for pattern in date_patterns:
            match = re.search(pattern, text_block)
            if match:
                date_text = match.group(1) if len(match.groups()) > 0 else match.group(0)
                if not self.is_period_date(date_text, record["税款所属时期"]):
                    record["入(退)库日期"] = date_text.strip()
                    found_date = True
                    break
        
        if not found_date:
            all_dates = re.findall(r'\d{4}-\d{1,2}-\d{1,2}', text_block)
            for date in all_dates:
                if not self.is_period_date(date, record["税款所属时期"]):
                    record["入(退)库日期"] = date
                    break
        
        # 提取实缴(退)金额 - 支持负数金额
        amount_patterns = [
            r'[¥￥]?\s*(-?\d+\.\d{2})',
            r'(-?\d{1,3}(?:,\d{3})*\.\d{2})',
            r'实缴\(退\)金额[：:\s]*[¥￥]?\s*(-?\d{1,3}(?:,\d{3})*\.\d{2})',
            r'实缴\(退\)金额[：:\s]*[¥￥]?\s*(-?\d+\.\d{2})',
            r'退库金额[：:\s]*[¥￥]?\s*(-?\d+\.\d{2})',
            r'退款金额[：:\s]*[¥￥]?\s*(-?\d+\.\d{2})',
            r'负?\s*[¥￥]?\s*(\d+\.\d{2})',
            r'-\s*[¥￥]?\s*(\d+\.\d{2})'
        ]
        
        for pattern in amount_patterns:
            match = re.search(pattern, text_block)
            if match:
                amount_text = match.group(1).strip()
                
                # 处理特殊情况：如果匹配到带"负"字但没有负号的金额，添加负号
                if '负' in text_block[match.start():match.start()+10]:
                    if not amount_text.startswith('-'):
                        amount_text = '-' + amount_text
                
                # 处理特殊情况：如果匹配到带"-"符号但没有负号的金额，添加负号
                if '-' in text_block[match.start():match.start()+5]:
                    if not amount_text.startswith('-'):
                        amount_text = '-' + amount_text
                
                record["实缴(退)金额"] = amount_text
                break
        
        # 验证记录是否有效（至少需要税种和金额）
        if record["税种"] and record["实缴(退)金额"]:
            return record
        return None
    
    def is_period_date(self, date, period_text):
        """检查日期是否是税款所属时期的一部分"""
        if not period_text:
            return False
        
        if date in period_text:
            return True
        
        if '至' in period_text:
            dates = period_text.split('至')
            for d in dates:
                if date in d.strip():
                    return True
        
        return False
    
    def save_to_excel(self, data, output_folder, filename_prefix="税务信息汇总"):
        """将提取的数据保存到Excel文件"""
        try:
            # 创建DataFrame
            df = pd.DataFrame(data)
            
            # 处理金额列，确保负数正确显示
            if not df.empty and '实缴(退)金额' in df.columns:
                df['实缴(退)金额'] = df['实缴(退)金额'].astype(str)
            
            # 生成Excel文件名
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            excel_file = os.path.join(output_folder, f"{filename_prefix}_{timestamp}.xlsx")
            
            # 创建Excel写入器
            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                # 写入总表
                df.to_excel(writer, sheet_name='总表', index=False)
                
                # 获取所有税种，自定义税种排在前面
                tax_types = df['税种'].unique()
                # 将自定义税种排在前面
                sorted_tax_types = []
                for custom_tax in self.custom_tax_types:
                    if custom_tax in tax_types:
                        sorted_tax_types.append(custom_tax)
                for tax_type in tax_types:
                    if tax_type not in sorted_tax_types:
                        sorted_tax_types.append(tax_type)
                
                # 为每个税种创建单独的工作表
                for tax_type in sorted_tax_types:
                    if tax_type:
                        tax_df = df[df['税种'] == tax_type]
                        sheet_name = tax_type[:31]
                        tax_df.to_excel(writer, sheet_name=sheet_name, index=False)
                
                # 添加统计信息工作表
                self.add_statistics_sheet(writer, df)
            
            print(f"Excel文件已生成: {excel_file}")
            return excel_file
            
        except Exception as e:
            print(f"生成Excel文件时出错: {str(e)}")
            raise e
    
    def add_statistics_sheet(self, writer, df):
        """添加统计信息工作表"""
        try:
            stats_data = []
            
            # 统计总记录数
            stats_data.append(["总记录数", len(df)])
            
            # 统计各税种记录数（自定义税种排在前面）
            tax_stats = df['税种'].value_counts()
            stats_data.append(["", ""])
            stats_data.append(["各税种记录数", ""])
            
            # 先显示自定义税种
            for tax_type in self.custom_tax_types:
                if tax_type in tax_stats:
                    stats_data.append([f"★ {tax_type}", tax_stats[tax_type]])
            
            # 再显示其他税种
            for tax_type, count in tax_stats.items():
                if tax_type not in self.custom_tax_types:
                    stats_data.append([tax_type, count])
            
            # 统计金额汇总（区分正负）
            if '实缴(退)金额' in df.columns:
                stats_data.append(["", ""])
                stats_data.append(["金额统计", ""])
                
                positive_amounts = []
                negative_amounts = []
                
                for amount_str in df['实缴(退)金额']:
                    try:
                        clean_amount = str(amount_str).replace(',', '')
                        amount = float(clean_amount)
                        if amount >= 0:
                            positive_amounts.append(amount)
                        else:
                            negative_amounts.append(amount)
                    except (ValueError, TypeError):
                        continue
                
                stats_data.append(["正数金额记录数", len(positive_amounts)])
                stats_data.append(["负数金额记录数", len(negative_amounts)])
                stats_data.append(["正数金额总和", sum(positive_amounts)])
                stats_data.append(["负数金额总和", sum(negative_amounts)])
                stats_data.append(["净金额", sum(positive_amounts) + sum(negative_amounts)])
            
            # 创建统计DataFrame
            stats_df = pd.DataFrame(stats_data, columns=["统计项目", "数值"])
            
            # 写入统计工作表
            stats_df.to_excel(writer, sheet_name='统计信息', index=False)
            
        except Exception as e:
            print(f"添加统计信息工作表时出错: {str(e)}")


# 防止模块直接运行
if __name__ == "__main__":
    print("这是一个Python模块，请通过其他程序导入使用。")
    print("使用方法：")
    print("from tax_extractor_module import PDFTaxExtractorModule")
    print("extractor = PDFTaxExtractorModule()")
    print("extractor.set_custom_tax_types(['您的自定义税种'])")
    print("data = extractor.extract_from_folder('您的文件夹路径')")
    print("extractor.save_to_excel(data, '输出文件夹路径')")