# pdfall.py
"""
PDF税务信息处理主程序
功能：根据PDF内容特征自动选择处理模块
"""

import os
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pdfplumber
from datetime import datetime
import pandas as pd
import subprocess
import sys

# 导入pdf5模块的函数
try:
    from pdf5 import (
        extract_tax_info_from_pdf,
        save_all_to_excel,
        get_pdf_files
    )
    PDF5_AVAILABLE = True
except ImportError as e:
    print(f"警告: 导入pdf5模块失败 - {e}")
    PDF5_AVAILABLE = False

try:
    from pdf9 import PDFTaxExtractorModule
    PDF9_AVAILABLE = True
except ImportError:
    print("警告: 未找到pdf9模块，部分功能可能不可用")
    PDF9_AVAILABLE = False


class PDFTaxMainProcessor:
    """PDF税务信息主处理器"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("PDF税务信息智能处理系统")
        self.root.geometry("900x1100")
        
        # 绑定窗口关闭事件
        self.root.protocol("WM_DELETE_WINDOW", self.safe_exit)
        
        # 初始化变量
        self.folder_path = ""
        self.pdf_files = []
        self.processing_results = []
        self.custom_tax_types = []
        
        # 创建UI组件
        self.create_widgets()
    
    def create_widgets(self):
        """创建用户界面"""
        # 标题
        title_label = tk.Label(self.root, text="PDF税务信息智能处理系统", 
                              font=("Arial", 16, "bold"), fg="blue")
        title_label.pack(pady=20)
        
        # 说明文本
        desc_text = """系统说明：
1. 自动检测PDF文件内容特征，智能选择处理模块
2. 包含'xxxx-xx-xx至xxxx-xx-xx'格式时间数据 → 使用高级模块(pdf9)
3. 不包含上述格式时间数据 → 使用基础模块(pdf5)
4. 支持自定义税种查询，自定义税种将优先匹配和显示
5. 处理完成后可选择保存路径和文件名"""
        
        desc_label = tk.Label(self.root, text=desc_text, justify=tk.LEFT, 
                             font=("Arial", 10), bg="#f0f0f0", relief=tk.GROOVE)
        desc_label.pack(pady=10, padx=20, fill=tk.X)
        
        # 模块状态显示
        status_frame = tk.Frame(self.root)
        status_frame.pack(pady=5, fill=tk.X, padx=20)
        
        pdf5_status = "✓ 可用" if PDF5_AVAILABLE else "✗ 不可用"
        pdf9_status = "✓ 可用" if PDF9_AVAILABLE else "✗ 不可用"
        
        status_text = f"模块状态: pdf5模块 {pdf5_status} | pdf9模块 {pdf9_status}"
        status_label = tk.Label(status_frame, text=status_text, 
                               font=("Arial", 10), fg="green" if PDF5_AVAILABLE else "red")
        status_label.pack(anchor=tk.W)
        
        # 自定义税种输入区域
        custom_tax_frame = tk.Frame(self.root)
        custom_tax_frame.pack(pady=10, fill=tk.X, padx=20)
        
        custom_tax_label = tk.Label(custom_tax_frame, text="自定义税种（多个用逗号分隔，将优先匹配）:", 
                                   font=("Arial", 11, "bold"))
        custom_tax_label.pack(anchor=tk.W, padx=5)
        
        custom_tax_desc = tk.Label(custom_tax_frame, text="例如: 营业税,车船税,关税,文化事业建设费", 
                                  font=("Arial", 9), fg="gray")
        custom_tax_desc.pack(anchor=tk.W, padx=5)
        
        self.custom_tax_entry = tk.Entry(custom_tax_frame, width=80)
        self.custom_tax_entry.pack(fill=tk.X, padx=5, pady=5)
        
        # 税种显示区域
        tax_display_frame = tk.Frame(self.root)
        tax_display_frame.pack(pady=10, fill=tk.X, padx=20)
        
        tax_display_label = tk.Label(tax_display_frame, text="当前查询的税种类型:", 
                                    font=("Arial", 11, "bold"))
        tax_display_label.pack(anchor=tk.W, padx=5)
        
        # 创建滚动文本框显示税种
        tax_display_text_frame = tk.Frame(tax_display_frame)
        tax_display_text_frame.pack(fill=tk.X, padx=5, pady=5)
        
        self.tax_display_text = tk.Text(tax_display_text_frame, width=80, height=4, 
                                       wrap=tk.WORD, font=("Arial", 9))
        self.tax_display_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        tax_scrollbar = tk.Scrollbar(tax_display_text_frame, orient=tk.VERTICAL, 
                                   command=self.tax_display_text.yview)
        tax_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tax_display_text.config(yscrollcommand=tax_scrollbar.set)
        
        # 更新税种显示按钮
        update_tax_btn = tk.Button(tax_display_frame, text="更新税种显示", 
                                  command=self.update_tax_display, 
                                  font=("Arial", 9), bg="#607D8B", fg="white")
        update_tax_btn.pack(anchor=tk.W, padx=5, pady=5)
        
        # 文件夹选择区域
        folder_frame = tk.Frame(self.root)
        folder_frame.pack(pady=10, fill=tk.X, padx=20)
        
        folder_label = tk.Label(folder_frame, text="选择PDF文件夹:", 
                               font=("Arial", 12, "bold"))
        folder_label.pack(anchor=tk.W, padx=5)
        
        folder_input_frame = tk.Frame(folder_frame)
        folder_input_frame.pack(fill=tk.X, pady=5)
        
        self.folder_entry = tk.Entry(folder_input_frame, width=60)
        self.folder_entry.pack(side=tk.LEFT, padx=10, fill=tk.X, expand=True)
        
        folder_btn = tk.Button(folder_input_frame, text="选择文件夹", 
                              command=self.select_folder, bg="#4CAF50", fg="white")
        folder_btn.pack(side=tk.LEFT, padx=5)
        
        # 文件列表区域
        file_list_frame = tk.Frame(self.root)
        file_list_frame.pack(pady=10, fill=tk.BOTH, expand=True, padx=20)
        
        file_list_label = tk.Label(file_list_frame, text="PDF文件列表：", 
                                  font=("Arial", 11, "bold"))
        file_list_label.pack(anchor=tk.W, padx=5)
        
        self.file_listbox = tk.Listbox(file_list_frame, width=100, height=12)
        self.file_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)
        
        scrollbar = tk.Scrollbar(file_list_frame, orient=tk.VERTICAL, 
                                command=self.file_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.file_listbox.config(yscrollcommand=scrollbar.set)
        
        # 处理结果区域
        result_frame = tk.Frame(self.root)
        result_frame.pack(pady=10, fill=tk.X, padx=20)
        
        result_label = tk.Label(result_frame, text="处理结果：", 
                               font=("Arial", 11, "bold"))
        result_label.pack(anchor=tk.W, padx=5)
        
        self.result_text = tk.Text(result_frame, width=100, height=8)
        self.result_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        result_scrollbar = tk.Scrollbar(self.result_text)
        result_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.result_text.config(yscrollcommand=result_scrollbar.set)
        
        # 进度区域
        progress_frame = tk.Frame(self.root)
        progress_frame.pack(pady=10, fill=tk.X, padx=20)
        
        self.progress_label = tk.Label(progress_frame, text="准备就绪", 
                                      font=("Arial", 10))
        self.progress_label.pack(anchor=tk.W, padx=5)
        
        self.progress_bar = ttk.Progressbar(progress_frame, orient=tk.HORIZONTAL, 
                                           length=100, mode='determinate')
        self.progress_bar.pack(fill=tk.X, padx=5, pady=5)
        
        # 按钮区域
        button_frame = tk.Frame(self.root)
        button_frame.pack(pady=20)
        
        analyze_btn = tk.Button(button_frame, text="分析PDF特征", 
                               command=self.analyze_pdfs, 
                               font=("Arial", 12), bg="#2196F3", fg="white")
        analyze_btn.pack(side=tk.LEFT, padx=10)
        
        process_btn = tk.Button(button_frame, text="开始处理", 
                               command=self.start_processing, 
                               font=("Arial", 12), bg="#FF9800", fg="white")
        process_btn.pack(side=tk.LEFT, padx=10)
        
        exit_btn = tk.Button(button_frame, text="退出", 
                            command=self.safe_exit, 
                            font=("Arial", 12), bg="#f44336", fg="white")
        exit_btn.pack(side=tk.LEFT, padx=10)
        
        # 初始化税种显示
        self.update_tax_display()
    
    def safe_exit(self):
        """安全退出程序"""
        try:
            # 询问用户是否确认退出
            if messagebox.askokcancel("退出", "确定要退出程序吗？"):
                # 销毁主窗口
                self.root.destroy()
                # 完全退出程序
                sys.exit(0)
        except Exception as e:
            # 如果出现异常，强制退出
            sys.exit(1)
    
    def get_all_tax_types(self):
        """获取所有支持的税种类型"""
        # 基础税种列表
        base_tax_types = [
            # 滞纳金税种
            "企业所得税(滞纳金)", "增值税(滞纳金)", "个人所得税(滞纳金)", "消费税(滞纳金)",
            "房产税(滞纳金)", "城镇土地使用税(滞纳金)", "印花税(滞纳金)", "城市维护建设税(滞纳金)",
            "教育费附加(滞纳金)", "地方教育附加(滞纳金)", "土地增值税(滞纳金)", "契税(滞纳金)",
            "资源税(滞纳金)", "环境保护税(滞纳金)",
            
            # 正常税种
            "企业所得税", "增值税", "个人所得税", "消费税", "房产税", "城镇土地使用税",
            "印花税", "城市维护建设税", "教育费附加", "地方教育附加", "土地增值税", "契税",
            "资源税", "环境保护税",
            
            # 其他收入
            "税务部门罚没收入", "水土保持补偿费收入"
        ]
        
        return base_tax_types
    
    def update_tax_display(self):
        """更新税种显示"""
        # 获取自定义税种
        custom_tax_text = self.custom_tax_entry.get().strip()
        custom_tax_types = []
        if custom_tax_text:
            custom_tax_types = [tax.strip() for tax in custom_tax_text.split(',') if tax.strip()]
        
        # 获取基础税种
        base_tax_types = self.get_all_tax_types()
        
        # 清空显示
        self.tax_display_text.delete(1.0, tk.END)
        
        # 显示自定义税种（如果有）
        if custom_tax_types:
            self.tax_display_text.insert(tk.END, "★ 自定义税种（优先匹配）:\n", "custom")
            for i, tax_type in enumerate(custom_tax_types, 1):
                self.tax_display_text.insert(tk.END, f"  {i}. {tax_type}\n", "custom")
            self.tax_display_text.insert(tk.END, "\n")
        
        # 显示基础税种
        self.tax_display_text.insert(tk.END, "基础税种:\n", "base")
        for i, tax_type in enumerate(base_tax_types, 1):
            self.tax_display_text.insert(tk.END, f"  {i}. {tax_type}\n", "base")
        
        # 配置标签样式
        self.tax_display_text.tag_configure("custom", foreground="red", font=("Arial", 9, "bold"))
        self.tax_display_text.tag_configure("base", foreground="black", font=("Arial", 9))
        
        # 更新总数显示
        total_tax_count = len(custom_tax_types) + len(base_tax_types)
        self.tax_display_text.insert(tk.END, f"\n总计: {total_tax_count} 种税种类型", "total")
        self.tax_display_text.tag_configure("total", foreground="blue", font=("Arial", 9, "bold"))
    
    def select_folder(self):
        """选择文件夹并显示PDF文件"""
        self.folder_path = filedialog.askdirectory()
        if self.folder_path:
            self.folder_entry.delete(0, tk.END)
            self.folder_entry.insert(0, self.folder_path)
            
            # 使用pdf5模块的函数获取PDF文件
            if PDF5_AVAILABLE:
                try:
                    pdf_paths = get_pdf_files(self.folder_path)
                    self.pdf_files = [os.path.basename(pdf_path) for pdf_path in pdf_paths]
                except Exception as e:
                    self.update_result(f"获取PDF文件列表失败: {e}")
                    # 备用方法获取PDF文件
                    self.pdf_files = [f for f in os.listdir(self.folder_path) 
                                    if f.lower().endswith(".pdf")]
            else:
                # 备用方法获取PDF文件
                self.pdf_files = [f for f in os.listdir(self.folder_path) 
                                if f.lower().endswith(".pdf")]
            
            # 显示文件列表
            self.file_listbox.delete(0, tk.END)
            for file in self.pdf_files:
                self.file_listbox.insert(tk.END, file)
            
            self.update_result(f"找到 {len(self.pdf_files)} 个PDF文件")
            self.progress_label.config(text=f"找到 {len(self.pdf_files)} 个PDF文件")
    
    def analyze_pdfs(self):
        """分析PDF文件特征"""
        if not self.folder_path:
            messagebox.showwarning("警告", "请先选择文件夹")
            return
        
        if not self.pdf_files:
            messagebox.showwarning("警告", "所选文件夹中没有PDF文件")
            return
        
        # 获取自定义税种
        custom_tax_text = self.custom_tax_entry.get().strip()
        self.custom_tax_types = []
        if custom_tax_text:
            self.custom_tax_types = [tax.strip() for tax in custom_tax_text.split(',') if tax.strip()]
            self.update_result(f"自定义税种: {', '.join(self.custom_tax_types)}")
        
        # 显示当前查询的税种总数
        total_tax_count = len(self.custom_tax_types) + len(self.get_all_tax_types())
        self.update_result(f"当前查询的税种类型总数: {total_tax_count} 种")
        
        self.update_result("开始分析PDF文件特征...\n")
        self.progress_bar['value'] = 0
        
        analysis_results = []
        total_files = len(self.pdf_files)
        
        for i, file in enumerate(self.pdf_files):
            file_path = os.path.join(self.folder_path, file)
            self.progress_label.config(text=f"分析中: {file}")
            
            try:
                # 提取PDF文本
                text = self.extract_pdf_text(file_path)
                
                # 检测时间格式特征
                has_period_format = self.detect_period_format(text)
                module_type = "pdf9" if has_period_format and PDF9_AVAILABLE else "pdf5"
                
                result = {
                    'file': file,
                    'module': module_type,
                    'has_period': has_period_format,
                    'text_length': len(text)
                }
                analysis_results.append(result)
                
                self.update_result(f"✓ {file}: 使用{module_type}模块" + 
                                 f" ({'有' if has_period_format else '无'}时间范围格式)")
                
            except Exception as e:
                self.update_result(f"✗ {file}: 分析失败 - {str(e)}")
                analysis_results.append({
                    'file': file,
                    'module': 'pdf5',  # 默认使用pdf5模块
                    'error': str(e)
                })
            
            # 更新进度
            self.progress_bar['value'] = (i + 1) / total_files * 100
            self.root.update()
        
        self.analysis_results = analysis_results
        self.progress_label.config(text="分析完成")
        self.update_result("\n分析完成！点击'开始处理'进行数据处理")
    
    def detect_period_format(self, text):
        """检测是否包含xxxx-xx-xx至xxxx-xx-xx格式的时间数据"""
        # 匹配格式：xxxx-xx-xx至xxxx-xx-xx
        period_pattern = r'\d{4}-\d{2}-\d{2}至\d{4}-\d{2}-\d{2}'
        return bool(re.search(period_pattern, text))
    
    def extract_pdf_text(self, file_path):
        """从PDF提取文本"""
        try:
            all_text = ""
            with pdfplumber.open(file_path) as pdf:
                for page in pdf.pages:
                    text = page.extract_text()
                    if text:
                        all_text += text + "\n"
            return all_text
        except Exception as e:
            raise Exception(f"PDF读取失败: {str(e)}")
    
    def start_processing(self):
        """开始处理PDF文件"""
        if not hasattr(self, 'analysis_results'):
            messagebox.showwarning("警告", "请先点击'分析PDF特征'")
            return
        
        if not PDF5_AVAILABLE:
            messagebox.showerror("错误", "pdf5模块不可用，无法进行处理")
            return
        
        # 获取自定义税种
        custom_tax_text = self.custom_tax_entry.get().strip()
        self.custom_tax_types = []
        if custom_tax_text:
            self.custom_tax_types = [tax.strip() for tax in custom_tax_text.split(',') if tax.strip()]
            self.update_result(f"使用自定义税种: {', '.join(self.custom_tax_types)}")
        
        # 显示当前查询的税种信息
        total_tax_count = len(self.custom_tax_types) + len(self.get_all_tax_types())
        self.update_result(f"当前查询的税种类型总数: {total_tax_count} 种")
        if self.custom_tax_types:
            self.update_result(f"其中自定义税种: {len(self.custom_tax_types)} 种")
        
        # 统计模块使用情况
        module_stats = {'pdf5': 0, 'pdf9': 0, 'error': 0}
        for result in self.analysis_results:
            module_stats[result['module']] += 1
        
        self.update_result("开始处理PDF文件...\n")
        self.progress_bar['value'] = 0
        
        all_extracted_data = []
        total_files = len([r for r in self.analysis_results if r.get('error') is None])
        processed_count = 0
        
        for i, result in enumerate(self.analysis_results):
            if result.get('error'):
                self.update_result(f"跳过 {result['file']}: {result['error']}")
                continue
            
            file_path = os.path.join(self.folder_path, result['file'])
            self.progress_label.config(text=f"处理中: {result['file']}")
            
            try:
                if result['module'] == 'pdf9' and PDF9_AVAILABLE:
                    # 使用pdf9模块处理
                    try:
                        pdf9_extractor = PDFTaxExtractorModule()
                        # 设置自定义税种
                        if self.custom_tax_types:
                            pdf9_extractor.set_custom_tax_types(self.custom_tax_types)
                        
                        # 提取税务信息
                        tax_records = pdf9_extractor.extract_tax_info(file_path, result['file'])
                        
                        if tax_records:
                            # 转换为统一格式
                            for record in tax_records:
                                unified_record = {
                                    "文件名": result['file'],
                                    "税种": record.get('税种', ''),
                                    "税款所属时期": record.get('税款所属时期', ''),
                                    "税款所属时期起": self.extract_period_start(record.get('税款所属时期', '')),
                                    "税款所属时期止": self.extract_period_end(record.get('税款所属时期', '')),
                                    "入库日期": record.get('入(退)库日期', ''),
                                    "实缴金额": self.clean_amount(record.get('实缴(退)金额', 0)),
                                    "提取时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                    "处理模块": "pdf9"
                                }
                                all_extracted_data.append(unified_record)
                            
                            self.update_result(f"✓ {result['file']}: pdf9模块处理成功" + 
                                             f" ({len(tax_records)}条记录)")
                        else:
                            self.update_result(f"✗ {result['file']}: pdf9模块未提取到数据，回退到pdf5模块")
                            # 回退到pdf5模块
                            result['module'] = 'pdf5'
                            # 继续处理，不增加processed_count
                            continue
                        
                    except Exception as e:
                        self.update_result(f"✗ {result['file']}: pdf9模块处理失败，回退到pdf5模块 - {str(e)}")
                        # 回退到pdf5模块
                        result['module'] = 'pdf5'
                        # 继续处理，不增加processed_count
                        continue
                
                # 使用pdf5模块处理
                if result['module'] == 'pdf5':
                    # 设置pdf5模块的自定义税种
                    if self.custom_tax_types:
                        try:
                            from pdf5 import set_custom_tax_types
                            set_custom_tax_types(self.custom_tax_types)
                        except ImportError:
                            pass
                    
                    # 使用pdf5模块的函数处理
                    tax_records = extract_tax_info_from_pdf(file_path)
                    
                    if tax_records:
                        # 转换为统一格式
                        for record in tax_records:
                            unified_record = {
                                "文件名": result['file'],
                                "税种": record.get('税种', ''),
                                "税款所属时期": record.get('税款所属时期', ''),
                                "税款所属时期起": record.get('税款所属时期起', ''),
                                "税款所属时期止": record.get('税款所属时期止', ''),
                                "入库日期": record.get('入库日期', ''),
                                "实缴金额": record.get('实缴金额', 0),
                                "提取时间": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                                "处理模块": "pdf5"
                            }
                            all_extracted_data.append(unified_record)
                        
                        self.update_result(f"✓ {result['file']}: pdf5模块处理成功" + 
                                         f" ({len(tax_records)}条记录)")
                    else:
                        self.update_result(f"✗ {result['file']}: pdf5模块未提取到数据")
                
                processed_count += 1
                
            except Exception as e:
                self.update_result(f"✗ {result['file']}: 处理失败 - {str(e)}")
            
            # 更新进度
            self.progress_bar['value'] = processed_count / total_files * 100
            self.root.update()
        
        # 生成最终Excel文件
        if all_extracted_data:
            self.generate_final_excel(all_extracted_data)
            self.progress_label.config(text="处理完成！")
            self.update_result(f"\n处理完成！共提取 {len(all_extracted_data)} 条记录")
            
            # 显示自定义税种统计
            if self.custom_tax_types:
                custom_tax_count = 0
                for record in all_extracted_data:
                    if record['税种'] in self.custom_tax_types:
                        custom_tax_count += 1
                self.update_result(f"其中自定义税种记录: {custom_tax_count} 条")
            
            messagebox.showinfo("成功", "处理完成！Excel文件已生成")
        else:
            self.progress_label.config(text="处理完成，但未提取到数据")
            self.update_result("\n处理完成，但未提取到任何有效数据")
            messagebox.showwarning("警告", "未提取到任何有效数据")
    
    def extract_period_start(self, period_text):
        """从期间文本中提取开始日期"""
        if not period_text:
            return ""
        if '至' in period_text:
            parts = period_text.split('至')
            return parts[0].strip() if len(parts) > 0 else ""
        return period_text
    
    def extract_period_end(self, period_text):
        """从期间文本中提取结束日期"""
        if not period_text:
            return ""
        if '至' in period_text:
            parts = period_text.split('至')
            return parts[1].strip() if len(parts) > 1 else ""
        return period_text
    
    def clean_amount(self, amount):
        """清理金额数据"""
        if not amount:
            return 0
        try:
            # 移除逗号和货币符号
            clean_amount = str(amount).replace(',', '').replace('¥', '').replace('￥', '')
            return float(clean_amount)
        except (ValueError, TypeError):
            return 0
    
    def generate_final_excel(self, data):
        """生成最终的Excel文件"""
        try:
            # 创建DataFrame
            df = pd.DataFrame(data)
            
            # 询问用户是否自定义保存路径和文件名
            save_path = self.ask_save_path()
            if not save_path:
                self.update_result("用户取消保存操作")
                return
            
            # 写入Excel
            with pd.ExcelWriter(save_path, engine='openpyxl') as writer:
                # 总表
                df.to_excel(writer, sheet_name='总表', index=False)
                
                # 按税种分表（自定义税种排在前面）
                tax_types = df['税种'].unique()
                
                # 排序：自定义税种在前，其他税种在后
                sorted_tax_types = []
                # 先添加自定义税种
                for custom_tax in self.custom_tax_types:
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
                
                # 按处理模块分表
                modules = df['处理模块'].unique()
                for module in modules:
                    if module:
                        module_df = df[df['处理模块'] == module]
                        sheet_name = f"{module}模块"
                        module_df.to_excel(writer, sheet_name=sheet_name, index=False)
                
                # 添加统计信息工作表
                self.add_statistics_sheet(writer, df)
            
            self.update_result(f"Excel文件已生成: {save_path}")
            
            # 自动打开文件
            self.open_file(save_path)
            
        except Exception as e:
            self.update_result(f"生成Excel文件失败: {str(e)}")
            raise
    
    def ask_save_path(self):
        """询问用户保存路径和文件名"""
        try:
            # 生成默认文件名
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            default_filename = f"税务信息智能汇总_{timestamp}.xlsx"
            default_path = os.path.join(self.folder_path, default_filename)
            
            # 询问用户是否自定义保存
            choice = messagebox.askyesno(
                "保存选项", 
                f"默认保存位置：{default_path}\n\n是否自定义选择保存位置和文件名？\n\n"
                "选择'是'：自定义选择保存位置和文件名\n"
                "选择'否'：使用默认位置和文件名"
            )
            
            if choice:
                # 用户选择自定义保存
                save_path = filedialog.asksaveasfilename(
                    title="保存Excel文件",
                    defaultextension=".xlsx",
                    filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
                    initialfile=f"税务信息智能汇总_{timestamp}.xlsx"
                )
                if not save_path:  # 用户取消选择
                    return None
                return save_path
            else:
                # 用户选择默认保存
                return default_path
                
        except Exception as e:
            self.update_result(f"保存路径选择失败: {str(e)}，使用默认路径")
            # 出错时使用默认路径
            return os.path.join(self.folder_path, default_filename)
    
    def add_statistics_sheet(self, writer, df):
        """添加统计信息工作表"""
        try:
            stats_data = []
            
            # 统计总记录数
            stats_data.append(["总记录数", len(df)])
            
            # 如果有自定义税种，显示自定义税种信息
            if self.custom_tax_types:
                stats_data.append(["", ""])
                stats_data.append(["自定义税种", ""])
                stats_data.append([", ".join(self.custom_tax_types), ""])
            
            # 统计各税种记录数（自定义税种排在前面）
            tax_stats = df['税种'].value_counts()
            stats_data.append(["", ""])
            stats_data.append(["各税种记录数", ""])
            
            # 先显示自定义税种
            custom_tax_found = False
            for tax_type in self.custom_tax_types:
                if tax_type in tax_stats:
                    stats_data.append([f"★ {tax_type}", tax_stats[tax_type]])
                    custom_tax_found = True
            
            # 如果有自定义税种，添加分隔线
            if custom_tax_found:
                stats_data.append(["-" * 20, "-" * 10])
            
            # 再显示其他税种
            for tax_type, count in tax_stats.items():
                if tax_type not in self.custom_tax_types:
                    stats_data.append([tax_type, count])
            
            # 统计金额汇总
            if '实缴金额' in df.columns:
                stats_data.append(["", ""])
                stats_data.append(["金额统计", ""])
                
                total_amount = df['实缴金额'].sum()
                positive_amount = df[df['实缴金额'] > 0]['实缴金额'].sum()
                negative_amount = df[df['实缴金额'] < 0]['实缴金额'].sum()
                positive_count = len(df[df['实缴金额'] > 0])
                negative_count = len(df[df['实缴金额'] < 0])
                
                stats_data.append(["正数金额记录数", positive_count])
                stats_data.append(["负数金额记录数", negative_count])
                stats_data.append(["正数金额总和", f"{positive_amount:.2f}"])
                stats_data.append(["负数金额总和", f"{negative_amount:.2f}"])
                stats_data.append(["净金额", f"{total_amount:.2f}"])
            
            # 按处理模块统计
            stats_data.append(["", ""])
            stats_data.append(["处理模块统计", ""])
            module_stats = df['处理模块'].value_counts()
            for module, count in module_stats.items():
                stats_data.append([f"{module}模块", count])
            
            # 创建统计DataFrame
            stats_df = pd.DataFrame(stats_data, columns=["统计项目", "数值"])
            
            # 写入统计工作表
            stats_df.to_excel(writer, sheet_name='统计信息', index=False)
            
        except Exception as e:
            print(f"添加统计信息工作表时出错: {str(e)}")
    
    def open_file(self, file_path):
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
    
    def update_result(self, message):
        """更新结果文本框"""
        self.result_text.insert(tk.END, message + "\n")
        self.result_text.see(tk.END)
        self.root.update()


def main():
    """主函数"""
    root = tk.Tk()
    app = PDFTaxMainProcessor(root)
    root.mainloop()


if __name__ == "__main__":
    main()