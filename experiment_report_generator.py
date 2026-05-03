import os
import pandas as pd
import numpy as np
import codecs
import tempfile
import shutil
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from datetime import datetime

try:
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    import seaborn as sns
    MATPLOTLIB_AVAILABLE = True
except ImportError:
    MATPLOTLIB_AVAILABLE = False
    print("警告: matplotlib或seaborn未安装，图表功能将不可用")
    print("请运行: pip install matplotlib seaborn")


class ExperimentDataAggregator:
    def __init__(self, data_dir):
        self.data_dir = data_dir
        self.all_data = []
        self.data_files = []
        self.statistics = {}
        self.column_info = {}
        self.encoding_used = {}
        
    def _detect_encoding(self, file_path):
        encodings = ['utf-8-sig', 'utf-8', 'gbk', 'gb2312', 'gb18030', 'latin1']
        
        for encoding in encodings:
            try:
                with codecs.open(file_path, 'r', encoding=encoding) as f:
                    f.read(1024)
                return encoding
            except (UnicodeDecodeError, UnicodeError):
                continue
        
        return 'utf-8'
    
    def _standardize_column_name(self, col_name):
        standardized = col_name.strip()
        standardized = standardized.replace('\ufeff', '')
        return standardized
    
    def _validate_and_standardize_columns(self, df, file_name):
        df.columns = [self._standardize_column_name(col) for col in df.columns]
        
        current_columns = set(df.columns)
        
        if not self.column_info:
            self.column_info = {
                'reference_columns': current_columns,
                'reference_file': file_name,
                'columns_by_file': {}
            }
            self.column_info['columns_by_file'][file_name] = current_columns
            return df, None
        
        reference_columns = self.column_info['reference_columns']
        self.column_info['columns_by_file'][file_name] = current_columns
        
        extra_columns = current_columns - reference_columns
        missing_columns = reference_columns - current_columns
        
        issues = []
        if extra_columns:
            issues.append(f"额外列: {', '.join(extra_columns)}")
        if missing_columns:
            issues.append(f"缺失列: {', '.join(missing_columns)}")
        
        common_columns = reference_columns & current_columns
        if common_columns:
            df = df[list(common_columns) + [col for col in df.columns if col not in reference_columns]]
        
        warning_msg = None
        if issues:
            warning_msg = f"列名不一致 - {'; '.join(issues)}"
        
        return df, warning_msg
        
    def load_csv_files(self):
        print(f"正在从目录加载CSV文件: {self.data_dir}")
        
        if not os.path.exists(self.data_dir):
            raise FileNotFoundError(f"目录不存在: {self.data_dir}")
        
        csv_files = [f for f in os.listdir(self.data_dir) if f.endswith('.csv')]
        
        if not csv_files:
            raise ValueError(f"在目录中未找到CSV文件: {self.data_dir}")
        
        print(f"找到 {len(csv_files)} 个CSV文件")
        
        warnings = []
        
        for csv_file in csv_files:
            file_path = os.path.join(self.data_dir, csv_file)
            try:
                encoding = self._detect_encoding(file_path)
                self.encoding_used[csv_file] = encoding
                
                df = pd.read_csv(file_path, encoding=encoding)
                
                df, warning = self._validate_and_standardize_columns(df, csv_file)
                
                if warning:
                    warnings.append(f"{csv_file}: {warning}")
                    print(f"警告: {csv_file} - {warning}")
                
                df['数据源'] = csv_file
                self.all_data.append(df)
                self.data_files.append(csv_file)
                print(f"成功加载: {csv_file} (编码: {encoding}, 共 {len(df)} 行数据)")
            except Exception as e:
                print(f"加载文件 {csv_file} 时出错: {e}")
        
        if not self.all_data:
            raise ValueError("没有成功加载任何数据文件")
        
        self.column_info['warnings'] = warnings
        
        self.combined_data = pd.concat(self.all_data, ignore_index=True)
        print(f"数据合并完成，总共 {len(self.combined_data)} 行数据")
        return self.combined_data
    
    def calculate_statistics(self):
        print("正在计算统计数据...")
        
        numeric_columns = self.combined_data.select_dtypes(include=[np.number]).columns.tolist()
        
        for col in numeric_columns:
            data = self.combined_data[col].dropna()
            if len(data) > 0:
                self.statistics[col] = {
                    'count': len(data),
                    'mean': data.mean(),
                    'std': data.std(),
                    'min': data.min(),
                    'max': data.max(),
                    'median': data.median()
                }
        
        print("统计计算完成")
        return self.statistics
    
    def get_individual_file_stats(self):
        individual_stats = {}
        for df, file_name in zip(self.all_data, self.data_files):
            numeric_columns = df.select_dtypes(include=[np.number]).columns.tolist()
            file_stats = {}
            for col in numeric_columns:
                data = df[col].dropna()
                if len(data) > 0:
                    file_stats[col] = {
                        'count': len(data),
                        'mean': data.mean(),
                        'std': data.std()
                    }
            individual_stats[file_name] = file_stats
        return individual_stats
    
    def calculate_correlation(self):
        print("正在计算相关性矩阵...")
        
        numeric_data = self.combined_data.select_dtypes(include=[np.number])
        
        if numeric_data.empty or len(numeric_data.columns) < 2:
            print("警告: 数值列不足，无法计算相关性")
            self.correlation_matrix = None
            return None
        
        self.correlation_matrix = numeric_data.corr()
        
        self.correlation_pairs = []
        cols = self.correlation_matrix.columns.tolist()
        for i in range(len(cols)):
            for j in range(i + 1, len(cols)):
                corr_value = self.correlation_matrix.iloc[i, j]
                if not pd.isna(corr_value):
                    self.correlation_pairs.append({
                        'variable1': cols[i],
                        'variable2': cols[j],
                        'correlation': corr_value,
                        'abs_correlation': abs(corr_value)
                    })
        
        self.correlation_pairs.sort(key=lambda x: x['abs_correlation'], reverse=True)
        
        print("相关性分析完成")
        return self.correlation_matrix


class ChartGenerator:
    def __init__(self, aggregator, temp_dir=None):
        self.aggregator = aggregator
        self.temp_dir = temp_dir or tempfile.mkdtemp()
        self.generated_charts = []
        
    def _setup_plot_style(self):
        if not MATPLOTLIB_AVAILABLE:
            return
        
        import warnings
        warnings.filterwarnings('ignore', category=UserWarning, message='Glyph.*missing')
        
        chinese_fonts = [
            'SimHei',
            'Microsoft YaHei',
            'SimSun',
            'KaiTi',
            'FangSong',
            'Arial Unicode MS',
            'Noto Sans CJK SC',
            'WenQuanYi Micro Hei',
            'WenQuanYi Zen Hei',
        ]
        
        found_font = None
        from matplotlib.font_manager import fontManager
        available_fonts = {f.name for f in fontManager.ttflist}
        
        for font in chinese_fonts:
            if font in available_fonts:
                found_font = font
                break
        
        if found_font:
            plt.rcParams['font.sans-serif'] = [found_font] + ['DejaVu Sans']
        else:
            plt.rcParams['font.sans-serif'] = ['Arial Unicode MS', 'DejaVu Sans']
        
        plt.rcParams['axes.unicode_minus'] = False
        plt.rcParams['figure.dpi'] = 150
        plt.rcParams['figure.figsize'] = (10, 6)
        sns.set_style("whitegrid")
        
    def _save_chart(self, chart_name):
        if not MATPLOTLIB_AVAILABLE:
            return None
        
        chart_path = os.path.join(self.temp_dir, f"{chart_name}.png")
        plt.tight_layout()
        plt.savefig(chart_path, dpi=150, bbox_inches='tight', facecolor='white')
        plt.close()
        
        self.generated_charts.append(chart_path)
        return chart_path
    
    def generate_correlation_heatmap(self):
        if not MATPLOTLIB_AVAILABLE:
            print("警告: matplotlib不可用，跳过相关性热力图生成")
            return None
        
        if not hasattr(self.aggregator, 'correlation_matrix') or self.aggregator.correlation_matrix is None:
            print("警告: 相关性矩阵未计算，跳过热力图生成")
            return None
        
        print("正在生成相关性热力图...")
        self._setup_plot_style()
        
        fig, ax = plt.subplots(figsize=(10, 8))
        
        corr_matrix = self.aggregator.correlation_matrix
        mask = np.triu(np.ones_like(corr_matrix, dtype=bool))
        
        cmap = sns.diverging_palette(220, 20, as_cmap=True)
        
        sns.heatmap(
            corr_matrix,
            mask=mask,
            cmap=cmap,
            vmax=1.0,
            vmin=-1.0,
            center=0,
            square=True,
            linewidths=0.5,
            annot=True,
            fmt='.3f',
            cbar_kws={"shrink": 0.7, "label": "相关系数"},
            ax=ax
        )
        
        ax.set_title('变量相关性热力图', fontsize=14, fontweight='bold', pad=20)
        
        return self._save_chart('correlation_heatmap')
    
    def generate_distribution_plots(self):
        if not MATPLOTLIB_AVAILABLE:
            print("警告: matplotlib不可用，跳过分布图生成")
            return []
        
        numeric_columns = self.aggregator.combined_data.select_dtypes(include=[np.number]).columns.tolist()
        
        if not numeric_columns:
            return []
        
        print(f"正在生成变量分布图，共 {len(numeric_columns)} 个变量...")
        self._setup_plot_style()
        
        chart_paths = []
        
        for col in numeric_columns:
            data = self.aggregator.combined_data[col].dropna()
            
            if len(data) == 0:
                continue
            
            fig, axes = plt.subplots(1, 2, figsize=(12, 5))
            
            sns.histplot(data, kde=True, ax=axes[0], color='steelblue')
            axes[0].set_title(f'{col} - 直方图与密度曲线', fontsize=12, fontweight='bold')
            axes[0].set_xlabel(col)
            axes[0].set_ylabel('频数')
            
            sns.boxplot(x=data, ax=axes[1], color='lightcoral')
            axes[1].set_title(f'{col} - 箱线图', fontsize=12, fontweight='bold')
            axes[1].set_xlabel(col)
            
            stats_text = (
                f"样本数: {len(data)}\n"
                f"平均值: {data.mean():.4f}\n"
                f"标准差: {data.std():.4f}\n"
                f"中位数: {data.median():.4f}"
            )
            axes[1].text(1.02, 0.5, stats_text, transform=axes[1].transAxes, 
                        verticalalignment='center', fontsize=10,
                        bbox=dict(boxstyle='round', facecolor='wheat', alpha=0.5))
            
            chart_name = f'distribution_{col.replace("/", "_").replace("(", "").replace(")", "")}'
            chart_path = self._save_chart(chart_name)
            if chart_path:
                chart_paths.append({'column': col, 'path': chart_path})
        
        return chart_paths
    
    def generate_scatter_plots(self):
        if not MATPLOTLIB_AVAILABLE:
            print("警告: matplotlib不可用，跳过散点图生成")
            return []
        
        if not hasattr(self.aggregator, 'correlation_pairs') or not self.aggregator.correlation_pairs:
            return []
        
        print("正在生成变量关系散点图...")
        self._setup_plot_style()
        
        chart_paths = []
        
        top_pairs = self.aggregator.correlation_pairs[:6]
        
        for pair in top_pairs:
            var1 = pair['variable1']
            var2 = pair['variable2']
            corr = pair['correlation']
            
            data = self.aggregator.combined_data[[var1, var2]].dropna()
            
            if len(data) < 3:
                continue
            
            fig, ax = plt.subplots(figsize=(10, 6))
            
            sns.regplot(
                x=var1, 
                y=var2, 
                data=data,
                ax=ax,
                scatter_kws={'alpha': 0.7, 'color': 'steelblue'},
                line_kws={'color': 'red', 'linewidth': 2}
            )
            
            if '数据源' in self.aggregator.combined_data.columns:
                sns.scatterplot(
                    x=var1, 
                    y=var2, 
                    hue='数据源',
                    data=self.aggregator.combined_data,
                    ax=ax,
                    alpha=0.7,
                    palette='Set2'
                )
            
            ax.set_title(f'{var1} vs {var2} (相关系数: {corr:.3f})', 
                        fontsize=14, fontweight='bold', pad=15)
            ax.set_xlabel(var1, fontsize=11)
            ax.set_ylabel(var2, fontsize=11)
            ax.grid(True, alpha=0.3)
            
            corr_strength = "强正相关" if corr > 0.7 else "中等正相关" if corr > 0.3 else \
                           "强负相关" if corr < -0.7 else "中等负相关" if corr < -0.3 else "弱相关"
            
            ax.text(0.02, 0.98, f"相关性强度: {corr_strength}", 
                    transform=ax.transAxes, fontsize=10,
                    verticalalignment='top',
                    bbox=dict(boxstyle='round', facecolor='lightgreen', alpha=0.5))
            
            chart_name = f'scatter_{var1.replace("/", "_")}_vs_{var2.replace("/", "_")}'
            chart_name = chart_name.replace("(", "").replace(")", "")
            chart_path = self._save_chart(chart_name)
            if chart_path:
                chart_paths.append({
                    'variable1': var1,
                    'variable2': var2,
                    'correlation': corr,
                    'path': chart_path
                })
        
        return chart_paths
    
    def generate_comparison_charts(self):
        if not MATPLOTLIB_AVAILABLE:
            print("警告: matplotlib不可用，跳过对比图生成")
            return []
        
        individual_stats = self.aggregator.get_individual_file_stats()
        
        if not individual_stats:
            return []
        
        first_file = list(individual_stats.keys())[0]
        numeric_columns = list(individual_stats[first_file].keys())
        
        if not numeric_columns:
            return []
        
        print("正在生成文件对比图表...")
        self._setup_plot_style()
        
        chart_paths = []
        
        for col in numeric_columns:
            file_names = []
            means = []
            stds = []
            
            for file_name, stats in individual_stats.items():
                if col in stats:
                    file_names.append(file_name)
                    means.append(stats[col]['mean'])
                    stds.append(stats[col]['std'])
            
            if not means:
                continue
            
            fig, axes = plt.subplots(1, 2, figsize=(14, 6))
            
            x_pos = np.arange(len(file_names))
            bars = axes[0].bar(x_pos, means, yerr=stds, capsize=5, 
                               color='steelblue', alpha=0.8, edgecolor='black')
            
            axes[0].set_xlabel('数据文件', fontsize=11)
            axes[0].set_ylabel(f'{col} 平均值', fontsize=11)
            axes[0].set_title(f'{col} - 各文件平均值对比（误差线为标准差）', 
                             fontsize=12, fontweight='bold', pad=15)
            axes[0].set_xticks(x_pos)
            axes[0].set_xticklabels(file_names, rotation=45, ha='right')
            axes[0].grid(True, alpha=0.3, axis='y')
            
            for bar, mean_val in zip(bars, means):
                axes[0].text(bar.get_x() + bar.get_width()/2, bar.get_height(),
                           f'{mean_val:.3f}', ha='center', va='bottom', fontsize=9)
            
            all_data = []
            labels = []
            for df, file_name in zip(self.aggregator.all_data, self.aggregator.data_files):
                if col in df.columns:
                    col_data = df[col].dropna()
                    if len(col_data) > 0:
                        all_data.append(col_data.tolist())
                        labels.append(file_name)
            
            if all_data:
                import matplotlib
                from packaging import version
                
                if version.parse(matplotlib.__version__) >= version.parse("3.9"):
                    bp = axes[1].boxplot(all_data, tick_labels=labels, patch_artist=True)
                else:
                    bp = axes[1].boxplot(all_data, labels=labels, patch_artist=True)
                
                colors = plt.cm.Set3(np.linspace(0, 1, len(all_data)))
                for patch, color in zip(bp['boxes'], colors):
                    patch.set_facecolor(color)
                    patch.set_alpha(0.7)
                
                axes[1].set_xlabel('数据文件', fontsize=11)
                axes[1].set_ylabel(col, fontsize=11)
                axes[1].set_title(f'{col} - 各文件分布对比（箱线图）', 
                                 fontsize=12, fontweight='bold', pad=15)
                axes[1].grid(True, alpha=0.3, axis='y')
                plt.setp(axes[1].get_xticklabels(), rotation=45, ha='right')
            
            chart_name = f'comparison_{col.replace("/", "_").replace("(", "").replace(")", "")}'
            chart_path = self._save_chart(chart_name)
            if chart_path:
                chart_paths.append({'column': col, 'path': chart_path})
        
        return chart_paths
    
    def cleanup(self):
        if os.path.exists(self.temp_dir):
            shutil.rmtree(self.temp_dir)
            print(f"临时目录已清理: {self.temp_dir}")


class WordReportGenerator:
    def __init__(self, aggregator):
        self.aggregator = aggregator
        self.document = Document()
        self.chart_generator = None
        
    def _set_table_style(self, table, header_row=True):
        try:
            table.style = 'Light Grid Accent 1'
        except:
            try:
                table.style = 'Table Grid'
            except:
                pass
        
        for row_idx, row in enumerate(table.rows):
            for cell_idx, cell in enumerate(row.cells):
                for paragraph in cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in paragraph.runs:
                        run.font.size = Pt(10)
                        run.font.name = 'Arial'
                        
                        if row_idx == 0 and header_row:
                            run.bold = True
                            run.font.color.rgb = RGBColor(255, 255, 255)
        
        if header_row and len(table.rows) > 0:
            for cell in table.rows[0].cells:
                try:
                    shading_elm = cell._tc.get_or_add_tcPr()
                    from docx.oxml.shared import OxmlElement
                    shd = OxmlElement('w:shd')
                    shd.set(qn('w:fill'), '4472C4')
                    shading_elm.append(shd)
                except:
                    pass
    
    def add_title(self):
        title = self.document.add_heading('实验数据汇总报告', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in title.runs:
            run.font.name = 'Arial'
            run.font.size = Pt(24)
        
        subtitle = self.document.add_paragraph('自动生成实验数据统计分析报告')
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in subtitle.runs:
            run.font.name = 'Arial'
            run.font.size = Pt(14)
            run.italic = True
        
        date_paragraph = self.document.add_paragraph(f'生成时间: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}')
        date_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in date_paragraph.runs:
            run.font.name = 'Arial'
            run.font.size = Pt(11)
        
        self.document.add_page_break()
    
    def add_executive_summary(self):
        self.document.add_heading('报告概览', level=1)
        
        summary_paragraph = self.document.add_paragraph()
        summary_paragraph.add_run('本报告汇总分析了以下实验数据文件: ').bold = True
        summary_paragraph.add_run(', '.join(self.aggregator.data_files))
        
        summary_paragraph = self.document.add_paragraph()
        summary_paragraph.add_run(f'数据文件总数: ').bold = True
        summary_paragraph.add_run(f'{len(self.aggregator.data_files)} 个')
        
        summary_paragraph = self.document.add_paragraph()
        summary_paragraph.add_run(f'总数据记录数: ').bold = True
        summary_paragraph.add_run(f'{len(self.aggregator.combined_data)} 条')
        
        summary_paragraph = self.document.add_paragraph()
        summary_paragraph.add_run(f'分析的变量数: ').bold = True
        summary_paragraph.add_run(f'{len(self.aggregator.statistics)} 个')
        
        if hasattr(self.aggregator, 'encoding_used') and self.aggregator.encoding_used:
            self.document.add_paragraph()
            encoding_heading = self.document.add_paragraph()
            encoding_heading.add_run('文件编码信息:').bold = True
            
            for file_name, encoding in self.aggregator.encoding_used.items():
                encoding_paragraph = self.document.add_paragraph()
                encoding_paragraph.add_run(f'  • {file_name}: ').bold = True
                encoding_paragraph.add_run(f'{encoding}')
        
        if hasattr(self.aggregator, 'column_info') and self.aggregator.column_info.get('warnings'):
            self.document.add_paragraph()
            warning_heading = self.document.add_paragraph()
            warning_heading.add_run('⚠️ 数据质量警告:').bold = True
            warning_heading.runs[0].font.color.rgb = RGBColor(255, 0, 0)
            
            for warning in self.aggregator.column_info['warnings']:
                warning_paragraph = self.document.add_paragraph()
                warning_paragraph.add_run(f'  • {warning}')
                warning_paragraph.runs[0].font.color.rgb = RGBColor(192, 0, 0)
    
    def add_statistics_summary(self):
        self.document.add_heading('统计概要', level=1)
        
        for col, stats in self.aggregator.statistics.items():
            self.document.add_heading(f'{col} 统计分析', level=2)
            
            table = self.document.add_table(rows=2, cols=7)
            
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = '样本数'
            hdr_cells[1].text = '平均值'
            hdr_cells[2].text = '标准差'
            hdr_cells[3].text = '最小值'
            hdr_cells[4].text = '中位数'
            hdr_cells[5].text = '最大值'
            hdr_cells[6].text = '变异系数'
            
            row_cells = table.rows[1].cells
            row_cells[0].text = str(stats['count'])
            row_cells[1].text = f"{stats['mean']:.4f}"
            row_cells[2].text = f"{stats['std']:.4f}"
            row_cells[3].text = f"{stats['min']:.4f}"
            row_cells[4].text = f"{stats['median']:.4f}"
            row_cells[5].text = f"{stats['max']:.4f}"
            
            cv = stats['std'] / stats['mean'] * 100 if stats['mean'] != 0 else 0
            row_cells[6].text = f"{cv:.2f}%"
            
            self._set_table_style(table)
            self.document.add_paragraph()
    
    def add_individual_file_comparison(self):
        self.document.add_heading('各文件数据对比', level=1)
        
        individual_stats = self.aggregator.get_individual_file_stats()
        
        if not individual_stats:
            return
        
        first_file = list(individual_stats.keys())[0]
        columns = list(individual_stats[first_file].keys())
        
        for col in columns:
            self.document.add_heading(f'{col} - 各文件对比', level=2)
            
            table = self.document.add_table(rows=1, cols=4)
            
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = '文件名'
            hdr_cells[1].text = '样本数'
            hdr_cells[2].text = '平均值'
            hdr_cells[3].text = '标准差'
            
            for file_name, stats in individual_stats.items():
                if col in stats:
                    row_cells = table.add_row().cells
                    row_cells[0].text = file_name
                    row_cells[1].text = str(stats[col]['count'])
                    row_cells[2].text = f"{stats[col]['mean']:.4f}"
                    row_cells[3].text = f"{stats[col]['std']:.4f}"
            
            self._set_table_style(table)
            self.document.add_paragraph()
    
    def add_data_samples(self):
        self.document.add_heading('数据样本', level=1)
        
        sample_data = self.aggregator.combined_data.head(10)
        
        table = self.document.add_table(rows=1, cols=len(sample_data.columns))
        
        hdr_cells = table.rows[0].cells
        for i, col in enumerate(sample_data.columns):
            hdr_cells[i].text = col
        
        for _, row in sample_data.iterrows():
            row_cells = table.add_row().cells
            for i, value in enumerate(row):
                row_cells[i].text = str(value)
        
        self._set_table_style(table)
        
        note = self.document.add_paragraph()
        note.add_run('注: 以上仅展示前10条数据样本')
        note.italic = True
    
    def _insert_chart(self, chart_path, width=Inches(6), caption=None):
        if not chart_path or not os.path.exists(chart_path):
            return
        
        self.document.add_picture(chart_path, width=width)
        
        if caption:
            caption_para = self.document.add_paragraph()
            caption_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            caption_run = caption_para.add_run(caption)
            caption_run.italic = True
            caption_run.font.size = Pt(10)
        
        self.document.add_paragraph()
    
    def add_correlation_analysis(self):
        if not hasattr(self.aggregator, 'correlation_matrix') or self.aggregator.correlation_matrix is None:
            return
        
        self.document.add_heading('相关性分析', level=1)
        
        if hasattr(self.aggregator, 'correlation_pairs') and self.aggregator.correlation_pairs:
            self.document.add_heading('关键相关性摘要', level=2)
            
            summary_table = self.document.add_table(rows=1, cols=4)
            
            hdr_cells = summary_table.rows[0].cells
            hdr_cells[0].text = '变量1'
            hdr_cells[1].text = '变量2'
            hdr_cells[2].text = '相关系数'
            hdr_cells[3].text = '相关性强度'
            
            for pair in self.aggregator.correlation_pairs[:10]:
                row_cells = summary_table.add_row().cells
                row_cells[0].text = pair['variable1']
                row_cells[1].text = pair['variable2']
                row_cells[2].text = f"{pair['correlation']:.4f}"
                
                corr = pair['correlation']
                if corr > 0.7:
                    strength = '强正相关'
                elif corr > 0.3:
                    strength = '中等正相关'
                elif corr > 0:
                    strength = '弱正相关'
                elif corr > -0.3:
                    strength = '弱负相关'
                elif corr > -0.7:
                    strength = '中等负相关'
                else:
                    strength = '强负相关'
                
                row_cells[3].text = strength
            
            self._set_table_style(summary_table)
            self.document.add_paragraph()
        
        if self.chart_generator and MATPLOTLIB_AVAILABLE:
            self.document.add_heading('相关性热力图', level=2)
            
            heatmap_path = self.chart_generator.generate_correlation_heatmap()
            if heatmap_path:
                self._insert_chart(heatmap_path, width=Inches(5.5), 
                                  caption='图1: 变量相关性热力图（颜色越深表示相关性越强）')
            
            self.document.add_heading('变量关系散点图', level=2)
            
            scatter_charts = self.chart_generator.generate_scatter_plots()
            for i, chart in enumerate(scatter_charts):
                caption = f'图{i+2}: {chart["variable1"]} 与 {chart["variable2"]} 的关系散点图（相关系数: {chart["correlation"]:.3f}）'
                self._insert_chart(chart['path'], width=Inches(6), caption=caption)
    
    def add_distribution_analysis(self):
        if not self.chart_generator or not MATPLOTLIB_AVAILABLE:
            return
        
        self.document.add_heading('变量分布分析', level=1)
        
        distribution_charts = self.chart_generator.generate_distribution_plots()
        
        for i, chart in enumerate(distribution_charts):
            self.document.add_heading(f'{chart["column"]} 分布分析', level=2)
            caption = f'图{i+1}: {chart["column"]} 的直方图、密度曲线与箱线图'
            self._insert_chart(chart['path'], width=Inches(6.5), caption=caption)
    
    def add_comparison_charts(self):
        if not self.chart_generator or not MATPLOTLIB_AVAILABLE:
            return
        
        if len(self.aggregator.data_files) < 2:
            return
        
        self.document.add_heading('文件间数据对比图表', level=1)
        
        comparison_charts = self.chart_generator.generate_comparison_charts()
        
        for i, chart in enumerate(comparison_charts):
            self.document.add_heading(f'{chart["column"]} 跨文件对比', level=2)
            caption = f'图{i+1}: {chart["column"]} 在各文件中的平均值对比与分布对比'
            self._insert_chart(chart['path'], width=Inches(6.5), caption=caption)
    
    def generate_report(self, output_path, include_charts=True):
        print(f"正在生成Word报告: {output_path}")
        
        if include_charts and MATPLOTLIB_AVAILABLE:
            self.chart_generator = ChartGenerator(self.aggregator)
            print("图表生成功能已启用")
        
        self.add_title()
        self.add_executive_summary()
        
        if include_charts and MATPLOTLIB_AVAILABLE:
            self.add_distribution_analysis()
        
        self.add_statistics_summary()
        
        if include_charts and MATPLOTLIB_AVAILABLE:
            self.add_correlation_analysis()
            self.add_comparison_charts()
        
        self.add_individual_file_comparison()
        self.add_data_samples()
        
        self.document.save(output_path)
        print(f"报告已成功生成: {output_path}")
        
        if self.chart_generator:
            self.chart_generator.cleanup()
        
        return output_path


def main():
    data_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'experiment_data')
    output_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'output')
    
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    output_path = os.path.join(output_dir, f'experiment_report_{timestamp}.docx')
    
    try:
        print("=" * 60)
        print("实验数据自动汇总与报告生成工具")
        print("=" * 60)
        
        aggregator = ExperimentDataAggregator(data_dir)
        aggregator.load_csv_files()
        aggregator.calculate_statistics()
        aggregator.calculate_correlation()
        
        report_generator = WordReportGenerator(aggregator)
        report_generator.generate_report(output_path)
        
        print("\n" + "=" * 60)
        print("处理完成!")
        print(f"报告位置: {output_path}")
        print("=" * 60)
        
    except Exception as e:
        print(f"处理过程中发生错误: {e}")
        import traceback
        traceback.print_exc()


if __name__ == '__main__':
    main()
