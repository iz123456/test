import os
import re
import uuid
import shutil
import subprocess
import io
import html
import numpy as np
import logging
import jieba
import jieba.analyse
from pathlib import Path
from bs4 import BeautifulSoup
import mammoth
from datetime import datetime

# 确保中文显示正常
jieba.setLogLevel(logging.ERROR)

# 初始化jieba
jieba.initialize()


class CozeDocumentProcessor:
    def __init__(self, input_dir, output_dir,
                 heading_numbering_style="multi_level",  # 编号样式: "single_level" 或 "multi_level"
                 h1_number_type="chinese",  # h1编号类型: "chinese" 或 "arabic"
                 heading_score_threshold=4,  # 标题识别阈值
                 bold_weight=2,  # 加粗特征权重
                 numbering_weight=3,  # 编号特征权重
                 length_weight=2,  # 长度特征权重
                 image_counter_reset="same_level",  # 图片计数重置方式
                 enable_auto_format_detection=True,
                 enable_content_summarization=False,  # 是否启用内容摘要生成
                 enable_keyword_optimization=True):  # 是否启用关键词优化
        """初始化文档处理器，支持标题层级自定义配置"""
        self.input_dir = Path(input_dir)
        self.output_dir = Path(output_dir)
        self.temp_dir = self.output_dir / "temp_processing"
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        self.enable_auto_format_detection = enable_auto_format_detection
        self.enable_content_summarization = enable_content_summarization
        self.enable_keyword_optimization = enable_keyword_optimization

        # 初始化日志文件
        self.log_file = self.output_dir / "processing_log.txt"
        with io.open(self.log_file, "w", encoding="utf-8", errors="replace") as f:
            f.write("Coze文档处理日志\n")
            f.write("=" * 40 + "\n")

        # 文档格式特征库（用于自动检测）
        self.format_features = {
            'markdown': ['.md', '# ', '## ', '### ', '**', '*', '```'],
            'html': ['<html>', '<body>', '<div>', '<p>', '<h1>', '<table>'],
            'docx': ['.docx'],
            'pdf': ['.pdf'],
            'txt': ['.txt']
        }

        # 编号映射字典
        self.cn_to_num = {
            '一': 1, '二': 2, '三': 3, '四': 4, '五': 5,
            '六': 6, '七': 7, '八': 8, '九': 9, '十': 10,
            '十一': 11, '十二': 12, '十三': 13, '十四': 14, '十五': 15,
            '十六': 16, '十七': 17, '十八': 18, '十九': 19, '二十': 20
        }
        self.num_to_cn = {v: k for k, v in self.cn_to_num.items()}
        self.roman_to_num = {
            'I': 1, 'V': 5, 'X': 10, 'L': 50, 'C': 100,
            'II': 2, 'III': 3, 'IV': 4, 'VI': 6, 'VII': 7,
            'VIII': 8, 'IX': 9, 'X': 10
        }
        self.letter_to_num = {chr(ord('A') + i): i + 1 for i in range(26)}
        self.letter_to_num.update({chr(ord('a') + i): i + 1 for i in range(26)})

        # 标题配置参数
        self.heading_numbering_style = heading_numbering_style
        self.h1_number_type = h1_number_type
        self.heading_score_threshold = heading_score_threshold
        self.bold_weight = bold_weight
        self.numbering_weight = numbering_weight
        self.length_weight = length_weight
        self.image_counter_reset = image_counter_reset

    def log(self, message):
        """记录处理日志"""
        print(message)
        with io.open(self.log_file, "a", encoding="utf-8", errors="replace") as f:
            f.write(f"{message}\n")

    def process_all(self):
        """批量处理所有文档"""
        self.log(f"开始处理目录: {self.input_dir}")
        processed_count = 0
        failed_count = 0
        skipped_count = 0

        supported_formats = ['.docx', '.doc', '.pdf']
        for file_path in self.input_dir.glob('*'):
            if file_path.suffix.lower() in supported_formats:
                try:
                    self.log(f"\n处理文件: {file_path.name}")

                    # 统一转换为docx格式
                    if file_path.suffix.lower() == '.doc':
                        docx_path = self.convert_doc_to_docx(file_path)
                    elif file_path.suffix.lower() == '.pdf':
                        docx_path = self.convert_pdf_to_docx(file_path)
                    else:
                        docx_path = file_path

                    # 处理并保存为Markdown
                    safe_chars = r'[^\w\.-]'
                    safe_output_name = re.sub(safe_chars, '_', file_path.stem) + ".md"
                    md_path = self.output_dir / safe_output_name
                    self.process_docx(docx_path, md_path)
                    processed_count += 1
                    self.log(f"成功处理: {md_path.name}")
                except Exception as e:
                    error_msg = f"处理失败: {file_path.name} - {str(e)}"
                    self.log(error_msg)
                    failed_count += 1
            else:
                skipped_count += 1
                self.log(f"跳过不支持的文件: {file_path.name} (格式: {file_path.suffix})")

        # 清理临时文件
        shutil.rmtree(self.temp_dir, ignore_errors=True)

        self.log("\n处理完成!")
        self.log(f"总文件数: {processed_count + failed_count + skipped_count}")
        self.log(f"成功处理: {processed_count}")
        self.log(f"处理失败: {failed_count}")
        self.log(f"跳过文件: {skipped_count}")
        self.log(f"输出目录: {self.output_dir}")

    def convert_doc_to_docx(self, doc_path):
        """将.doc转换为.docx格式"""
        # 处理文件名中的特殊字符
        safe_stem = re.sub(r'[^\w\.-]', '_', doc_path.stem)
        output_path = self.temp_dir / f"{safe_stem}.docx"
        convert_cmd = [
            "soffice", "--headless", "--convert-to", "docx",
            "--outdir", str(self.temp_dir), str(doc_path)
        ]
        try:
            result = subprocess.run(convert_cmd, check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
            # 检查文件是否成功创建
            if not output_path.exists():
                # 尝试查找可能的输出文件（处理 soffice 可能的命名问题）
                possible_files = list(self.temp_dir.glob(f"*{doc_path.stem}*.docx"))
                if possible_files:
                    output_path = possible_files[0]
                else:
                    raise Exception(f"转换成功但未找到输出文件: {output_path}")
            return output_path
        except subprocess.CalledProcessError as e:
            error_msg = f"转换失败: {e.stderr.decode('utf-8', errors='ignore') if e.stderr else str(e)}"
            raise Exception(error_msg)

    def convert_pdf_to_docx(self, pdf_path):
        """将PDF转换为.docx格式（增强版，保留更多格式信息）"""
        try:
            import fitz  # PyMuPDF
            from docx import Document
            
            output_path = self.temp_dir / f"{pdf_path.stem}.docx"
            doc = Document()
            
            # 打开PDF文件
            pdf_document = fitz.open(pdf_path)
            
            # 遍历每一页
            for page_num in range(len(pdf_document)):
                page = pdf_document[page_num]
                text = page.get_text()
                blocks = page.get_text("blocks")  # 获取文本块信息

                # 按文本块处理，尝试保留格式
                current_paragraph = []
                for block in blocks:
                    if len(block) >= 4 and isinstance(block[4], str):
                        block_text = block[4].strip()
                        if block_text:
                            current_paragraph.append(block_text)
                        elif current_paragraph:
                            # 添加段落
                            doc.add_paragraph(' '.join(current_paragraph))
                            current_paragraph = []

                # 添加最后一个段落
                if current_paragraph:
                    doc.add_paragraph(' '.join(current_paragraph))
                
                # 添加分页符（除了最后一页）
                if page_num < len(pdf_document) - 1:
                    doc.add_page_break()
            
            # 保存Word文档
            doc.save(output_path)
            self.log(f"PDF转换成功: {pdf_path.name} -> {output_path.name}")
            return output_path
        except ImportError as e:
            self.log(f"PDF转换依赖库未安装: {str(e)}")
            self.log("请安装必要的库: pip install pymupdf python-docx")
            # 尝试创建一个包含错误信息的DOCX
            try:
                error_doc = Document()
                error_doc.add_heading('PDF转换错误', 0)
                error_doc.add_paragraph(f'文件: {pdf_path.name}')
                error_doc.add_paragraph(f'错误信息: 依赖库未安装 - {str(e)}')
                error_doc.add_paragraph('请安装必要的库: pip install pymupdf python-docx')
                error_doc.save(output_path)
                return output_path
            except:
                return pdf_path
        except Exception as e:
            self.log(f"PDF转换失败: {str(e)}")
            # 尝试创建一个包含错误信息的DOCX
            try:
                error_doc = Document()
                error_doc.add_heading('PDF转换错误', 0)
                error_doc.add_paragraph(f'文件: {pdf_path.name}')
                error_doc.add_paragraph(f'错误信息: {str(e)}')
                error_doc.add_paragraph('请检查原始PDF文件格式是否规范，或者尝试使用其他工具进行转换。')
                error_doc.save(output_path)
                return output_path
            except:
                return pdf_path

    def process_docx(self, input_path, output_path):
        """处理单个docx文档"""
        html_content = self.convert_docx_to_html(input_path)
        soup = BeautifulSoup(html_content, 'html.parser')

        # 先检测未设置标题格式的大标题并自动标记
        self.detect_untitled_headings(soup)

        self.optimize_structure(soup, input_path.name)  # 优化结构（含标题处理）
        self.process_images(soup)  # 保留图片Base64
        md_content = self.generate_coze_markdown(soup, input_path)

        with io.open(output_path, 'w', encoding='utf-8') as f:
            f.write(md_content)

    def convert_docx_to_html(self, docx_path):
        """将docx转换为HTML（保留图片Base64，支持样式映射）"""
        # 定义docx样式到HTML标题的映射
        style_map = """
        p[style-name='标题 1'] => h1:fresh
        p[style-name='标题 2'] => h2:fresh
        p[style-name='标题 3'] => h3:fresh
        p[style-name='Heading 1'] => h1:fresh
        p[style-name='Heading 2'] => h2:fresh
        p[style-name='Heading 3'] => h3:fresh
        """
        with open(docx_path, 'rb') as docx_file:
            result = mammoth.convert_to_html(docx_file, style_map=style_map)
            return result.value

    def detect_untitled_headings(self, soup):
        """检测未设置标题格式的大标题并自动赋予标题级别（增强版）"""
        # 收集所有段落元素，但排除表格中的段落
        paragraphs = []
        for p in soup.find_all(['p', 'div']):
            # 检查是否是表格单元格内的段落
            is_table_cell = bool(p.find_parents(['td', 'th']))
            if not is_table_cell:
                paragraphs.append(p)
        if not paragraphs:
            return

        # 计算段落文本长度分布，用于动态调整标题识别阈值
        text_lengths = [len(p.get_text().strip()) for p in paragraphs if p.get_text().strip()]
        if text_lengths:
            avg_length = np.mean(text_lengths)
            std_length = np.std(text_lengths)
            # 动态设置长度权重阈值
            self.length_weight = max(1, min(5, int(std_length / avg_length * 3)))
        else:
            self.length_weight = 2

        # 分析段落特征，识别可能的标题
        heading_candidates = []
        for i, para in enumerate(paragraphs):
            text = para.get_text().strip()
            if not text:
                continue

            # 先清理可能的编号前缀
            cleaned_text = self.remove_number_prefix(text)

            # 标题特征分析
            is_bold = bool(para.find(['b', 'strong']))
            text_length = len(cleaned_text)
            has_numbering = text != cleaned_text  # 判断是否有编号前缀
            prev_empty = i > 0 and not paragraphs[i - 1].get_text().strip()
            next_empty = i < len(paragraphs) - 1 and not paragraphs[i + 1].get_text().strip()

            # 额外特征：首行缩进和字体大小
            style = para.get('style', '')
            has_indent = 'text-indent' in style or 'padding-left' in style
            has_large_font = 'font-size' in style and ('large' in style or '16px' in style or '18px' in style)
            # 新增特征：段落位置（文档开头的段落更可能是标题）
            is_early = i < len(paragraphs) * 0.1  # 前10%的段落

            # 综合评分（使用自定义权重）
            score = 0
            if has_numbering:
                score += self.numbering_weight
            if is_bold:
                score += self.bold_weight
            if 5 <= text_length <= 100:  # 扩大标题长度范围
                # 长度越接近典型标题长度(10-30)，得分越高
                ideal_length = 20
                length_score = max(0, min(3, 1 - abs(text_length - ideal_length) / ideal_length))
                score += length_score * self.length_weight
            if prev_empty or next_empty:
                score += 1.5  # 增加权重
            if has_indent:
                score -= 0.5  # 首行缩进通常不是标题
            if has_large_font:
                score += 2  # 增加大字体权重
            if is_early:
                score += 1  # 文档开头的段落增加权重

            # 动态调整阈值：根据文档整体特征调整
            if text_lengths:
                # 如果文档中有明显的短段落聚集，降低阈值
                short_paragraph_ratio = sum(1 for l in text_lengths if l <= 50) / len(text_lengths)
                if short_paragraph_ratio > 0.3:
                    dynamic_threshold = max(3.5, min(6, self.heading_score_threshold))  # 提高最小阈值
                else:
                    dynamic_threshold = max(4, min(7, self.heading_score_threshold * 1.2))  # 提高阈值和乘数
            else:
                dynamic_threshold = max(4, self.heading_score_threshold)  # 提高默认阈值

            # 增加额外的标题特征检查：排除列表项和普通段落
            is_list_item = bool(re.match(r'^[•●○■□◆◇△▲※\d\w]\s*[\.\)]\s+', text))
            # 改进：更精确的普通段落检测（长文本、没有特殊格式且包含更多句子）
            has_multiple_sentences = len(re.findall(r'[。！？；\.?!;]', cleaned_text)) >= 2
            is_likely_body = len(cleaned_text) > 80 and not is_bold and not has_large_font and has_multiple_sentences
            # 新增：检查是否包含常见正文关键词
            body_keywords = ['如下', '例如', '但是', '因此', '综上所述', '具体来说', '首先', '其次', '最后']
            contains_body_keywords = any(keyword in cleaned_text for keyword in body_keywords)
            is_likely_body = is_likely_body or contains_body_keywords
            if score >= dynamic_threshold and not is_list_item and not is_likely_body and len(cleaned_text) >= 5:
                heading_candidates.append((i, para, text, cleaned_text, score))

        # 如果没有识别到标题，仅将文档开头的第一个短段落设为标题
        if not heading_candidates and len(paragraphs) > 0:
            para = paragraphs[0]
            text = para.get_text().strip()
            cleaned_text = self.remove_number_prefix(text)
            if 5 <= len(cleaned_text) <= 100:
                heading_candidates.append((0, para, text, cleaned_text, 3))

        # 为识别到的标题分配级别
        if heading_candidates:
            heading_candidates.sort(key=lambda x: x[0])

            # 改进的标题级别分配算法
            # 1. 首先识别所有可能的一级标题（得分最高的几个）
            scores = [item[4] for item in heading_candidates]
            max_score = max(scores)
            # 一级标题阈值：不低于最高得分的90%（进一步提高阈值减少误识别）
            level1_threshold = max_score * 0.90
            level1_candidates = [idx for idx, score in enumerate(scores) if score >= level1_threshold]

            if not level1_candidates:
                level1_candidates = [scores.index(max_score)]

            # 2. 分配级别
            prev_level = 1
            prev_pos = -100  # 确保第一个标题是一级
            max_allowed_level = 6  # 默认为最高级别
            active_level_limits = []  # 存储激活的级别限制
            min_heading_length = 5  # 标题最小长度
            max_heading_length = 60  # 标题最大长度（减少过长段落被误识别）

            for idx, (pos, para, original_text, cleaned_text, score) in enumerate(heading_candidates):
                # 更新激活的级别限制：移除不再有效的限制
                active_level_limits = [limit for limit in active_level_limits if pos <= limit['end_pos']]
                
                # 确定当前最大允许级别
                if active_level_limits:
                    max_allowed_level = min(limit['max_level'] for limit in active_level_limits)
                else:
                    max_allowed_level = 6
                
                # 检查是否是列表项（项目符号或编号列表）
                is_list_item = bool(re.match(r'^[•●○■□◆◇△▲※]\s+', original_text))
                
                # 检查文本长度是否在合理标题范围内
                is_reasonable_length = min_heading_length <= len(cleaned_text) <= max_heading_length
                
                # 标题可信度评分（结合多个特征）
            confidence = score
            # 降低列表项的可信度
            if is_list_item:
                confidence -= 3
            # 降低长度不合理的段落的可信度
            if not is_reasonable_length:
                confidence -= 2
            # 降低包含正文关键词的段落的可信度
            if contains_body_keywords:
                confidence -= 2
            # 增加对段落复杂度的考量（句子数量）
            if has_multiple_sentences:
                confidence -= 1.5
            # 只有可信度足够高的才被视为标题
            is_confident_heading = confidence >= max(3, dynamic_threshold * 0.85)  # 提高最低可信度阈值
            
            # 检查是否是一级标题候选
            # 收紧一级标题判定条件：必须是候选列表中的，且距离足够远且可信度高
            is_outside_limits = not any(limit['start_pos'] <= pos <= limit['end_pos'] for limit in active_level_limits)
            if ((idx in level1_candidates and is_confident_heading) and 
                (pos - prev_pos > 100 or prev_level == 0)):  # 增加距离要求，首次标题不受距离限制
                level = 1
                # 清除所有级别限制
                active_level_limits = []
            elif not is_confident_heading:
                # 可信度不足，不将其视为标题
                # 更新前一个标题信息
                prev_pos = pos
                # 不使用continue，而是使用条件判断跳过后续代码
                is_heading = False
            else:
                is_heading = True
                # 基于与前一个标题的位置关系和得分差异确定级别
                distance = pos - prev_pos
                score_diff = score - heading_candidates[idx-1][4]

                # 改进逻辑：更严格地控制级别提升和降级
                if distance <= 2 and score_diff < -4:  # 进一步缩小距离阈值，增加得分差异要求
                    # 距离极近且得分显著低，才升一级
                    level = min(prev_level + 1, max_allowed_level)
                elif distance > 70 and score_diff > 4:  # 进一步增加距离阈值，增加得分差异要求
                    # 距离更远且得分显著高，才降一级
                    level = max(prev_level - 1, 1)
                else:
                    # 保持同级
                    level = prev_level
                    # 确保不超过最大允许级别
                    level = min(level, max_allowed_level)

                    # 新增：如果当前段落长度远大于前一个标题，更可能是正文而非更高级别标题
                    prev_heading_length = len(heading_candidates[idx-1][3])
                    if len(cleaned_text) > prev_heading_length * 2 and level < prev_level:
                        level = prev_level  # 取消降级

                    # 额外限制：除非有明确的降级信号，否则保持或降低级别
                    if prev_level >= 2 and level > prev_level and score_diff < -1:
                        level = prev_level  # 取消升级

                    # 额外限制：防止在一级标题后直接跳到三级或更高级别
                    if prev_level == 1 and level > 2:
                        level = 2

                    # 额外检查：确保不会在三级标题后错误地生成二级标题
                    if prev_level >= 3 and level < prev_level:
                        # 如果前一个标题是三级或更高级别，当前标题级别不应低于前一个级别
                        level = prev_level
                
            # 只有在确认是标题的情况下才创建标题标签
            if is_heading:
                # 如果是二级或三级标题，添加级别限制
                if level == 2 or level == 3:
                    # 计算限制的结束位置：下一个同级或更高级标题之前
                    end_pos = float('inf')
                    for next_idx in range(idx + 1, len(heading_candidates)):
                        next_level = heading_candidates[next_idx][1].name[1]
                        if int(next_level) <= level:
                            end_pos = heading_candidates[next_idx][0] - 1
                            break
                        
                        # 添加级别限制：后续标题级别不能超过当前级别
                        active_level_limits.append({
                            'start_pos': pos,
                            'end_pos': end_pos,
                            'max_level': level
                        })

                heading_tag = soup.new_tag(f'h{level}')
                heading_tag.string = cleaned_text
                para.replace_with(heading_tag)
                self.log(f"自动识别标题: 原始='{original_text}' 清理后='{cleaned_text}' (级别: h{level}, 可信度: {confidence:.2f}) ")

                # 更新前一个标题信息
                prev_pos = pos
                prev_level = level
                prev_heading_length = len(cleaned_text)
            else:
                # 不是标题，只更新位置信息
                prev_pos = pos

    def remove_number_prefix(self, text):
        """专门用于彻底移除标题中的各种编号前缀，处理连续编号情况"""
        if not text:
            return text

        cleaned = text
        prev_cleaned = ""

        # 循环清理，直到没有更多变化或达到最大清理次数
        max_attempts = 5
        attempts = 0

        # 定义更全面的编号模式，覆盖更多情况
        patterns = [
            # 多级括号数字编号，如(1.1)、(2.1.3)等
            r'^\(\s*(\d+)(\.\d+)*\s*\)\s*',
            # 中文括号的多级数字编号，如（1.1）、（2.1.3）等
            r'^（\s*(\d+)(\.\d+)*\s*）\s*',
            # 多级数字编号，如1.1.1、1.2.3.4等
            r'^(\d+)(\.\d+){1,}\s*[.)）、:：]\s*',
            # 一级数字编号，如1.、2)、3：等
            r'^\d+\s*[.)）、:：]\s*',
            # 处理类似".2"这样的不完整编号
            r'^\.\s*\d+\s*[.)）、:：]?\s*',
            # 中文数字编号，如一、二、三等
            r'^[一二三四五六七八九十百千万]+[.)）、:：]\s*',
            # 罗马数字编号，如I.、II.、III)等
            r'^[IVXLCDMivxlcdm]+\s*[.)）、:：]\s*',
            # 字母编号，如A.、B)、c.等
            r'^[A-Za-z]\s*[.)）、:：]\s*',
            # 多级字母编号，如A.1、B.2.3等
            r'^[A-Za-z]\.(\d+)(\.\d+)*\s*[.)）、:：]?\s*',
            # 简单数字编号，如1、2、3等（不带其他符号）
            r'^\d+\s*',
            # 数字加顿号，如1、2、3等
            r'^\d+[、:：.。]\s*',
            # 项目符号后的空格
            r'^[•●○■□◆◇△▲※]*\s*',
            # 处理可能的多余标点
            r'^[、:：.，,)\]]+\s*',
            # 处理不规范的括号和分隔符
            r'^[【】「」『』《》()（）\[\]]+\s*',
            # 处理重复的标题标记
            r'^#++\s*'
        ]

        # 循环清理，确保所有可能的前缀都被移除
        while cleaned != prev_cleaned and attempts < max_attempts:
            prev_cleaned = cleaned
            for pattern in patterns:
                cleaned = re.sub(pattern, '', cleaned, flags=re.UNICODE)
            attempts += 1

        return cleaned.strip()

    def parse_number_prefix(self, text):
        """解析标题前缀，识别并移除不同格式的编号"""
        original_text = text
        cleaned_text = self.remove_number_prefix(text)

        return {
            'has_prefix': original_text != cleaned_text,
            'original_prefix': original_text[
                               :len(original_text) - len(cleaned_text)] if original_text != cleaned_text else '',
            'cleaned_text': cleaned_text
        }

    def optimize_structure(self, soup, filename):
        """优化文档结构（支持多级编号和自定义编号类型）"""
        header_counters = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0}

        # 首先处理现有的标题
        for header in soup.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6']):
            level = int(header.name[1])
            header_text = header.get_text().strip()

            # 彻底清理标题中可能存在的原有编号（包括中文数字）
            cleaned_text = self.remove_number_prefix(header_text)

            # 记录清理过程用于调试
            if header_text != cleaned_text:
                self.log(f"标题清理: 原始='{header_text}' 清理后='{cleaned_text}'")
            else:
                self.log(f"标题无需清理: '{cleaned_text}'")

            # 更新序号计数器
            if level == 1:
                header_counters[1] += 1
                # 重置所有下级标题计数器
                for lvl in range(2, 7):
                    header_counters[lvl] = 0
            else:
                # 确保上级标题计数器已初始化
                if header_counters[level - 1] == 0:
                    header_counters[level - 1] = 1
                header_counters[level] += 1
                # 重置下级标题计数器
                for lvl in range(level + 1, 7):
                    header_counters[lvl] = 0

            # 生成编号（按用户要求的格式）
            if level == 1:
                # 一级标题：一、二、三（中文数字 + 顿号）
                cn_number = self.num_to_cn.get(header_counters[level], str(header_counters[level]))
                full_number = f"{cn_number}、"
            elif level == 2:
                # 二级标题：1、2、3（仅整数，无小数）
                full_number = f"{header_counters[level]}、"
            else:
                # 三级及以上标题：1.1、1.2.1等
                number_parts = []
                # 从二级标题开始计数
                for lvl in range(2, level + 1):
                    number_parts.append(str(header_counters[lvl]))
                # 前缀为二级标题编号
                full_number = ".".join(number_parts) + "、"

            # 设置新标题，只包含新编号和清理后的文本
            header.string = f"{full_number} {cleaned_text}"

        # 处理大标题下的带数字编号但未应用小标题格式的内容
        self._process_unnumbered_subheadings(soup)

    def _process_unnumbered_subheadings(self, soup):
        """处理大标题下的带数字编号但未应用小标题格式的内容"""
        # 获取所有标题
        headers = soup.find_all(['h1', 'h2', 'h3', 'h4', 'h5', 'h6'])
        
        # 为每个标题创建一个独立的计数器
        for i, header in enumerate(headers):
            level = int(header.name[1])
            
            # 获取当前标题之后、下一个同级或更高级标题之前的所有段落
            next_header = None
            if i < len(headers) - 1:
                next_header = headers[i + 1]
                next_level = int(next_header.name[1])
                if next_level >= level:
                    next_header = None
            
            # 创建子标题计数器
            subheader_counters = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0, 6: 0}
            current_level = level
            
            # 用于跟踪前一个段落是否是无编号的普通段落
            prev_para_without_number = None
            
            # 查找当前标题和下一个同级/更高级标题之间的所有段落
            current = header.next_sibling
            while current and (not next_header or current != next_header):
                if current.name == 'p':
                    text = current.get_text().strip()
                    
                    # 检查是否有数字编号前缀
                    prefix_info = self.parse_number_prefix(text)
                    if prefix_info['has_prefix']:
                        # 这是一个潜在的小标题
                        cleaned_text = prefix_info['cleaned_text']
                        original_prefix = prefix_info['original_prefix']
                        
                        # 确定小标题级别
                        # 检查前缀是否为括号格式 (1), (2) 等
                        is_bracketed_number = bool(re.match(r'^\(\d+\)', original_prefix.strip()))
                        # 检查是否为多级括号编号 (1.1), (2.1.3) 等
                        is_multi_level_bracketed = bool(re.match(r'^\(\d+(\.\d+)+\)', original_prefix.strip()))
                        # 检查是否为字母编号 A., B), c. 等
                        is_letter_number = bool(re.match(r'^[A-Za-z]\s*[.)）、:：]\s*', original_prefix.strip()))
                        # 检查是否为非括号格式的多级数字编号 1.1, 2.1.3 等
                        is_multi_level_number = bool(re.match(r'^\d+(\.\d+)+\s*[.)）、:：]\s*', original_prefix.strip()))

                        # 根据不同的编号格式和上级标题级别确定小标题级别
                        if is_multi_level_bracketed or is_multi_level_number:
                            # 多级编号，级别为上级标题级别+多级深度
                            level_depth = len(re.findall(r'\d+', original_prefix))
                            # 对于"2.2.1"这样的三级编号，深度为3，上级标题是2级，则子标题级别为2+3=5级（可能过高）
                            # 但考虑到通常文档结构不会超过4级，我们限制最大级别为4
                            subheading_level = min(current_level + level_depth, 4)
                        elif is_bracketed_number or is_letter_number:
                            # 单级括号编号或字母编号，级别为上级标题级别+1
                            subheading_level = min(current_level + 1, 6)
                        else:
                            # 检查是否是类似"2.2"这样的二级编号
                            two_level_match = re.match(r'^\d+\.\d+\s*[.)）、:：]\s*', original_prefix.strip())
                            if two_level_match and current_level == 1:
                                # 如果是一级标题下的"2.2"格式编号，将其设为三级标题
                                subheading_level = min(3, 6)
                            else:
                                # 对于简单数字编号格式(如"1、""2、"等)，始终保持为二级标题
                                if current_level == 1:
                                    subheading_level = 2
                                else:
                                    subheading_level = min(current_level + 1, 6) 
                        # 检查是否有明确的级别标识
                        level_match = re.search(r'^(\d+)\.', original_prefix)
                        if level_match and int(level_match.group(1)) > subheader_counters.get(current_level, 0):
                            # 如果编号大于当前级别的计数器，可能是新的同级标题
                            subheading_level = current_level

                        # 额外检查：一级标题下的数字编号内容始终保持为二级标题
                        if current_level == 1 and subheading_level > 2:
                            subheading_level = 2
                         
                        # 特殊处理规则：如果前一个段落是无编号的普通段落
                        if prev_para_without_number and subheading_level > current_level:
                            # 为前一个段落创建同级小标题
                            prev_text = prev_para_without_number.get_text().strip()
                            
                            # 更新子标题计数器（为前一个段落）
                            if subheader_counters[subheading_level - 1] == 0:
                                subheader_counters[subheading_level - 1] = 1
                            subheader_counters[subheading_level] += 1
                            
                            # 生成编号（对于前一个段落）
                            number_parts = []
                            for lvl in range(level + 1, subheading_level + 1):
                                number_parts.append(str(subheader_counters[lvl]))
                            full_number_prev = ".".join(number_parts) + "、"
                            
                            # 创建新的小标题标签（对于前一个段落）
                            subheading_tag_prev = soup.new_tag(f'h{subheading_level}')
                            subheading_tag_prev.string = f"{full_number_prev} {prev_text}"
                            
                            # 替换原始段落
                            prev_para_without_number.replace_with(subheading_tag_prev)
                            self.log(f"自动创建小标题: '{prev_text}' 为 h{subheading_level}")
                            
                            # 重置标记
                            prev_para_without_number = None
                        
                        # 更新子标题计数器（为当前段落）
                        if subheading_level == 1:
                            subheader_counters[1] += 1
                            for lvl in range(2, 7):
                                subheader_counters[lvl] = 0
                        else:
                            # 确保上级计数器已初始化
                            if subheader_counters[subheading_level - 1] == 0:
                                subheader_counters[subheading_level - 1] = 1
                            
                            # 如果是编号格式，检查是否为连续编号
                            if is_bracketed_number or re.search(r'\d+', original_prefix):
                                # 尝试从前缀中提取数字
                                match = re.search(r'\d+', original_prefix)
                                if match:
                                    number = int(match.group())
                                    # 如果提取的数字与当前计数器不同，则更新计数器
                                    if number != subheader_counters[subheading_level] + 1:
                                        subheader_counters[subheading_level] = number - 1
                            elif is_letter_number:
                                # 处理字母编号
                                letter = re.search(r'[A-Za-z]', original_prefix).group()
                                number = self.letter_to_num.get(letter.upper(), 1)
                                if number != subheader_counters[subheading_level] + 1:
                                    subheader_counters[subheading_level] = number - 1
                            
                            subheader_counters[subheading_level] += 1
                            # 重置下级标题计数器
                            for lvl in range(subheading_level + 1, 7):
                                subheader_counters[lvl] = 0
                        
                        # 生成编号
                        if subheading_level == 1:
                            # 一级标题：中文数字 + 顿号
                            cn_number = self.num_to_cn.get(subheader_counters[subheading_level], str(subheader_counters[subheading_level]))
                            full_number = f"{cn_number}、"
                        elif subheading_level == 2:
                            # 二级标题：1、2、3（仅整数）
                            full_number = f"{subheader_counters[subheading_level]}、"
                        else:
                            # 三级及以上标题：1.1、1.2.1等
                            number_parts = []
                            # 从一级标题的下一级开始计数
                            start_level = 2 if subheading_level >= 2 else 1
                            for lvl in range(start_level, subheading_level + 1):
                                number_parts.append(str(subheader_counters[lvl]))
                            full_number = ".".join(number_parts) + "、"
                        
                        # 创建新的小标题标签
                        subheading_tag = soup.new_tag(f'h{subheading_level}')
                        subheading_tag.string = f"{full_number} {cleaned_text}"
                        
                        # 替换原始段落
                        current.replace_with(subheading_tag)
                        self.log(f"识别并转换小标题: '{text}' 为 h{subheading_level}")
                        
                        # 更新当前级别为新创建的小标题级别
                        current_level = subheading_level
                        prev_para_without_number = None
                    else:
                        # 检查是否是列表项（项目符号或编号列表）
                        is_list_item = bool(re.match(r'^[•●○■□◆◇△▲※]\s+', text))
                        
                        if is_list_item:
                            # 列表项保持不变
                            prev_para_without_number = None
                        else:
                            # 如果没有数字编号前缀，可能是普通段落
                            if level <= 3:  # 对于3级及以下标题下的普通段落
                                prev_para_without_number = current
                            else:
                                prev_para_without_number = None
                else:
                    # 如果不是段落，重置标记
                    prev_para_without_number = None
                
                # 移动到下一个节点
                current = current.next_sibling
        
        for i, header in enumerate(headers):
            level = int(header.name[1])
            
            # 只处理级别为1或2的大标题
            if level > 2:
                continue
            
            # 获取当前标题之后、下一个同级或更高级标题之前的所有段落
            next_header = None
            if i < len(headers) - 1:
                next_header = headers[i + 1]
                next_level = int(next_header.name[1])
                if next_level >= level:
                    next_header = None
            
            # 查找当前标题和下一个同级/更高级标题之间的所有段落
            current = header.next_sibling
            while current and (not next_header or current != next_header):
                if current.name == 'p':
                    text = current.get_text().strip()
                    
                    # 检查是否有数字编号前缀
                    prefix_info = self.parse_number_prefix(text)
                    if prefix_info['has_prefix']:
                        # 这是一个潜在的小标题
                        cleaned_text = prefix_info['cleaned_text']
                        
                        # 创建新的小标题标签
                        subheading_level = level + 1
                        if subheading_level > 6:
                            subheading_level = 6
                        
                        subheading_tag = soup.new_tag(f'h{subheading_level}')
                        subheading_tag.string = text
                        
                        # 替换原始段落
                        current.replace_with(subheading_tag)
                        self.log(f"识别并转换小标题: '{text}' 为 h{subheading_level}")
                        
                # 移动到下一个节点
                current = current.next_sibling

    def process_images(self, soup):
        """处理图片为Base64嵌入（保留完整图片）"""
        for img in soup.find_all('img'):
            src = img.get('src')
            if src and src.startswith('data:'):
                img['src'] = src  # 保留Base64图片
            else:
                img.decompose()  # 移除非Base64图片

    def clean_paragraph_text(self, text):
        """清理段落文本，处理不规范格式"""
        if not text:
            return text

        # 移除多余的空白字符
        text = re.sub(r'\s+', ' ', text).strip()

        # 处理不规范的标点符号
        text = re.sub(r'，+', '，', text)
        text = re.sub(r'。+', '。', text)
        text = re.sub(r'、+', '、', text)
        text = re.sub(r'；+', '；', text)
        text = re.sub(r'：+', '：', text)

        # 统一引号格式
        text = re.sub(r'[“”]', '"', text)
        text = re.sub(r'[‘’]', '\'', text)

        # 修复HTML实体编码
        text = html.unescape(text)

        return text

    def html_table_to_markdown(self, table):
        """将HTML表格转换为Markdown表格（支持复杂表格结构）"""
        md_table = []
        rows = table.find_all('tr')
        if not rows:
            return ''

        # 检测表格是否有合并单元格
        has_merged_cells = False
        for row in rows:
            cells = row.find_all(['td', 'th'])
            for cell in cells:
                if cell.has_attr('colspan') or cell.has_attr('rowspan'):
                    has_merged_cells = True
                    break
            if has_merged_cells:
                break

        # 简单表格处理
        if not has_merged_cells:
            # 处理表头
            header_row = rows[0]
            headers = header_row.find_all(['th', 'td'])
            if headers:
                header_texts = [th.get_text().strip() for th in headers]
                md_table.append('| ' + ' | '.join(header_texts) + ' |')
                # 表头分隔线
                separator = '| ' + ' | '.join(['---' for _ in headers]) + ' |'
                md_table.append(separator)

            # 处理数据行
            for row in rows[1:]:
                cells = row.find_all(['td', 'th'])
                cell_texts = [td.get_text().strip() for td in cells]
                md_table.append('| ' + ' | '.join(cell_texts) + ' |')
        else:
            # 复杂表格（含有合并单元格）的优化处理
            md_table.append('> 注意：此表格包含合并单元格，以下是最佳转换结果：\n')

            # 尝试构建表格矩阵
            max_cols = 0
            table_matrix = []
            for row in rows:
                cells = row.find_all(['td', 'th'])
                row_cells = []
                for cell in cells:
                    colspan = int(cell.get('colspan', 1))
                    rowspan = int(cell.get('rowspan', 1))
                    cell_text = cell.get_text().strip()
                    row_cells.append((cell_text, colspan, rowspan))
                    max_cols = max(max_cols, colspan)
                table_matrix.append(row_cells)

            # 创建一个空矩阵来表示表格
            empty_matrix = []
            row_index = 0
            while row_index < len(table_matrix):
                current_row = table_matrix[row_index]
                empty_row = [''] * max_cols
                col_index = 0
                cell_index = 0
                while col_index < max_cols and cell_index < len(current_row):
                    # 找到下一个空单元格
                    while col_index < max_cols and empty_row[col_index]:
                        col_index += 1
                    if col_index >= max_cols:
                        break

                    # 填充当前单元格
                    cell_text, colspan, rowspan = current_row[cell_index]
                    for c in range(col_index, min(col_index + colspan, max_cols)):
                        empty_row[c] = cell_text
                    # 处理跨行
                    if rowspan > 1:
                        for r in range(row_index + 1, min(row_index + rowspan, len(table_matrix))):
                            while len(empty_matrix) <= r:
                                empty_matrix.append([''] * max_cols)
                            for c in range(col_index, min(col_index + colspan, max_cols)):
                                empty_matrix[r][c] = cell_text
                    cell_index += 1
                empty_matrix.append(empty_row)
                row_index += 1

            # 从矩阵生成Markdown表格
            if empty_matrix:
                # 表头行
                header_texts = empty_matrix[0]
                md_table.append('| ' + ' | '.join(header_texts) + ' |')
                # 表头分隔线
                separator = '| ' + ' | '.join(['---' for _ in header_texts]) + ' |'
                md_table.append(separator)

                # 数据行
                for row in empty_matrix[1:]:
                    md_table.append('| ' + ' | '.join(row) + ' |')

            md_table.append('\n> 注：合并单元格已展开显示，可能与原始表格布局略有不同。')

        return '\n'.join(md_table) + '\n\n'

    def extract_document_title(self, soup):
        """从文档中提取标题"""
        # 尝试从h1标签获取标题
        h1_tag = soup.find('h1')
        if h1_tag:
            return h1_tag.get_text().strip()
        
        # 如果没有h1标签，尝试从文档前几行提取
        paragraphs = soup.find_all(['p', 'div'])[:5]
        for para in paragraphs:
            text = para.get_text().strip()
            if text and len(text) <= 100:
                return text
        
        return "未命名文档"

    def extract_document_title_from_md(self, md_content):
        """从Markdown内容中提取标题"""
        # 查找title字段
        title_match = re.search(r'title: (.+)', md_content)
        if title_match:
            return title_match.group(1).strip()
        
        # 如果没有找到title字段，尝试从第一个标题行提取
        first_heading_match = re.search(r'^#+\s+(.+)', md_content, re.MULTILINE)
        if first_heading_match:
            return first_heading_match.group(1).strip()
        
        return "未命名文档"

    def extract_keywords(self, soup, max_keywords=5):
        """从文档中提取关键词"""
        if not self.enable_keyword_optimization:
            return []

        import jieba.analyse
        
        # 获取文档文本
        text = soup.get_text().strip()
        if not text:
            return []
        
        # 使用jieba提取关键词，优化参数设置以提高准确性
        try:
            # 提高关键词提取的多样性和准确性
            keywords = jieba.analyse.extract_tags(
                text, 
                topK=max_keywords, 
                withWeight=True, 
                allowPOS=('n', 'vn', 'v', 'a', 'ad', 'an')  # 优先考虑名词、动词、形容词
            )
            # 只返回关键词列表
            return [keyword for keyword, weight in keywords]
        except Exception as e:
            self.log(f"关键词提取失败: {str(e)}")
            return []

    def optimize_keywords(self, keywords, doc_text=None):
        """优化关键词列表，提高在Coze知识库中的搜索准确性"""
        if not self.enable_keyword_optimization or not keywords:
            return keywords

        # 去除重复关键词
        unique_keywords = list(set(keywords))

        # 关键词语义扩展（简单实现）
        expanded_keywords = []
        for keyword in unique_keywords:
            expanded_keywords.append(keyword)
            # 添加常见的相关形式（如复数、动名词等简单变形）
            if keyword.endswith('的'):
                expanded_keywords.append(keyword[:-1])
            elif keyword.endswith('性'):
                expanded_keywords.append(keyword[:-1])

        # 关键词重要性排序（基于长度和出现频率）
        if doc_text:
            keyword_counts = {kw: doc_text.count(kw) for kw in expanded_keywords}
            # 结合长度和出现频率进行排序
            sorted_keywords = sorted(
                expanded_keywords,
                key=lambda x: (keyword_counts.get(x, 0), len(x)),
                reverse=True
            )
            return sorted_keywords[:len(unique_keywords)]  # 保持原长度

        return expanded_keywords[:len(unique_keywords)]  # 保持原长度

    def generate_content_summary(self, doc_text, max_sentences=5):
        """生成文档内容摘要，提高在Coze知识库中的解析准确性"""
        if not doc_text:
            return ""

        try:
            # 使用jieba提取关键句子
            # 首先进行分句
            sentences = re.split(r'[。！？；]', doc_text)
            # 过滤空句子
            sentences = [s.strip() for s in sentences if s.strip()]

            # 如果句子数量少于最大句子数，直接返回所有句子
            if len(sentences) <= max_sentences:
                return '。'.join(sentences) + '。'

            # 提取关键词
            keywords = jieba.analyse.extract_tags(doc_text, topK=20, withWeight=False)

            # 计算每个句子的关键词覆盖率
            sentence_scores = []
            for sentence in sentences:
                score = 0
                for keyword in keywords:
                    if keyword in sentence:
                        score += 1
                # 归一化得分
                score = score / len(keywords) if keywords else 0
                # 考虑句子长度（越长的句子通常包含更多信息）
                score += len(sentence) / len(doc_text) * 0.1
                sentence_scores.append((score, sentence))

            # 按得分排序并选择前N个句子
            sentence_scores.sort(reverse=True, key=lambda x: x[0])
            top_sentences = [s for _, s in sentence_scores[:max_sentences]]

            # 按照原顺序排列句子
            top_sentences_indices = [sentences.index(s) for s in top_sentences]
            top_sentences_indices.sort()
            ordered_top_sentences = [sentences[i] for i in top_sentences_indices]

            # 组合成摘要
            summary = '。'.join(ordered_top_sentences) + '。'
            return summary
        except Exception as e:
            self.log(f"生成内容摘要失败: {str(e)}")
            return ""

    def detect_document_format(self, file_path):
        """自动检测文档格式"""
        file_path = Path(file_path)
        ext = file_path.suffix.lower()

        # 首先根据文件扩展名判断
        for fmt, features in self.format_features.items():
            if ext in features:
                return fmt

        # 如果扩展名不明确，尝试根据文件内容判断
        try:
            with open(file_path, 'rb') as f:
                content = f.read(1024).decode('utf-8', errors='ignore')

            for fmt, features in self.format_features.items():
                for feature in features:
                    if feature in content and fmt != 'txt':  # 排除txt，因为它是默认格式
                        return fmt
        except Exception as e:
            self.log(f"文档格式检测失败: {str(e)}")

        return 'txt'  # 默认格式

    def generate_coze_markdown(self, soup, docx_path=None):
        """生成Coze兼容的Markdown（支持图片计数规则自定义）"""
        md_content = "---\n"
        md_content += f"document_id: {uuid.uuid4()}\n"
        md_content += f"processed_at: {datetime.now().isoformat()}\n"

        # 提取并添加文档标题
        doc_title = self.extract_document_title(soup)
        md_content += f"title: {doc_title}\n"

        # 添加文档来源信息
        if docx_path:
            md_content += f"source: {docx_path.name}\n"
            md_content += f"source_path: {str(docx_path)}\n"

            # 自动检测文档格式
            if self.enable_auto_format_detection:
                doc_format = self.detect_document_format(docx_path)
                md_content += f"format: {doc_format}\n"

        # 提取、优化并添加关键词
        keywords = self.extract_keywords(soup)
        if keywords:
            # 获取文档文本用于关键词优化
            doc_text = soup.get_text().strip()
            # 优化关键词
            optimized_keywords = self.optimize_keywords(keywords, doc_text)
            md_content += f"keywords: {', '.join(optimized_keywords)}\n"
        else:
            md_content += f"keywords: 未识别\n"

        # 生成并添加内容摘要（如果启用）
        if self.enable_content_summarization:
            doc_text = soup.get_text().strip()
            content_summary = self.generate_content_summary(doc_text)
            if content_summary:
                md_content += f"summary: {content_summary}\n"
            else:
                md_content += f"summary: 无法生成摘要\n"

        md_content += "---\n\n"

        # 添加文档预处理信息
        md_content += "> 文档预处理信息：\n"
        md_content += "> - 已自动识别并优化标题结构\n"
        md_content += "> - 已清理段落文本格式\n"
        md_content += "> - 已处理表格内容\n\n"

        # 存储完整标题路径，用于图片标注和上下文理解
        full_title_path = []
        image_counter = 1  # 图片计数器
        table_counter = 1  # 表格计数器

        for element in soup.find_all():
            if element.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
                new_level = int(element.name[1])
                current_title_text = element.get_text().strip()

                # 检查标题是否包含图片
                img_in_heading = element.find('img')
                if img_in_heading:
                    src = img_in_heading.get('src', '')
                    if src.startswith('data:'):  # 确保是Base64图片
                        # 更新完整标题路径
                        if len(full_title_path) >= new_level:
                            full_title_path = full_title_path[:new_level - 1]
                        else:
                            # 补充中间可能缺失的标题层级
                            while len(full_title_path) < new_level - 1:
                                full_title_path.append("")
                        full_title_path.append(current_title_text)

                        # 重置当前标题下的计数器
                        if self.image_counter_reset == "same_level":
                            image_counter = 1
                            table_counter = 1
                        elif self.image_counter_reset == "any_level":
                            image_counter = 1
                            table_counter = 1

                        # 获取当前标题路径文本（忽略空值）
                        title_path_text = " > ".join([t for t in full_title_path if t])
                        alt_text = f"图{image_counter}：{title_path_text} - {current_title_text}"
                        # 保留标题格式并插入图片
                        md_content += f"{'#' * new_level} {current_title_text}\n\n"
                        md_content += f'![{alt_text}]({src})\n\n'
                        image_counter += 1
                    else:
                        # 非Base64图片，仅保留标题文本
                        # 更新完整标题路径
                        if len(full_title_path) >= new_level:
                            full_title_path = full_title_path[:new_level - 1]
                        else:
                            # 补充中间可能缺失的标题层级
                            while len(full_title_path) < new_level - 1:
                                full_title_path.append("")
                        full_title_path.append(current_title_text)

                        # 重置当前标题下的计数器
                        if self.image_counter_reset == "same_level":
                            image_counter = 1
                            table_counter = 1
                        elif self.image_counter_reset == "any_level":
                            image_counter = 1
                            table_counter = 1

                        md_content += f"{'#' * new_level} {current_title_text}\n\n"
                else:
                    # 普通标题处理
                    # 更新完整标题路径
                    if len(full_title_path) >= new_level:
                        full_title_path = full_title_path[:new_level - 1]
                    else:
                        # 补充中间可能缺失的标题层级
                        while len(full_title_path) < new_level - 1:
                            full_title_path.append("")
                    full_title_path.append(current_title_text)

                    # 重置当前标题下的计数器
                    if self.image_counter_reset == "same_level":
                        image_counter = 1
                        table_counter = 1
                    elif self.image_counter_reset == "any_level":
                        image_counter = 1
                        table_counter = 1

                    md_content += f"{'#' * new_level} {current_title_text}\n\n"

            elif element.name == 'p':
                text = element.get_text().strip()
                if text:  # 只添加非空段落
                    # 清理段落文本
                    cleaned_text = self.clean_paragraph_text(text)
                    md_content += f"{cleaned_text}\n\n"

            elif element.name == 'img':
                src = element.get('src', '')
                if src.startswith('data:'):  # 确保是Base64图片
                    # 获取当前标题路径文本（忽略空值）
                    title_path_text = " > ".join([t for t in full_title_path if t])
                    alt_text = f"图{image_counter}：{title_path_text}"
                    md_content += f'![{alt_text}]({src})\n\n'
                    image_counter += 1

            elif element.name == 'table':
                # 处理表格
                table_caption = f"表{table_counter}："
                table_counter += 1

                # 尝试获取表格标题
                caption_tag = element.find('caption')
                if caption_tag:
                    table_caption += caption_tag.get_text().strip()
                else:
                    # 如果没有标题，使用当前标题路径
                    title_path_text = " > ".join([t for t in full_title_path if t])
                    if title_path_text:
                        table_caption += title_path_text
                    else:
                        table_caption += "表格"

                # 检查表格是否为空
                rows = element.find_all('tr')
                if len(rows) <= 1:
                    md_content += f"> {table_caption}（空表格）\n\n"
                else:
                    md_content += f"{table_caption}\n"
                    md_content += self.html_table_to_markdown(element)

        # 添加文档结构概述
        valid_titles = [t for t in full_title_path if t]
        if valid_titles:
            md_content += "\n# 文档结构\n"
            # 分析标题层级关系
            structured_titles = []
            current_level = 1
            for title in valid_titles:
                # 简单判断标题级别（根据编号格式）
                if re.match(r'^[一二三四五六七八九十百千万]+、', title):
                    level = 1
                elif re.match(r'^\d+、', title):
                    level = 2
                elif re.match(r'^\d+\.\d+、', title):
                    level = 3
                elif re.match(r'^\d+\.\d+\.\d+、', title):
                    level = 4
                else:
                    level = current_level

                structured_titles.append((level, title))
                current_level = level

            # 生成结构化目录
            for level, title in structured_titles:
                indent = '  ' * (level - 1)
                md_content += f"{indent}- {title}\n"

        # 清理多余的空行，提高可读性
        md_content += "\n"
        md_content = re.sub(r'\n{3,}', '\n\n', md_content)
        return md_content


def main():
    # 配置路径 - 从环境变量或命令行参数获取，默认使用当前目录下的input文件夹
    import os
    import sys

    # 从环境变量获取输入输出目录，如果不存在则使用默认值
    INPUT_DIR = os.environ.get('INPUT_DIR', os.path.join(os.getcwd(), 'input'))
    OUTPUT_DIR = os.environ.get('OUTPUT_DIR', os.path.join(os.getcwd(), 'output'))

    # 允许通过命令行参数覆盖默认值
    if len(sys.argv) > 1:
        INPUT_DIR = sys.argv[1]
    if len(sys.argv) > 2:
        OUTPUT_DIR = sys.argv[2]

    # 确保输入输出目录存在
    os.makedirs(INPUT_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    # 可根据需求调整以下参数
    processor = CozeDocumentProcessor(
        INPUT_DIR, OUTPUT_DIR,
        heading_numbering_style="multi_level",  # 多级编号
        h1_number_type="chinese",  # h1用中文数字
        heading_score_threshold=4,  # 标题识别阈值
        bold_weight=2,  # 加粗特征权重
        numbering_weight=3,  # 编号特征权重
        image_counter_reset="same_level"  # 图片计数重置方式
    )
    processor.process_all()


if __name__ == "__main__":
    main()
