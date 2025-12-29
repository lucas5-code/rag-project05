import os
import json
import PyPDF2
import markdown
from bs4 import BeautifulSoup
import re
from typing import List, Dict, Any, Optional
import base64
from PIL import Image
import io
import logging

# 配置日志
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class DocumentProcessor:
    """RAG框架文档处理工具"""
    
    def __init__(self):
        self.supported_formats = ['.pdf', '.txt', '.md', '.html', '.docx', '.doc']
        self.documents = []
        
    def load_file(self, file_path: str, encoding: str = 'utf-8', 
                  extract_images: bool = False, extract_tables: bool = True) -> List[Dict[str, Any]]:
        """
        Load File: 加载不同格式的文档
        
        Args:
            file_path: 文件路径
            encoding: 文本编码
            extract_images: 是否提取图片
            extract_tables: 是否提取表格
        """
        file_extension = os.path.splitext(file_path)[1].lower()
        
        if file_extension not in self.supported_formats:
            raise ValueError(f"不支持的文件格式: {file_extension}")
        
        logger.info(f"正在加载文件: {file_path}")
        
        if file_extension == '.pdf':
            content = self._load_pdf(file_path, extract_images, extract_tables)
        elif file_extension in ['.txt', '.md']:
            content = self._load_text_file(file_path, encoding)
        elif file_extension in ['.html']:
            content = self._load_html_file(file_path, extract_tables)
        elif file_extension in ['.docx', '.doc']:
            content = self._load_docx_file(file_path, extract_images, extract_tables)
        else:
            raise ValueError(f"不支持的文件格式: {file_extension}")
        
        # 格式化为统一的JSON结构
        formatted_docs = []
        for i, doc in enumerate(content):
            formatted_docs.append({
                "id": f"doc_{len(self.documents) + i}",
                "content": doc,
                "metadata": {
                    "source_file": file_path,
                    "file_type": file_extension,
                    "chunk_index": i,
                    "original_length": len(doc)
                }
            })
        
        self.documents.extend(formatted_docs)
        logger.info(f"成功加载 {len(formatted_docs)} 个文档块")
        return formatted_docs
    
    def _load_pdf(self, file_path: str, extract_images: bool, extract_tables: bool) -> List[str]:
        """加载PDF文件"""
        try:
            with open(file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                pages = []
                
                for page_num, page in enumerate(pdf_reader.pages):
                    text = page.extract_text()
                    pages.append(text)
                
                # 如果需要提取表格和图片
                if extract_tables or extract_images:
                    # 这里可以进一步处理PDF中的表格和图片
                    # 简化版本：直接返回文本内容
                    pass
                
                return pages
        except Exception as e:
            logger.error(f"加载PDF文件失败: {e}")
            raise
    
    def _load_text_file(self, file_path: str, encoding: str) -> List[str]:
        """加载文本文件"""
        try:
            with open(file_path, 'r', encoding=encoding) as file:
                content = file.read()
                # 按段落分割
                paragraphs = [p.strip() for p in content.split('\n\n') if p.strip()]
                return paragraphs
        except Exception as e:
            logger.error(f"加载文本文件失败: {e}")
            raise
    
    def _load_html_file(self, file_path: str, extract_tables: bool) -> List[str]:
        """加载HTML文件"""
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                content = file.read()
                soup = BeautifulSoup(content, 'html.parser')
                
                # 提取表格
                if extract_tables:
                    tables = soup.find_all('table')
                    for table in tables:
                        # 将表格转换为markdown格式
                        table_md = self._html_table_to_markdown(table)
                        # 在适当位置插入表格内容
                        table.replace_with(f"\n{table_md}\n")
                
                # 提取纯文本
                text = soup.get_text(separator='\n')
                paragraphs = [p.strip() for p in text.split('\n') if p.strip()]
                return paragraphs
        except Exception as e:
            logger.error(f"加载HTML文件失败: {e}")
            raise
    
    def _load_docx_file(self, file_path: str, extract_images: bool, extract_tables: bool) -> List[str]:
        """加载Word文档"""
        try:
            import docx
            doc = docx.Document(file_path)
            paragraphs = []
            
            for para in doc.paragraphs:
                if para.text.strip():
                    paragraphs.append(para.text)
            
            # 处理表格
            if extract_tables:
                for table in doc.tables:
                    table_content = self._docx_table_to_text(table)
                    if table_content.strip():
                        paragraphs.append(table_content)
            
            # 处理图片（简化：只记录图片存在信息）
            if extract_images:
                for rel in doc.part.rels.values():
                    if "image" in rel.target_ref:
                        paragraphs.append(f"[图片: {rel.target_ref}]")
            
            return paragraphs
        except ImportError:
            logger.error("需要安装python-docx库: pip install python-docx")
            raise
        except Exception as e:
            logger.error(f"加载Word文档失败: {e}")
            raise
    
    def _html_table_to_markdown(self, table) -> str:
        """将HTML表格转换为Markdown格式"""
        rows = table.find_all('tr')
        if not rows:
            return ""
        
        markdown_table = []
        for i, row in enumerate(rows):
            cells = [cell.get_text().strip() for cell in row.find_all(['td', 'th'])]
            if cells:
                markdown_row = "| " + " | ".join(cells) + " |"
                markdown_table.append(markdown_row)
                if i == 0:  # 添加分隔行
                    separator = "| " + " | ".join(["---"] * len(cells)) + " |"
                    markdown_table.append(separator)
        
        return "\n".join(markdown_table)
    
    def _docx_table_to_text(self, table) -> str:
        """将Word表格转换为文本"""
        table_text = []
        for row in table.rows:
            row_text = []
            for cell in row.cells:
                cell_text = cell.text.strip()
                if cell_text:
                    row_text.append(cell_text)
            if row_text:
                table_text.append(" | ".join(row_text))
        return "\n".join(table_text)
    
    def chunk_file(self, documents: List[Dict[str, Any]], 
                   chunk_method: str = 'sentence', 
                   chunk_size: int = 512,
                   overlap: int = 50,
                   min_chunk_size: int = 50) -> List[Dict[str, Any]]:
        """
        Chunk File: 将文档按照不同方案切块
        
        Args:
            documents: 输入文档列表
            chunk_method: 切块方法 ('sentence', 'word', 'paragraph', 'fixed')
            chunk_size: 每块大小
            overlap: 重叠大小
            min_chunk_size: 最小块大小
        """
        logger.info(f"开始按 {chunk_method} 方法切块，块大小: {chunk_size}, 重叠: {overlap}")
        
        chunked_docs = []
        
        for doc in documents:
            content = doc['content']
            chunks = []
            
            if chunk_method == 'sentence':
                chunks = self._split_by_sentence(content, chunk_size, overlap, min_chunk_size)
            elif chunk_method == 'word':
                chunks = self._split_by_word(content, chunk_size, overlap, min_chunk_size)
            elif chunk_method == 'paragraph':
                chunks = self._split_by_paragraph(content, chunk_size, overlap, min_chunk_size)
            elif chunk_method == 'fixed':
                chunks = self._split_fixed_size(content, chunk_size, overlap, min_chunk_size)
            else:
                raise ValueError(f"不支持的切块方法: {chunk_method}")
            
            # 为每个块创建文档
            for i, chunk in enumerate(chunks):
                chunked_doc = {
                    "id": f"{doc['id']}_chunk_{i}",
                    "content": chunk,
                    "metadata": {
                        **doc['metadata'],
                        "chunk_index": i,
                        "chunk_method": chunk_method,
                        "chunk_size": len(chunk),
                        "original_doc_id": doc['id']
                    }
                }
                chunked_docs.append(chunked_doc)
        
        logger.info(f"切块完成，生成 {len(chunked_docs)} 个文档块")
        return chunked_docs
    
    def _split_by_sentence(self, text: str, chunk_size: int, overlap: int, min_chunk_size: int) -> List[str]:
        """按句子切块"""
        # 使用正则表达式分割句子
        sentences = re.split(r'[.!?。！？]+', text)
        sentences = [s.strip() for s in sentences if s.strip()]
        
        chunks = []
        current_chunk = ""
        
        for sentence in sentences:
            sentence = sentence + "."
            if len(current_chunk + sentence) <= chunk_size:
                current_chunk += sentence
            else:
                if len(current_chunk) >= min_chunk_size:
                    chunks.append(current_chunk)
                
                # 处理重叠
                if overlap > 0 and chunks:
                    last_chunk = chunks[-1]
                    overlap_text = last_chunk[-overlap:] if len(last_chunk) > overlap else last_chunk
                    current_chunk = overlap_text + sentence
                else:
                    current_chunk = sentence
        
        if current_chunk and len(current_chunk) >= min_chunk_size:
            chunks.append(current_chunk)
        
        return chunks
    
    def _split_by_word(self, text: str, chunk_size: int, overlap: int, min_chunk_size: int) -> List[str]:
        """按词语切块"""
        words = text.split()
        chunks = []
        current_chunk_words = []
        
        for word in words:
            test_chunk = ' '.join(current_chunk_words + [word])
            if len(test_chunk) <= chunk_size:
                current_chunk_words.append(word)
            else:
                chunk_text = ' '.join(current_chunk_words)
                if len(chunk_text) >= min_chunk_size:
                    chunks.append(chunk_text)
                
                # 处理重叠
                if overlap > 0 and chunks:
                    last_chunk_words = chunks[-1].split()
                    overlap_words = last_chunk_words[-(overlap//5):] if len(last_chunk_words) > (overlap//5) else last_chunk_words
                    current_chunk_words = overlap_words + [word]
                else:
                    current_chunk_words = [word]
        
        if current_chunk_words:
            chunk_text = ' '.join(current_chunk_words)
            if len(chunk_text) >= min_chunk_size:
                chunks.append(chunk_text)
        
        return chunks
    
    def _split_by_paragraph(self, text: str, chunk_size: int, overlap: int, min_chunk_size: int) -> List[str]:
        """按段落切块"""
        paragraphs = text.split('\n\n')
        chunks = []
        current_chunk = ""
        
        for paragraph in paragraphs:
            paragraph = paragraph.strip()
            if not paragraph:
                continue
                
            if len(current_chunk + paragraph) <= chunk_size:
                current_chunk += f"\n\n{paragraph}" if current_chunk else paragraph
            else:
                if len(current_chunk) >= min_chunk_size:
                    chunks.append(current_chunk)
                
                # 处理重叠
                if overlap > 0 and chunks:
                    last_chunk = chunks[-1]
                    overlap_text = last_chunk[-overlap:] if len(last_chunk) > overlap else last_chunk
                    current_chunk = overlap_text + f"\n\n{paragraph}"
                else:
                    current_chunk = paragraph
        
        if current_chunk and len(current_chunk) >= min_chunk_size:
            chunks.append(current_chunk)
        
        return chunks
    
    def _split_fixed_size(self, text: str, chunk_size: int, overlap: int, min_chunk_size: int) -> List[str]:
        """固定大小切块"""
        chunks = []
        start = 0
        
        while start < len(text):
            end = start + chunk_size
            chunk = text[start:end]
            
            if len(chunk) >= min_chunk_size:
                chunks.append(chunk)
            
            start = end - overlap if overlap < chunk_size else end
        
        return chunks
    
    def parse_file(self, file_path: str, 
                   extract_images: bool = True, 
                   extract_tables: bool = True,
                   convert_images_to_text: bool = True) -> List[Dict[str, Any]]:
        """
        Parse File: 解析格式化文档，提取表格和图片
        
        Args:
            file_path: 文件路径
            extract_images: 是否提取图片
            extract_tables: 是否提取表格
            convert_images_to_text: 是否将图片转换为文字（模拟OCR）
        """
        logger.info(f"开始解析文件: {file_path}")
        
        # 根据文件类型选择解析方法
        file_extension = os.path.splitext(file_path)[1].lower()
        
        if file_extension == '.pdf':
            content = self._parse_pdf(file_path, extract_images, extract_tables, convert_images_to_text)
        elif file_extension == '.md':
            content = self._parse_markdown(file_path, extract_images, extract_tables)
        elif file_extension == '.html':
            content = self._parse_html(file_path, extract_images, extract_tables, convert_images_to_text)
        else:
            # 对于其他格式，先加载再解析
            raw_docs = self.load_file(file_path, extract_images=extract_images, extract_tables=extract_tables)
            content = []
            for doc in raw_docs:
                content.append({
                    "id": doc["id"],
                    "content": doc["content"],
                    "metadata": {
                        **doc["metadata"],
                        "parsed_from": file_path,
                        "parse_method": "direct_load"
                    }
                })
        
        logger.info(f"文件解析完成，生成 {len(content)} 个文档块")
        return content
    
    def _parse_pdf(self, file_path: str, extract_images: bool, extract_tables: bool, convert_images_to_text: bool) -> List[Dict[str, Any]]:
        """解析PDF文件，提取表格和图片"""
        try:
            with open(file_path, 'rb') as file:
                pdf_reader = PyPDF2.PdfReader(file)
                results = []
                
                for page_num, page in enumerate(pdf_reader.pages):
                    text = page.extract_text()
                    
                    # 提取表格信息（简化：识别表格样式的文本）
                    table_pattern = r'(\|.*?\|[\s\n]*)+'
                    table_matches = re.findall(table_pattern, text)
                    
                    # 提取图片信息（简化：标记图片位置）
                    image_info = f"[第{page_num+1}页图片信息]"
                    
                    # 创建文档块
                    doc_block = {
                        "id": f"pdf_parsed_{os.path.basename(file_path)}_page_{page_num}",
                        "content": text,
                        "metadata": {
                            "source_file": file_path,
                            "file_type": ".pdf",
                            "page_number": page_num,
                            "extracted_tables": len(table_matches),
                            "extracted_images": 1 if extract_images else 0,
                            "parse_method": "pdf_parser",
                            "has_tables": len(table_matches) > 0,
                            "has_images": extract_images
                        }
                    }
                    
                    # 如果需要转换图片为文字（模拟）
                    if convert_images_to_text and extract_images:
                        doc_block["content"] += f"\n[图片内容描述: {image_info}]"
                    
                    results.append(doc_block)
                
                return results
        except Exception as e:
            logger.error(f"解析PDF文件失败: {e}")
            raise
    
    def _parse_markdown(self, file_path: str, extract_images: bool, extract_tables: bool) -> List[Dict[str, Any]]:
        """解析Markdown文件"""
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                content = file.read()
            
            # 使用markdown库解析
            html = markdown.markdown(content)
            soup = BeautifulSoup(html, 'html.parser')
            
            results = []
            
            # 提取表格
            tables = soup.find_all('table')
            for i, table in enumerate(tables):
                table_md = self._html_table_to_markdown(table)
                results.append({
                    "id": f"md_table_{os.path.basename(file_path)}_{i}",
                    "content": table_md,
                    "metadata": {
                        "source_file": file_path,
                        "file_type": ".md",
                        "element_type": "table",
                        "parse_method": "markdown_parser",
                        "table_index": i
                    }
                })
            
            # 提取普通文本段落
            text_content = soup.get_text()
            paragraphs = [p.strip() for p in text_content.split('\n') if p.strip()]
            
            for i, para in enumerate(paragraphs):
                results.append({
                    "id": f"md_text_{os.path.basename(file_path)}_{i}",
                    "content": para,
                    "metadata": {
                        "source_file": file_path,
                        "file_type": ".md",
                        "element_type": "text",
                        "parse_method": "markdown_parser",
                        "paragraph_index": i
                    }
                })
            
            return results
        except Exception as e:
            logger.error(f"解析Markdown文件失败: {e}")
            raise
    
    def _parse_html(self, file_path: str, extract_images: bool, extract_tables: bool, convert_images_to_text: bool) -> List[Dict[str, Any]]:
        """解析HTML文件"""
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                content = file.read()
            
            soup = BeautifulSoup(content, 'html.parser')
            results = []
            
            # 提取表格
            if extract_tables:
                tables = soup.find_all('table')
                for i, table in enumerate(tables):
                    table_md = self._html_table_to_markdown(table)
                    results.append({
                        "id": f"html_table_{os.path.basename(file_path)}_{i}",
                        "content": table_md,
                        "metadata": {
                            "source_file": file_path,
                            "file_type": ".html",
                            "element_type": "table",
                            "parse_method": "html_parser",
                            "table_index": i
                        }
                    })
            
            # 提取图片描述
            if extract_images:
                images = soup.find_all('img')
                for i, img in enumerate(images):
                    img_desc = f"图片: {img.get('alt', '')} | 链接: {img.get('src', '')}"
                    if convert_images_to_text:
                        # 模拟OCR转换
                        img_desc += " [OCR转换文本: 图片内容已转换为文本]"
                    
                    results.append({
                        "id": f"html_image_{os.path.basename(file_path)}_{i}",
                        "content": img_desc,
                        "metadata": {
                            "source_file": file_path,
                            "file_type": ".html",
                            "element_type": "image",
                            "parse_method": "html_parser",
                            "image_index": i,
                            "image_src": img.get('src'),
                            "image_alt": img.get('alt')
                        }
                    })
            
            # 提取主要内容
            main_content = soup.get_text(separator=' ')
            results.append({
                "id": f"html_main_{os.path.basename(file_path)}",
                "content": main_content,
                "metadata": {
                    "source_file": file_path,
                    "file_type": ".html",
                    "element_type": "main_content",
                    "parse_method": "html_parser",
                    "has_tables": len(tables) > 0,
                    "has_images": len(images) > 0
                }
            })
            
            return results
        except Exception as e:
            logger.error(f"解析HTML文件失败: {e}")
            raise
    
    def save_documents(self, documents: List[Dict[str, Any]], output_path: str):
        """保存文档为JSON格式"""
        try:
            with open(output_path, 'w', encoding='utf-8') as file:
                json.dump(documents, file, ensure_ascii=False, indent=2)
            logger.info(f"文档已保存到: {output_path}")
        except Exception as e:
            logger.error(f"保存文档失败: {e}")
            raise
    
    def process_pipeline(self, input_file: str, output_path: str, 
                        chunk_method: str = 'sentence', chunk_size: int = 512, 
                        overlap: int = 50, min_chunk_size: int = 50,
                        parse_first: bool = False):
        """
        完整处理流程：加载 -> (可选解析) -> 切块 -> 保存
        
        Args:
            input_file: 输入文件路径
            output_path: 输出文件路径
            chunk_method: 切块方法
            chunk_size: 块大小
            overlap: 重叠大小
            min_chunk_size: 最小块大小
            parse_first: 是否先解析文件
        """
        logger.info("开始执行文档处理流程")
        
        # 步骤1: 加载文件
        if parse_first:
            docs = self.parse_file(input_file)
        else:
            docs = self.load_file(input_file)
        
        logger.info(f"加载完成，共 {len(docs)} 个文档")
        
        # 步骤2: 切块
        chunked_docs = self.chunk_file(docs, chunk_method, chunk_size, overlap, min_chunk_size)
        
        logger.info(f"切块完成，共 {len(chunked_docs)} 个文档块")
        
        # 步骤3: 保存
        self.save_documents(chunked_docs, output_path)
        
        logger.info("文档处理流程完成")
        return chunked_docs


def main():
    """主函数 - 演示用法"""
    processor = DocumentProcessor()
    
    # 示例文件路径（需要根据实际情况修改）
    example_file = "example_document.pdf"
    
    # 检查示例文件是否存在
    if not os.path.exists(example_file):
        # 创建一个示例文本文件用于演示
        example_content = """
# 示例文档

这是一个示例文档，用于演示RAG框架的文档处理功能。

## 表格示例

| 列1 | 列2 | 列3 |
|-----|-----|-----|
| 数据1 | 数据2 | 数据3 |
| 数据4 | 数据5 | 数据6 |

## 段落实例

这是第一个段落。它包含一些文本内容，用于演示文档切块功能。

这是第二个段落。它也包含一些文本内容，用于进一步测试切块算法。

## 图片描述

[图片: 示例图片，包含图表数据]
        """
        with open("example_document.txt", "w", encoding="utf-8") as f:
            f.write(example_content)
        example_file = "example_document.txt"
    
    print("=== RAG框架文档处理工具演示 ===\n")
    
    # 演示Load File功能
    print("1. 演示Load File功能:")
    try:
        loaded_docs = processor.load_file(example_file, encoding='utf-8')
        print(f"   加载了 {len(loaded_docs)} 个文档块")
        for i, doc in enumerate(loaded_docs[:2]):  # 只显示前两个
            print(f"   文档块 {i+1}: {doc['content'][:100]}...")
        print()
    except Exception as e:
        print(f"   加载文件失败: {e}\n")
    
    # 演示Chunk File功能
    print("2. 演示Chunk File功能:")
    try:
        chunked_docs = processor.chunk_file(loaded_docs, 
                                          chunk_method='sentence', 
                                          chunk_size=100, 
                                          overlap=20, 
                                          min_chunk_size=30)
        print(f"   切块后得到 {len(chunked_docs)} 个文档块")
        for i, doc in enumerate(chunked_docs[:3]):  # 只显示前三个
            print(f"   切块 {i+1}: {doc['content'][:100]}...")
            print(f"     - 块大小: {doc['metadata']['chunk_size']}")
            print(f"     - 切块方法: {doc['metadata']['chunk_method']}")
        print()
    except Exception as e:
        print(f"   切块失败: {e}\n")
    
    # 演示Parse File功能
    print("3. 演示Parse File功能:")
    try:
        parsed_docs = processor.parse_file(example_file, 
                                          extract_images=True, 
                                          extract_tables=True, 
                                          convert_images_to_text=True)
        print(f"   解析后得到 {len(parsed_docs)} 个文档块")
        for i, doc in enumerate(parsed_docs[:2]):  # 只显示前两个
            print(f"   解析块 {i+1}: 类型={doc['metadata'].get('element_type', 'unknown')}, 长度={len(doc['content'])}")
        print()
    except Exception as e:
        print(f"   解析文件失败: {e}\n")
    
    # 完整处理流程演示
    print("4. 完整处理流程演示:")
    try:
        output_file = "processed_document.json"
        final_docs = processor.process_pipeline(
            example_file, 
            output_file, 
            chunk_method='word', 
            chunk_size=80, 
            overlap=15, 
            min_chunk_size=20
        )
        print(f"   完整流程处理完成，输出文件: {output_file}")
        print(f"   最终文档块数量: {len(final_docs)}")
        print()
    except Exception as e:
        print(f"   完整流程失败: {e}\n")
    
    # 显示输出文件内容预览
    if os.path.exists("processed_document.json"):
        print("5. 输出文件内容预览:")
        with open("processed_document.json", 'r', encoding='utf-8') as f:
            data = json.load(f)
            print(f"   JSON文件包含 {len(data)} 个文档对象")
            print("   每个文档对象结构:")
            if data:
                sample_doc = data[0]
                print(f"   - id: {type(sample_doc.get('id'))}")
                print(f"   - content: {type(sample_doc.get('content'))}")
                print(f"   - metadata: {type(sample_doc.get('metadata'))}")
                print("   示例内容:", sample_doc.get('content', '')[:100] + "...")


if __name__ == "__main__":
    main()