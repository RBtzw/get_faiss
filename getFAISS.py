#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
本地文件夹多格式文件向量数据库工具
==========================================
支持格式：Word(.docx)、Excel(.xlsx)、PDF(.pdf)、PPT/PPTX(.ppt/.pptx)、JPG(.jpg)、PNG(.png)
向量模型：all-MiniLM-L6-v2（轻量级、本地运行快）
向量库：FAISS（Facebook AI Similarity Search）

作者：Matrix Agent
创建时间：2026-01-30
"""

# ============================================================================
# 第一部分：导入必要的库
# ============================================================================

import os               # 文件系统操作
import sys              # 系统操作
import tkinter as tk    # 图形界面（文件夹选择）
from tkinter import filedialog, messagebox  # 文件对话框和消息框
import json             # JSON序列化（元数据存储）
import hashlib          # 文件哈希计算（判断文件是否变化）
import pickle           # Python对象序列化（FAISS索引保存）
import numpy as np      # 数值计算
import logging          # 日志记录
from datetime import datetime  # 时间处理
from pathlib import Path       # 路径操作

# 机器学习与向量数据库相关
from sentence_transformers import SentenceTransformer  # 句子嵌入模型
import faiss                                      # FAISS向量索引库

# 文档解析相关库
import docx                                       # Word文档解析
import openpyxl                                   # Excel文件解析
from pptx import Presentation                     # PowerPoint解析
import PyPDF2                                     # PDF解析（基础文本提取）

# OCR图像识别相关
from PIL import Image                             # 图像处理
import pytesseract                                # OCR文字识别

# 文本处理相关
import re                                         # 正则表达式
from typing import List, Dict, Tuple, Optional, Any  # 类型注解

# ============================================================================
# 第二部分：配置参数（可按需修改）
# ============================================================================

class Config:
    """配置类：集中管理所有可调整的参数"""
    
    # -------------------------- 向量模型配置 --------------------------
    # 使用all-MiniLM-L6-v2模型：轻量级（90MB）、速度快、效果不错
    # 本地运行，无需联网
    MODEL_NAME = "all-MiniLM-L6-v2"
    
    # -------------------------- 文本分块配置 --------------------------
    # 文本块目标大小（字符数）
    CHUNK_SIZE = 500
    # 文本块重叠大小（避免边界截断丢失上下文）
    CHUNK_OVERLAP = 50
    
    # -------------------------- 文件格式配置 --------------------------
    # 支持的文件扩展名（必须小写）
    SUPPORTED_EXTENSIONS = {
        '.docx': 'Word文档',
        '.xlsx': 'Excel工作簿', 
        '.xls': 'Excel工作簿（旧格式）',
        '.pptx': 'PowerPoint演示文稿',
        '.ppt': 'PowerPoint演示文稿（旧格式）',
        '.pdf': 'PDF文档',
        '.jpg': 'JPEG图片',
        '.jpeg': 'JPEG图片',
        '.png': 'PNG图片'
    }
    
    # -------------------------- 查询配置 --------------------------
    # 查询返回的最大结果数量
    TOP_K_RESULTS = 5
    # 相似度阈值（低于此值的结果不返回，0-1之间）
    SIMILARITY_THRESHOLD = 0.1
    
    # -------------------------- 向量库配置 --------------------------
    # 向量库存储文件夹名称
    VECTOR_DB_DIR_NAME = ".vector_db"
    # FAISS索引文件名
    FAISS_INDEX_NAME = "index.faiss"
    # 元数据文件名
    METADATA_NAME = "metadata.pkl"
    # 文档向量文件名（存储原始文本块）
    DOCUMENTS_NAME = "documents.pkl"
    # 指纹文件名（记录文件修改时间等信息）
    FINGERPRINT_NAME = "fingerprints.json"
    
    # -------------------------- OCR配置 --------------------------
    # Tesseract可执行文件路径（Windows系统可能需要修改）
    # Linux/Mac通常在PATH中，无需设置
    # Windows示例："C:\\Program Files\\Tesseract-OCR\\tesseract.exe"
    TESSERACT_PATH = None  # None表示使用系统PATH中的tesseract
    
    # OCR语言设置（支持中英文）
    # 英文：'eng'
    # 中文：'chi_sim'
    # 中英文混合：'eng+chi_sim'
    OCR_LANGUAGE = 'eng+chi_sim'
    
    # -------------------------- 日志配置 --------------------------
    # 日志级别：DEBUG, INFO, WARNING, ERROR
    LOG_LEVEL = logging.INFO


# ============================================================================
# 第三部分：日志配置
# ============================================================================

def setup_logging():
    """配置日志系统，记录程序运行状态和问题"""
    # 创建日志格式
    formatter = logging.Formatter(
        fmt='%(asctime)s [%(levelname)s] %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    # 获取根日志记录器
    logger = logging.getLogger()
    logger.setLevel(Config.LOG_LEVEL)
    
    # 清除已有的处理器（避免重复）
    logger.handlers.clear()
    
    # 控制台处理器
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(formatter)
    console_handler.setLevel(Config.LOG_LEVEL)
    logger.addHandler(console_handler)
    
    return logger


# ============================================================================
# 第四部分：工具函数
# ============================================================================

def calculate_file_hash(file_path: str) -> str:
    """
    计算文件的MD5哈希值，用于判断文件是否发生变化
    
    Args:
        file_path: 文件路径
    
    Returns:
        文件的MD5哈希字符串
    """
    try:
        hash_md5 = hashlib.md5()
        with open(file_path, "rb") as f:
            # 分块读取，避免大文件占用过多内存
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    except Exception as e:
        logging.warning(f"计算文件哈希失败 {file_path}: {e}")
        return ""


def get_file_info(file_path: str) -> Dict[str, Any]:
    """
    获取文件的详细信息
    
    Args:
        file_path: 文件路径
    
    Returns:
        包含文件信息的字典
    """
    try:
        stat = os.stat(file_path)
        return {
            'path': file_path,
            'name': os.path.basename(file_path),
            'extension': os.path.splitext(file_path)[1].lower(),
            'size': stat.st_size,
            'mtime': stat.st_mtime,
            'ctime': stat.st_ctime,
            'hash': calculate_file_hash(file_path)
        }
    except Exception as e:
        logging.error(f"获取文件信息失败 {file_path}: {e}")
        return {}


def split_text_into_chunks(text: str, source_name: str = "未知来源") -> List[Dict[str, str]]:
    """
    将长文本分割成小块（带上下文标注）
    
    分割策略：
    1. 优先按句号、问号、感叹号等句子结束符分割
    2. 如果句子太长（超过CHUNK_SIZE），再按段落或空格分割
    
    Args:
        text: 待分割的原始文本
        source_name: 来源名称（如文件名），用于上下文标注
    
    Returns:
        文本块列表，每个元素包含 'content'（文本内容）和 'context'（上下文描述）
    """
    chunks = []
    
    # 预处理：清理多余空白字符
    text = re.sub(r'\n+', '\n', text)  # 多换行变单换行
    text = re.sub(r'[ \t]+', ' ', text)  # 多空格变单空格
    text = text.strip()
    
    if not text:
        return chunks
    
    # 第一步：尝试按句子分割
    # 句子分隔符：句号、问号、感叹号、省略号（考虑中文和英文）
    sentence_pattern = r'[^。？！…\.\!\?]+[。？！…\.\!\?]'
    
    sentences = re.findall(sentence_pattern, text)
    
    # 如果没有找到句子（可能是纯数字或特殊字符），直接返回整块
    if not sentences:
        if len(text) <= Config.CHUNK_SIZE:
            return [{'content': text, 'context': source_name}]
        sentences = [text]
    
    current_chunk = ""
    current_start_pos = 0
    chunk_index = 0
    
    for sentence in sentences:
        # 如果加上这个句子会超过块大小，先保存当前块
        if len(current_chunk) + len(sentence) > Config.CHUNK_SIZE:
            if current_chunk:
                # 记录上下文（位置信息）
                chunk_info = {
                    'content': current_chunk.strip(),
                    'context': f"{source_name}-第{chunk_index}段"
                }
                chunks.append(chunk_info)
                chunk_index += 1
            
            current_chunk = sentence
        else:
            current_chunk += sentence
    
    # 保存最后一个块
    if current_chunk:
        chunk_info = {
            'content': current_chunk.strip(),
            'context': f"{source_name}-第{chunk_index}段"
        }
        chunks.append(chunk_info)
    
    # 第二步：如果某些块还是太大，进行二次分割
    final_chunks = []
    for chunk in chunks:
        if len(chunk['content']) <= Config.CHUNK_SIZE:
            final_chunks.append(chunk)
        else:
            # 按段落或句子再分割
            sub_chunks = split_long_text(chunk['content'], chunk['context'])
            final_chunks.extend(sub_chunks)
    
    return final_chunks


def split_long_text(text: str, base_context: str) -> List[Dict[str, str]]:
    """
    分割过长的文本块
    
    Args:
        text: 待分割的文本
        base_context: 基础上下文描述
    
    Returns:
        分割后的文本块列表
    """
    chunks = []
    start = 0
    sub_index = 0
    
    while start < len(text):
        end = min(start + Config.CHUNK_SIZE, len(text))
        chunk_text = text[start:end]
        
        chunk_info = {
            'content': chunk_text,
            'context': f"{base_context}-片段{sub_index}"
        }
        chunks.append(chunk_info)
        
        start = end - Config.CHUNK_OVERLAP  # 考虑重叠
        sub_index += 1
    
    return chunks


# ============================================================================
# 第五部分：文档解析函数
# ============================================================================

def extract_text_from_docx(file_path: str) -> List[Dict[str, str]]:
    """
    从Word文档(.docx)提取文本
    
    Args:
        file_path: Word文件路径
    
    Returns:
        文本块列表
    """
    try:
        doc = docx.Document(file_path)
        text_parts = []
        
        # 提取段落
        for para_idx, para in enumerate(doc.paragraphs):
            if para.text.strip():
                context = f"{os.path.basename(file_path)}-第{para_idx + 1}段"
                text_parts.append((para.text, context))
        
        # 提取表格内容
        for table_idx, table in enumerate(doc.tables):
            for row_idx, row in enumerate(table.rows):
                row_text = []
                for cell_idx, cell in enumerate(row.cells):
                    if cell.text.strip():
                        row_text.append(cell.text.strip())
                if row_text:
                    context = f"{os.path.basename(file_path)}-表格{table_idx + 1}-第{row_idx + 1}行"
                    text_parts.append(("\n".join(row_text), context))
        
        # 合并所有文本并分块
        all_text = " ".join([t[0] for t in text_parts])
        return split_text_into_chunks(all_text, os.path.basename(file_path))
        
    except Exception as e:
        logging.error(f"解析Word文档失败 {file_path}: {e}")
        return []


def extract_text_from_xlsx(file_path: str) -> List[Dict[str, str]]:
    """
    从Excel文件(.xlsx)提取文本
    
    Args:
        file_path: Excel文件路径
    
    Returns:
        文本块列表
    """
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        text_parts = []
        
        # 遍历所有工作表
        for sheet_idx, sheet_name in enumerate(wb.sheetnames):
            ws = wb[sheet_name]
            
            # 提取工作表名称和范围信息
            sheet_info = f"{os.path.basename(file_path)}-工作表「{sheet_name}」"
            
            # 合并单元格的值
            for row_idx, row in enumerate(ws.iter_rows(), start=1):
                row_text = []
                for col_idx, cell in enumerate(row, start=1):
                    if cell.value is not None:
                        # 格式化单元格引用（如A1、B2）
                        cell_ref = openpyxl.utils.get_column_letter(col_idx) + str(row_idx)
                        row_text.append(f"{cell_ref}:{str(cell.value)}")
                
                if row_text:
                    context = f"{sheet_info}-第{row_idx}行"
                    text_parts.append(("\n".join(row_text), context))
        
        # 合并并分块
        all_text = " ".join([t[0] for t in text_parts])
        return split_text_into_chunks(all_text, os.path.basename(file_path))
        
    except Exception as e:
        logging.error(f"解析Excel文件失败 {file_path}: {e}")
        return []


def extract_text_from_pptx(file_path: str) -> List[Dict[str, str]]:
    """
    从PowerPoint文件(.pptx)提取文本
    
    Args:
        file_path: PowerPoint文件路径
    
    Returns:
        文本块列表
    """
    try:
        prs = Presentation(file_path)
        text_parts = []
        
        # 遍历所有幻灯片
        for slide_idx, slide in enumerate(prs.slides):
            slide_context = f"{os.path.basename(file_path)}-第{slide_idx + 1}页"
            
            # 提取标题
            if slide.shapes.title and slide.shapes.title.text.strip():
                text_parts.append((slide.shapes.title.text, f"{slide_context}-标题"))
            
            # 提取所有文本框
            text_box_count = 0
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    # 排除标题（已经提取过）
                    if not (shape == slide.shapes.title):
                        text_box_count += 1
                        context = f"{slide_context}-文本框{text_box_count}"
                        text_parts.append((shape.text, context))
            
            # 提取表格内容
            for table_idx, shape in enumerate(slide.shapes):
                if hasattr(shape, "has_table") and shape.has_table:
                    table = shape.table
                    table_text = []
                    for row_idx, row in enumerate(table.rows):
                        row_content = []
                        for cell in row.cells:
                            if cell.text.strip():
                                row_content.append(cell.text.strip())
                        if row_content:
                            table_text.append(" | ".join(row_content))
                    if table_text:
                        context = f"{slide_context}-表格{table_idx + 1}"
                        text_parts.append(("\n".join(table_text), context))
        
        # 合并并分块
        all_text = " ".join([t[0] for t in text_parts])
        return split_text_into_chunks(all_text, os.path.basename(file_path))
        
    except Exception as e:
        logging.error(f"解析PowerPoint文件失败 {file_path}: {e}")
        return []


def extract_text_from_pdf(file_path: str) -> List[Dict[str, str]]:
    """
    从PDF文件提取文本
    
    Args:
        file_path: PDF文件路径
    
    Returns:
        文本块列表
    """
    try:
        text_parts = []
        
        with open(file_path, 'rb') as f:
            pdf_reader = PyPDF2.PdfReader(f)
            num_pages = len(pdf_reader.pages)
            
            for page_idx in range(num_pages):
                page = pdf_reader.pages[page_idx]
                text = page.extract_text()
                
                if text and text.strip():
                    context = f"{os.path.basename(file_path)}-第{page_idx + 1}页"
                    text_parts.append((text, context))
        
        # 合并并分块
        all_text = " ".join([t[0] for t in text_parts])
        return split_text_into_chunks(all_text, os.path.basename(file_path))
        
    except Exception as e:
        logging.error(f"解析PDF文件失败 {file_path}: {e}")
        return []


def extract_text_from_image(file_path: str) -> List[Dict[str, str]]:
    """
    从图片文件(JPG/PNG)提取文本（OCR识别）
    
    Args:
        file_path: 图片文件路径
    
    Returns:
        文本块列表
    """
    try:
        # 配置Tesseract路径（如果指定）
        if Config.TESSERACT_PATH:
            pytesseract.pytesseract.tesseract_cmd = Config.TESSERACT_PATH
        
        # 打开并处理图片
        image = Image.open(file_path)
        
        # OCR识别
        text = pytesseract.image_to_string(image, lang=Config.OCR_LANGUAGE)
        
        if text and text.strip():
            # 分块处理OCR结果
            return split_text_into_chunks(text, os.path.basename(file_path))
        else:
            logging.warning(f"图片OCR未识别到文字 {file_path}")
            return []
            
    except pytesseract.TesseractNotFoundError:
        logging.error(
            f"Tesseract OCR引擎未找到！\n"
            f"请确保已安装Tesseract并配置正确路径。\n"
            f"当前配置路径: {Config.TESSERACT_PATH or '使用系统PATH'}"
        )
        return []
    except Exception as e:
        logging.error(f"解析图片文件失败 {file_path}: {e}")
        return []


# ============================================================================
# 第六部分：向量数据库核心类
# ============================================================================

class VectorDatabase:
    """
    向量数据库类：管理FAISS索引的创建、更新和查询
    
    主要功能：
    1. 创建向量索引
    2. 添加/删除文档向量
    3. 相似度搜索
    4. 持久化存储
    """
    
    def __init__(self, vector_db_dir: str):
        """
        初始化向量数据库
        
        Args:
            vector_db_dir: 向量库存储目录
        """
        self.vector_db_dir = vector_db_dir
        self.db_path = os.path.join(vector_db_dir, Config.VECTOR_DB_DIR_NAME)
        
        # 确保目录存在
        os.makedirs(self.db_path, exist_ok=True)
        
        # FAISS索引
        self.index = None
        # 元数据（包含文件路径、上下文等信息）
        self.metadata = []
        # 原始文档（文本块内容）
        self.documents = []
        # 文件指纹（用于检测文件变化）
        self.fingerprints = {}
        
        # 加载已存在的向量库
        self._load_existing_db()
        
        # 初始化编码模型
        logging.info(f"正在加载模型 {Config.MODEL_NAME}...")
        self.model = SentenceTransformer(Config.MODEL_NAME)
        logging.info("模型加载完成")
        
    def _get_index_path(self) -> str:
        """获取FAISS索引文件路径"""
        return os.path.join(self.db_path, Config.FAISS_INDEX_NAME)
    
    def _get_metadata_path(self) -> str:
        """获取元数据文件路径"""
        return os.path.join(self.db_path, Config.METADATA_NAME)
    
    def _get_documents_path(self) -> str:
        """获取文档文件路径"""
        return os.path.join(self.db_path, Config.DOCUMENTS_NAME)
    
    def _get_fingerprints_path(self) -> str:
        """获取指纹文件路径"""
        return os.path.join(self.db_path, Config.FINGERPRINT_NAME)
    
    def _load_existing_db(self):
        """加载已存在的向量数据库"""
        index_path = self._get_index_path()
        metadata_path = self._get_metadata_path()
        documents_path = self._get_documents_path()
        fingerprints_path = self._get_fingerprints_path()
        
        # 加载FAISS索引
        if os.path.exists(index_path):
            try:
                self.index = faiss.read_index(index_path)
                logging.info(f"已加载FAISS索引，包含 {self.index.ntotal} 个向量")
            except Exception as e:
                logging.error(f"加载FAISS索引失败: {e}")
                self.index = None
        
        # 加载元数据
        if os.path.exists(metadata_path):
            try:
                with open(metadata_path, 'rb') as f:
                    self.metadata = pickle.load(f)
            except Exception as e:
                logging.error(f"加载元数据失败: {e}")
                self.metadata = []
        
        # 加载文档
        if os.path.exists(documents_path):
            try:
                with open(documents_path, 'rb') as f:
                    self.documents = pickle.load(f)
            except Exception as e:
                logging.error(f"加载文档失败: {e}")
                self.documents = []
        
        # 加载指纹
        if os.path.exists(fingerprints_path):
            try:
                with open(fingerprints_path, 'r', encoding='utf-8') as f:
                    self.fingerprints = json.load(f)
            except Exception as e:
                logging.error(f"加载指纹失败: {e}")
                self.fingerprints = {}
    
    def _save_db(self):
        """保存向量数据库到磁盘"""
        # 保存FAISS索引
        if self.index is not None:
            faiss.write_index(self.index, self._get_index_path())
        
        # 保存元数据
        with open(self._get_metadata_path(), 'wb') as f:
            pickle.dump(self.metadata, f)
        
        # 保存文档
        with open(self._get_documents_path(), 'wb') as f:
            pickle.dump(self.documents, f)
        
        # 保存指纹
        with open(self._get_fingerprints_path(), 'w', encoding='utf-8') as f:
            json.dump(self.fingerprints, f, ensure_ascii=False, indent=2)
        
        logging.info("向量数据库已保存")
    
    def _extract_file_text(self, file_path: str) -> List[Dict[str, str]]:
        """
        根据文件扩展名选择合适的解析函数
        
        Args:
            file_path: 文件路径
        
        Returns:
            文本块列表
        """
        ext = os.path.splitext(file_path)[1].lower()
        
        extractors = {
            '.docx': extract_text_from_docx,
            '.xlsx': extract_text_from_xlsx,
            '.xls': extract_text_from_xlsx,
            '.pptx': extract_text_from_pptx,
            '.ppt': extract_text_from_pptx,
            '.pdf': extract_text_from_pdf,
            '.jpg': extract_text_from_image,
            '.jpeg': extract_text_from_image,
            '.png': extract_text_from_image
        }
        
        extractor = extractors.get(ext)
        if extractor:
            return extractor(file_path)
        else:
            logging.warning(f"不支持的文件格式: {ext}")
            return []
    
    def build_from_folder(self, folder_path: str) -> Dict[str, Any]:
        """
        从指定文件夹构建向量数据库（全量扫描）
        
        Args:
            folder_path: 目标文件夹路径
        
        Returns:
            构建结果统计
        """
        logging.info(f"开始从 {folder_path} 构建向量数据库...")
        
        # 收集所有支持的文件
        all_files = []
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                ext = os.path.splitext(file)[1].lower()
                if ext in Config.SUPPORTED_EXTENSIONS:
                    file_path = os.path.join(root, file)
                    all_files.append(file_path)
        
        logging.info(f"找到 {len(all_files)} 个支持的文件")
        
        # 清空现有数据
        self.metadata = []
        self.documents = []
        self.fingerprints = {}
        
        if self.index is not None:
            faiss.destroy_index(self.index)
        
        # 创建新的FAISS索引
        # 使用内积索引（归一化后等价于余弦相似度）
        self.index = None
        
        # 统计信息
        stats = {
            'total_files': len(all_files),
            'success_files': 0,
            'failed_files': 0,
            'total_chunks': 0,
            'failed_files_list': []
        }
        
        # 处理每个文件
        for file_path in all_files:
            try:
                file_info = get_file_info(file_path)
                text_chunks = self._extract_file_text(file_path)
                
                if text_chunks:
                    # 添加到索引
                    for chunk in text_chunks:
                        self.metadata.append({
                            'file_path': file_path,
                            'file_name': os.path.basename(file_path),
                            'context': chunk['context'],
                            'file_info': file_info
                        })
                        self.documents.append(chunk['content'])
                    
                    # 记录指纹
                    self.fingerprints[file_path] = {
                        'hash': file_info.get('hash', ''),
                        'mtime': file_info.get('mtime', 0),
                        'chunks': len(text_chunks)
                    }
                    
                    stats['success_files'] += 1
                    stats['total_chunks'] += len(text_chunks)
                    logging.debug(f"成功处理: {file_path} ({len(text_chunks)} 个文本块)")
                else:
                    stats['failed_files'] += 1
                    stats['failed_files_list'].append(file_path)
                    logging.warning(f"未提取到文本: {file_path}")
                    
            except Exception as e:
                stats['failed_files'] += 1
                stats['failed_files_list'].append(file_path)
                logging.error(f"处理文件失败 {file_path}: {e}")
        
        # 批量编码并构建索引
        if self.documents:
            logging.info(f"正在编码 {len(self.documents)} 个文本块...")
            embeddings = self.model.encode(self.documents, show_progress_bar=True)
            
            # 归一化向量（用于内积计算余弦相似度）
            faiss.normalize_L2(embeddings)
            
            # 创建索引
            dimension = embeddings.shape[1]
            self.index = faiss.IndexFlatIP(dimension)
            self.index.add(embeddings)
            
            logging.info(f"向量索引构建完成，包含 {self.index.ntotal} 个向量")
        
        # 保存数据库
        self._save_db()
        
        stats['vector_count'] = self.index.ntotal if self.index else 0
        return stats
    
    def update_from_folder(self, folder_path: str) -> Dict[str, Any]:
        """
        更新向量数据库（增量更新，对比修改时间）
        
        Args:
            folder_path: 目标文件夹路径
        
        Returns:
            更新结果统计
        """
        logging.info(f"开始增量更新 {folder_path} 的向量数据库...")
        
        # 收集当前文件夹中的文件
        current_files = {}
        for root, dirs, files in os.walk(folder_path):
            for file in files:
                ext = os.path.splitext(file)[1].lower()
                if ext in Config.SUPPORTED_EXTENSIONS:
                    file_path = os.path.join(root, file)
                    file_info = get_file_info(file_path)
                    current_files[file_path] = {
                        'info': file_info,
                        'hash': file_info.get('hash', ''),
                        'mtime': file_info.get('mtime', 0)
                    }
        
        # 分类文件：新增、修改、删除、未变化
        to_add = []      # 新增的文件
        to_update = []   # 修改的文件
        to_delete = []   # 删除的文件
        unchanged = []   # 未变化的文件
        
        # 检查新增和修改
        for file_path, file_data in current_files.items():
            if file_path not in self.fingerprints:
                to_add.append(file_path)
            elif (file_data['hash'] != self.fingerprints[file_path]['hash'] or
                  file_data['mtime'] != self.fingerprints[file_path]['mtime']):
                to_update.append(file_path)
            else:
                unchanged.append(file_path)
        
        # 检查删除
        for file_path in self.fingerprints:
            if file_path not in current_files:
                to_delete.append(file_path)
        
        logging.info(f"文件状态: 新增{len(to_add)}, 修改{len(to_update)}, 删除{len(to_delete)}, 未变化{len(unchanged)}")
        
        # 统计信息
        stats = {
            'added_files': len(to_add),
            'updated_files': len(to_update),
            'deleted_files': len(to_delete),
            'added_chunks': 0,
            'deleted_chunks': 0,
            'failed_files': [],
            'unchanged_files': len(unchanged)
        }
        
        # 删除文件：找到对应的向量并移除
        if to_delete:
            delete_indices = set()
            for file_path in to_delete:
                for idx, meta in enumerate(self.metadata):
                    if meta['file_path'] == file_path:
                        delete_indices.add(idx)
            
            if delete_indices:
                delete_indices = sorted(delete_indices, reverse=True)
                for idx in delete_indices:
                    self.metadata.pop(idx)
                    self.documents.pop(idx)
                
                # 重建索引
                if self.documents:
                    logging.info(f"正在重新编码 {len(self.documents)} 个文本块...")
                    embeddings = self.model.encode(self.documents, show_progress_bar=True)
                    faiss.normalize_L2(embeddings)
                    
                    if self.index is not None:
                        faiss.destroy_index(self.index)
                    
                    dimension = embeddings.shape[1]
                    self.index = faiss.IndexFlatIP(dimension)
                    self.index.add(embeddings)
                
                stats['deleted_chunks'] = len(delete_indices)
                logging.info(f"删除了 {len(delete_indices)} 个向量")
            
            # 从指纹中移除
            for file_path in to_delete:
                self.fingerprints.pop(file_path, None)
        
        # 添加新文件
        for file_path in to_add:
            try:
                file_info = get_file_info(file_path)
                text_chunks = self._extract_file_text(file_path)
                
                if text_chunks:
                    # 追加到末尾
                    for chunk in text_chunks:
                        self.metadata.append({
                            'file_path': file_path,
                            'file_name': os.path.basename(file_path),
                            'context': chunk['context'],
                            'file_info': file_info
                        })
                        self.documents.append(chunk['content'])
                    
                    self.fingerprints[file_path] = {
                        'hash': file_info.get('hash', ''),
                        'mtime': file_info.get('mtime', 0),
                        'chunks': len(text_chunks)
                    }
                    
                    stats['added_chunks'] += len(text_chunks)
                    logging.debug(f"新增: {file_path} ({len(text_chunks)} 个文本块)")
                else:
                    stats['failed_files'].append(file_path)
                    
            except Exception as e:
                stats['failed_files'].append(file_path)
                logging.error(f"处理新增文件失败 {file_path}: {e}")
        
        # 更新修改的文件（先删除旧向量，再添加新向量）
        if to_update:
            # 收集所有受影响的向量索引
            update_old_indices = set()
            for file_path in to_update:
                for idx, meta in enumerate(self.metadata):
                    if meta['file_path'] == file_path:
                        update_old_indices.add(idx)
            
            update_old_indices = sorted(update_old_indices, reverse=True)
            
            # 删除旧向量
            for idx in update_old_indices:
                self.metadata.pop(idx)
                self.documents.pop(idx)
            
            # 添加新向量
            for file_path in to_update:
                try:
                    file_info = get_file_info(file_path)
                    text_chunks = self._extract_file_text(file_path)
                    
                    if text_chunks:
                        for chunk in text_chunks:
                            self.metadata.append({
                                'file_path': file_path,
                                'file_name': os.path.basename(file_path),
                                'context': chunk['context'],
                                'file_info': file_info
                            })
                            self.documents.append(chunk['content'])
                        
                        self.fingerprints[file_path] = {
                            'hash': file_info.get('hash', ''),
                            'mtime': file_info.get('mtime', 0),
                            'chunks': len(text_chunks)
                        }
                        
                        stats['added_chunks'] += len(text_chunks)
                        logging.debug(f"更新: {file_path} ({len(text_chunks)} 个文本块)")
                    else:
                        stats['failed_files'].append(file_path)
                        
                except Exception as e:
                    stats['failed_files'].append(file_path)
                    logging.error(f"处理更新文件失败 {file_path}: {e}")
            
            # 重建索引
            if self.documents:
                logging.info(f"正在重新编码 {len(self.documents)} 个文本块...")
                embeddings = self.model.encode(self.documents, show_progress_bar=True)
                faiss.normalize_L2(embeddings)
                
                if self.index is not None:
                    faiss.destroy_index(self.index)
                
                dimension = embeddings.shape[1]
                self.index = faiss.IndexFlatIP(dimension)
                self.index.add(embeddings)
        
        # 保存数据库
        self._save_db()
        
        stats['total_vectors'] = self.index.ntotal if self.index else 0
        return stats
    
    def search(self, query: str, top_k: int = None) -> List[Dict[str, Any]]:
        """
        搜索相似文档
        
        Args:
            query: 查询文本
            top_k: 返回的最大结果数量
        
        Returns:
            搜索结果列表，每个元素包含文件名、文件路径、上下文、匹配文本、相似度
        """
        if self.index is None or self.index.ntotal == 0:
            logging.warning("向量数据库为空，请先构建索引")
            return []
        
        if top_k is None:
            top_k = Config.TOP_K_RESULTS
        
        # 限制top_k不超过索引总数
        top_k = min(top_k, self.index.ntotal)
        
        try:
            # 编码查询文本
            query_embedding = self.model.encode([query])
            faiss.normalize_L2(query_embedding)
            
            # 搜索
            similarities, indices = self.index.search(query_embedding, top_k)
            
            # 构建结果
            results = []
            for i, (sim, idx) in enumerate(zip(similarities[0], indices[0])):
                if idx < len(self.metadata) and sim >= Config.SIMILARITY_THRESHOLD:
                    results.append({
                        'rank': i + 1,
                        'file_name': self.metadata[idx]['file_name'],
                        'file_path': self.metadata[idx]['file_path'],
                        'context': self.metadata[idx]['context'],
                        'text': self.documents[idx],
                        'similarity': float(sim)
                    })
            
            return results
            
        except Exception as e:
            logging.error(f"搜索失败: {e}")
            return []
    
    def get_stats(self) -> Dict[str, Any]:
        """获取向量数据库统计信息"""
        return {
            'total_vectors': self.index.ntotal if self.index else 0,
            'total_files': len(set(meta['file_path'] for meta in self.metadata)),
            'index_path': self.db_path
        }


# ============================================================================
# 第七部分：用户界面交互
# ============================================================================

def select_folder() -> str:
    """
    弹出文件夹选择对话框
    
    Returns:
        选中的文件夹路径，如果取消则返回空字符串
    """
    root = tk.Tk()
    root.withdraw()  # 隐藏主窗口
    
    folder_path = filedialog.askdirectory(
        title="选择要建立向量数据库的文件夹",
        initialdir=os.path.expanduser("~")  # 从用户目录开始
    )
    
    root.destroy()
    
    if not folder_path:
        logging.info("用户取消选择文件夹")
    
    return folder_path


def show_menu() -> str:
    """
    显示主菜单并获取用户选择
    
    Returns:
        用户选择的操作 ('build', 'update', 'search', 'quit')
    """
    print("\n" + "=" * 50)
    print("  本地文件夹多格式文件向量数据库工具")
    print("=" * 50)
    print("  1. 构建向量库（全量扫描）")
    print("  2. 更新向量库（增量更新）")
    print("  3. 字段查询（相似度搜索）")
    print("  4. 查看统计信息")
    print("  5. 退出")
    print("=" * 50)
    
    while True:
        choice = input("请输入选项 (1-5): ").strip()
        
        if choice in ['1', '2', '3', '4', '5']:
            return {
                '1': 'build',
                '2': 'update', 
                '3': 'search',
                '4': 'stats',
                '5': 'quit'
            }[choice]
        else:
            print("无效选项，请重新输入")


def format_search_result(result: Dict[str, Any], index: int) -> str:
    """
    格式化搜索结果用于显示
    
    Args:
        result: 单个搜索结果
        index: 结果序号（1-based）
    
    Returns:
        格式化的结果字符串
    """
    lines = [
        "-" * 50,
        f"【结果 {index}】相似度: {result['similarity']:.4f}",
        f"  文件名: {result['file_name']}",
        f"  路径: {result['file_path']}",
        f"  上下文: {result['context']}",
        f"  匹配内容: {result['text'][:200]}..." if len(result['text']) > 200 else f"  匹配内容: {result['text']}",
        "-" * 50
    ]
    return "\n".join(lines)


def main():
    """主程序入口"""
    # 配置日志
    logger = setup_logging()
    
    print("=" * 50)
    print("  本地文件夹多格式文件向量数据库工具")
    print("  支持: Word/Excel/PDF/PPT/图片")
    print("=" * 50)
    
    # 步骤1：选择文件夹
    print("\n[步骤1] 请选择要建立向量数据库的文件夹")
    folder_path = select_folder()
    
    if not folder_path:
        print("未选择文件夹，程序退出")
        return
    
    print(f"已选择文件夹: {folder_path}")
    
    # 确定向量库存储位置（在选中的文件夹内）
    vector_db_dir = folder_path
    
    # 初始化向量数据库
    try:
        vector_db = VectorDatabase(vector_db_dir)
    except Exception as e:
        logging.error(f"初始化向量数据库失败: {e}")
        return
    
    # 主循环
    while True:
        choice = show_menu()
        
        if choice == 'build':
            print("\n[构建向量库] 开始全量扫描...")
            stats = vector_db.build_from_folder(folder_path)
            print(f"\n构建完成！统计信息:")
            print(f"  - 成功处理文件: {stats['success_files']}/{stats['total_files']}")
            print(f"  - 文本块总数: {stats['total_chunks']}")
            print(f"  - 向量总数: {stats.get('vector_count', 0)}")
            if stats['failed_files']:
                print(f"  - 失败文件: {len(stats['failed_files'])}")
                for f in stats['failed_files'][:5]:
                    print(f"    - {f}")
        
        elif choice == 'update':
            print("\n[更新向量库] 开始增量更新...")
            stats = vector_db.update_from_folder(folder_path)
            print(f"\n更新完成！统计信息:")
            print(f"  - 新增文件: {stats['added_files']}")
            print(f"  - 修改文件: {stats['updated_files']}")
            print(f"  - 删除文件: {stats['deleted_files']}")
            print(f"  - 新增文本块: {stats['added_chunks']}")
            print(f"  - 删除文本块: {stats['deleted_chunks']}")
            print(f"  - 向量总数: {stats.get('total_vectors', 0)}")
        
        elif choice == 'search':
            print("\n[字段查询] 请输入查询内容（输入q返回主菜单）")
            while True:
                query = input("查询: ").strip()
                if query.lower() == 'q':
                    break
                if not query:
                    print("请输入有效的查询内容")
                    continue
                
                results = vector_db.search(query)
                
                if not results:
                    print("\n未找到匹配的结果，请尝试其他查询")
                else:
                    print(f"\n找到 {len(results)} 个相似结果:")
                    for i, result in enumerate(results, 1):
                        print(format_search_result(result, i))
        
        elif choice == 'stats':
            print("\n[统计信息]")
            stats = vector_db.get_stats()
            print(f"  - 向量总数: {stats['total_vectors']}")
            print(f"  - 索引文件数: {stats['total_files']}")
            print(f"  - 向量库位置: {stats['index_path']}")
        
        elif choice == 'quit':
            print("\n感谢使用，再见！")
            break


# ============================================================================
# 第八部分：程序入口
# ============================================================================

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n检测到用户中断，程序退出")
    except Exception as e:
        logging.error(f"程序发生错误: {e}")
        import traceback
        traceback.print_exc()