#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
万智牌卡图下载与处理程序（带GUI版本）
功能：根据系列代号，自动从API获取卡牌信息，下载中英文卡图，并进行自动化处理
"""

import os
import sys
import re
import json
import logging
from datetime import datetime
from PIL import Image
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import threading
from openpyxl import Workbook

# 在打包版中，程序目录用于保存用户数据，_MEIPASS 用于读取打包进去的只读资源。
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
RESOURCE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
DEFAULT_WATERMARK = os.path.join(APP_DIR, "watermark.png")
if not os.path.exists(DEFAULT_WATERMARK):
    DEFAULT_WATERMARK = os.path.join(RESOURCE_DIR, "watermark.png")

# 配置日志
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler(os.path.join(APP_DIR, 'log.txt'), encoding='utf-8')]
)
logger = logging.getLogger(__name__)

class MTGCardProcessor:
    def __init__(self, set_code, rarities, watermark_path, output_dir, languages=None, excel_only=False, card_number_range=None, extra_numbers=None):
        """
        初始化处理器
        :param set_code: 系列代号
        :param rarities: 要处理的罕贵度列表
        :param watermark_path: 水印图片路径
        :param output_dir: 输出目录
        :param languages: 要处理的语言列表
        :param excel_only: 是否仅生成Excel表格
        :param card_number_range: 卡牌编号范围元组 (min, max)，如 (30, 60)
        :param extra_numbers: dict {系列代号: {编号, ...}}，指定某系列额外强制处理的卡牌编号（绕过罕贵度和编号范围过滤）
                              如 {"MH2": {492, 5}, "MH3": {381, "381z"}}
        """
        self.set_code = set_code.upper()
        self.rarities = rarities
        self.watermark_path = watermark_path
        self.output_dir = output_dir
        self.set_output_dir = os.path.join(output_dir, set_code.upper())
        self.languages = languages if languages else ["中文", "英文"]
        self.excel_only = excel_only
        self.card_number_range = card_number_range  # 如 (30, 60) 或 None
        self.extra_numbers = extra_numbers if extra_numbers else {}  # {str(set_code_upper): set}
        self.excel_data = []  # 存储Excel数据
        self.session = self._create_session()
        self.watermark = self._load_watermark()
    
    def _create_session(self):
        """
        创建带重试机制的请求会话
        """
        session = requests.Session()
        retries = Retry(total=5, backoff_factor=2, status_forcelist=[429, 500, 502, 503, 504])
        session.mount('https://', HTTPAdapter(max_retries=retries))
        return session
    
    def _load_watermark(self):
        """
        加载水印图片
        """
        if not self.watermark_path or not os.path.exists(self.watermark_path):
            logger.warning("水印图片未找到，闪卡将不添加闪膜效果")
            return None
        try:
            return Image.open(self.watermark_path)
        except Exception as e:
            logger.error(f"加载水印图片失败: {e}")
            return None
    
    def get_cards_data(self):
        """
        从API获取卡牌数据
        """
        url = f"https://mtgch.com/api/v1/set/{self.set_code}/cards/?unique=id&priority_chinese=true"
        logger.info(f"正在获取系列 {self.set_code} 的卡牌数据...")
        
        try:
            response = self.session.get(url, timeout=30)
            response.raise_for_status()
            data = response.json()
            
            if not data.get('items'):
                logger.warning(f"未获取到系列 {self.set_code} 的卡牌数据")
                return []
            
            logger.info(f"成功获取 {len(data['items'])} 张卡牌数据")
            return data['items']
        except Exception as e:
            logger.error(f"获取卡牌数据失败: {e}")
            return []
    
    def filter_cards_by_rarity(self, cards):
        """
        根据罕贵度过滤卡牌
        """
        rarity_map = {
            "mythic": "秘稀",
            "rare": "金牌",
            "uncommon": "银牌",
            "common": "铁牌"
        }
        
        filtered_cards = []
        for card in cards:
            rarity = card.get('rarity')
            if rarity and rarity_map.get(rarity) in self.rarities:
                filtered_cards.append(card)
        
        logger.info(f"根据罕贵度过滤后，剩余 {len(filtered_cards)} 张卡牌")
        return filtered_cards
    
    def get_card_names(self, card):
        """
        获取卡牌的中文名和英文名
        双面牌：只取正面牌名（按 " // " 分割取第一部分）
        """
        # 按优先级获取中文名
        chinese_name = None
        name_fields = ['atomic_translated_name', 'zhs_name', 'atomic_official_name', 'full_official_name', 'full_translated_name']
        for field in name_fields:
            if card.get(field):
                chinese_name = card[field]
                break

        # 双面牌处理：按 " // " 分割，只取正面牌名
        if chinese_name and ' // ' in chinese_name:
            chinese_name = chinese_name.split(' // ')[0]

        # 获取英文名
        english_name = card.get('name', '')
        if english_name and ' // ' in english_name:
            english_name = english_name.split(' // ')[0]

        return chinese_name, english_name
    
    def get_card_images(self, card):
        """
        获取卡牌的中文和英文卡图URL
        仅当官方有简中版本（zhs_language 非空）时才返回简中图，
        避免 mtgch 上非官方翻译图被误下载
        """
        # 中文卡图：需要同时有 zhs_image_uris（图片URL）和 zhs_language（官方简中标识）
        chinese_image = None
        if card.get('zhs_image_uris') and card.get('zhs_language'):
            chinese_image = card['zhs_image_uris'].get('normal')
        
        # 英文卡图
        english_image = None
        if card.get('image_uris'):
            english_image = card['image_uris'].get('normal')
        
        return chinese_image, english_image
    
    def get_finish_suffix(self, card):
        """
        根据卡牌的版本信息获取后缀
        """
        finishes = card.get('finishes', [])
        has_foil = any(finish in ['foil', 'etched'] for finish in finishes)
        has_nonfoil = 'nonfoil' in finishes
        
        if has_nonfoil and has_foil:
            return '_re'
        elif has_nonfoil:
            return '_NFonly'
        elif has_foil:
            return '_Fonly'
        else:
            return ''
    
    @staticmethod
    def _parse_collector_number(collector_number):
        """
        从 collector_number 中解析出数字编号，兼容带字母/符号的格式（如 "1701a"、"★1"）
        :return: int 编号，解析失败返回 None
        """
        if collector_number is None:
            return None
        match = re.search(r'\d+', str(collector_number))
        if match:
            return int(match.group())
        return None

    def get_style_info(self, set_code, collector_number, is_foil=False):
        """
        根据系列代号和卡片编号获取样式名、样式和系列名
        :param is_foil: 是否为闪卡
        :return: (样式名, 样式, 系列名)
        """
        # 兼容带字母/符号的编号（如 "1701a"、"★1"），提取数字部分
        num = self._parse_collector_number(collector_number)
        if num is None:
            return "", "", ""
        
        set_code_upper = set_code.upper()
        
        if set_code_upper == "MSH":
            # MSH系列
            series_name = "漫威"
            if 277 <= num <= 286:
                return "大画 基本地", "大画", series_name
            elif 297 <= num <= 313:
                return "漫画 异画", "异画", series_name
            elif 314 <= num <= 351:
                return "连画 场景 异画", "场景异画", series_name
            elif 352 <= num <= 379:
                return "角色 异画", "异画", series_name
            elif 380 <= num <= 384:
                return "扩画 异画", "异画", series_name
            elif 387 <= num <= 401:
                return "漫画 异画", "异画", series_name
            elif 402 <= num <= 429:
                return "扩画", "扩画", series_name
            else:
                return "", "", series_name
        
        elif set_code_upper == "MSC":
            # MSC系列
            if 583 <= num <= 874:
                return "", "", "速战 漫威"
            elif 829 <= num <= 833:
                return "", "", "迎新套牌 漫威"
            elif 8 <= num <= 290:
                if is_foil:
                    return "潮涌", "潮涌", "漫威 指挥官"
                else:
                    return "", "", "漫威 指挥官"
            elif 291 <= num <= 500:
                return "扩画", "扩画", "漫威 指挥官"
            elif 501 <= num <= 512:
                return "连画 场景 异画", "场景异画", "漫威 指挥官"
            elif 875 <= num <= 883:
                if is_foil:
                    return "潮涌", "潮涌", "漫威 指挥官"
                else:
                    return "", "", "漫威 指挥官"
            else:
                return "", "", "漫威 指挥官"
        
        elif set_code_upper == "HOC":
            # HOC 系列（霍比特人 / 迎新 霍比特人）
            # 161~212 系列名"迎新 霍比特人"；其余默认"霍比特人"
            if 161 <= num <= 212:
                series_name = "迎新 霍比特人"
                # 161~212: 样式名空、样式空；仅非闪（在 process_card 中强制过滤）
                return "", "", series_name
            else:
                series_name = "霍比特人"
                if 1 <= num <= 12:
                    return "异画 场景 连画", "异画", series_name
                elif 13 <= num <= 52:
                    return "异画 Topper", "异画", series_name
                elif 53 <= num <= 92:
                    # 仅闪时样式名"异画 Topper 潮涌"，样式"异画潮涌"；仅下载记录闪牌（在 process_card 中强制过滤）
                    if is_foil:
                        return "异画 Topper 潮涌", "异画潮涌", series_name
                    else:
                        return "", "", series_name
                elif 93 <= num <= 97:
                    return "矮人语 异画 Topper", "异画", series_name
                elif 98 <= num <= 106:
                    return "扩画", "扩画", series_name
                else:
                    # 不在规则编号范围内：样式名空、样式空
                    return "", "", series_name
        
        elif set_code_upper == "HOB":
            # HOB 系列（霍比特人）
            # 默认：样式名空、样式空、系列名"霍比特人"
            series_name = "霍比特人"
            if 199 <= num <= 213:
                return "异画 场景 连画", "异画", series_name
            elif 214 <= num <= 238:
                return "异画", "异画", series_name
            elif 239 <= num <= 248:
                return "异画 海报 书封", "异画", series_name
            elif num == 249:
                # 仅有闪牌（样式名 异画 烁金；样式 异画烁金）
                return "异画 烁金", "异画烁金", series_name
            elif 250 <= num <= 274:
                # 仅闪时样式名"异画 潮涌"，样式"异画潮涌"；仅有闪牌
                if is_foil:
                    return "异画 潮涌", "异画潮涌", series_name
                else:
                    return "", "", series_name
            elif 275 <= num <= 284:
                # 仅闪时样式名"异画 海报 书封 潮涌"，样式"异画潮涌"；仅有闪牌
                if is_foil:
                    return "异画 海报 书封 潮涌", "异画潮涌", series_name
                else:
                    return "", "", series_name
            elif 285 <= num <= 312:
                return "扩画", "扩画", series_name
            else:
                # 不在规则编号范围内：样式名空、样式空
                return "", "", series_name
        
        elif set_code_upper == "FRA":
            # FRA 系列（现实裂界）
            series_name = "现实裂界"
            if 291 <= num <= 320:
                return "异画", "异画", series_name
            elif 321 <= num <= 333:
                return "异画 棱镜", "异画棱镜", series_name
            elif 334 <= num <= 381:
                return "异画", "异画", series_name
            elif 382 <= num <= 396:
                return "异画 大画 基本地", "异画", series_name
            elif 397 <= num <= 401:
                return "异画", "异画", series_name
            elif num == 402:
                # 仅闪时样式名"异画 编号"，样式"编号"；仅有闪牌
                if is_foil:
                    return "异画 编号", "编号", series_name
                else:
                    return "", "", series_name
            elif 403 <= num <= 412:
                return "异画 和风", "和风", series_name
            elif 413 <= num <= 422:
                # 仅闪时样式名"异画 和风 破碎"，样式"和风破碎"；仅有闪牌
                if is_foil:
                    return "异画 和风 破碎", "和风破碎", series_name
                else:
                    return "", "", series_name
            elif 423 <= num <= 431:
                return "扩画", "扩画", series_name
            elif 432 <= num <= 436:
                return "赠卡 特卡", "特卡", series_name
            elif num == 437:
                # 仅闪时样式名"肥包 赠卡"，样式"肥包"；仅有闪牌
                if is_foil:
                    return "肥包 赠卡", "肥包", series_name
                else:
                    return "", "", series_name
            elif 438 <= num <= 448:
                # 仅闪时样式名"异画 肥包"，样式"异画"；仅有闪牌
                if is_foil:
                    return "异画 肥包", "异画", series_name
                else:
                    return "", "", series_name
            elif 449 <= num <= 461:
                # 仅闪时样式名"异画 棱镜"，样式"棱镜"；仅有闪牌
                if is_foil:
                    return "异画 棱镜", "棱镜", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "FRC":
            # FRC 系列（现实裂界）
            # 3~87 与 88~103 仅非闪牌（在 process_card 中强制过滤）
            series_name = "现实裂界"
            if 3 <= num <= 87:
                return "", "", series_name
            elif 88 <= num <= 103:
                return "扩画", "扩画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "TRK":
            # TRK 系列（星际迷航）
            series_name = "星际迷航"
            if 332 <= num <= 337:
                return "异画", "异画", series_name
            elif 338 <= num <= 362:
                return "异画 场景 连画", "异画", series_name
            elif 363 <= num <= 425:
                return "异画", "异画", series_name
            elif 426 <= num <= 435:
                return "异画 克林贡", "异画", series_name
            elif 436 <= num <= 445:
                return "克林贡语 异画", "异画", series_name
            elif 446 <= num <= 481:
                return "扩画", "扩画", series_name
            elif 482 <= num <= 486:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "基本地 大画 潮涌", "大画潮涌", series_name
                else:
                    return "", "", series_name
            elif 487 <= num <= 549:
                # 仅有闪牌
                if is_foil:
                    return "异画 潮涌", "异画潮涌", series_name
                else:
                    return "", "", series_name
            elif 550 <= num <= 557:
                # 仅有闪牌
                if is_foil:
                    return "异画 潮涌", "异画潮涌", series_name
                else:
                    return "", "", series_name
            elif num == 558:
                # 仅有闪牌
                if is_foil:
                    return "肥包 异画", "肥包", series_name
                else:
                    return "", "", series_name
            elif 1701 <= num <= 1706:
                # 仅有闪牌
                if is_foil:
                    return "异画 签名", "异画签名", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "TRC":
            # TRC 系列（星际迷航 指挥官）
            series_name = "星际迷航 指挥官"
            if 5 <= num <= 8:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "潮涌", "潮涌", series_name
                else:
                    return "", "", series_name
            elif 180 <= num <= 191:
                return "异画 场景", "异画 场景", series_name
            elif 202 <= num <= 211:
                return "异画", "异画", series_name
            elif 212 <= num <= 417:
                # 仅有非闪牌（在 process_card 中强制过滤）
                return "扩画", "扩画", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "SDS":
            # SDS 系列（星际迷航 星历重现）
            series_name = "星际迷航 星历重现"
            if 1 <= num <= 30:
                return "异画", "异画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "MH3":
            # MH3 系列（摩登新篇3）
            series_name = "摩登新篇3"
            # 检查字母后缀（如 "381z"）
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            has_z_suffix = cn_str.endswith('z')
            # 381z/382z/383z 编号概念异画（仅有闪牌）
            if has_z_suffix and num in (381, 382, 383):
                if is_foil:
                    return "编号 概念 异画", "异画编号", series_name
                else:
                    return "", "", series_name
            if 320 <= num <= 380:
                return "异画", "异画", series_name
            elif 381 <= num <= 383:
                return "概念 异画", "异画", series_name
            elif 384 <= num <= 441:
                return "老框", "老框", series_name
            elif 442 <= num <= 446:
                return "异画", "异画", series_name
            elif 447 <= num <= 467:
                return "扩画", "扩画", series_name
            elif 468 <= num <= 472:
                # 仅有闪牌
                if is_foil:
                    return "异画 质感", "异画质感", series_name
                else:
                    return "", "", series_name
            elif 473 <= num <= 494:
                # 仅有闪牌
                if is_foil:
                    return "蚀刻", "蚀刻", series_name
                else:
                    return "", "", series_name
            elif num == 495:
                # 仅有闪牌
                if is_foil:
                    return "肥包", "肥包", series_name
                else:
                    return "", "", series_name
            elif num == 496:
                # 仅有闪牌
                if is_foil:
                    return "盒闪 老框", "老框", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PMH3":
            # PMH3 系列（摩登新篇3）
            series_name = "摩登新篇3"
            # 检查字母后缀
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 以 p 结尾：带标赠卡，样式取决于平/闪
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 以 s 结尾：现开纪念，仅有闪牌
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "MH2":
            # MH2 系列（摩登新篇2）
            series_name = "摩登新篇2"
            if 304 <= num <= 326:
                return "异画", "异画", series_name
            elif 327 <= num <= 380:
                return "素描", "素描", series_name
            elif 381 <= num <= 441:
                # 平卡/闪卡主样式都是老框（闪卡另有老框蚀刻由 _get_foil_style_variants 展开）
                return "老框", "老框", series_name
            elif 442 <= num <= 480:
                return "扩画", "扩画", series_name
            elif num == 491:
                return "老框 盒闪", "老框", series_name
            elif num == 492:
                return "肥包 赠卡", "肥包", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "M3C":
            # M3C 系列（摩登新篇3指挥官）
            series_name = "摩登新篇3指挥官"
            if 9 <= num <= 16:
                return "异画", "异画", series_name
            elif 17 <= num <= 24:
                # 仅有闪牌
                return "蚀刻", "蚀刻", series_name
            elif 25 <= num <= 83:
                # 平卡：扩画
                # 闪卡：大部分为「扩画 涟漪」，少部分编号为单独「涟漪」
                if is_foil:
                    # 闪卡中仅有涟漪（无扩画）的编号
                    ripple_only = (
                        (32 <= num <= 39)
                        or num == 46
                        or num == 51
                        or num == 53
                        or num == 57
                        or num == 63
                    )
                    if ripple_only:
                        return "涟漪", "涟漪", series_name
                    else:
                        return "扩画 涟漪", "扩画涟漪", series_name
                else:
                    return "扩画", "扩画", series_name
            elif 136 <= num <= 143:
                # 仅有闪牌
                return "涟漪", "涟漪", series_name
            elif 144 <= num <= 147:
                # 仅有闪牌
                return "厚卡", "厚卡", series_name
            elif 148 <= num <= 151:
                # 仅有闪牌
                return "涟漪 厚卡", "涟漪 厚卡", series_name
            elif 152 <= num <= 411:
                # 仅闪卡有涟漪样式
                if is_foil:
                    return "涟漪", "涟漪", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "H1R":
            # H1R 系列（摩登新篇1复古框重印）
            series_name = "摩登新篇1复古框重印"
            if 1 <= num <= 40:
                # 平卡/闪卡主样式都是老框；闪卡另有老框 蚀刻由 _get_foil_style_variants 展开
                return "老框", "老框", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "H2R":
            # H2R 系列（摩登新篇2复古框重印）
            series_name = "摩登新篇2复古框重印"
            if 1 <= num <= 16:
                return "老框", "老框", series_name
            else:
                return "", "", series_name

        else:
            return "", "", ""
    
    def clean_filename(self, filename):
        """
        清理文件名中的非法字符
        """
        illegal_chars = '\\/:*?"<>|'
        for char in illegal_chars:
            filename = filename.replace(char, '')
        return filename
    
    def download_image(self, url):
        """
        下载图片
        """
        import time
        max_retries = 3
        retry_delay = 0.5
        
        for attempt in range(max_retries):
            try:
                # 添加随机延迟，减少请求频率
                time.sleep(retry_delay + attempt * 0.2)
                
                response = self.session.get(url, timeout=30, stream=True)
                response.raise_for_status()
                
                # 检查响应内容是否为图片
                content_type = response.headers.get('Content-Type', '')
                if not content_type.startswith('image/'):
                    logger.error(f"下载的不是图片: {content_type}")
                    if attempt < max_retries - 1:
                        logger.info(f"重试下载图片 ({attempt + 1}/{max_retries})...")
                        continue
                    return None
                
                from io import BytesIO
                return Image.open(BytesIO(response.content))
            except Exception as e:
                logger.error(f"下载图片失败: {e}")
                if attempt < max_retries - 1:
                    logger.info(f"重试下载图片 ({attempt + 1}/{max_retries})...")
                    continue
                return None
    
    def _compute_fit_geometry(self, original_width, original_height):
        """
        计算图片在 800x800 画布中的缩放与居中几何参数。
        与 tcg-image-processor 的 processImage 保持一致：
        取 min(800/w, 800/h) 作为缩放比，使较长边贴合画布并在 x/y 双向居中。
        返回 (new_width, new_height, x_offset, y_offset)。
        """
        CANVAS_SIZE = 800
        scale = min(CANVAS_SIZE / original_width, CANVAS_SIZE / original_height)
        new_width = int(round(original_width * scale))
        new_height = int(round(original_height * scale))
        x_offset = (CANVAS_SIZE - new_width) // 2
        y_offset = (CANVAS_SIZE - new_height) // 2
        return new_width, new_height, x_offset, y_offset

    def process_image(self, image):
        """
        处理图片：添加白底、调整尺寸（800x800 居中）。
        返回 (processed_image, new_width, new_height, x_offset, y_offset)，
        几何参数供 add_watermark 生成闪卡时复用，确保水印严格覆盖卡图区域。
        """
        if not image:
            return None

        try:
            # 创建800x800的白色背景
            bg = Image.new('RGBA', (800, 800), (255, 255, 255, 255))

            # 计算缩放后的尺寸与居中位置（双向居中，与 tcg-image-processor 一致）
            original_width, original_height = image.size
            new_width, new_height, x_offset, y_offset = self._compute_fit_geometry(
                original_width, original_height
            )

            # 缩放图片
            resized_image = image.resize((new_width, new_height), Image.LANCZOS)

            # 粘贴到背景上
            if resized_image.mode != 'RGBA':
                resized_image = resized_image.convert('RGBA')
            bg.paste(resized_image, (x_offset, y_offset), resized_image)

            return bg, new_width, new_height, x_offset, y_offset
        except Exception as e:
            logger.error(f"处理图片失败: {e}")
            return None

    def add_watermark(self, base_image, new_width, new_height, x_offset, y_offset):
        """
        为图片添加水印（闪膜效果）。
        与 tcg-image-processor 一致：以标准图为基础副本，将水印拉伸至卡图区域
        (new_width x new_height) 并粘贴到 (x_offset, y_offset)，仅覆盖卡图区域。
        """
        if not self.watermark or not base_image:
            return base_image

        try:
            # 调整水印尺寸至卡图区域
            resized_watermark = self.watermark.resize((new_width, new_height), Image.LANCZOS)
            if resized_watermark.mode != 'RGBA':
                resized_watermark = resized_watermark.convert('RGBA')

            # 创建副本以避免修改原图
            result = base_image.copy()

            # 粘贴水印（使用与卡图一致的偏移，覆盖卡图区域）
            result.paste(resized_watermark, (x_offset, y_offset), resized_watermark)

            return result
        except Exception as e:
            logger.error(f"添加水印失败: {e}")
            return base_image
    
    def save_image(self, image, filename):
        """
        保存图片
        """
        if not image:
            return False
        
        try:
            # 确保输出目录存在
            os.makedirs(self.set_output_dir, exist_ok=True)
            
            # 保存为PNG格式
            filepath = os.path.join(self.set_output_dir, f"{filename}.png")
            image.save(filepath, 'PNG')
            logger.debug(f"保存图片: {filepath}")
            return True
        except Exception as e:
            logger.error(f"保存图片失败: {e}")
            return False
    
    def _excel_headers(self):
        """
        返回 Excel 表头列表
        """
        return [
            "宝贝标题", "导购标题", "类目编号", "店铺分类", "发布类型", "宝贝类型",
            "价格", "数量", "商家编码", "商品条码", "购买须知", "运费模板",
            "上架方式", "上架时间", "主图视频比例", "图片", "视频", "电脑描述",
            "手机描述", "宝贝属性", "输入ID", "输入值", "级联属性", "销售属性",
            "展示模式", "图片属性", "sku", "skuMap", "sku搜索标题", "sku条形码",
            "sku长度", "sku高度", "销售属性名称", "销售属性别名", "属性值备注",
            "自定义属性值", "尺码组", "支持定制", "定制工具", "采购地", "库存类型",
            "国家地区", "发货地", "报关方式", "发货时效", "发货时间", "库存计数",
            "发票", "保修", "退换货承诺", "7天退货", "会员打折", "商品资质",
            "拍卖", "食品专项", "食品2", "公益宝贝", "物流重量", "物流体积",
            "省", "城市", "快递", "ems", "商品预检", "违规提醒", "鉴别服务",
            "发货地(全球购)", "发货地类型", "省2", "城市2", "国家地区2",
            "来源编号", "来源平台", "本店编号", "使用本店编号", "下载方式"
        ]

    def _write_excel_file(self, records, filename):
        """
        将记录列表写入指定文件名的 Excel 表格
        """
        wb = Workbook()
        ws = wb.active
        ws.title = "卡牌信息"
        headers = self._excel_headers()
        for col, header in enumerate(headers, 1):
            ws.cell(row=1, column=col, value=header)
        for row_idx, card_info in enumerate(records, 2):
            for col_idx, value in enumerate(card_info, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)
        excel_path = os.path.join(self.set_output_dir, filename)
        wb.save(excel_path)
        logger.info(f"Excel表格已生成: {excel_path}")
        return excel_path

    @staticmethod
    def _collector_number_from_record(record):
        """
        从 Excel 记录中解析卡片编号（商家编码格式为 {set_code}_{collector_number}）
        """
        merchant_code = record[8]  # 商家编码列
        if merchant_code and "_" in merchant_code:
            try:
                return int(merchant_code.rsplit("_", 1)[1])
            except (ValueError, IndexError):
                return None
        return None

    def generate_excel(self):
        """
        生成Excel表格
        TRC 系列导出两份：9~130/132~201/418~577 为一份，其余为另一份
        """
        if not self.excel_data:
            logger.warning("无Excel数据可生成")
            return False
        
        try:
            # 确保输出目录存在
            os.makedirs(self.set_output_dir, exist_ok=True)

            if self.set_code.upper() == "TRC":
                # TRC 分两组导出
                group_a = []  # 9~130, 132~201, 418~577
                group_b = []  # 其余
                for record in self.excel_data:
                    num = self._collector_number_from_record(record)
                    if num is not None and (
                        (9 <= num <= 130) or (132 <= num <= 201) or (418 <= num <= 577)
                    ):
                        group_a.append(record)
                    else:
                        group_b.append(record)
                if group_a:
                    self._write_excel_file(group_a, f"{self.set_code}_非闪牌.xlsx")
                if group_b:
                    self._write_excel_file(group_b, f"{self.set_code}_其他.xlsx")
                if not group_a and not group_b:
                    logger.warning("TRC 分组后无数据可导出")
                    return False
                logger.info(f"TRC 双 Excel 导出完成：非闪牌 {len(group_a)} 条，其他 {len(group_b)} 条")
                return True

            # 其他系列：单文件导出
            self._write_excel_file(self.excel_data, f"{self.set_code}_cards.xlsx")
            return True
        except Exception as e:
            logger.error(f"生成Excel表格失败: {e}")
            return False
    
    @staticmethod
    def _get_languages(set_code, collector_number, card_detail=None):
        """
        返回该系列/卡片支持的语言代码列表
        :param card_detail: mtgch 返回的卡牌详情 JSON，用于动态判断该卡实际有无官方简中
        :return: list of str，如 ["EN", "JA"] 或 ["EN", "JA", "SC"] 或 ["EN"]
        """
        set_code_upper = set_code.upper() if set_code else ""
        cn_str = str(collector_number).lower() if collector_number is not None else ""

        # PMH3 以 p 结尾的卡片仅有英文版本
        if set_code_upper == "PMH3" and cn_str.endswith('p'):
            langs = ["EN"]

        # PMH3 以 s 结尾的卡片有英文和简中（无日文）
        elif set_code_upper == "PMH3" and cn_str.endswith('s'):
            langs = ["EN", "SC"]

        # MH3 有简中版本
        elif set_code_upper == "MH3":
            langs = ["EN", "JA", "SC"]

        # H2R 有简中版本
        elif set_code_upper == "H2R":
            langs = ["EN", "JA", "SC"]

        # M3C（摩登新篇3指挥官）有简中版本
        elif set_code_upper == "M3C":
            langs = ["EN", "JA", "SC"]

        # MH2（摩登新篇2）有简中版本
        elif set_code_upper == "MH2":
            langs = ["EN", "JA", "SC"]

        # H1R（摩登新篇1复古框重印）只有英文（无简中、无日文）
        elif set_code_upper == "H1R":
            langs = ["EN"]

        # 默认：英文 + 日文
        else:
            langs = ["EN", "JA"]

        # 动态过滤/补充：根据 card_detail 判断该卡实际有无官方简中
        # 官方简中判断标准：card_detail 中 zhs_language 存在且非空
        # - 如果基础列表有 SC 但卡没有官方简中 → 移除 SC
        # - 如果基础列表没有 SC 但卡有官方简中 → 追加 SC
        if card_detail is not None:
            zhs_lang = card_detail.get('zhs_language') if isinstance(card_detail, dict) else None
            has_official_sc = bool(zhs_lang)
            if has_official_sc and "SC" not in langs:
                langs = langs + ["SC"]
            elif not has_official_sc and "SC" in langs:
                langs = [l for l in langs if l != "SC"]

        return langs

    @staticmethod
    def _distinguishes_foil_print(set_code, collector_number=None, is_foil=False):
        """
        该系列的闪卡是否区分美印/日印
        默认区分，PMH3/M3C 不区分（M3C #9~16 闪卡例外）
        """
        set_code_upper = set_code.upper() if set_code else ""
        if set_code_upper == "PMH3":
            return False
        if set_code_upper == "H2R":
            return False
        if set_code_upper == "H1R":
            return False
        if set_code_upper == "M3C":
            # M3C 默认不区分，但 #9~16 闪卡区分
            if collector_number is not None and is_foil:
                num = MTGCardProcessor._parse_collector_number(collector_number)
                if num is not None and 9 <= num <= 16:
                    return True
            return False
        if set_code_upper == "MH2":
            # MH2 默认区分，但特定编号闪卡不区分
            # #442~480 扩画 / #491 老框盒闪 / #492 肥包赠卡
            if is_foil and collector_number is not None:
                num = MTGCardProcessor._parse_collector_number(collector_number)
                if num is not None:
                    if (442 <= num <= 480) or num == 491 or num == 492:
                        return False
            return True
        return True

    @staticmethod
    def _lang_label(code):
        """语言代码 → 中文标签"""
        return {"EN": "英文", "JA": "日文", "SC": "简中"}.get(code, "")

    def _get_foil_style_variants(self, set_code, collector_number):
        """
        返回该编号闪卡的所有样式变体列表
        返回 list of tuple: (style_name, style_type, series_name, distinguish_override)
          - distinguish_override: None=用默认值, True=强制区分美印日印, False=强制不区分
        大部分系列只返回 1 个变体，仅 MH2 #381~441 闪卡返回 2 个
        """
        style_name, style_type, series_name = self.get_style_info(
            set_code, collector_number, is_foil=True
        )
        set_code_upper = set_code.upper() if set_code else ""
        num = MTGCardProcessor._parse_collector_number(collector_number) if collector_number is not None else None

        # H1R #1~40 闪卡有两种样式：老框 + 老框 蚀刻（H1R 整体不区分美印日印）
        if set_code_upper == "H1R" and num is not None and 1 <= num <= 40:
            return [
                ("老框", "老框", series_name, None),          # 默认不区分（H1R 默认 False）
                ("老框 蚀刻", "老框 蚀刻", series_name, False),  # 强制不区分
            ]

        # MH2 #381~441 闪卡有两种样式：老框（区分） + 老框 蚀刻（不区分）
        if set_code_upper == "MH2" and num is not None and 381 <= num <= 441:
            return [
                ("老框", "老框", series_name, None),          # 默认区分（MH2 默认 True）
                ("老框 蚀刻", "老框 蚀刻", series_name, False),  # 强制不区分
            ]

        # 默认：单一变体
        return [(style_name, style_type, series_name, None)]

    @staticmethod
    def _is_non_distinguish_foil_style(style_name):
        """
        判断样式名是否强制不区分美印日印（MH3 特殊闪卡样式）
        这些样式的闪牌只有一种印刷版本
        """
        non_distinguish_styles = {
            "蚀刻",
            "异画 质感",
            "扩画",
            "肥包",
            "盒闪 老框",
            "编号 概念 异画",
        }
        return (style_name or "") in non_distinguish_styles

    @staticmethod
    def _get_sku_configs(set_code, collector_number, is_foil, style_name="", card_detail=None, distinguish_override=None):
        """
        返回完整的 SKU 槽位配置列表
        distinguish_override: None=用 _distinguishes_foil_print 默认值, True/False=强制覆盖
        """
        languages = MTGCardProcessor._get_languages(set_code, collector_number, card_detail)
        distinguish = MTGCardProcessor._distinguishes_foil_print(set_code, collector_number, is_foil)

        # 外部覆盖（如 MH2 #381~441 老框蚀刻强制不区分）
        if distinguish_override is not None:
            distinguish = distinguish_override

        # 特殊规则：指定样式强制不区分美印日印
        if MTGCardProcessor._is_non_distinguish_foil_style(style_name):
            distinguish = False

        configs = []

        if is_foil and distinguish:
            # 区分美印日印闪：每种语言两个槽位
            slot_base = 1000
            for lang_idx, lang in enumerate(languages):
                # 每语言占 2 个槽位，EN=1001/1002, JA=1003/1004, SC=1005/1006
                en_offset = {"EN": 0, "JA": 2, "SC": 4}.get(lang, 0)
                # 美印
                configs.append({
                    "slot": slot_base + en_offset + 1,
                    "lang_label": MTGCardProcessor._lang_label(lang),
                    "foil_suffix": "美印闪",
                })
                # 日印
                configs.append({
                    "slot": slot_base + en_offset + 2,
                    "lang_label": MTGCardProcessor._lang_label(lang),
                    "foil_suffix": "日印闪",
                })
        else:
            # 不区分（平卡 / PMH3 闪卡）：每种语言一个槽位
            slot_base = 1000
            for lang_idx, lang in enumerate(languages):
                configs.append({
                    "slot": slot_base + lang_idx + 1,
                    "lang_label": MTGCardProcessor._lang_label(lang),
                    "foil_suffix": "闪" if is_foil else "",
                })

        return configs

    def _create_excel_record(self, card_name, style_name, style_type, set_code, collector_number, en_image_name, zh_image_name, has_foil_suffix, language, series_name="", distinguish_foil_print=False, card_detail=None):
        """
        创建一条Excel记录
        :param en_image_name: 英文/日文共用的图片名称（带 en 标识的）
        :param zh_image_name: 简中专用的图片名称（带 zh 标识的），无简中系列可传 ""
        :param distinguish_foil_print: 是否为区分美印日印的闪卡（影响宝贝标题是否加"日印"）
        """
        # 宝贝标题格式：
        # 平卡: "【恺】万智牌" + 卡名 + 样式名 + 编号 + 系列代号 + 系列名
        # 闪卡: "【恺】万智牌" + 卡名 + 样式名 + "闪" + 编号 + 系列代号 + 系列名
        parts = ["【恺】万智牌", card_name]
        if style_name:
            parts.append(style_name)
        if has_foil_suffix:
            parts.append("闪")
        parts.extend([str(collector_number), set_code])
        if series_name:
            parts.append(series_name)
        baby_title = " ".join(parts)
        
        # 商家编码: 【系列代号】_【卡片编号】
        merchant_code = f"{set_code}_{collector_number}"

        # 确定 SKU 槽位配置
        is_foil = bool(has_foil_suffix)
        sku_configs = self._get_sku_configs(set_code, collector_number, is_foil, style_name, card_detail, distinguish_override=distinguish_foil_print)

        # 图片字段:
        # 主图 (:1:0:) → en_image_name
        # EN/JA 槽位 → en_image_name
        # SC 槽位 → zh_image_name（回退到 en_image_name 如无）
        main_img = en_image_name if en_image_name else zh_image_name
        image_parts = [f"{main_img}:1:0:|;"]
        for cfg in sku_configs:
            img_name = zh_image_name if (cfg['lang_label'] == '简中' and zh_image_name) else en_image_name
            image_parts.append(f"{img_name}:2:0:1627207:-{cfg['slot']}|;")
        image_str = "".join(image_parts)

        # 自定义属性值: 1627207:-{slot}:【系列代号】{语言标签}【样式】{闪后缀}; ...
        custom_attr_parts = []
        for cfg in sku_configs:
            custom_attr_parts.append(
                f"1627207:-{cfg['slot']}:{set_code}{cfg['lang_label']}{style_type}{cfg['foil_suffix']};"
            )
        custom_attr = "".join(custom_attr_parts)

        # 销售属性: 1627207:-1001;1627207:-1002;...
        sale_attr = "".join(f"1627207:-{cfg['slot']};" for cfg in sku_configs)

        # sku / skuMap 的编号（从 1234 递增）
        base_id = 1234
        sku_ids = [base_id + i for i in range(len(sku_configs))]
        sku_slots = [cfg["slot"] for cfg in sku_configs]

        # sku: 99999:0::1234;99999:0::1235;...
        sku_parts = [f"99999:0::{sid};" for sid in sku_ids]
        sku_str = "".join(sku_parts)

        # skuMap: 1234:"1627207:-1001;";1235:"1627207:-1002;";...
        sku_map_parts = [f'{sid}:"1627207:-{slot};"' for sid, slot in zip(sku_ids, sku_slots)]
        sku_map_str = ";".join(sku_map_parts) + ";"

        # 创建完整的79列记录
        record = [
            baby_title,           # 宝贝标题
            "",                  # 导购标题
            "201660601",         # 类目编号
            "",                  # 店铺分类
            "0",                 # 发布类型
            "0",                 # 宝贝类型
            "999999",            # 价格
            "0",                 # 数量
            merchant_code,       # 商家编码
            "",                  # 商品条码
            "",                  # 购买须知
            "0",                 # 运费模板
            "2",                 # 上架方式
            "",                  # 上架时间
            "1",                 # 主图视频比例
            image_str,           # 图片
            "",                  # 视频
            '<img src="E:\\MTGcards\\Detail.jpg"><br>',  # 电脑描述
            "",                  # 手机描述
            "20000:8066865;6724495:152243364;587472827:39026013;587457470:34373140563;20017:103479;品牌:威世智;",  # 宝贝属性
            "20000",             # 输入ID
            "威世智;货号;万智牌",  # 输入值
            "",                  # 级联属性
            sale_attr,           # 销售属性
            "",                  # 展示模式
            "",                  # 图片属性
            sku_str,             # sku
            sku_map_str,         # skuMap
            "",                  # sku搜索标题
            "",                  # sku条形码
            "",                  # sku长度
            "",                  # sku高度
            "1627207:颜色分类;",  # 销售属性名称
            "",                  # 销售属性别名
            "",                  # 属性值备注
            custom_attr,         # 自定义属性值
            "",                  # 尺码组
            "0",                 # 支持定制
            "0",                 # 定制工具
            "0",                 # 采购地
            "0",                 # 库存类型
            "",                  # 国家地区
            "0",                 # 发货地
            "0",                 # 报关方式
            "2",                 # 发货时效
            "3",                 # 发货时间
            "0",                 # 库存计数
            "0",                 # 发票
            "0",                 # 保修
            "0",                 # 退换货承诺
            "0",                 # 7天退货
            "0",                 # 会员打折
            "",                  # 商品资质
            "",                  # 拍卖
            "",                  # 食品专项
            "",                  # 食品2
            "",                  # 公益宝贝
            "bulk:0.000000",     # 物流重量
            "bulk:0.000000",     # 物流体积
            "上海",              # 省
            "上海",              # 城市
            "0",                 # 快递
            "0",                 # ems
            "0",                 # 商品预检
            "0",                 # 违规提醒
            "0",                 # 鉴别服务
            "0",                 # 发货地(全球购)
            "0",                 # 发货地类型
            "",                  # 省2
            "",                  # 城市2
            "",                  # 国家地区2
            "1040000000000",     # 来源编号
            "淘宝",              # 来源平台
            "",                  # 本店编号
            "0",                 # 使用本店编号
            "8"                  # 下载方式
        ]
        
        return record
    
    def get_card_detail(self, card_detail_url):
        """
        从card_detail_url获取卡牌详细信息
        """
        if not card_detail_url:
            return None
        
        try:
            # 构建完整的URL
            base_url = "https://mtgch.com/api/v1"
            full_url = base_url + card_detail_url
            
            response = self.session.get(full_url, timeout=30)
            response.raise_for_status()
            
            return response.json()
        except Exception as e:
            logger.error(f"获取卡牌详细信息失败: {e}")
            return None
    
    def process_card(self, card):
        """
        处理单张卡牌
        """
        import time
        
        # 获取card_detail_url
        card_detail_url = card.get('card_detail_url')
        if not card_detail_url:
            logger.warning("卡牌无详细信息URL，跳过处理")
            return False
        
        # 获取卡牌详细信息
        card_detail = self.get_card_detail(card_detail_url)
        if not card_detail:
            logger.warning("获取卡牌详细信息失败，跳过处理")
            return False
        
        # 从详细信息中获取卡牌名称
        chinese_name, english_name = self.get_card_names(card_detail)
        base_name = chinese_name if chinese_name else english_name
        if not base_name:
            logger.warning("卡牌无名称，跳过处理")
            return False
        
        # 获取前缀（set+collector_number）
        set_code = card_detail.get('set', '')
        collector_number = card_detail.get('collector_number', '')
        prefix = f"{set_code}{collector_number}-" if set_code and collector_number else ""
        
        # 清理文件名
        base_name = self.clean_filename(base_name)
        
        # 从详细信息中获取卡图URL
        chinese_image_url, english_image_url = self.get_card_images(card_detail)
        
        # 从详细信息中获取版本后缀
        suffix = self.get_finish_suffix(card_detail)
        if not suffix:
            logger.warning(f"卡牌 {base_name} 无版本信息，跳过处理")
            return False
        
        # HOB 特殊规则：编号 249~284 的卡只保留闪卡版本
        if set_code.upper() == "HOB":
            num = self._parse_collector_number(collector_number)
            if num is not None and 249 <= num <= 284:
                if suffix == '_re':
                    logger.info(f"HOB {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"HOB {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # HOC 特殊规则
        if set_code.upper() == "HOC":
            num = self._parse_collector_number(collector_number)
            if num is not None:
                if 53 <= num <= 92:
                    # 53~92 仅下载和记录闪牌
                    if suffix == '_re':
                        logger.info(f"HOC {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                        suffix = '_Fonly'
                    elif suffix == '_NFonly':
                        logger.warning(f"HOC {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                        return False
                elif 161 <= num <= 212:
                    # 161~212 仅下载和记录非闪牌
                    if suffix == '_re':
                        logger.info(f"HOC {num} 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                        suffix = '_NFonly'
                    elif suffix == '_Fonly':
                        logger.warning(f"HOC {num} 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                        return False

        # FRA 特殊规则：以下编号仅有闪牌（402/413~422/437/438~448/449~461）
        if set_code.upper() == "FRA":
            num = self._parse_collector_number(collector_number)
            foil_only = (
                num == 402
                or (413 <= num <= 422)
                or num == 437
                or (438 <= num <= 448)
                or (449 <= num <= 461)
            ) if num is not None else False
            if foil_only:
                if suffix == '_re':
                    logger.info(f"FRA {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"FRA {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # FRC 特殊规则：3~103 仅有非闪牌
        if set_code.upper() == "FRC":
            num = self._parse_collector_number(collector_number)
            if num is not None and 3 <= num <= 103:
                if suffix == '_re':
                    logger.info(f"FRC {num} 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                    suffix = '_NFonly'
                elif suffix == '_Fonly':
                    logger.warning(f"FRC {num} 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                    return False

        # TRK 特殊规则：以下编号仅有闪牌（482~558 / 1701~1706）
        if set_code.upper() == "TRK":
            num = self._parse_collector_number(collector_number)
            foil_only = (
                (482 <= num <= 558)
                or (1701 <= num <= 1706)
            ) if num is not None else False
            if foil_only:
                if suffix == '_re':
                    logger.info(f"TRK {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"TRK {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # TRC 特殊规则
        if set_code.upper() == "TRC":
            num = self._parse_collector_number(collector_number)
            if num is not None:
                if 5 <= num <= 8:
                    # 5~8 仅有闪牌
                    if suffix == '_re':
                        logger.info(f"TRC {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                        suffix = '_Fonly'
                    elif suffix == '_NFonly':
                        logger.warning(f"TRC {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                        return False
                elif (9 <= num <= 130) or (132 <= num <= 201) or (212 <= num <= 417) or (418 <= num <= 577):
                    # 9~130, 132~201, 212~417, 418~577 仅有非闪牌
                    if suffix == '_re':
                        logger.info(f"TRC {num} 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                        suffix = '_NFonly'
                    elif suffix == '_Fonly':
                        logger.warning(f"TRC {num} 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                        return False

        # MH3 特殊规则
        if set_code.upper() == "MH3":
            num = self._parse_collector_number(collector_number)
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            # 检查是否为 z 后缀（381z/382z/383z）
            is_z_suffix = cn_str.endswith('z') and num in (381, 382, 383)
            foil_only = is_z_suffix or (
                (468 <= num <= 472)
                or (473 <= num <= 494)
                or num == 495
                or num == 496
            ) if num is not None else False
            if foil_only:
                if suffix == '_re':
                    logger.info(f"MH3 {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"MH3 {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PMH3 特殊规则
        if set_code.upper() == "PMH3":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            # s 后缀（现开纪念）仅有闪牌
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PMH3 {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PMH3 {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # M3C 特殊规则
        if set_code.upper() == "M3C":
            num = self._parse_collector_number(collector_number)
            if num is not None:
                foil_only = (
                    (17 <= num <= 24)
                    or (136 <= num <= 143)
                    or (144 <= num <= 147)
                    or (148 <= num <= 151)
                )
                nonfoil_only = (92 <= num <= 135)
                if foil_only:
                    if suffix == '_re':
                        logger.info(f"M3C {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                        suffix = '_Fonly'
                    elif suffix == '_NFonly':
                        logger.warning(f"M3C {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                        return False
                elif nonfoil_only:
                    if suffix == '_re':
                        logger.info(f"M3C {num} 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                        suffix = '_NFonly'
                    elif suffix == '_Fonly':
                        logger.warning(f"M3C {num} 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                        return False

        # MH2 特殊规则：#491 / #492 仅有闪牌
        if set_code.upper() == "MH2":
            num = self._parse_collector_number(collector_number)
            if num is not None:
                foil_only = (num == 491 or num == 492)
                if foil_only:
                    if suffix == '_re':
                        logger.info(f"MH2 {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                        suffix = '_Fonly'
                    elif suffix == '_NFonly':
                        logger.warning(f"MH2 {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                        return False

        # H1R 特殊规则：#1~40 仅有闪牌（强制 _Fonly，不依赖 mtgch 的 finish 字段）
        if set_code.upper() == "H1R":
            num = self._parse_collector_number(collector_number)
            if num is not None and 1 <= num <= 40:
                if suffix == '_Fonly':
                    pass  # 已经是闪卡，无需改动
                elif suffix == '_NFonly':
                    # mtgch 误标为仅平卡 → 强制改为仅闪卡（H1R #1~40 实际只有闪版）
                    logger.info(f"H1R {num} 号卡 mtgch 标为仅平卡，强制改为仅闪卡 _Fonly")
                    suffix = '_Fonly'
                elif suffix == '_re':
                    logger.info(f"H1R {num} 号卡由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                else:
                    # 空字符串或其他意外值 → 强制闪卡
                    logger.info(f"H1R {num} 号卡 suffix 为 '{suffix}'，强制改为 _Fonly 仅闪卡处理")
                    suffix = '_Fonly'

        # 判断是否为闪卡
        is_foil = suffix in ['_re', '_Fonly']
        has_foil_suffix = "闪" if is_foil else ""
        
        # 获取样式名、样式和系列名
        style_name, style_type, series_name = self.get_style_info(set_code, collector_number, is_foil=False)

        # 是否为区分美印日印的闪卡
        distinguish_foil = self._distinguishes_foil_print(set_code, collector_number, is_foil)

        # 图片保存成功标志（先下载，后构建 Excel）
        zh_saved_nf = False  # 中文平卡
        zh_saved_f = False   # 中文闪卡
        en_saved_nf = False  # 英文平卡
        en_saved_f = False   # 英文闪卡
        
        # 如果是仅生成Excel模式，跳过图片下载
        if not self.excel_only:
            # 处理中文卡图
            if "中文" in self.languages and chinese_image_url:
                chinese_image = self.download_image(chinese_image_url)
                if chinese_image:
                    result = self.process_image(chinese_image)
                    if result:
                        processed_chinese, new_width, new_height, x_offset, y_offset = result
                        
                        if suffix == '_re':
                            self.save_image(processed_chinese, f"{prefix}{base_name}_zh_re")
                            zh_saved_nf = True
                            foil_chinese = self.add_watermark(processed_chinese, new_width, new_height, x_offset, y_offset)
                            self.save_image(foil_chinese, f"{prefix}{base_name}_zh_re_闪")
                            zh_saved_f = True
                        elif suffix == '_NFonly':
                            self.save_image(processed_chinese, f"{prefix}{base_name}_zh_NFonly")
                            zh_saved_nf = True
                        elif suffix == '_Fonly':
                            foil_chinese = self.add_watermark(processed_chinese, new_width, new_height, x_offset, y_offset)
                            self.save_image(foil_chinese, f"{prefix}{base_name}_zh_Fonly")
                            zh_saved_f = True
            
            # 处理英文卡图
            if "英文" in self.languages and english_image_url:
                english_image = self.download_image(english_image_url)
                if english_image:
                    result = self.process_image(english_image)
                    if result:
                        processed_english, new_width, new_height, x_offset, y_offset = result
                        
                        if suffix == '_re':
                            self.save_image(processed_english, f"{prefix}{base_name}_en_re")
                            en_saved_nf = True
                            foil_english = self.add_watermark(processed_english, new_width, new_height, x_offset, y_offset)
                            self.save_image(foil_english, f"{prefix}{base_name}_en_re_闪")
                            en_saved_f = True
                        elif suffix == '_NFonly':
                            self.save_image(processed_english, f"{prefix}{base_name}_en_NFonly")
                            en_saved_nf = True
                        elif suffix == '_Fonly':
                            foil_english = self.add_watermark(processed_english, new_width, new_height, x_offset, y_offset)
                            self.save_image(foil_english, f"{prefix}{base_name}_en_Fonly")
                            en_saved_f = True
            
            # 添加处理延迟，减少请求频率
            time.sleep(0.1)

        # 下载完成后构建 Excel 记录（根据实际下载结果决定 zh_img 是否为空）
        excel_records = []

        # 如果是仅生成Excel模式，所有图片名都假定存在
        if self.excel_only:
            zh_saved_nf = zh_saved_f = en_saved_nf = en_saved_f = True

        if suffix == '_re':
            style_name_nf, style_type_nf, series_name_nf = self.get_style_info(set_code, collector_number, is_foil=False)
            style_name_f, style_type_f, series_name_f = self.get_style_info(set_code, collector_number, is_foil=True)

            en_img_nf = f"{prefix}{base_name}_en_re" if en_saved_nf else ""
            zh_img_nf = f"{prefix}{base_name}_zh_re" if zh_saved_nf else ""
            # 如果 zh 不存在但 en 存在，SC 槽位会自动回退到 en
            excel_records.append(self._create_excel_record(
                card_name=base_name,
                style_name=style_name_nf,
                style_type=style_type_nf,
                set_code=set_code,
                collector_number=collector_number,
                en_image_name=en_img_nf,
                zh_image_name=zh_img_nf,
                has_foil_suffix="",
                language="中文",
                series_name=series_name_nf,
                card_detail=card_detail
            ))
            en_img_f = f"{prefix}{base_name}_en_re_闪" if en_saved_f else ""
            zh_img_f = f"{prefix}{base_name}_zh_re_闪" if zh_saved_f else ""
            # 闪卡样式变体展开（MH2 #381~441 闪卡有两种样式）
            for sname_f, stype_f, sname_series_f, dist_override in self._get_foil_style_variants(set_code, collector_number):
                actual_distinguish = dist_override if dist_override is not None else distinguish_foil
                excel_records.append(self._create_excel_record(
                    card_name=base_name,
                    style_name=sname_f,
                    style_type=stype_f,
                    set_code=set_code,
                    collector_number=collector_number,
                    en_image_name=en_img_f,
                    zh_image_name=zh_img_f,
                    has_foil_suffix="闪",
                    language="中文",
                    series_name=sname_series_f,
                    distinguish_foil_print=actual_distinguish,
                    card_detail=card_detail
                ))

        elif suffix == '_NFonly':
            style_name_nf, style_type_nf, series_name_nf = self.get_style_info(set_code, collector_number, is_foil=False)
            en_img = f"{prefix}{base_name}_en_NFonly" if en_saved_nf else ""
            zh_img = f"{prefix}{base_name}_zh_NFonly" if zh_saved_nf else ""
            excel_records.append(self._create_excel_record(
                card_name=base_name,
                style_name=style_name_nf,
                style_type=style_type_nf,
                set_code=set_code,
                collector_number=collector_number,
                en_image_name=en_img,
                zh_image_name=zh_img,
                has_foil_suffix="",
                language="中文",
                series_name=series_name_nf,
                card_detail=card_detail
            ))

        elif suffix == '_Fonly':
            en_img = f"{prefix}{base_name}_en_Fonly" if en_saved_f else ""
            zh_img = f"{prefix}{base_name}_zh_Fonly" if zh_saved_f else ""
            # 闪卡样式变体展开（MH2 #381~441 闪卡有两种样式）
            for sname_f, stype_f, sname_series_f, dist_override in self._get_foil_style_variants(set_code, collector_number):
                actual_distinguish = dist_override if dist_override is not None else distinguish_foil
                excel_records.append(self._create_excel_record(
                    card_name=base_name,
                    style_name=sname_f,
                    style_type=stype_f,
                    set_code=set_code,
                    collector_number=collector_number,
                    en_image_name=en_img,
                    zh_image_name=zh_img,
                    has_foil_suffix="闪",
                    language="中文",
                    series_name=sname_series_f,
                    distinguish_foil_print=actual_distinguish,
                    card_detail=card_detail
                ))
        
        # 添加到Excel数据列表
        self.excel_data.extend(excel_records)
        
        # 只要处理了至少一张图片就算成功
        if self.excel_only:
            return True
        return chinese_image_url is not None or english_image_url is not None
    
    def _is_card_in_number_range(self, card, min_num, max_num):
        """
        检查卡牌是否在指定的编号范围内
        需要先获取card_detail_url的详细信息来判断
        """
        card_detail_url = card.get('card_detail_url')
        if not card_detail_url:
            return False
        
        try:
            card_detail = self.get_card_detail(card_detail_url)
            if not card_detail:
                return False
            
            collector_number = card_detail.get('collector_number')
            if collector_number is None:
                return False
            
            num = self._parse_collector_number(collector_number)
            if num is None:
                return False
            return min_num <= num <= max_num
        except Exception:
            return False
    
    def run(self):
        """
        执行完整处理流程
        两阶段处理：
        1. 罕贵度+编号范围过滤后的正常处理
        2. 额外指定编号（extra_numbers）的处理（绕过过滤，去重）
        """
        start_time = datetime.now()
        logger.info(f"开始处理系列 {self.set_code}")
        
        # 获取卡牌数据
        cards = self.get_cards_data()
        if not cards:
            logger.error("无卡牌数据可处理")
            return False
        
        # --- 阶段 1：正常过滤处理 ---
        filtered_cards = self.filter_cards_by_rarity(cards)
        
        # 按卡牌编号范围过滤
        if self.card_number_range:
            min_num, max_num = self.card_number_range
            original_count = len(filtered_cards)
            filtered_cards = [
                card for card in filtered_cards
                if self._is_card_in_number_range(card, min_num, max_num)
            ]
            logger.info(f"卡牌编号范围过滤: {original_count} -> {len(filtered_cards)} 张 (范围: {min_num}-{max_num})")

        processed_numbers = set()  # 已处理过的编号，用于 extra 阶段去重
        
        def _process_card_list(card_list, stage_label):
            """内部函数：处理一批卡牌，返回 (成功, 失败)"""
            nonlocal processed_numbers
            if not card_list:
                return 0, 0
            success = 0
            failure = 0
            total = len(card_list)
            for i, card in enumerate(card_list, 1):
                cn = str(card.get('collector_number', ''))
                logger.info(f"[{stage_label}] 处理第 {i}/{total} 张 (编号 {cn})...")
                if cn:
                    processed_numbers.add(cn)
                if self.process_card(card):
                    success += 1
                else:
                    failure += 1
            return success, failure

        total_success = 0
        total_failure = 0
        
        if filtered_cards:
            logger.info(f"=== 阶段 1/2：罕贵度筛选，共 {len(filtered_cards)} 张 ===")
            s, f = _process_card_list(filtered_cards, "1/2")
            total_success += s
            total_failure += f
        else:
            logger.info("阶段 1/2：无符合罕贵度的卡牌（仅处理额外指定编号）")
        
        # --- 阶段 2：额外指定编号 ---
        stage2_numbers = self.extra_numbers.get(self.set_code) if isinstance(self.extra_numbers, dict) else self.extra_numbers
        if stage2_numbers:
            # 从完整卡片列表里按编号提取（绕过罕贵度+编号范围过滤）
            extra_cards = []
            for card in cards:
                cn = str(card.get('collector_number', '')).lower()
                cn_base = cn.rstrip('psz') if len(cn) > 1 else cn  # 去掉末尾 p/s/z 后缀匹配基础编号
                cn_num = self._parse_collector_number(cn)
                # 匹配：精确匹配完整字符串 或 数字基础编号匹配
                match = (
                    cn in stage2_numbers
                    or cn_base in stage2_numbers
                    or (cn_num is not None and cn_num in stage2_numbers)
                )
                # 去重：阶段 1 已处理过则跳过
                if match and cn not in processed_numbers:
                    extra_cards.append(card)
            
            # 最终去重（按 collector_number）
            seen = set()
            unique_extra = []
            for c in extra_cards:
                cn = str(c.get('collector_number', ''))
                if cn not in seen:
                    seen.add(cn)
                    unique_extra.append(c)
            extra_cards = unique_extra
            
            if extra_cards:
                logger.info(f"=== 阶段 2/2：额外指定编号（{self.set_code}） {sorted(stage2_numbers, key=str)}，共 {len(extra_cards)} 张 ===")
                s, f = _process_card_list(extra_cards, "2/2")
                total_success += s
                total_failure += f
            else:
                logger.info(f"阶段 2/2：额外指定的编号（{self.set_code}）{sorted(stage2_numbers, key=str)} 在阶段 1 已全部处理过，跳过")
        else:
            logger.info("阶段 2/2：未指定额外编号，跳过")
        
        # 生成Excel表格
        if self.excel_data:
            self.generate_excel()
        
        # 输出结果
        end_time = datetime.now()
        duration = (end_time - start_time).total_seconds()
        
        logger.info(f"处理完成！")
        logger.info(f"总计：{total_success + total_failure} 张卡牌")
        logger.info(f"成功：{total_success} 张")
        logger.info(f"失败：{total_failure} 张")
        logger.info(f"耗时：{duration:.2f} 秒")
        logger.info(f"输出目录：{self.set_output_dir}")
        logger.info(f"Excel记录数：{len(self.excel_data)} 条")
        
        return True

class MTGCardProcessorGUI:
    """
    万智牌卡图下载与处理程序GUI界面
    """
    def __init__(self, root):
        self.root = root
        self.root.title("万智牌卡图下载与处理程序")
        self.root.geometry("600x500")
        self.root.resizable(True, True)
        
        # 配置字体
        self.font = ("SimHei", 10)
        
        # 创建主框架
        self.main_frame = ttk.Frame(self.root, padding="20")
        self.main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建输入区域
        self.input_frame = ttk.LabelFrame(self.main_frame, text="输入配置", padding="10")
        self.input_frame.pack(fill=tk.X, pady=5)
        
        # 系列代号输入
        ttk.Label(self.input_frame, text="系列代号:", font=self.font).grid(row=0, column=0, sticky=tk.W, pady=5)
        self.set_code_var = tk.StringVar()
        ttk.Entry(self.input_frame, textvariable=self.set_code_var, width=40, font=self.font).grid(row=0, column=1, sticky=tk.W, pady=5)
        ttk.Label(self.input_frame, text="例如：MH3 ECL MOM（用空格隔开）", font=self.font, foreground="gray").grid(row=0, column=2, sticky=tk.W, pady=5)
        
        # 罕贵度选择
        ttk.Label(self.input_frame, text="罕贵度:", font=self.font).grid(row=1, column=0, sticky=tk.W, pady=5)
        self.rarity_frame = ttk.Frame(self.input_frame)
        self.rarity_frame.grid(row=1, column=1, columnspan=2, sticky=tk.W, pady=5)
        
        self.rarity_vars = {}
        rarity_options = ["秘稀", "金牌", "银牌", "铁牌"]
        for i, rarity in enumerate(rarity_options):
            var = tk.BooleanVar(value=True)  # 默认全选
            self.rarity_vars[rarity] = var
            ttk.Checkbutton(self.rarity_frame, text=rarity, variable=var).grid(row=0, column=i, padx=10, sticky=tk.W)
        
        # 语言选择
        ttk.Label(self.input_frame, text="语言:", font=self.font).grid(row=2, column=0, sticky=tk.W, pady=5)
        self.language_frame = ttk.Frame(self.input_frame)
        self.language_frame.grid(row=2, column=1, columnspan=2, sticky=tk.W, pady=5)
        
        self.language_vars = {}
        language_options = ["中文", "英文"]
        for i, language in enumerate(language_options):
            var = tk.BooleanVar(value=True)  # 默认全选
            self.language_vars[language] = var
            ttk.Checkbutton(self.language_frame, text=language, variable=var).grid(row=0, column=i, padx=10, sticky=tk.W)
        
        # 配置区域
        self.config_frame = ttk.LabelFrame(self.main_frame, text="高级配置", padding="10")
        self.config_frame.pack(fill=tk.X, pady=5)
        
        # 水印图片路径
        ttk.Label(self.config_frame, text="水印图片:", font=self.font).grid(row=0, column=0, sticky=tk.W, pady=5)
        self.watermark_path_var = tk.StringVar(value=DEFAULT_WATERMARK)
        ttk.Entry(self.config_frame, textvariable=self.watermark_path_var, width=40, font=self.font).grid(row=0, column=1, sticky=tk.W, pady=5)
        ttk.Button(self.config_frame, text="浏览...", command=self.browse_watermark).grid(row=0, column=2, padx=5, pady=5)
        
        # 输出文件夹路径
        ttk.Label(self.config_frame, text="输出文件夹:", font=self.font).grid(row=1, column=0, sticky=tk.W, pady=5)
        self.output_dir_var = tk.StringVar(value=APP_DIR)
        ttk.Entry(self.config_frame, textvariable=self.output_dir_var, width=40, font=self.font).grid(row=1, column=1, sticky=tk.W, pady=5)
        ttk.Button(self.config_frame, text="浏览...", command=self.browse_output).grid(row=1, column=2, padx=5, pady=5)
        
        # 仅生成Excel选项
        self.excel_only_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.config_frame, text="仅生成Excel表格（不下载图片）", variable=self.excel_only_var).grid(row=2, column=0, columnspan=3, sticky=tk.W, pady=5)
        
        # 卡牌编号范围筛选
        ttk.Label(self.config_frame, text="卡牌编号范围:", font=self.font).grid(row=3, column=0, sticky=tk.W, pady=5)
        self.card_num_start_var = tk.StringVar(value="")
        ttk.Label(self.config_frame, text="从", font=self.font).grid(row=3, column=1, sticky=tk.W, padx=5)
        ttk.Entry(self.config_frame, textvariable=self.card_num_start_var, width=8, font=self.font).grid(row=3, column=1, sticky=tk.W, padx=25)
        ttk.Label(self.config_frame, text="到", font=self.font).grid(row=3, column=2, sticky=tk.W, padx=5)
        self.card_num_end_var = tk.StringVar(value="")
        ttk.Entry(self.config_frame, textvariable=self.card_num_end_var, width=8, font=self.font).grid(row=3, column=2, sticky=tk.W, padx=40)
        ttk.Label(self.config_frame, text="（留空表示不限制）", font=self.font).grid(row=3, column=2, sticky=tk.W, padx=105)
        
        # 额外添加指定编号（绕过罕贵度过滤）
        ttk.Label(self.config_frame, text="额外编号:", font=self.font).grid(row=4, column=0, sticky=tk.W, pady=5)
        self.extra_numbers_var = tk.StringVar(value="")
        ttk.Entry(self.config_frame, textvariable=self.extra_numbers_var, width=40, font=self.font).grid(row=4, column=1, sticky=tk.W, pady=5)
        ttk.Label(self.config_frame, text="精确: MH3_67 MH2_492；纯编号如 50 自动给所有系列", font=self.font, foreground="gray").grid(row=4, column=2, sticky=tk.W, pady=5)
        
        # 状态显示区域
        self.status_frame = ttk.LabelFrame(self.main_frame, text="处理状态", padding="10")
        self.status_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        
        self.status_text = tk.Text(self.status_frame, width=60, height=10, font=self.font, wrap=tk.WORD)
        self.status_text.pack(fill=tk.BOTH, expand=True)
        self.status_scrollbar = ttk.Scrollbar(self.status_text, command=self.status_text.yview)
        self.status_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.status_text.config(yscrollcommand=self.status_scrollbar.set)
        
        # 按钮区域
        self.button_frame = ttk.Frame(self.main_frame)
        self.button_frame.pack(fill=tk.X, pady=5)
        
        ttk.Button(self.button_frame, text="开始处理", command=self.start_process, width=20).pack(side=tk.LEFT, padx=5)
        ttk.Button(self.button_frame, text="退出", command=self.root.quit, width=20).pack(side=tk.RIGHT, padx=5)
        
        # 重定向日志到文本框
        self.setup_logger()
    
    def setup_logger(self):
        """
        设置日志重定向到文本框
        """
        class TextHandler(logging.Handler):
            def __init__(self, text_widget):
                logging.Handler.__init__(self)
                self.text_widget = text_widget
            
            def emit(self, record):
                msg = self.format(record)
                def append():
                    self.text_widget.insert(tk.END, msg + "\n")
                    self.text_widget.see(tk.END)
                self.text_widget.after(0, append)
        
        # 创建文本处理器
        text_handler = TextHandler(self.status_text)
        text_handler.setLevel(logging.INFO)
        formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
        text_handler.setFormatter(formatter)
        
        # 获取根日志器并添加处理器
        root_logger = logging.getLogger()
        root_logger.addHandler(text_handler)
    
    def browse_watermark(self):
        """
        浏览水印图片
        """
        file_path = filedialog.askopenfilename(
            title="选择水印图片",
            filetypes=[("PNG图片", "*.png"), ("JPG图片", "*.jpg"), ("所有文件", "*.*")]
        )
        if file_path:
            self.watermark_path_var.set(file_path)
    
    def browse_output(self):
        """
        浏览输出文件夹
        """
        dir_path = filedialog.askdirectory(
            title="选择输出文件夹"
        )
        if dir_path:
            self.output_dir_var.set(dir_path)
    
    def start_process(self):
        """
        开始处理
        """
        # 获取系列代号（支持多个，用空格隔开）
        set_codes_str = self.set_code_var.get().strip().upper()
        if not set_codes_str:
            messagebox.showerror("错误", "系列代号不能为空")
            return
        
        # 分割多个系列代号
        set_codes = [code for code in set_codes_str.split() if code]
        if not set_codes:
            messagebox.showerror("错误", "系列代号不能为空")
            return
        
        # 获取选中的罕贵度
        selected_rarities = []
        for rarity, var in self.rarity_vars.items():
            if var.get():
                selected_rarities.append(rarity)
        
        if not selected_rarities:
            messagebox.showerror("错误", "至少选择一种罕贵度")
            return
        
        # 获取选中的语言
        selected_languages = []
        for language, var in self.language_vars.items():
            if var.get():
                selected_languages.append(language)
        
        if not selected_languages:
            messagebox.showerror("错误", "至少选择一种语言")
            return
        
        # 获取水印图片路径
        watermark_path = self.watermark_path_var.get()
        if not os.path.exists(watermark_path):
            messagebox.showwarning("警告", "水印图片未找到，闪卡将不添加闪膜效果")
        
        # 获取输出目录
        output_dir = self.output_dir_var.get()
        if not os.path.exists(output_dir):
            messagebox.showerror("错误", "输出文件夹不存在")
            return
        
        # 清空状态文本
        self.status_text.delete(1.0, tk.END)
        
        # 获取仅生成Excel模式
        excel_only = self.excel_only_var.get()
        
        # 显示配置信息
        logger.info("=== 开始处理 ===")
        logger.info(f"系列代号: {', '.join(set_codes)}")
        logger.info(f"选择的罕贵度: {', '.join(selected_rarities)}")
        logger.info(f"水印图片路径: {watermark_path}")
        logger.info(f"输出目录: {output_dir}")
        logger.info(f"仅生成Excel: {excel_only}")
        
        # 获取卡牌编号范围
        card_num_start = self.card_num_start_var.get().strip()
        card_num_end = self.card_num_end_var.get().strip()
        card_number_range = None
        if card_num_start and card_num_end:
            try:
                card_number_range = (int(card_num_start), int(card_num_end))
                logger.info(f"卡牌编号范围: {card_num_start}-{card_num_end}")
            except ValueError:
                messagebox.showerror("错误", "卡牌编号必须是数字")
                start_button.config(state=tk.NORMAL)
                return
        elif card_num_start or card_num_end:
            messagebox.showerror("错误", "请填写完整的卡牌编号范围（起始和结束）")
            start_button.config(state=tk.NORMAL)
            return
        
        # 解析额外编号（支持精确格式 MH3_67 MH2_492，也支持纯编号 50 自动归到所有当前系列）
        extra_numbers = {}  # {set_code_upper: {number, ...}}
        extra_raw = self.extra_numbers_var.get().strip()
        if extra_raw:
            tokens = re.split(r"[\s,;，；、]+", extra_raw)
            for tok in tokens:
                tok = tok.strip().upper()
                if not tok:
                    continue
                if "_" in tok:
                    # 精确格式：MH3_67 / MH2_492 / MH3_381Z
                    parts = tok.split("_", 1)
                    sc = parts[0]
                    num_tok = parts[1]
                    num_set = set()
                    num_set.add(num_tok)
                    num_part = MTGCardProcessor._parse_collector_number(num_tok)
                    if num_part is not None:
                        num_set.add(num_part)
                    extra_numbers.setdefault(sc, set()).update(num_set)
                else:
                    # 纯编号（无下划线）：归到所有当前处理的系列
                    num_set = set()
                    num_set.add(tok)
                    num_part = MTGCardProcessor._parse_collector_number(tok)
                    if num_part is not None:
                        num_set.add(num_part)
                    for sc in set_codes:
                        extra_numbers.setdefault(sc, set()).update(num_set)
            if extra_numbers:
                summary = ", ".join(f"{k}: {sorted(v, key=str)}" for k, v in sorted(extra_numbers.items()))
                logger.info(f"额外指定编号: {summary}")
        
        logger.info("================")
        
        # 禁用开始按钮，防止重复点击
        start_button = self.button_frame.winfo_children()[0]
        start_button.config(state=tk.DISABLED)
        
        # 定义后台处理函数
        def process_in_background():
            # 处理每个系列
            all_success = True
            for set_code in set_codes:
                logger.info(f"\n开始处理系列: {set_code}")
                logger.info("-" * 50)
                
                # 创建处理器实例
                processor = MTGCardProcessor(
                    set_code=set_code,
                    rarities=selected_rarities,
                    watermark_path=watermark_path,
                    output_dir=output_dir,
                    languages=selected_languages,
                    excel_only=excel_only,
                    card_number_range=card_number_range,
                    extra_numbers=extra_numbers
                )
                
                # 执行处理
                try:
                    success = processor.run()
                    if not success:
                        all_success = False
                except Exception as e:
                    logger.error(f"处理系列 {set_code} 时发生错误: {e}")
                    all_success = False
            
            # 处理完成后启用按钮并显示结果
            def show_result():
                start_button.config(state=tk.NORMAL)
                if all_success:
                    messagebox.showinfo("成功", f"所有系列处理完成！")
                else:
                    messagebox.showwarning("警告", "部分系列处理失败，请查看日志了解详情")
            
            # 在主线程中执行UI操作
            self.root.after(0, show_result)
        
        # 启动后台线程
        thread = threading.Thread(target=process_in_background)
        thread.daemon = True
        thread.start()

if __name__ == "__main__":
    # 创建主窗口
    root = tk.Tk()
    
    # 创建GUI实例
    app = MTGCardProcessorGUI(root)
    
    # 运行主循环
    root.mainloop()
