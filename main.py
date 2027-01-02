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
import shutil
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

# 语言 / SKU 槽位输出顺序：简中 → 英文 → 日文 → 非瑞文（缺失语言自动跳过）
LANGUAGE_ORDER = ("SC", "EN", "JA", "PH")


def _order_languages(langs):
    """按 简中、英文、日文、非瑞文 的顺序排列语言列表（缺失语言自动跳过）"""
    order = {code: idx for idx, code in enumerate(LANGUAGE_ORDER)}
    return sorted(langs or [], key=lambda code: order.get(code, len(LANGUAGE_ORDER)))


# Scryfall 语言印刷缓存：{(系列代号, 语言): set(卡片编号) 或 None(未知)}
# 语言使用 Scryfall 代码：ja=日文、zhs=简中
_SCRYFALL_LANG_SET_CACHE = {}
_SCRYFALL_SESSION = None


def _get_scryfall_session():
    """带重试的 Scryfall 会话"""
    global _SCRYFALL_SESSION
    if _SCRYFALL_SESSION is None:
        session = requests.Session()
        session.headers.update({"User-Agent": "MTGCardTool/1.0"})
        retries = Retry(total=3, backoff_factor=1, status_forcelist=[429, 500, 502, 503, 504])
        session.mount('https://', HTTPAdapter(max_retries=retries))
        _SCRYFALL_SESSION = session
    return _SCRYFALL_SESSION


def _scryfall_set_exists(set_code):
    """判断 Scryfall 是否收录该系列（用于区分"无日文"与"系列不认识"）"""
    import urllib.parse
    url = "https://api.scryfall.com/cards/search?q=set%3A{}&unique=prints&page=1".format(
        urllib.parse.quote(str(set_code).lower())
    )
    try:
        response = _get_scryfall_session().get(url, timeout=30)
        if response.status_code == 200:
            return True
        if response.status_code == 404:
            return False
    except Exception as e:
        logger.warning(f"Scryfall 系列查询失败（{set_code}）：{e}")
    return None


def _scryfall_language_numbers(set_code, lang):
    """
    批量获取某系列所有指定语言印刷的卡片编号
    :param lang: Scryfall 语言代码（ja=日文、zhs=简中，也支持 en 等）
    :return: set(编号) / set()=该系列确认无该语言印刷 / None=查询失败或系列未知（调用方保持原有规则）
    """
    import urllib.parse
    import time
    key = (str(set_code).upper(), str(lang).lower())
    if key in _SCRYFALL_LANG_SET_CACHE:
        return _SCRYFALL_LANG_SET_CACHE[key]

    lang_code = str(lang).lower()
    numbers = set()
    page = 1
    while page <= 20:
        url = "https://api.scryfall.com/cards/search?q=set%3A{}+lang%3A{}&unique=prints&page={}".format(
            urllib.parse.quote(str(set_code).lower()), urllib.parse.quote(lang_code), page
        )
        try:
            response = _get_scryfall_session().get(url, timeout=30)
        except Exception as e:
            logger.warning(f"Scryfall {lang_code} 查询失败（{set_code}）：{e}")
            _SCRYFALL_LANG_SET_CACHE[key] = None
            return None

        if response.status_code == 404:
            if page == 1:
                # 无结果：确认系列本身是否被 Scryfall 收录
                exists = _scryfall_set_exists(set_code)
                result = set() if exists is True else None
                _SCRYFALL_LANG_SET_CACHE[key] = result
                return result
            break
        if response.status_code != 200:
            logger.warning(f"Scryfall {lang_code} 查询异常（{set_code}）：HTTP {response.status_code}")
            _SCRYFALL_LANG_SET_CACHE[key] = None
            return None

        payload = response.json()
        for card in payload.get("data", []):
            numbers.add(str(card.get("collector_number", "")).lower())
        if not payload.get("has_more"):
            break
        page += 1
        time.sleep(0.2)

    _SCRYFALL_LANG_SET_CACHE[key] = numbers
    return numbers


def _scryfall_japanese_numbers(set_code):
    """兼容旧调用：获取某系列所有日文印刷的卡片编号"""
    return _scryfall_language_numbers(set_code, "ja")


def _parse_extra_endpoint(token, set_codes_upper):
    """
    解析额外编号端点，返回 (系列代号或 None, 数字, 后缀小写) 或 None
    支持：纯数字/带后缀（50、381Z）、SET_NUM（MH3_67）、前缀编号（CMM1，优先匹配当前系列代号）
    """
    ep = str(token).strip().upper()
    if not ep:
        return None
    # 纯数字（可带字母后缀，如 50 / 381Z）
    m = re.fullmatch(r"(\d+)([A-Z]*)", ep)
    if m:
        return None, int(m.group(1)), m.group(2).lower()
    # 下划线格式：SET_NUM
    if "_" in ep:
        sc, num_tok = ep.split("_", 1)
        m = re.fullmatch(r"(\d+)([A-Z]*)", num_tok)
        if sc and m:
            return sc, int(m.group(1)), m.group(2).lower()
        return None
    # 无下划线前缀格式：优先匹配当前系列代号（按长度降序，兼容 MH3 这类带数字的代号）
    for sc in sorted(set_codes_upper or [], key=len, reverse=True):
        if ep.startswith(sc) and len(ep) > len(sc):
            m = re.fullmatch(r"(\d+)([A-Z]*)", ep[len(sc):])
            if m:
                return sc, int(m.group(1)), m.group(2).lower()
    # 兜底：纯字母前缀 + 数字（如 CMM1）
    m = re.fullmatch(r"([A-Z]+)(\d+)([A-Z]*)", ep)
    if m:
        return m.group(1), int(m.group(2)), m.group(3).lower()
    return None


def parse_extra_numbers_input(raw_text, set_codes):
    """
    解析「额外编号」输入，返回 {系列代号(UPPER): set(编号字符串/int)}
    支持写法：
    - 精确格式：MH3_67 / MH2_492 / MH3_381Z
    - 纯编号：50（自动归属当前所有系列）
    - 前缀编号：CMM5（前缀匹配当前系列代号时归属该系列）
    - 范围：CMM1~CMM60（= CMM1, CMM2, ... CMM60 共 60 个）；CMM_1~CMM_60 亦可；
            纯数字范围 1~60 归属当前所有系列；~ 两侧可有空格
    """
    extra_numbers = {}
    if not raw_text or not raw_text.strip():
        return extra_numbers
    set_codes_upper = [str(sc).upper() for sc in (set_codes or []) if sc]

    # 允许 ~ 两侧有空格
    normalized = re.sub(r"\s*[~～]\s*", "~", raw_text.strip())
    tokens = [t.strip() for t in re.split(r"[\s,;，；、]+", normalized) if t.strip()]

    def add_to_set(sc, values):
        extra_numbers.setdefault(str(sc).upper(), set()).update(values)

    for raw_tok in tokens:
        tok = raw_tok.upper()
        if "~" in tok:
            parts = tok.split("~")
            if len(parts) != 2:
                logger.warning(f"额外编号范围格式无效，已跳过: {raw_tok}")
                continue
            start = _parse_extra_endpoint(parts[0], set_codes_upper)
            end = _parse_extra_endpoint(parts[1], set_codes_upper)
            if start is None or end is None:
                logger.warning(f"额外编号范围格式无效，已跳过: {raw_tok}")
                continue
            sc1, n1, suf1 = start
            sc2, n2, suf2 = end
            if sc1 and sc2 and sc1 != sc2:
                logger.warning(f"额外编号范围两端系列代号不一致，已跳过: {raw_tok}")
                continue
            if suf1 != suf2:
                logger.warning(f"额外编号范围两端后缀不一致，已跳过: {raw_tok}")
                continue
            if n1 > n2:
                logger.warning(f"额外编号范围起始大于结束，已跳过: {raw_tok}")
                continue
            if n2 - n1 > 100000:
                logger.warning(f"额外编号范围过大，已跳过: {raw_tok}")
                continue
            sc = sc1 or sc2
            targets = [sc] if sc else set_codes_upper
            suffix = suf1
            values = set()
            for n in range(n1, n2 + 1):
                if suffix:
                    # 带后缀范围只匹配带后缀编号（避免误匹配同数字的无后缀卡）
                    values.add(f"{n}{suffix}")
                else:
                    values.add(str(n))
                    values.add(n)
            for target in targets:
                add_to_set(target, values)
            continue

        parsed = _parse_extra_endpoint(tok, set_codes_upper)
        if parsed is not None:
            sc, num, suffix = parsed
            values = {str(num), num}
            if suffix:
                values.add(f"{num}{suffix}")
            if sc:
                add_to_set(sc, values)
            else:
                for target in set_codes_upper:
                    add_to_set(target, values)
        else:
            # 兼容旧逻辑：无法解析的 token 按原样字符串处理
            if "_" in tok:
                sc, num_tok = tok.split("_", 1)
                values = {num_tok.lower()}
                m = re.search(r"\d+", num_tok)
                if m:
                    values.add(int(m.group()))
                add_to_set(sc, values)
            else:
                values = {tok.lower()}
                m = re.search(r"\d+", tok)
                if m:
                    values.add(int(m.group()))
                for target in set_codes_upper:
                    add_to_set(target, values)

    return extra_numbers


class MTGCardProcessor:
    def __init__(self, set_code, rarities, watermark_path, output_dir, languages=None, excel_only=False, card_number_range=None, extra_numbers=None, mode="tianyin", split_batches=False, batch_size=35, process_all_numbers=False, compress_images=False):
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
        :param mode: 输出模式，"tianyin"=天音模式（默认，原模式），"qianniu"=千牛模式
        :param split_batches: 是否拆分（千牛模式下按 batch_size 个商品序号打包到一个文件夹）
        :param batch_size: 拆分时每个文件夹包含的商品序号数量，默认 35
        :param process_all_numbers: 是否处理所有编号（不按罕贵度过滤）
        :param compress_images: 是否压缩图片（转为 800×800 JPG，质量 80，约 100KB/张，清晰度几乎不变）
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
        self.mode = mode if mode in ("tianyin", "qianniu") else "tianyin"
        self.split_batches = split_batches
        self.batch_size = batch_size if isinstance(batch_size, int) and batch_size > 0 else self.DEFAULT_BATCH_SIZE
        self.process_all_numbers = process_all_numbers
        self.compress_images = bool(compress_images)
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
        
        # 勾选「处理所有编号」：不按罕贵度过滤
        if self.process_all_numbers:
            logger.info(f"已勾选处理所有编号，跳过罕贵度过滤，共 {len(cards)} 张卡牌")
            return list(cards)
        
        # 未勾选任何罕贵度：不处理任何编号（额外指定编号仍会在阶段2处理）
        if not self.rarities:
            logger.info("未勾选罕贵度且未勾选「处理所有编号」，阶段1不处理任何编号")
            return []
        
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
            elif 497 <= num <= 521:
                # 仅有闪牌
                if is_foil:
                    return "涟漪", "涟漪", series_name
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

        elif set_code_upper == "MH1":
            # MH1 系列（摩登新篇1）
            series_name = "摩登新篇1"
            if 250 <= num <= 254:
                return "大画 基本地", "大画", series_name
            else:
                # 其余编号样式名空、样式空（#255 仅有非闪牌，在 process_card 中强制过滤）
                return "", "", series_name

        elif set_code_upper == "BIG":
            # BIG 系列（满载而归）
            series_name = "满载而归"
            if 31 <= num <= 60:
                return "异画 宝库", "异画宝库", series_name
            elif 61 <= num <= 65:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "异画 宝库 浮雕", "异画宝库浮雕", series_name
                else:
                    return "", "", series_name
            elif 66 <= num <= 95:
                return "扩画", "扩画", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "PBIG":
            # PBIG 系列（满载而归 带标赠卡）
            series_name = "满载而归"
            if 1 <= num <= 30:
                # 平卡样式「标平」，闪卡样式「标」
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "PMH1":
            # PMH1 系列（摩登新篇1 带标赠卡）
            series_name = "摩登新篇1"
            if num == 1:
                # 平卡样式「标平」，闪卡样式「标」
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif num == 3:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "OTP":
            # OTP 系列（号外新闻）
            series_name = "号外新闻"
            if 1 <= num <= 65:
                return "异画", "异画", series_name
            elif 66 <= num <= 80:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "异画 质感", "异画质感", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "OTC":
            # OTC 系列（光雷驿镖客指挥官）
            series_name = "光雷驿镖客指挥官"
            if 41 <= num <= 76:
                # 仅有平卡（在 process_card 中强制过滤）
                return "扩画", "扩画", series_name
            else:
                # 其余编号样式名空、样式空（#9~342 仅有平卡）
                return "", "", series_name

        elif set_code_upper == "MPS":
            # MPS 系列（卡拉德许发明）
            series_name = "卡拉德许发明"
            if 1 <= num <= 54:
                # 闪卡三种样式（宝藏美印面闪/宝藏比印框闪/宝藏日印框闪）在 SKU 配置中区分
                return "宝藏", "宝藏", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "MP2":
            # MP2 系列（阿芒凯祝愿）
            series_name = "阿芒凯祝愿"
            if 1 <= num <= 54:
                return "宝藏", "宝藏", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "EXP":
            # EXP 系列（赞迪卡远探）
            series_name = "赞迪卡远探"
            if 1 <= num <= 45:
                return "宝藏", "宝藏", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "ZNE":
            # ZNE 系列（赞迪卡再起）
            series_name = "赞迪卡再起"
            if 1 <= num <= 30:
                # 样式名「Topper 宝藏」，样式为空
                return "Topper 宝藏", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "BRR":
            # BRR 系列（兄弟之战复古框重印牌）
            series_name = "兄弟之战复古框重印牌"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            # 64z~126z 图解老框编号（仅有闪牌、仅有英文）
            if cn_str.endswith('z') and 64 <= num <= 126:
                if is_foil:
                    return "图解 老框 编号", "编号", series_name
                else:
                    return "", "", series_name
            elif 1 <= num <= 63:
                return "老框", "老框", series_name
            elif 64 <= num <= 126:
                return "图解老框", "图解老框", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "BRC":
            # BRC 系列（兄弟之战指挥官）
            series_name = "兄弟之战指挥官"
            if (1 <= num <= 20) or (29 <= num <= 36) or (68 <= num <= 211):
                return "老框", "老框", series_name
            elif 39 <= num <= 40:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "老框 厚卡", "厚卡", series_name
                else:
                    return "", "", series_name
            elif 41 <= num <= 67:
                return "扩画", "扩画", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "BRO":
            # BRO 系列（兄弟之战）
            series_name = "兄弟之战"
            if 278 <= num <= 287:
                return "大画 基本地", "大画", series_name
            elif 293 <= num <= 300:
                return "异画", "异画", series_name
            elif 301 <= num <= 377:
                return "扩画", "扩画", series_name
            elif num == 378:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "盒闪 老框", "老框", series_name
                else:
                    return "", "", series_name
            elif num == 379:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "赠卡 老框", "老框", series_name
                else:
                    return "", "", series_name
            elif 380 <= num <= 384:
                return "特卡", "特卡", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "KTK":
            # KTK 系列（鞑契可汗）：所有编号样式名空、样式空
            return "", "", "鞑契可汗"

        elif set_code_upper == "STA":
            # STA 系列（斯翠海文）：闪卡第二样式（蚀刻）由 _get_foil_style_variants 展开
            series_name = "斯翠海文"
            if 1 <= num <= 63:
                return "秘典", "", series_name
            elif 64 <= num <= 126:
                if is_foil:
                    return "日文 异画 秘典", "异画秘典", series_name
                else:
                    return "日文 异画 秘典", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "STX":
            # STX 系列（斯翠海文）
            series_name = "斯翠海文"
            if 276 <= num <= 284:
                return "异画", "异画", series_name
            elif 285 <= num <= 376:
                return "扩画", "扩画", series_name
            elif num == 377:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "赠卡", "赠卡", series_name
                else:
                    return "", "", series_name
            elif 378 <= num <= 382:
                return "特卡", "特卡", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "LCI":
            # LCI 系列（依夏兰迷窟）
            series_name = "依夏兰迷窟"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            # 410a~410f 彩色霓虹异画（仅有闪牌、仅有英文）
            neon_styles = {
                "410a": ("彩色 异画 霓虹", "彩色异画"),
                "410b": ("黄色 异画 霓虹", "黄色异画"),
                "410c": ("蓝色 异画 霓虹", "蓝色异画"),
                "410d": ("紫色 异画 霓虹", "紫色异画"),
                "410e": ("红色 异画 霓虹", "红色异画"),
                "410f": ("绿色 异画 霓虹", "绿色异画"),
            }
            if 287 <= num <= 291:
                return "大画 基本地", "大画", series_name
            elif 292 <= num <= 352:
                return "异画", "异画", series_name
            elif 353 <= num <= 392:
                return "扩画", "扩画", series_name
            elif num == 403:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "盒闪 扩画", "扩画", series_name
                else:
                    return "", "", series_name
            elif num == 404:
                # 仅有闪牌、仅有英文
                if is_foil:
                    return "肥包", "肥包", series_name
                else:
                    return "", "", series_name
            elif 405 <= num <= 409:
                return "特卡", "特卡", series_name
            elif cn_str in neon_styles:
                # 仅有闪牌、仅有英文
                if is_foil:
                    style_name, style_type = neon_styles[cn_str]
                    return style_name, style_type, series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "PSTX":
            # PSTX 系列（斯翠海文 推广卡）
            series_name = "斯翠海文"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "PBRO":
            # PBRO 系列（兄弟之战 推广卡）
            series_name = "兄弟之战"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "PONE":
            # PONE 系列（万界归一 推广卡）
            series_name = "万界归一"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」；仅有英文
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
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

        elif set_code_upper == "REX":
            # REX 系列（侏罗纪世界）
            series_name = "侏罗纪世界"
            if 21 <= num <= 25:
                return "大画 双面 基本地", "大画", series_name
            elif num == 26:
                return "异画", "异画", series_name
            elif 27 <= num <= 45:
                # 仅有闪牌、仅有英文（process_card 强制 _Fonly，语言见 _get_explicit_languages）
                if is_foil:
                    return "徽章", "徽章", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "LCC":
            # LCC 系列（依夏兰迷窟指挥官）
            series_name = "依夏兰迷窟指挥官"
            if 17 <= num <= 20:
                return "异画", "异画", series_name
            elif 21 <= num <= 68:
                return "扩画", "扩画", series_name
            elif 101 <= num <= 120:
                return "Topper 异画", "异画", series_name
            elif 121 <= num <= 124:
                # 仅有闪牌、仅有英文（process_card 强制 _Fonly，语言见 _get_explicit_languages）
                if is_foil:
                    return "厚卡 蚀刻", "厚卡", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号（含 69~100、125~370 仅平卡）样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "PLCI":
            # PLCI 系列（依夏兰迷窟 推广卡）
            series_name = "依夏兰迷窟"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」；仅有英文
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌、只有英文+简中（process_card 强制仅闪）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                # 其余编号样式名空、样式空
                return "", "", series_name

        elif set_code_upper == "ONE":
            # ONE 系列（万界归一）
            series_name = "万界归一"
            if 262 <= num <= 266:
                return "大画 基本地", "大画", series_name
            elif 267 <= num <= 271:
                return "非瑞文 大画 基本地", "大画", series_name
            elif 277 <= num <= 281:
                return "特卡", "特卡", series_name
            elif 282 <= num <= 283:
                return "肥包", "肥包", series_name
            elif num == 284:
                return "盒闪 扩画", "扩画", series_name
            elif 285 <= num <= 324:
                return "脓水 异画", "异画", series_name
            elif 325 <= num <= 414:
                if 330 <= num <= 344 or 370 <= num <= 374:
                    return "异画", "异画", series_name
                elif 345 <= num <= 364:
                    return "异画 烁油 浮油", "异画浮油", series_name
                elif 365 <= num <= 369:
                    return "基本地 烁油 浮油", "浮油", series_name
                elif (375 <= num <= 403) or (409 <= num <= 413):
                    return "扩画", "扩画", series_name
                else:
                    return "", "", series_name
            elif num == 415:
                return "伊藤润二 异画", "异画", series_name
            elif num == 416:
                return "概念 异画", "概念异画", series_name
            elif 417 <= num <= 479:
                if num in (418, 429, 443, 453, 466, 472):
                    return "完化", "完化", series_name
                elif num == 419:
                    return "伊藤润二 完化 异画", "完化异画", series_name
                elif num == 420:
                    return "脓水 完化 异画", "完化异画", series_name
                elif num == 421:
                    return "概念 完化 异画", "完化异画", series_name
                else:
                    return "完化 异画", "完化", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "ONC":
            # ONC 系列（万界归一指挥官）
            series_name = "万界归一指挥官"
            if 29 <= num <= 30:
                # 仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "厚卡 蚀刻", "厚卡", series_name
                else:
                    return "", "", series_name
            elif 31 <= num <= 58:
                return "扩画", "扩画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "SPM":
            # SPM 系列（漫威蜘蛛侠）
            series_name = "漫威蜘蛛侠"
            if 189 <= num <= 193:
                return "基本地 大画", "大画", series_name
            elif 199 <= num <= 207:
                return "连画 场景 异画", "场景异画", series_name
            elif 208 <= num <= 217:
                return "蛛丝 异画", "蛛丝异画", series_name
            elif 218 <= num <= 231:
                return "异画", "异画", series_name
            elif 232 <= num <= 234:
                return "漫画 异画", "漫画", series_name
            elif 235 <= num <= 241:
                return "变装 异画", "变装", series_name
            elif num == 242:
                return "宝石 异画", "宝石异画", series_name
            elif num == 243:
                return "手套 异画", "手套异画", series_name
            elif 244 <= num <= 283:
                return "扩画", "扩画", series_name
            elif num == 284:
                return "盒闪 扩画", "扩画盒", series_name
            elif 285 <= num <= 286:
                return "肥包", "肥包", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "SPE":
            # SPE 系列（漫威蜘蛛侠）
            series_name = "漫威蜘蛛侠"
            if 21 <= num <= 26:
                return "连画 场景 异画", "场景异画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PSPM":
            # PSPM 系列（漫威蜘蛛侠 推广卡）
            series_name = "漫威蜘蛛侠"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str == "14s":
                # 异画 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "异画 现开 纪念", "异画纪念", series_name
                else:
                    return "", "", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PMH2":
            # PMH2 系列（摩登新篇2 推广卡）
            series_name = "摩登新篇2"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "RVR":
            # RVR 系列（拉尼卡重制）
            series_name = "拉尼卡重制"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('z') and num is not None and 302 <= num <= 415:
                # 编号 老框：仅有英文、仅有闪牌（process_card 强制 _Fonly）
                if is_foil:
                    return "编号 老框", "编号老框", series_name
                else:
                    return "", "", series_name
            elif 292 <= num <= 301:
                return "异画", "异画", series_name
            elif 416 <= num <= 445:
                return "二次元 异画", "异画", series_name
            elif 302 <= num <= 467:
                return "老框", "老框", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "TDM":
            # TDM 系列（鞑契 龙岚录）
            series_name = "鞑契 龙岚录"
            if 287 <= num <= 291:
                return "基本地 龙眼地 大画", "大画", series_name
            elif 292 <= num <= 326:
                return "巨龙 异画", "异画", series_name
            elif 377 <= num <= 398:
                return "异画", "异画", series_name
            elif 327 <= num <= 378:
                return "部落 异画", "异画", series_name
            elif 399 <= num <= 408:
                return "灵火 异画", "灵火异画", series_name
            elif 409 <= num <= 418:
                return "灵火 光晕 异画", "灵火光晕异画", series_name
            elif num == 419:
                return "编号 老框", "编号老框", series_name
            elif 420 <= num <= 424:
                return "特卡", "特卡", series_name
            elif num == 425:
                return "肥包", "肥包", series_name
            elif num == 426:
                return "盒闪 扩画", "扩画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PTDM":
            # PTDM 系列（鞑契 龙岚录 推广卡）
            series_name = "鞑契 龙岚录"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」；仅有英文
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "TDC":
            # TDC 系列（鞑契 龙岚录指挥官）
            series_name = "鞑契 龙岚录指挥官"
            if 51 <= num <= 90:
                return "扩画", "扩画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "CMM":
            # CMM 系列（指挥官大师）
            series_name = "指挥官大师"
            if 437 <= num <= 451:
                return "基本地 老框", "老框", series_name
            elif 452 <= num <= 621:
                return "蚀刻", "蚀刻", series_name
            elif 622 <= num <= 667:
                return "异画", "异画", series_name
            elif 668 <= num <= 703:
                return "档案 异画", "异画", series_name
            elif 744 <= num <= 778:
                return "扩画", "扩画", series_name
            elif 779 <= num <= 782:
                return "蚀刻 厚卡", "厚卡蚀刻", series_name
            elif 1057 <= num <= 1066:
                return "异画 质感", "异画质感", series_name
            elif num == 1067:
                return "赠卡 异画", "异画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "ECL":
            # ECL 系列（洛温 暗影笼罩）
            series_name = "洛温 暗影笼罩"
            if 284 <= num <= 351:
                return "异画", "异画", series_name
            elif num == 352:
                return "编号 异画", "编号异画", series_name
            elif 353 <= num <= 381:
                return "扩画", "扩画", series_name
            elif 382 <= num <= 391:
                return "和风 异画", "和风异画", series_name
            elif 392 <= num <= 401:
                return "和风 异画 破碎", "和风异画破碎", series_name
            elif 402 <= num <= 406:
                return "特卡", "特卡", series_name
            elif num == 407:
                return "肥包 赠卡", "肥包", series_name
            elif num == 408:
                return "盒闪 扩画", "扩画盒", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "ECC":
            # ECC 系列（洛温 暗影笼罩指挥官）
            series_name = "洛温 暗影笼罩指挥官"
            if 25 <= num <= 44:
                return "扩画", "扩画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PECL":
            # PECL 系列（洛温 暗影笼罩 推广卡）
            series_name = "洛温 暗影笼罩"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」；仅有英文
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "TMT":
            # TMT 系列（忍者神龟）
            series_name = "忍者神龟"
            if 191 <= num <= 195:
                return "基本地 大画", "大画", series_name
            elif 196 <= num <= 214:
                return "场景 连画 异画", "场景异画", series_name
            elif 215 <= num <= 222:
                return "剪影 异画", "异画", series_name
            elif 253 <= num <= 257:
                return "披萨 基本地 大画", "大画", series_name
            elif 258 <= num <= 280:
                return "扩画", "扩画", series_name
            elif 281 <= num <= 290:
                return "和风 二次元 异画", "和风异画", series_name
            elif 291 <= num <= 300:
                return "和风 二次元 异画 破碎", "和风异画破碎", series_name
            elif 301 <= num <= 304:
                return "签名 异画", "签名异画", series_name
            elif 305 <= num <= 309:
                return "基本地 大画 潮涌", "大画潮涌", series_name
            elif 310 <= num <= 314:
                return "披萨 基本地 大画 潮涌", "大画潮涌", series_name
            elif num == 320:
                return "肥包", "肥包", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "TMC":
            # TMC 系列（忍者神龟指挥官）
            series_name = "忍者神龟指挥官"
            if 7 <= num <= 82:
                # 仅闪牌有「潮涌」样式，平卡样式空
                if is_foil:
                    return "潮涌", "潮涌", series_name
                else:
                    return "", "", series_name
            elif 83 <= num <= 97:
                return "像素 异画", "像素异画", series_name
            elif 98 <= num <= 130:
                return "TEAM-UP", "", series_name
            elif 131 <= num <= 136:
                return "披萨 异画", "异画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "CLB":
            # CLB 系列（争战博德之门）
            series_name = "争战博德之门"
            if 362 <= num <= 374:
                return "异画", "异画", series_name
            elif 375 <= num <= 450:
                return "羊皮纸 异画", "异画", series_name
            elif 471 <= num <= 552:
                return "蚀刻", "蚀刻", series_name
            elif 553 <= num <= 645:
                return "扩画", "扩画", series_name
            elif 931 <= num <= 934:
                return "厚卡 蚀刻", "厚卡蚀刻", series_name
            elif num == 935:
                return "肥包", "肥包", series_name
            elif num == 936:
                return "盒闪 扩画", "扩画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PCLB":
            # PCLB 系列（争战博德之门 推广卡）
            series_name = "争战博德之门"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('p'):
                # 带标赠卡：平卡「标平」，闪卡「标」
                if is_foil:
                    return "带标 赠卡", "标", series_name
                else:
                    return "带标 赠卡", "标平", series_name
            elif cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "FIN":
            # FIN 系列（最终幻想）
            series_name = "最终幻想"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            # 551 及带字母后缀的特别版本（按完整编号精确匹配，551e 不在规则内 → 空样式）
            fin_551_styles = {
                "551": ("黑色", "黑色异画"),
                "551a": ("黄色", "黄色异画"),
                "551b": ("粉色", "粉色异画"),
                "551c": ("蓝色", "蓝色异画"),
                "551d": ("绿色", "绿色异画"),
                "551f": ("金色 编号", "金色编号"),
            }
            if cn_str in fin_551_styles:
                style_name, style_type = fin_551_styles[cn_str]
                return style_name, style_type, series_name
            if 294 <= num <= 309:
                return "大画 基本地", "大画", series_name
            elif 310 <= num <= 314:
                return "异画", "异画", series_name
            elif 315 <= num <= 373 or num in (406, 577):
                return "异画", "异画", series_name
            elif 374 <= num <= 405:
                return "角色 异画", "异画", series_name
            elif 421 <= num <= 518:
                return "扩画", "扩画", series_name
            elif 519 <= num <= 550:
                return "潮涌 异画", "潮涌 异画", series_name
            elif 552 <= num <= 563:
                return "新手包", "", series_name
            elif 564 <= num <= 571:
                return "异画 陆行鸟 肥包", "肥包异画", series_name
            elif 572 <= num <= 576:
                return "大画 潮涌 基本地", "大画潮涌", series_name
            elif 578 <= num <= 585:
                return "潮涌", "潮涌", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "FIC":
            # FIC 系列（最终幻想指挥官）
            series_name = "最终幻想指挥官"
            if (9 <= num <= 100) or (229 <= num <= 441) or (484 <= num <= 486):
                # 仅闪牌有「潮涌」样式，平卡样式空
                if is_foil:
                    return "潮涌", "潮涌", series_name
                else:
                    return "", "", series_name
            elif 101 <= num <= 193:
                return "扩画", "扩画", series_name
            elif 194 <= num <= 208:
                return "异画", "异画", series_name
            elif 209 <= num <= 216:
                return "潮涌 异画", "潮涌异画", series_name
            elif 220 <= num <= 227:
                return "潮涌", "潮涌", series_name
            elif num == 228:
                return "盒闪 扩画", "扩画", series_name
            elif 442 <= num <= 465:
                return "场景 连画", "场景", series_name
            elif 466 <= num <= 477:
                return "异画 陆行鸟 肥包", "肥包异画", series_name
            elif 478 <= num <= 482:
                return "大画 陆行鸟 肥包", "肥包大画", series_name
            elif num == 483:
                return "异画 陆行鸟 肥包", "肥包异画", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "FCA":
            # FCA 系列（最终幻想）
            series_name = "最终幻想"
            if 1 <= num <= 64:
                return "异画", "", series_name
            else:
                return "", "", series_name

        elif set_code_upper == "PFIN":
            # PFIN 系列（最终幻想 推广卡）
            series_name = "最终幻想"
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                # 现开纪念：仅有闪牌（在 process_card 中强制过滤）
                if is_foil:
                    return "现开 纪念", "纪念", series_name
                else:
                    return "", "", series_name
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
            
            if self.compress_images:
                # 图片压缩：转为 800x800 JPG（质量 80），体积约 100KB/张，清晰度几乎不变
                filepath = os.path.join(self.set_output_dir, f"{filename}.jpg")
                if image.mode == 'RGBA':
                    rgb_image = Image.new('RGB', image.size, (255, 255, 255))
                    rgb_image.paste(image, mask=image.split()[-1])
                else:
                    rgb_image = image.convert('RGB')
                rgb_image.save(filepath, 'JPEG', quality=80, optimize=True)
            else:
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

    @staticmethod
    def _parse_tianyin_record_skus(record):
        """
        从一条天音模式记录中解析商品序号与各 SKU 信息（供千牛模式转换使用）
        :return: (商品序号, [ {color, price, stock, image}, ... ])，SKU 顺序与记录中一致
        """
        merchant_code = record[8] or ""
        custom_attr = record[35] or ""
        image_str = record[15] or ""
        sku_str = record[26] or ""
        sku_map_str = record[27] or ""

        # 槽位 → 颜色分类（取自自定义属性值 1627207:-1001:MH3英文美印闪）
        slot_color = {}
        for entry in custom_attr.split(';'):
            entry = entry.strip()
            if not entry:
                continue
            parts = entry.split(':', 2)
            if len(parts) == 3:
                slot_color[parts[1].lstrip('-')] = parts[2]

        # 槽位 → 图片名（取自图片字段 name:2:0:1627207:-1001）
        slot_image = {}
        main_image = ""
        for entry in image_str.split('|;'):
            entry = entry.strip()
            if not entry:
                continue
            parts = entry.split(':')
            if len(parts) == 5:
                slot_image[parts[4].lstrip('-')] = parts[0]
            elif len(parts) == 4:
                main_image = parts[0]

        # skuMap：sku编号 → 槽位
        sku_id_slot = {sid: slot for sid, slot in re.findall(r'(\d+):"1627207:-(\d+);"', sku_map_str)}

        skus = []
        is_foil = False
        for entry in sku_str.split(';'):
            entry = entry.strip()
            if not entry:
                continue
            # sku 格式：价格:数量::sku编号
            parts = entry.split(':')
            if len(parts) < 4:
                continue
            price, stock, sku_id = parts[0], parts[1], parts[3]
            slot = sku_id_slot.get(sku_id, "")
            color = slot_color.get(slot, "")
            if color.endswith("闪"):
                is_foil = True
            skus.append({
                "color": color,
                "price": price,
                "stock": stock,
                "image": slot_image.get(slot, main_image),
            })

        # 商品序号：【系列代号】_【卡片编号】_【闪后缀 N/F】
        product_no = f"{merchant_code}_{'F' if is_foil else 'N'}"
        return product_no, skus

    @staticmethod
    def _to_number(value):
        """字符串转数字，失败返回 None"""
        try:
            return float(value)
        except (TypeError, ValueError):
            return None

    def _calc_one_price(self, skus):
        """
        计算一口价：取有库存 SKU 中的最低价格；全部无库存时取所有 SKU 的最低价
        """
        in_stock = [s for s in skus if (self._to_number(s.get("stock")) or 0) > 0]
        pool = in_stock if in_stock else skus
        prices = [p for p in (self._to_number(s.get("price")) for s in pool) if p is not None]
        if not prices:
            return ""
        low = min(prices)
        return str(int(low)) if low == int(low) else str(low)

    # 同一卡片编号存在多种样式时，按样式名追加商品编号后缀（如 MH2 #381~441 的蚀刻样式）
    STYLE_PRODUCT_SUFFIXES = {"蚀刻": "_Etched"}

    @classmethod
    def _style_product_suffix(cls, skus):
        """
        根据 SKU 颜色分类判断样式，返回商品编号样式后缀（无匹配返回空串）
        """
        for sku in skus:
            color = sku.get("color", "")
            for style_text, suffix in cls.STYLE_PRODUCT_SUFFIXES.items():
                if style_text in color:
                    return suffix
        return ""

    def _build_qianniu_data(self):
        """
        由天音模式记录构建千牛模式数据
        :return: (rows, groups) rows=表格行列表, groups=OrderedDict{商品序号: {"base": 记录, "skus": [...]}}
        """
        from collections import OrderedDict
        # 先按基础商品序号分组，判断同一序号是否存在多条记录（即同一编号多种样式）
        entries_by_base = OrderedDict()
        for record in self.excel_data:
            product_no, skus = self._parse_tianyin_record_skus(record)
            entries_by_base.setdefault(product_no, []).append((record, skus))

        groups = OrderedDict()
        for base_no, entries in entries_by_base.items():
            for record, skus in entries:
                product_no = base_no
                if len(entries) > 1:
                    # 多条记录共用同一编号：按样式名追加后缀区分商品编号
                    product_no += self._style_product_suffix(skus)
                if product_no not in groups:
                    groups[product_no] = {"base": record, "skus": []}
                groups[product_no]["skus"].extend(skus)

        rows = []
        for product_no, info in groups.items():
            base = info["base"]
            one_price = self._calc_one_price(info["skus"])
            for sku in info["skus"]:
                rows.append([
                    product_no,                                       # 商品编号
                    "潮玩模玩/动漫娱乐周边/三坑娃圈>>收藏卡牌/卡片",      # 类目
                    base[0],                                          # 宝贝标题
                    "",                                               # 导购标题
                    "品牌:威世智; 货号:万智牌; 出售状态:在售; 是否可定制:不可定制; 是否限量:常规发售; 适用年龄:12岁以上",  # 商品属性
                    base[8],                                          # 商家编码
                    one_price,                                        # 一口价
                    "",                                               # 销售属性-商品规格
                    sku["color"],                                     # 销售属性-颜色分类
                    "",                                               # 销售属性-套装类型
                    sku["price"],                                     # 价格
                    sku["stock"],                                     # 数量
                    "",                                               # SKU商家编码
                    "",                                               # SKU参数
                ])
        return rows, groups

    def _write_qianniu_excel(self, rows, filename, target_dir=None):
        """
        将千牛模式数据写入 Excel
        :param target_dir: 输出目录，默认系列输出目录（拆分时传批次文件夹）
        """
        headers = [
            "商品编号", "类目", "宝贝标题", "导购标题", "商品属性", "商家编码", "一口价",
            "销售属性-商品规格", "销售属性-颜色分类", "销售属性-套装类型",
            "价格", "数量", "SKU商家编码", "SKU参数"
        ]
        wb = Workbook()
        ws = wb.active
        ws.title = "千牛商品"
        for col, header in enumerate(headers, 1):
            ws.cell(row=1, column=col, value=header)
        for row_idx, row in enumerate(rows, 2):
            for col_idx, value in enumerate(row, 1):
                ws.cell(row=row_idx, column=col_idx, value=value)
        out_dir = target_dir if target_dir else self.set_output_dir
        os.makedirs(out_dir, exist_ok=True)
        excel_path = os.path.join(out_dir, filename)
        wb.save(excel_path)
        logger.info(f"千牛模式Excel表格已生成: {excel_path}")
        return excel_path

    # 千牛模式每个商品序号下的固定子文件夹
    QIANNIU_SUB_DIRS = ["3比4主图", "SKU搜索主图", "白底图", "详情图", "销售属性图", "主图"]

    # 拆分模式下每个文件夹包含的商品序号数量（默认值，可由界面自定义）
    DEFAULT_BATCH_SIZE = 35

    def _build_qianniu_folders(self, groups, target_dir=None):
        """
        为每个商品序号建立固定文件夹结构，并填充详情图、销售属性图与主图
        :param target_dir: 商品文件夹的父目录，默认系列输出目录（拆分时传批次文件夹）
        """
        parent_dir = target_dir if target_dir else self.set_output_dir
        # 详情图固定图片（项目根目录，兼容打包环境）
        detail_src = os.path.join(APP_DIR, "详情图_01.jpg")
        if not os.path.exists(detail_src):
            detail_src = os.path.join(RESOURCE_DIR, "详情图_01.jpg")

        for product_no, info in groups.items():
            base_dir = os.path.join(parent_dir, product_no)
            for sub in self.QIANNIU_SUB_DIRS:
                os.makedirs(os.path.join(base_dir, sub), exist_ok=True)

            # 详情图：固定图片
            if os.path.exists(detail_src):
                shutil.copy2(detail_src, os.path.join(base_dir, "详情图", os.path.basename(detail_src)))
            else:
                logger.warning("未找到详情图固定图片 详情图_01.jpg，跳过复制")

            # 销售属性图：每个 SKU 一张，命名为 销售属性图_序号_颜色分类
            img_ext = ".jpg" if self.compress_images else ".png"
            for idx, sku in enumerate(info["skus"], 1):
                image_name = sku.get("image", "")
                src = os.path.join(self.set_output_dir, f"{image_name}{img_ext}") if image_name else ""
                if src and os.path.exists(src):
                    target = f"销售属性图_{idx:02d}_{self.clean_filename(sku['color'])}{img_ext}"
                    shutil.copy2(src, os.path.join(base_dir, "销售属性图", target))
                else:
                    logger.warning(f"{product_no} 第 {idx} 个SKU缺少卡图（{image_name or '无图片名'}），跳过复制")

            # 主图：第一个 SKU 使用的图片
            if info["skus"]:
                first_image = info["skus"][0].get("image", "")
                src = os.path.join(self.set_output_dir, f"{first_image}{img_ext}") if first_image else ""
                if src and os.path.exists(src):
                    shutil.copy2(src, os.path.join(base_dir, "主图", f"主图_01{img_ext}"))
                else:
                    logger.warning(f"{product_no} 主图缺失（{first_image or '无图片名'}），跳过复制")

            logger.info(f"千牛模式文件夹已生成: {base_dir}")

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

            # 千牛模式：转换表格并生成商品文件夹结构
            if self.mode == "qianniu":
                rows, groups = self._build_qianniu_data()
                if not rows:
                    logger.warning("千牛模式无数据可导出")
                    return False

                if self.split_batches:
                    # 拆分：每 batch_size 个商品序号打包到 {SET}{n} 文件夹，并附该批次文档
                    from collections import OrderedDict
                    group_items = list(groups.items())
                    for start in range(0, len(group_items), self.batch_size):
                        batch_no = start // self.batch_size + 1
                        batch_name = f"{self.set_code}{batch_no}"
                        batch_dir = os.path.join(self.set_output_dir, batch_name)
                        batch_groups = OrderedDict(group_items[start:start + self.batch_size])
                        self._build_qianniu_folders(batch_groups, target_dir=batch_dir)
                        batch_rows = [row for row in rows if row[0] in batch_groups]
                        self._write_qianniu_excel(batch_rows, f"{batch_name}.xlsx", target_dir=batch_dir)
                        logger.info(f"拆分批次 {batch_name}: {len(batch_groups)} 个商品，{len(batch_rows)} 条SKU记录")
                else:
                    self._build_qianniu_folders(groups)

                self._write_qianniu_excel(rows, f"{self.set_code}_cards_千牛.xlsx")
                logger.info(f"千牛模式导出完成：{len(groups)} 个商品，{len(rows)} 条SKU记录")
                return True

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
    def _get_explicit_languages(set_code, collector_number, is_foil=None):
        """
        系列刻意指定的语言（硬性覆盖，直接返回，不参与 Scryfall 默认检测）
        返回 None 表示没有显式语言规则，由 _get_languages 按 Scryfall 数据判断
        """
        set_code_upper = set_code.upper() if set_code else ""
        cn_str = str(collector_number).lower() if collector_number is not None else ""
        num = MTGCardProcessor._parse_collector_number(collector_number)

        if set_code_upper == "PMH3":
            # p 带标赠卡仅英文；s 现开纪念 英文+简中
            if cn_str.endswith('p'):
                return ["EN"]
            if cn_str.endswith('s'):
                return ["EN", "SC"]
        elif set_code_upper == "MH3":
            # #497~521 涟漪：只有英文/日文；其余按默认规则
            if num is not None and 497 <= num <= 521:
                return ["EN", "JA"]
        elif set_code_upper == "PBIG":
            return ["EN"]
        elif set_code_upper == "MPS":
            return ["EN"]
        elif set_code_upper == "MP2":
            return ["EN"]
        elif set_code_upper == "EXP":
            return ["EN"]
        elif set_code_upper == "OTP" and num is not None and 66 <= num <= 80:
            return ["EN"]
        elif set_code_upper == "ZNE" and is_foil:
            # 闪卡无简中
            return ["EN", "JA"]
        elif set_code_upper == "BRR" and cn_str.endswith('z') and num is not None and 64 <= num <= 126:
            return ["EN"]
        elif set_code_upper == "BRC" and num in (39, 40):
            return ["EN", "JA"]
        elif set_code_upper == "LCI":
            # #404、#410a~410f 仅有英文
            if cn_str == "404" or cn_str in ("410a", "410b", "410c", "410d", "410e", "410f"):
                return ["EN"]
            # LCI 默认有简中/英文/日文（#292~352、#353~392 同为三语）
            return ["EN", "JA", "SC"]
        elif set_code_upper == "REX" and num is not None and 27 <= num <= 45:
            return ["EN"]
        elif set_code_upper == "LCC":
            # #1~8：非闪 简中/英文/日文；闪卡 英文/日文
            if num is not None and 1 <= num <= 8:
                return ["EN", "JA"] if is_foil else ["EN", "JA", "SC"]
            # #9~16、#17~20、#21~68：有简中/英文/日文
            if num is not None and (9 <= num <= 16 or 17 <= num <= 20 or 21 <= num <= 68):
                return ["EN", "JA", "SC"]
            if num is not None and 121 <= num <= 124:
                return ["EN"]
            if num is not None and (69 <= num <= 100 or 125 <= num <= 370):
                return ["EN", "JA"]
        elif set_code_upper == "ONE":
            # #267~271、#325~329、#365~369、#414、#418/#429/#443/#453/#466/#472：语言只有非瑞文（PH）
            if num is not None and (267 <= num <= 271 or 365 <= num <= 369):
                return ["PH"]
            # #277~281 特卡：有简中/英文/日文
            if num is not None and 277 <= num <= 281:
                return ["EN", "JA", "SC"]
            # #282~283 肥包、#284 盒闪扩画：只有英文
            if num is not None and 282 <= num <= 284:
                return ["EN"]
            # #345~364：只有英文
            if num is not None and 345 <= num <= 364:
                return ["EN"]
            if num is not None and (325 <= num <= 329 or num == 414):
                return ["PH"]
            if num is not None and num in (418, 429, 443, 453, 466, 472):
                return ["PH"]
            # ONE 默认有简中/英文/日文
            return ["EN", "JA", "SC"]
        elif set_code_upper == "ONC":
            # #1~4、#21~28、#31~58 有简中/英文/日文；其余默认只有英文/日文
            if num is not None and (1 <= num <= 4 or 21 <= num <= 28 or 31 <= num <= 58):
                return ["EN", "JA", "SC"]
            return ["EN", "JA"]
        elif set_code_upper == "SPM":
            # #232~243、#285~286 只有英文；其余默认只有英文/日文
            if num is not None and (232 <= num <= 243 or 285 <= num <= 286):
                return ["EN"]
            return ["EN", "JA"]
        elif set_code_upper == "SPE":
            # SPE 默认只有英文
            return ["EN"]
        elif set_code_upper == "PSPM":
            # PSPM 默认只有英文
            return ["EN"]
        elif set_code_upper == "PMH2":
            # PMH2 默认只有简中+英文（p/s 结尾相同）
            return ["EN", "SC"]
        elif set_code_upper == "RVR":
            # #302z~415z 只有英文；其余默认简中/英文/日文
            if cn_str.endswith('z') and num is not None and 302 <= num <= 415:
                return ["EN"]
            return ["EN", "JA", "SC"]
        elif set_code_upper == "TDM":
            # #419、#425~426 只有英文；其余默认英文/日文（含 #409~418）
            if num is not None and (num == 419 or num in (425, 426)):
                return ["EN"]
            return ["EN", "JA"]
        elif set_code_upper == "PTDM":
            # PTDM 默认只有英文
            return ["EN"]
        elif set_code_upper == "TDC":
            # TDC 默认只有英文/日文
            return ["EN", "JA"]
        elif set_code_upper == "CMM":
            # #704~743、#779~782、#800~1056 只有英文/日文；其余默认简中/英文/日文
            if num is not None and ((704 <= num <= 743) or (779 <= num <= 782) or (800 <= num <= 1056)):
                return ["EN", "JA"]
            return ["EN", "JA", "SC"]
        elif set_code_upper == "ECL":
            # #402~408 只有英文；其余默认英文/日文
            if num is not None and 402 <= num <= 408:
                return ["EN"]
            return ["EN", "JA"]
        elif set_code_upper == "ECC":
            # ECC 默认只有英文/日文
            return ["EN", "JA"]
        elif set_code_upper == "PECL":
            # PECL 默认只有英文
            return ["EN"]
        elif set_code_upper == "TMT":
            # #301~314、#320 只有英文；其余默认英文/日文
            if num is not None and ((301 <= num <= 314) or num == 320):
                return ["EN"]
            return ["EN", "JA"]
        elif set_code_upper == "TMC":
            # #98~136 只有英文；其余默认英文/日文
            if num is not None and 98 <= num <= 136:
                return ["EN"]
            return ["EN", "JA"]
        elif set_code_upper == "CLB":
            # #553~645 只有英文/日文；#935 只有英文；其余默认简中/英文/日文
            if num is not None and 553 <= num <= 645:
                return ["EN", "JA"]
            if num is not None and num == 935:
                return ["EN"]
            return ["EN", "JA", "SC"]
        elif set_code_upper == "PCLB":
            # PCLB 默认只有简中+英文
            return ["EN", "SC"]
        elif set_code_upper == "FIN":
            # #551 只有日文；#551a~551d/#551f、#564~571 只有英文；
            # #421~518 仅闪牌只有英文（平卡英文/日文）；其余默认英文/日文
            if cn_str in ("551a", "551b", "551c", "551d", "551f"):
                return ["EN"]
            if cn_str == "551":
                return ["JA"]
            if num is not None and 564 <= num <= 571:
                return ["EN"]
            if num is not None and 421 <= num <= 518 and is_foil:
                return ["EN"]
            return ["EN", "JA"]
        elif set_code_upper == "FIC":
            # FIC 默认只有英文/日文
            return ["EN", "JA"]
        elif set_code_upper == "FCA":
            # FCA 默认只有英文/日文
            return ["EN", "JA"]
        elif set_code_upper == "PFIN":
            # PFIN 默认只有英文
            return ["EN"]
        elif set_code_upper == "PLCI":
            if cn_str.endswith('p'):
                return ["EN", "SC"]
            if cn_str.endswith('s'):
                return ["EN", "SC"]
        elif set_code_upper == "PSTX":
            if cn_str.endswith('p'):
                return ["EN"]
            if cn_str.endswith('s'):
                return ["EN", "SC"]
        elif set_code_upper == "PBRO":
            if cn_str.endswith('p'):
                return ["EN"]
            if cn_str.endswith('s'):
                return ["EN", "SC"]
        elif set_code_upper == "PONE":
            # p 结尾、s 结尾：简中+英文
            if cn_str.endswith('p'):
                return ["EN", "SC"]
            if cn_str.endswith('s'):
                return ["EN", "SC"]
        elif set_code_upper == "STA" and num is not None and 64 <= num <= 126:
            return ["JA"]
        elif set_code_upper == "STX" and num == 377:
            return ["EN"]
        elif set_code_upper == "H1R":
            return ["EN"]

        return None

    @staticmethod
    def _get_languages(set_code, collector_number, card_detail=None, is_foil=None):
        """
        返回该系列/卡片支持的语言代码列表
        1. 显式语言规则（_get_explicit_languages）优先，直接生效
        2. 默认按 Scryfall 数据判断该编号实际存在的语言印刷：
           英文（基准）+ 日文（lang:ja 列表包含该编号）+ 简中（lang:zhs 列表包含该编号）
        3. Scryfall 查询失败/系列未收录时回退到系列默认规则（_get_languages_base + zhs_language）
        4. 最终输出顺序统一为：简中 → 英文 → 日文（缺失语言自动跳过）
        """
        explicit = MTGCardProcessor._get_explicit_languages(set_code, collector_number, is_foil)
        if explicit is not None:
            return _order_languages(explicit)

        base = MTGCardProcessor._get_languages_base(set_code, collector_number, card_detail, is_foil)
        cn_str = str(collector_number).lower() if collector_number is not None else ""

        # 英文：基准语言
        langs = ["EN"] if "EN" in base else []

        # 日文：按 Scryfall 是否存在日文印刷判断
        ja_numbers = _scryfall_language_numbers(set_code, "ja")
        if ja_numbers is None:
            include_ja = "JA" in base
        else:
            include_ja = cn_str in ja_numbers
        if include_ja:
            langs.append("JA")

        # 简中：按 Scryfall 是否存在简中印刷判断；查询失败时回退 zhs_language
        zhs_numbers = _scryfall_language_numbers(set_code, "zhs")
        if zhs_numbers is None:
            if card_detail is not None:
                zhs_lang = card_detail.get('zhs_language') if isinstance(card_detail, dict) else None
                include_sc = bool(zhs_lang)
            else:
                include_sc = "SC" in base
        else:
            include_sc = cn_str in zhs_numbers
        if include_sc:
            langs.append("SC")

        return _order_languages(langs)

    @staticmethod
    def _get_languages_base(set_code, collector_number, card_detail=None, is_foil=None):
        """
        系列默认语言列表（软规则：仅在 Scryfall 查询失败/系列未收录时作为回退）
        刻意强调的语言限制/补充见 _get_explicit_languages
        :param card_detail: mtgch 返回的卡牌详情 JSON，回退时用于判断该卡有无官方简中（zhs_language）
        :return: list of str，如 ["EN", "JA"] 或 ["EN", "JA", "SC"]
        """
        set_code_upper = set_code.upper() if set_code else ""

        # 有简中版本的系列（回退默认）
        sc_series = {
            "MH3", "H2R", "M3C", "MH2", "MH1", "BIG", "PMH1", "OTP", "OTC",
            "BRO", "BRC", "BRR", "ZNE", "LCC", "PLCI", "STX",
        }
        if set_code_upper in sc_series:
            langs = ["EN", "JA", "SC"]
        else:
            # LCI / STA / PSTX / PBRO / 未收录系列等：英文 + 日文
            langs = ["EN", "JA"]

        # 回退：根据 card_detail 判断该卡实际有无官方简中
        # 官方简中判断标准：card_detail 中 zhs_language 存在且非空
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
        if set_code_upper == "BIG":
            return False
        if set_code_upper == "PBIG":
            return False
        if set_code_upper == "PMH1":
            return False
        if set_code_upper == "OTP":
            return False
        if set_code_upper == "OTC":
            return False
        if set_code_upper == "ZNE":
            return False
        if set_code_upper == "PBRO":
            return False
        if set_code_upper == "PSTX":
            return False
        if set_code_upper == "PONE":
            return False
        if set_code_upper == "KTK":
            return False
        if set_code_upper == "REX":
            return False
        if set_code_upper == "LCC":
            # LCC 默认不区分美印日印；#9~16 闪卡例外：区分
            if is_foil and collector_number is not None:
                num = MTGCardProcessor._parse_collector_number(collector_number)
                if num is not None and 9 <= num <= 16:
                    return True
            return False
        if set_code_upper == "ONC":
            # ONC 默认不区分美印日印；#1~4、#21~28 闪卡例外：区分
            if is_foil and collector_number is not None:
                num = MTGCardProcessor._parse_collector_number(collector_number)
                if num is not None and (1 <= num <= 4 or 21 <= num <= 28):
                    return True
            return False
        if set_code_upper == "SPM" and is_foil and collector_number is not None:
            # #232~286 闪卡不区分美印日印；其余默认区分
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and 232 <= num <= 286:
                return False
        if set_code_upper == "SPE":
            return False
        if set_code_upper == "PSPM":
            return False
        if set_code_upper == "PMH2":
            return False
        if set_code_upper == "RVR":
            return False
        if set_code_upper == "TDM" and is_foil and collector_number is not None:
            # #287~291、#399~426 闪卡不区分美印日印；其余默认区分
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and ((287 <= num <= 291) or (399 <= num <= 426)):
                return False
        if set_code_upper == "PTDM":
            return False
        if set_code_upper == "TDC":
            return False
        if set_code_upper == "CMM" and is_foil and collector_number is not None:
            # #452~621、#704~782、#800~1067 闪卡不区分美印日印；其余默认区分
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and ((452 <= num <= 621) or (704 <= num <= 782) or (800 <= num <= 1067)):
                return False
        if set_code_upper == "ECL" and is_foil and collector_number is not None:
            # #353~408 闪卡不区分美印日印；其余默认区分
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and 353 <= num <= 408:
                return False
        if set_code_upper == "ECC":
            return False
        if set_code_upper == "PECL":
            return False
        if set_code_upper == "TMT":
            return False
        if set_code_upper == "TMC":
            return False
        if set_code_upper == "CLB":
            return False
        if set_code_upper == "PCLB":
            return False
        if set_code_upper == "FIN" and is_foil and collector_number is not None:
            # #421~550、#551 系列、#564~576、#578~585、#232 闪卡不区分美印日印
            cn_str = str(collector_number).lower()
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if cn_str in ("551", "551a", "551b", "551c", "551d", "551f"):
                return False
            if num is not None and (
                (421 <= num <= 550) or (564 <= num <= 576) or (578 <= num <= 585)
            ):
                return False
        if set_code_upper == "FIC":
            return False
        if set_code_upper == "FCA":
            return False
        if set_code_upper == "PFIN":
            return False
        if set_code_upper == "ONE" and is_foil and collector_number is not None:
            # #277~284 / #345~369 / #375~403 / #409~413 / #417~479 闪卡不区分美印日印
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and (
                (277 <= num <= 284) or (345 <= num <= 369)
                or (375 <= num <= 403) or (409 <= num <= 413) or (417 <= num <= 479)
            ):
                return False
        if set_code_upper == "PLCI":
            return False
        if set_code_upper == "STX" and is_foil and collector_number is not None:
            # #285~376 扩画 / #377 赠卡 / #378~382 特卡 闪卡不区分美印日印
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and ((285 <= num <= 376) or num == 377 or (378 <= num <= 382)):
                return False
        if set_code_upper == "LCI" and is_foil and collector_number is not None:
            # #353~392 扩画 / #403 / #404 / #405~409 / #410a~410f 闪卡不区分美印日印
            cn_str = str(collector_number).lower()
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if cn_str in ("410a", "410b", "410c", "410d", "410e", "410f"):
                return False
            if num is not None and (
                (353 <= num <= 392) or num == 403 or num == 404 or (405 <= num <= 409)
            ):
                return False
        if set_code_upper == "BRR" and is_foil and collector_number is not None:
            # 64z~126z 图解老框编号闪卡不区分美印日印
            cn_str = str(collector_number).lower()
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if cn_str.endswith('z') and num is not None and 64 <= num <= 126:
                return False
        if set_code_upper == "BRO" and is_foil and collector_number is not None:
            # #301~377 扩画 / #378 盒闪老框 / #379 赠卡老框 闪卡不区分美印日印
            num = MTGCardProcessor._parse_collector_number(collector_number)
            if num is not None and ((301 <= num <= 377) or num == 378 or num == 379):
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
        return {"EN": "英文", "JA": "日文", "SC": "简中", "PH": "非瑞文"}.get(code, "")

    def _get_foil_style_variants(self, set_code, collector_number):
        """
        返回该编号闪卡的所有样式变体列表
        返回 list of tuple: (style_name, style_type, series_name, distinguish_override)
          - distinguish_override: None=用默认值, True=强制区分美印日印, False=强制不区分
        大部分系列只返回 1 个变体，仅 MH2 #262~303 与 #381~441 闪卡返回 2 个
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

        # STA #1~63 闪卡有两种样式：秘典（区分） + 秘典 蚀刻（不区分）
        if set_code_upper == "STA" and num is not None and 1 <= num <= 63:
            return [
                ("秘典", "", series_name, None),              # 默认区分
                ("秘典 蚀刻", "蚀刻", series_name, False),     # 强制不区分
            ]

        # STA #64~126 闪卡有两种样式：日文 异画 秘典（区分） + 蚀刻（不区分）
        if set_code_upper == "STA" and num is not None and 64 <= num <= 126:
            return [
                ("日文 异画 秘典", "异画秘典", series_name, None),  # 默认区分
                ("蚀刻", "蚀刻", series_name, False),             # 强制不区分
            ]

        # MH2 #262~303 闪卡有两种样式：无样式（区分） + 蚀刻（不区分）
        if set_code_upper == "MH2" and num is not None and 262 <= num <= 303:
            return [
                ("", "", series_name, None),              # 无样式，默认区分（MH2 默认 True）
                ("蚀刻", "蚀刻", series_name, False),      # 强制不区分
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
        languages = MTGCardProcessor._get_languages(set_code, collector_number, card_detail, is_foil)
        distinguish = MTGCardProcessor._distinguishes_foil_print(set_code, collector_number, is_foil)

        # MPS 特殊规则：英文闪卡三种印刷，分别对应独立槽位与样式
        if (set_code or "").upper() == "MPS" and is_foil:
            return [
                {"slot": 1001, "lang_label": "英文", "foil_suffix": "", "style_type": "宝藏美印面闪"},
                {"slot": 1002, "lang_label": "英文", "foil_suffix": "", "style_type": "宝藏比印框闪"},
                {"slot": 1003, "lang_label": "英文", "foil_suffix": "", "style_type": "宝藏日印框闪"},
            ]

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
                # 每语言占 2 个槽位，EN=1001/1002, JA=1003/1004, SC=1005/1006, PH=1007/1008
                en_offset = {"EN": 0, "JA": 2, "SC": 4, "PH": 6}.get(lang, 0)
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
            # 槽位按语言固定：英文1001、日文1002、简中1003、非瑞文1004，缺失语言跳过
            slot_base = 1000
            lang_offsets = {"EN": 1, "JA": 2, "SC": 3, "PH": 4}
            for lang in languages:
                configs.append({
                    "slot": slot_base + lang_offsets.get(lang, len(configs) + 1),
                    "lang_label": MTGCardProcessor._lang_label(lang),
                    "foil_suffix": "闪" if is_foil else "",
                })

        return configs

    @staticmethod
    def _truncate_title_gbk(title, max_bytes=60):
        """
        宝贝标题超过 max_bytes 个 GBK 字节时，在 max_bytes 处截断
        GBK 编码：汉字/中文标点占 2 字节，ASCII 字符占 1 字节
        只保留完整字符（不截出半个汉字），截断后字节数 <= max_bytes
        """
        if not title:
            return title
        encoding = 'gbk'
        try:
            title.encode('gbk')
        except UnicodeEncodeError:
            # GBK 无法表示的字符（生僻字/表情等）退回 GB18030（GBK 的超集）
            encoding = 'gb18030'
        if len(title.encode(encoding)) <= max_bytes:
            return title
        result = []
        total = 0
        for ch in title:
            ch_bytes = len(ch.encode(encoding))
            if total + ch_bytes > max_bytes:
                break
            result.append(ch)
            total += ch_bytes
        return "".join(result)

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
        # 区分美印日印的闪卡需在样式名后插入"日印"
        parts = ["【恺】万智牌", card_name]
        if style_name:
            parts.append(style_name)
        if has_foil_suffix and distinguish_foil_print:
            parts.append("日印")
        if has_foil_suffix:
            parts.append("闪")
        parts.extend([str(collector_number), set_code])
        if series_name:
            parts.append(series_name)
        baby_title = " ".join(parts)
        # 标题超过 60 个 GBK 字节时，在 60 字节处截断（只保留完整字符）
        truncated_title = self._truncate_title_gbk(baby_title)
        if truncated_title != baby_title:
            logger.info(f"宝贝标题超过60字节已截断: {baby_title} -> {truncated_title}")
            baby_title = truncated_title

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
        # MPS 等系列的样式按槽位不同（cfg 中带 style_type）
        custom_attr_parts = []
        for cfg in sku_configs:
            cfg_style = cfg.get("style_type", style_type)
            custom_attr_parts.append(
                f"1627207:-{cfg['slot']}:{set_code}{cfg['lang_label']}{cfg_style}{cfg['foil_suffix']};"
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
                or (497 <= num <= 521)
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

        # MH1 特殊规则：#255 仅有非闪牌
        if set_code.upper() == "MH1":
            num = self._parse_collector_number(collector_number)
            if num == 255:
                if suffix == '_re':
                    logger.info("MH1 255 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                    suffix = '_NFonly'
                elif suffix == '_Fonly':
                    logger.warning("MH1 255 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                    return False

        # BRC 特殊规则：#39~40 仅有闪牌
        if set_code.upper() == "BRC":
            num = self._parse_collector_number(collector_number)
            if num in (39, 40):
                if suffix == '_re':
                    logger.info(f"BRC {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"BRC {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # STX 特殊规则：#377 仅有闪牌
        if set_code.upper() == "STX":
            num = self._parse_collector_number(collector_number)
            if num == 377:
                if suffix == '_re':
                    logger.info("STX 377 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning("STX 377 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # LCI 特殊规则：#403 / #404 / #410a~410f 仅有闪牌
        if set_code.upper() == "LCI":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            num = self._parse_collector_number(collector_number)
            neon = cn_str in ("410a", "410b", "410c", "410d", "410e", "410f")
            if num in (403, 404) or neon:
                if suffix == '_re':
                    logger.info(f"LCI {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"LCI {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # REX 特殊规则：#27~45 仅有闪牌（且仅有英文，见 _get_explicit_languages）
        if set_code.upper() == "REX":
            num = self._parse_collector_number(collector_number)
            if num is not None and 27 <= num <= 45:
                if suffix == '_re':
                    logger.info(f"REX {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"REX {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # LCC 特殊规则：#69~100、#125~370 仅有非闪牌；#121~124 仅有闪牌
        if set_code.upper() == "LCC":
            num = self._parse_collector_number(collector_number)
            if num is not None and (69 <= num <= 100 or 125 <= num <= 370):
                if suffix == '_re':
                    logger.info(f"LCC {num} 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                    suffix = '_NFonly'
                elif suffix == '_Fonly':
                    logger.warning(f"LCC {num} 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                    return False
            elif num is not None and 121 <= num <= 124:
                if suffix == '_re':
                    logger.info(f"LCC {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"LCC {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # ONE 特殊规则：#282~284、#345~369、#417~479 仅有闪牌
        if set_code.upper() == "ONE":
            num = self._parse_collector_number(collector_number)
            if num is not None and (282 <= num <= 284 or 345 <= num <= 369 or 417 <= num <= 479):
                if suffix == '_re':
                    logger.info(f"ONE {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"ONE {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # ONC 特殊规则：#29~30 仅有闪牌
        if set_code.upper() == "ONC":
            num = self._parse_collector_number(collector_number)
            if num in (29, 30):
                if suffix == '_re':
                    logger.info(f"ONC {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"ONC {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PLCI 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PLCI":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PLCI {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PLCI {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PSTX 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PSTX":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PSTX {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PSTX {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PBRO 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PBRO":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PBRO {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PBRO {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PONE 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PONE":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PONE {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PONE {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PSPM 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PSPM":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PSPM {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PSPM {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PMH2 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PMH2":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PMH2 {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PMH2 {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # RVR 特殊规则：#302z~415z 仅有闪牌
        if set_code.upper() == "RVR":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            num = self._parse_collector_number(collector_number)
            if cn_str.endswith('z') and num is not None and 302 <= num <= 415:
                if suffix == '_re':
                    logger.info(f"RVR {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"RVR {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PTDM 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PTDM":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PTDM {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PTDM {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PCLB 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PCLB":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PCLB {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PCLB {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PFIN 特殊规则：s 结尾（现开纪念）仅有闪牌
        if set_code.upper() == "PFIN":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            if cn_str.endswith('s'):
                if suffix == '_re':
                    logger.info(f"PFIN {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"PFIN {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # BRO 特殊规则：#378 / #379 仅有闪牌
        if set_code.upper() == "BRO":
            num = self._parse_collector_number(collector_number)
            if num in (378, 379):
                if suffix == '_re':
                    logger.info(f"BRO {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"BRO {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # BRR 特殊规则：#64z~126z 仅有闪牌
        if set_code.upper() == "BRR":
            cn_str = str(collector_number).lower() if collector_number is not None else ""
            num = self._parse_collector_number(collector_number)
            if cn_str.endswith('z') and num is not None and 64 <= num <= 126:
                if suffix == '_re':
                    logger.info(f"BRR {collector_number} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"BRR {collector_number} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # OTC 特殊规则：#9~342 仅有非闪牌
        if set_code.upper() == "OTC":
            num = self._parse_collector_number(collector_number)
            if num is not None and 9 <= num <= 342:
                if suffix == '_re':
                    logger.info(f"OTC {num} 号卡仅保留非闪卡，由 _re 转换为 _NFonly 处理")
                    suffix = '_NFonly'
                elif suffix == '_Fonly':
                    logger.warning(f"OTC {num} 号卡仅非闪卡，但当前卡牌只有闪卡版本，跳过处理")
                    return False

        # OTP 特殊规则：#66~80 仅有闪牌
        if set_code.upper() == "OTP":
            num = self._parse_collector_number(collector_number)
            if num is not None and 66 <= num <= 80:
                if suffix == '_re':
                    logger.info(f"OTP {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"OTP {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # PMH1 特殊规则：#3 仅有闪牌
        if set_code.upper() == "PMH1":
            num = self._parse_collector_number(collector_number)
            if num is not None and num == 3:
                if suffix == '_re':
                    logger.info("PMH1 3 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning("PMH1 3 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
                    return False

        # BIG 特殊规则：#61~65 仅有闪牌
        if set_code.upper() == "BIG":
            num = self._parse_collector_number(collector_number)
            if num is not None and 61 <= num <= 65:
                if suffix == '_re':
                    logger.info(f"BIG {num} 号卡仅保留闪卡，由 _re 转换为 _Fonly 处理")
                    suffix = '_Fonly'
                elif suffix == '_NFonly':
                    logger.warning(f"BIG {num} 号卡仅闪卡，但当前卡牌只有平卡版本，跳过处理")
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
            # 闪卡样式变体展开（MH2 #262~303 / #381~441 闪卡有两种样式）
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
            # 闪卡样式变体展开（MH2 #262~303 / #381~441 闪卡有两种样式）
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
    COLORS = {
        "bg": "#eef2f7",
        "card": "#ffffff",
        "border": "#dbe2ea",
        "text": "#0f172a",
        "muted": "#64748b",
        "primary": "#4f46e5",
        "primary_hover": "#4338ca",
        "primary_active": "#3730a3",
        "header": "#1e1b4b",
        "header_sub": "#c7d2fe",
        "console_bg": "#0f172a",
        "console_fg": "#e2e8f0",
        "console_muted": "#64748b",
    }

    def __init__(self, root):
        self.root = root
        self.root.title("万智牌卡图下载与处理程序")
        self.root.configure(bg=self.COLORS["bg"])
        self.font_family = self._pick_font_family()
        self._setup_styles()
        self._center_window(780, 800)
        self.root.minsize(700, 680)

        self._build_header()

        # 主内容区
        self.main_frame = tk.Frame(self.root, bg=self.COLORS["bg"])
        self.main_frame.pack(fill=tk.BOTH, expand=True, padx=22, pady=(10, 0))

        self._build_basic_section()
        self._build_advanced_section()
        self._build_status_section()
        self._build_footer()

        # 重定向日志到文本框
        self.setup_logger()

    # ---------------- 样式与布局工具 ----------------
    def _pick_font_family(self):
        try:
            import tkinter.font as tkfont
            available = set(tkfont.families(self.root))
        except Exception:
            available = set()
        for name in ("Microsoft YaHei UI", "Microsoft YaHei", "SimHei"):
            if name in available:
                return name
        return "SimHei"

    def _center_window(self, width, height):
        screen_w = self.root.winfo_screenwidth()
        screen_h = self.root.winfo_screenheight()
        w = min(width, screen_w - 60)
        h = min(height, screen_h - 90)
        x = max(0, (screen_w - w) // 2)
        y = max(0, (screen_h - h) // 2 - 10)
        self.root.geometry("%dx%d+%d+%d" % (w, h, x, y))

    def _setup_styles(self):
        c = self.COLORS
        fam = self.font_family
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        # 复选框 / 单选框（白底卡片）
        for name in ("Card.TCheckbutton", "Card.TRadiobutton"):
            style.configure(name, background=c["card"], foreground=c["text"], font=(fam, 10),
                            focuscolor=c["card"], padding=2)
            style.map(name,
                      background=[("active", c["card"])],
                      indicatorcolor=[("selected", c["primary"]), ("!selected", "#ffffff")])

        # 输入框
        style.configure("Card.TEntry", fieldbackground="#ffffff", foreground=c["text"],
                        bordercolor=c["border"], lightcolor=c["border"], darkcolor=c["border"],
                        insertcolor=c["text"], padding=(8, 4))
        style.map("Card.TEntry",
                  bordercolor=[("focus", c["primary"])],
                  lightcolor=[("focus", c["primary"])],
                  darkcolor=[("focus", c["primary"])])

        # 主按钮
        style.configure("Accent.TButton", background=c["primary"], foreground="#ffffff",
                        font=(fam, 11, "bold"), borderwidth=0, focusthickness=0, padding=(26, 9))
        style.map("Accent.TButton",
                  background=[("disabled", "#a5b4fc"), ("pressed", c["primary_active"]), ("active", c["primary_hover"])],
                  foreground=[("disabled", "#eef2ff")])

        # 次要按钮（退出）
        style.configure("Ghost.TButton", background=c["card"], foreground=c["muted"], font=(fam, 10),
                        bordercolor=c["border"], lightcolor=c["card"], darkcolor=c["card"], padding=(20, 8))
        style.map("Ghost.TButton",
                  background=[("active", "#f1f5f9")],
                  foreground=[("active", c["text"])])

        # 浏览按钮
        style.configure("Link.TButton", background="#eef2ff", foreground=c["primary"], font=(fam, 9),
                        borderwidth=0, focusthickness=0, padding=(12, 6))
        style.map("Link.TButton",
                  background=[("active", "#e0e7ff")],
                  foreground=[("active", c["primary_hover"])])

        # 日志区滚动条
        style.configure("Console.Vertical.TScrollbar", gripcount=0,
                        background="#334155", darkcolor="#334155", lightcolor="#334155",
                        troughcolor=c["console_bg"], bordercolor=c["console_bg"], arrowcolor="#94a3b8")

    def _make_card(self, parent, title, expand=False):
        c = self.COLORS
        card = tk.Frame(parent, bg=c["card"], highlightbackground=c["border"], highlightthickness=1)
        card.pack(fill=tk.BOTH if expand else tk.X, expand=expand, pady=(0, 8))
        header = tk.Frame(card, bg=c["card"])
        header.pack(fill=tk.X, padx=18, pady=(8, 4))
        bar = tk.Frame(header, bg=c["primary"], width=4, height=16)
        bar.pack(side=tk.LEFT)
        bar.pack_propagate(False)
        tk.Label(header, text=title, bg=c["card"], fg=c["text"],
                 font=(self.font_family, 11, "bold")).pack(side=tk.LEFT, padx=(9, 0))
        body = tk.Frame(card, bg=c["card"])
        body.pack(fill=tk.BOTH, expand=True, padx=18, pady=(0, 8))
        return body

    def _form_label(self, parent, text):
        return tk.Label(parent, text=text, bg=self.COLORS["card"], fg=self.COLORS["text"],
                        font=(self.font_family, 10), anchor="w")

    def _hint_label(self, parent, text):
        return tk.Label(parent, text=text, bg=self.COLORS["card"], fg=self.COLORS["muted"],
                        font=(self.font_family, 9))

    # ---------------- 各区域构建 ----------------
    def _build_header(self):
        c = self.COLORS
        header = tk.Frame(self.root, bg=c["header"], height=72)
        header.pack(fill=tk.X)
        header.pack_propagate(False)
        tk.Label(header, text="万智牌卡图下载与处理程序", bg=c["header"], fg="#ffffff",
                 font=(self.font_family, 16, "bold")).pack(anchor="w", padx=26, pady=(11, 0))
        tk.Label(header, text="MTG Downloader  ·  卡图下载 / 淘宝（天音）与千牛上架表生成",
                 bg=c["header"], fg=c["header_sub"], font=(self.font_family, 9)).pack(anchor="w", padx=27, pady=(3, 0))

    def _build_basic_section(self):
        c = self.COLORS
        fam = self.font_family
        body = self._make_card(self.main_frame, "基本设置")
        body.grid_columnconfigure(1, weight=1)

        # 系列代号
        self._form_label(body, "系列代号").grid(row=0, column=0, sticky="w", pady=(0, 2))
        self.set_code_var = tk.StringVar()
        ttk.Entry(body, textvariable=self.set_code_var, font=(fam, 11), style="Card.TEntry").grid(
            row=0, column=1, sticky="ew", pady=(0, 3))
        self._hint_label(body, "多个系列用空格隔开，例如：MH3 ECL MOM").grid(
            row=1, column=1, sticky="w", pady=(0, 6))

        # 罕贵度
        self._form_label(body, "罕贵度").grid(row=2, column=0, sticky="w")
        self.rarity_frame = tk.Frame(body, bg=c["card"])
        self.rarity_frame.grid(row=2, column=1, sticky="w")
        self.rarity_vars = {}
        for rarity in ["秘稀", "金牌", "银牌", "铁牌"]:
            var = tk.BooleanVar(value=True)  # 默认全选
            self.rarity_vars[rarity] = var
            ttk.Checkbutton(self.rarity_frame, text=rarity, variable=var,
                            style="Card.TCheckbutton").pack(side=tk.LEFT, padx=(0, 14))
        tk.Frame(self.rarity_frame, bg=c["border"], width=1, height=18).pack(side=tk.LEFT, padx=(2, 14))
        # 处理所有编号（不按罕贵度过滤）
        self.all_numbers_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.rarity_frame, text="处理所有编号", variable=self.all_numbers_var,
                        style="Card.TCheckbutton").pack(side=tk.LEFT)
        self._hint_label(body, "罕贵度全不勾选且未勾选「处理所有编号」= 不处理任何编号，仅处理额外编号").grid(
            row=3, column=1, sticky="w", pady=(2, 6))

        # 语言选择
        self._form_label(body, "语言").grid(row=4, column=0, sticky="w")
        self.language_frame = tk.Frame(body, bg=c["card"])
        self.language_frame.grid(row=4, column=1, sticky="w")
        self.language_vars = {}
        for language in ["中文", "英文"]:
            var = tk.BooleanVar(value=True)  # 默认全选
            self.language_vars[language] = var
            ttk.Checkbutton(self.language_frame, text=language, variable=var,
                            style="Card.TCheckbutton").pack(side=tk.LEFT, padx=(0, 14))

    def _build_advanced_section(self):
        c = self.COLORS
        fam = self.font_family
        body = self._make_card(self.main_frame, "高级配置")
        body.grid_columnconfigure(1, weight=1)

        # 水印图片路径
        self._form_label(body, "水印图片").grid(row=0, column=0, sticky="w", pady=2)
        self.watermark_path_var = tk.StringVar(value=DEFAULT_WATERMARK)
        ttk.Entry(body, textvariable=self.watermark_path_var, font=(fam, 10), style="Card.TEntry").grid(
            row=0, column=1, sticky="ew", pady=2)
        ttk.Button(body, text="浏览…", command=self.browse_watermark, style="Link.TButton").grid(
            row=0, column=2, padx=(8, 0), pady=2)

        # 输出文件夹路径
        self._form_label(body, "输出文件夹").grid(row=1, column=0, sticky="w", pady=2)
        self.output_dir_var = tk.StringVar(value=APP_DIR)
        ttk.Entry(body, textvariable=self.output_dir_var, font=(fam, 10), style="Card.TEntry").grid(
            row=1, column=1, sticky="ew", pady=2)
        ttk.Button(body, text="浏览…", command=self.browse_output, style="Link.TButton").grid(
            row=1, column=2, padx=(8, 0), pady=2)

        # 卡牌编号范围筛选
        self._form_label(body, "卡牌编号范围").grid(row=2, column=0, sticky="w", pady=2)
        range_box = tk.Frame(body, bg=c["card"])
        range_box.grid(row=2, column=1, columnspan=2, sticky="w", pady=2)
        tk.Label(range_box, text="从", bg=c["card"], fg=c["text"], font=(fam, 10)).pack(side=tk.LEFT)
        self.card_num_start_var = tk.StringVar(value="")
        ttk.Entry(range_box, textvariable=self.card_num_start_var, width=7, font=(fam, 10),
                  style="Card.TEntry").pack(side=tk.LEFT, padx=(8, 14))
        tk.Label(range_box, text="到", bg=c["card"], fg=c["text"], font=(fam, 10)).pack(side=tk.LEFT)
        self.card_num_end_var = tk.StringVar(value="")
        ttk.Entry(range_box, textvariable=self.card_num_end_var, width=7, font=(fam, 10),
                  style="Card.TEntry").pack(side=tk.LEFT, padx=(8, 12))
        self._hint_label(range_box, "留空表示不限制").pack(side=tk.LEFT)

        # 额外添加指定编号（绕过罕贵度过滤）
        self._form_label(body, "额外编号").grid(row=3, column=0, sticky="w", pady=(2, 2))
        self.extra_numbers_var = tk.StringVar(value="")
        ttk.Entry(body, textvariable=self.extra_numbers_var, font=(fam, 10), style="Card.TEntry").grid(
            row=3, column=1, columnspan=2, sticky="ew", pady=(2, 2))
        self._hint_label(body, "精确格式：MH3_67 MH2_492；纯编号如 50 自动作用于所有系列").grid(
            row=4, column=1, columnspan=2, sticky="w", pady=(0, 6))

        # 仅生成 Excel + 输出模式
        options = tk.Frame(body, bg=c["card"])
        options.grid(row=5, column=0, columnspan=3, sticky="ew", pady=(2, 4))
        self.excel_only_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(options, text="仅生成 Excel 表格（不下载图片）", variable=self.excel_only_var,
                        style="Card.TCheckbutton").pack(side=tk.LEFT)
        tk.Frame(options, bg=c["border"], width=1, height=18).pack(side=tk.LEFT, padx=14)
        tk.Label(options, text="输出模式", bg=c["card"], fg=c["text"], font=(fam, 10)).pack(side=tk.LEFT, padx=(0, 6))
        self.mode_var = tk.StringVar(value="tianyin")
        ttk.Radiobutton(options, text="天音模式", variable=self.mode_var, value="tianyin",
                        style="Card.TRadiobutton").pack(side=tk.LEFT, padx=(0, 12))
        ttk.Radiobutton(options, text="千牛模式", variable=self.mode_var, value="qianniu",
                        style="Card.TRadiobutton").pack(side=tk.LEFT)

        # 拆分：每 N 个商品序号打包到一个文件夹（仅千牛模式生效）
        split_box = tk.Frame(body, bg=c["card"])
        split_box.grid(row=6, column=0, columnspan=3, sticky="w", pady=(0, 2))
        self.split_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(split_box, text="拆分（仅千牛模式生效），每", variable=self.split_var,
                        style="Card.TCheckbutton").pack(side=tk.LEFT)
        self.batch_size_var = tk.StringVar(value=str(MTGCardProcessor.DEFAULT_BATCH_SIZE))
        ttk.Entry(split_box, textvariable=self.batch_size_var, width=5, font=(fam, 10),
                  style="Card.TEntry").pack(side=tk.LEFT, padx=6)
        tk.Label(split_box, text="个商品序号一个文件夹", bg=c["card"], fg=c["text"], font=(fam, 10)).pack(side=tk.LEFT)

        # 图片压缩（体积约减半，清晰度变化小）
        compress_box = tk.Frame(body, bg=c["card"])
        compress_box.grid(row=7, column=0, columnspan=3, sticky="w", pady=(2, 2))
        self.compress_images_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(compress_box, text="压缩图片（转 JPG，约 100KB/张，清晰度几乎不变）", variable=self.compress_images_var,
                        style="Card.TCheckbutton").pack(side=tk.LEFT)

    def _build_status_section(self):
        c = self.COLORS
        body = self._make_card(self.main_frame, "处理状态", expand=True)
        console = tk.Frame(body, bg=c["console_bg"])
        console.pack(fill=tk.BOTH, expand=True)
        self.status_text = tk.Text(
            console, height=5, font=("Consolas", 9), wrap=tk.WORD,
            bg=c["console_bg"], fg=c["console_fg"], insertbackground=c["console_fg"],
            selectbackground="#334155", selectforeground="#ffffff",
            relief=tk.FLAT, bd=0, highlightthickness=0, padx=12, pady=10,
        )
        self.status_text.tag_config("info", foreground=c["console_fg"])
        self.status_text.tag_config("warning", foreground="#fbbf24")
        self.status_text.tag_config("error", foreground="#f87171")
        self.status_text.tag_config("muted", foreground=c["console_muted"])
        self.status_text.insert(tk.END, "就绪。填写系列代号后点击「开始处理」。\n", "muted")
        self.status_scrollbar = ttk.Scrollbar(console, orient=tk.VERTICAL, command=self.status_text.yview,
                                              style="Console.Vertical.TScrollbar")
        self.status_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.status_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.status_text.config(yscrollcommand=self.status_scrollbar.set)

    def _build_footer(self):
        footer = tk.Frame(self.main_frame, bg=self.COLORS["bg"])
        footer.pack(fill=tk.X, pady=(0, 10))
        self.button_frame = footer
        self.start_button = ttk.Button(footer, text="开始处理", command=self.start_process, style="Accent.TButton")
        self.start_button.pack(side=tk.LEFT)
        ttk.Button(footer, text="退出", command=self.root.quit, style="Ghost.TButton").pack(side=tk.RIGHT)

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
                if record.levelno >= logging.ERROR:
                    tag = "error"
                elif record.levelno >= logging.WARNING:
                    tag = "warning"
                else:
                    tag = "info"
                def append():
                    self.text_widget.insert(tk.END, msg + "\n", tag)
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
        
        # 获取选中的罕贵度与「处理所有编号」
        selected_rarities = []
        for rarity, var in self.rarity_vars.items():
            if var.get():
                selected_rarities.append(rarity)
        process_all_numbers = self.all_numbers_var.get()
        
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
        # 获取图片压缩选项
        compress_images = self.compress_images_var.get()
        
        # 获取输出模式
        mode = self.mode_var.get()
        # 拆分选项（仅千牛模式生效）：可自定义每批商品序号数量
        split_batches = self.split_var.get() and mode == "qianniu"
        batch_size = MTGCardProcessor.DEFAULT_BATCH_SIZE
        if split_batches:
            try:
                batch_size = int(self.batch_size_var.get().strip())
                if batch_size <= 0:
                    raise ValueError
            except ValueError:
                messagebox.showerror("错误", "拆分条数必须是大于 0 的整数")
                return
        
        # 显示配置信息
        logger.info("=== 开始处理 ===")
        logger.info(f"系列代号: {', '.join(set_codes)}")
        logger.info(f"选择的罕贵度: {', '.join(selected_rarities) if selected_rarities else '未选择'}")
        logger.info(f"处理所有编号: {process_all_numbers}")
        logger.info(f"水印图片路径: {watermark_path}")
        logger.info(f"输出目录: {output_dir}")
        logger.info(f"仅生成Excel: {excel_only}")
        logger.info(f"压缩图片: {compress_images}")
        logger.info(f"输出模式: {'千牛模式' if mode == 'qianniu' else '天音模式'}")
        logger.info(f"拆分: {split_batches}（每 {batch_size} 个商品序号一个文件夹）")
        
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
                return
        elif card_num_start or card_num_end:
            messagebox.showerror("错误", "请填写完整的卡牌编号范围（起始和结束）")
            return
        
        # 解析额外编号（支持精确格式 MH3_67 MH2_492、纯编号 50、前缀编号 CMM5、
        # 以及范围 CMM1~CMM60 = CMM1...CMM60 共 60 个）
        extra_raw = self.extra_numbers_var.get().strip()
        extra_numbers = parse_extra_numbers_input(extra_raw, set_codes)
        if extra_numbers:
            summary = ", ".join(f"{k}: {sorted(v, key=str)}" for k, v in sorted(extra_numbers.items()))
            logger.info(f"额外指定编号: {summary}")
        
        logger.info("================")
        
        # 禁用开始按钮，防止重复点击
        start_button = self.start_button
        start_button.config(state=tk.DISABLED, text="处理中…")
        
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
                    extra_numbers=extra_numbers,
                    mode=mode,
                    split_batches=split_batches,
                    batch_size=batch_size,
                    process_all_numbers=process_all_numbers,
                    compress_images=compress_images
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
                start_button.config(state=tk.NORMAL, text="开始处理")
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
