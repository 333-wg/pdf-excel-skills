from __future__ import annotations

import re
from typing import Any


FIELD_LABEL_TRANSLATIONS = {
    "material": "材质",
    "materials": "材质",
    "productmaterial": "材质",
    "mainmaterial": "主要材质",
    "size": "产品尺寸",
    "productsize": "产品尺寸",
    "itemsize": "产品尺寸",
    "dimensions": "产品尺寸",
    "dimension": "产品尺寸",
    "measurements": "产品尺寸",
    "measurement": "产品尺寸",
    "packingsize": "包装尺寸",
    "packagesize": "包装尺寸",
    "cartonsize": "包装尺寸",
    "ctnsize": "包装尺寸",
    "packagesizecm": "包装尺寸",
    "weight": "重量",
    "netweight": "净重",
    "nw": "净重",
    "grossweight": "毛重",
    "gw": "毛重",
    "packageweight": "包装重量",
    "color": "颜色",
    "colour": "颜色",
    "colors": "颜色",
    "colours": "颜色",
    "capacity": "容量",
    "volume": "容量",
    "feature": "特点",
    "features": "特点",
    "function": "功能",
    "functions": "功能",
    "description": "描述",
    "spec": "规格",
    "specification": "规格",
    "specifications": "规格",
    "package": "包装",
    "packaging": "包装",
    "packing": "包装",
    "packingquantity": "包装数量",
    "packagequantity": "包装数量",
    "cartonquantity": "装箱数量",
    "qty": "数量",
    "quantity": "数量",
    "pcsctn": "装箱数量",
    "pcscarton": "装箱数量",
    "voltage": "电压",
    "power": "功率",
    "wattage": "功率",
    "battery": "电池",
    "input": "输入",
    "output": "输出",
    "chargingtime": "充电时间",
    "workingtime": "工作时间",
    "usetime": "使用时间",
    "runtime": "续航时间",
    "range": "范围",
    "frequency": "频率",
    "accessories": "配件",
    "accessory": "配件",
    "configuration": "配置",
    "standardconfiguration": "标准配置",
}

PHRASE_TRANSLATIONS = {
    "source_sheet": "源工作表",
    "food grade": "食品级",
    "stainless steel": "不锈钢",
    "carbon steel": "碳钢",
    "alloy steel": "合金钢",
    "water resistant": "防水",
    "water-resistant": "防水",
    "water proof": "防水",
    "non slip": "防滑",
    "non-slip": "防滑",
    "anti slip": "防滑",
    "anti-slip": "防滑",
    "easy to clean": "易清洁",
    "easy clean": "易清洁",
    "eco friendly": "环保",
    "eco-friendly": "环保",
    "new arrival": "新品",
    "hot sale": "热销",
    "with handle": "带手柄",
    "without handle": "不带手柄",
    "for cats": "适用于猫",
    "for dogs": "适用于狗",
    "pet supplies": "宠物用品",
    "storage box": "收纳盒",
    "plastic cup": "塑料杯",
    "flashlight": "手电筒",
}

TOKEN_TRANSLATIONS = {
    "steel": "钢",
    "metal": "金属",
    "plastic": "塑料",
    "wood": "木质",
    "wooden": "木质",
    "bamboo": "竹",
    "glass": "玻璃",
    "silicone": "硅胶",
    "rubber": "橡胶",
    "ceramic": "陶瓷",
    "paper": "纸",
    "fabric": "布料",
    "cotton": "棉",
    "leather": "皮革",
    "aluminum": "铝",
    "aluminium": "铝",
    "iron": "铁",
    "alloy": "合金",
    "copper": "铜",
    "black": "黑色",
    "white": "白色",
    "red": "红色",
    "blue": "蓝色",
    "green": "绿色",
    "yellow": "黄色",
    "orange": "橙色",
    "pink": "粉色",
    "purple": "紫色",
    "gray": "灰色",
    "grey": "灰色",
    "silver": "银色",
    "gold": "金色",
    "transparent": "透明",
    "clear": "透明",
    "waterproof": "防水",
    "rechargeable": "可充电",
    "portable": "便携",
    "foldable": "可折叠",
    "adjustable": "可调节",
    "wireless": "无线",
    "lightweight": "轻便",
    "durable": "耐用",
    "washable": "可清洗",
    "removable": "可拆卸",
    "replaceable": "可替换",
    "automatic": "自动",
    "manual": "手动",
    "digital": "数显",
    "smart": "智能",
    "sheet": "工作表",
    "source": "来源",
}

ALLOWED_LATIN_TOKENS = {
    "abs",
    "pp",
    "pc",
    "pvc",
    "pet",
    "pe",
    "ps",
    "eva",
    "tpe",
    "tpr",
    "led",
    "lcd",
    "usb",
    "type",
    "ip",
    "ipx",
    "ac",
    "dc",
    "ce",
    "fcc",
    "rohs",
    "cm",
    "mm",
    "m",
    "kg",
    "g",
    "mg",
    "l",
    "ml",
    "oz",
    "lb",
    "w",
    "v",
    "a",
    "hz",
    "mah",
    "wh",
    "pcs",
    "pc",
    "set",
    "sets",
    "ctn",
    "rpm",
    "db",
    "wifi",
    "bluetooth",
}

LATIN_WORD_RE = re.compile(r"[A-Za-z][A-Za-z-]*")
FOREIGN_LETTER_RE = re.compile(r"[A-Za-zÀ-ÖØ-öø-ÿ]")


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\r\n", "\n").replace("\r", "\n")
    lines = [" ".join(line.split()) for line in text.split("\n")]
    return "\n".join(line for line in lines if line).strip()


def compact_key(value: Any) -> str:
    return re.sub(r"[\s:：_\-./\\|,，;；()（）\[\]【】]+", "", clean_text(value).lower())


def unique_lines(lines: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for line in lines:
        if line and line not in seen:
            seen.add(line)
            result.append(line)
    return result


def translate_description_label(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return ""
    key = compact_key(text)
    translated = FIELD_LABEL_TRANSLATIONS.get(key)
    if translated:
        return translated
    if any("\u4e00" <= char <= "\u9fff" for char in text):
        return translate_description_fragment(text)
    if FOREIGN_LETTER_RE.search(text):
        fragment = translate_description_fragment(text)
        return fragment if not has_untranslated_foreign(fragment) else "参数"
    return text


def phrase_pattern(source: str) -> re.Pattern[str]:
    return re.compile(rf"(?<![A-Za-z]){re.escape(source)}(?![A-Za-z])", re.IGNORECASE)


def translate_description_fragment(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return ""
    for source in sorted(PHRASE_TRANSLATIONS, key=len, reverse=True):
        text = phrase_pattern(source).sub(PHRASE_TRANSLATIONS[source], text)

    def replace_token(match: re.Match[str]) -> str:
        token = match.group(0)
        translated = TOKEN_TRANSLATIONS.get(token.lower())
        return translated if translated else token

    text = LATIN_WORD_RE.sub(replace_token, text)
    text = re.sub(r"\s*,\s*", "，", text)
    text = re.sub(r"\s*;\s*", "；", text)
    text = re.sub(r"\s*/\s*", "/", text)
    return clean_text(text)


def normalize_description_pair(label: Any, value: Any) -> str:
    label_text = translate_description_label(label)
    value_text = translate_description_fragment(value)
    if label_text and value_text:
        return f"{label_text}：{value_text}"
    return value_text or label_text


def normalize_description_line(value: Any) -> str:
    text = clean_text(value)
    if not text:
        return ""
    match = re.match(r"^([^:：]{1,40})[:：]\s*(.+)$", text)
    if match:
        return normalize_description_pair(match.group(1), match.group(2))
    return translate_description_fragment(text)


def normalize_description_to_chinese(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, dict):
        lines = [normalize_description_pair(key, item) for key, item in value.items()]
        return "\n".join(unique_lines([line for line in lines if line]))
    if isinstance(value, (list, tuple)):
        lines = [normalize_description_line(item) for item in value]
        return "\n".join(unique_lines([line for line in lines if line]))
    lines = [normalize_description_line(line) for line in clean_text(value).split("\n")]
    return "\n".join(unique_lines([line for line in lines if line]))


def has_untranslated_foreign(value: Any) -> bool:
    text = clean_text(value)
    if not text:
        return False
    probe = text
    for token in ALLOWED_LATIN_TOKENS:
        probe = re.sub(rf"(?<![A-Za-z]){re.escape(token)}(?![A-Za-z])", "", probe, flags=re.IGNORECASE)
    probe = re.sub(r"\b[A-Z]{2,}[A-Z0-9-]*\b", "", probe)
    probe = re.sub(r"\b\d+(?:[xX*.-]\d+)*(?:[A-Za-z]+)?\b", "", probe)
    return bool(FOREIGN_LETTER_RE.search(probe))


def untranslated_description_lines(value: Any) -> list[str]:
    text = clean_text(value)
    return [line for line in text.split("\n") if has_untranslated_foreign(line)]
