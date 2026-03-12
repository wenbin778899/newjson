#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
从数据文件夹中的招生简章文档（.docx/.pdf）中提取时间事件信息，
通过Kimi API进行文本理解，生成events.json格式的数据。
"""

import os
import json
import time
import re
import sys

from docx import Document
import pdfplumber
from openai import OpenAI

# ---- Configuration ----
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "数据")
API_KEY_FILE = os.path.join(BASE_DIR, "apikey")
OUTPUT_FILE = os.path.join(BASE_DIR, "events_output.json")
LOG_FILE = os.path.join(BASE_DIR, "process_events.log")

# Read API Key
with open(API_KEY_FILE, "r", encoding="utf-8") as f:
    API_KEY = f.read().strip()

# Kimi API client
client = OpenAI(
    api_key=API_KEY,
    base_url="https://api.moonshot.cn/v1",
)

# 院校名称 → 院校ID 映射（从现有events.json和majors.json中整理）
UNIVERSITY_NAME_TO_ID = {
    # 强基计划院校
    "北京大学": "3101",
    "北京航空航天大学": "3106",
    "北京师范大学": "3104",
    "重庆大学": "6201",
    "大连理工大学": "4131",
    "电子科技大学": "6104",
    "东北大学": "4101",
    "东南大学": "1102",
    "复旦大学": "2101",
    "国防科技大学": "102",
    "哈尔滨工业大学": "4301",
    "湖南大学": "5301",
    "华东师范大学": "2106",
    "华南理工大学": "5402",
    "华中科技大学": "5202",
    "吉林大学": "4201",
    "兰州大学": "7201",
    "南京大学": "1101",
    "南开大学": "3201",
    "清华大学": "3103",
    "厦门大学": "2411",
    "山东大学": "2601",
    "上海交通大学": "2103",
    "四川大学": "6101",
    "天津大学": "3202",
    "同济大学": "2102",
    "武汉大学": "5201",
    "西安交通大学": "7104",
    "西北工业大学": "7102",
    "西北农林科技大学": "7141",
    "浙江大学": "2201",
    "中国海洋大学": "2621",
    "中国科学技术大学": "2301",
    "中国农业大学": "3110",
    "中国人民大学": "3102",
    "中南大学": "5302",
    "中山大学": "5401",
    "中央民族大学": "3129",
    # 综评A类院校
    "北京外国语大学": "3116",
    "昆山杜克大学": "1922",
    "南方科技大学": "5455",
    "上海科技大学": "2129",
    "上海纽约大学": "2168",
    "深圳北理莫斯科大学": "5480",
    "西湖大学": "8055",
    "香港中文大学（深圳）": "5456",
    "中国科学院大学": "3156",
    # 综评B类院校
    "江苏大学": "1401",
    "江苏师范大学": "1222",
    "南京工业大学": "1110",
    "南京林业大学": "1115",
    "南京师范大学": "1108",
    "南京信息工程大学": "1106",
    "南京医科大学": "1112",
    "南京邮电大学": "1111",
    "南京中医药大学": "1113",
    "南通大学": "1301",
    "扬州大学": "1381",
}

# 文件夹分类路径
CATEGORY_PATHS = {
    "qiangji": os.path.join(DATA_DIR, "招生简章"),
    "cqaa": os.path.join(DATA_DIR, "综评院校", "综评A类"),
    "cqab": os.path.join(DATA_DIR, "综评院校", "综评B类"),
}

CATEGORY_NAMES = {
    "qiangji": "强基计划",
    "cqaa": "综合素质评价A类",
    "cqab": "综合素质评价B类",
}


def log(msg):
    """打印日志并写入日志文件"""
    print(msg)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")


def extract_text_from_docx(filepath):
    """从.docx文件中提取文本"""
    doc = Document(filepath)
    parts = []
    for p in doc.paragraphs:
        if p.text.strip():
            parts.append(p.text)
    # 提取表格内容
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                parts.append(" | ".join(cells))
    return "\n".join(parts)


def extract_text_from_pdf(filepath):
    """从PDF文件中提取文本"""
    parts = []
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                parts.append(text)
    return "\n".join(parts)


def extract_text(filepath):
    """根据文件扩展名提取文本"""
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".docx":
        return extract_text_from_docx(filepath)
    elif ext == ".pdf":
        return extract_text_from_pdf(filepath)
    return ""


def get_university_id(folder_name):
    """从文件夹名称获取院校ID，处理带括号后缀的情况"""
    if folder_name in UNIVERSITY_NAME_TO_ID:
        return UNIVERSITY_NAME_TO_ID[folder_name]
    # 去除括号及其内容
    clean_name = re.sub(r'[（(].+?[）)]', '', folder_name).strip()
    if clean_name in UNIVERSITY_NAME_TO_ID:
        return UNIVERSITY_NAME_TO_ID[clean_name]
    return None


def find_main_brochure(folder_path):
    """在文件夹中找到主要的招生简章文件"""
    all_files = [
        f for f in os.listdir(folder_path)
        if (f.endswith(".docx") or f.endswith(".pdf"))
        and not f.startswith("~")
    ]
    if not all_files:
        return None

    # 优先选择包含"招生简章"或"招生"的文件
    for keyword in ["招生简章", "招生"]:
        matches = [f for f in all_files if keyword in f]
        if matches:
            # 优先选择.docx文件
            docx_matches = [f for f in matches if f.endswith(".docx")]
            if docx_matches:
                return docx_matches[0]
            return matches[0]

    # 兜底：返回第一个文件
    return all_files[0]


def call_kimi_api(text, university_name, category_key, max_retries=3):
    """调用Kimi API从招生简章文本中提取事件信息"""
    category_desc = CATEGORY_NAMES[category_key]

    prompt = f"""请从以下"{university_name}"的{category_desc}招生简章中，提取所有与时间相关的重要事件/待办事项。

请严格按照以下JSON数组格式输出，不要输出任何其他内容：

[
    {{
        "time": "YYYY-MM-DD",
        "time_end": "YYYY-MM-DD",
        "description": "事件描述",
        "approximate": false
    }}
]

提取规则：
1. 提取所有报名、截止、考试、公布结果、打印准考证、确认、缴费、体测等关键时间节点
2. time字段必须是YYYY-MM-DD格式的日期
3. 如果原文给出了明确的日期范围（如"4月21日至5月10日"），则设置time为起始日期，time_end为结束日期
4. 如果事件只有一个时间点（无结束时间），则不要包含time_end字段
5. 如果时间描述是模糊的（如"X月中旬""X月底""高考后"等），approximate设为true，并尽可能估计一个合理的日期
6. 如果时间是精确的具体日期，approximate设为false
7. description应完整描述事件内容，可以包含原文中的关键信息
8. 按时间先后顺序排列
9. 只输出JSON数组，不要有任何其他文字说明、markdown标记

以下是招生简章原文内容：

{text}"""

    for attempt in range(max_retries):
        try:
            completion = client.chat.completions.create(
                model="moonshot-v1-auto",
                messages=[
                    {
                        "role": "system",
                        "content": "你是一个专业的信息提取助手。你的任务是从招生简章中提取时间相关的事件信息，并以严格的JSON数组格式输出。只输出JSON数组，不要有任何其他内容，不要使用markdown代码块。"
                    },
                    {
                        "role": "user",
                        "content": prompt
                    }
                ],
                temperature=0.1,
            )

            response_text = completion.choices[0].message.content.strip()

            # 处理可能的markdown代码块包装
            if "```json" in response_text:
                response_text = response_text.split("```json")[1].split("```")[0].strip()
            elif "```" in response_text:
                parts = response_text.split("```")
                if len(parts) >= 3:
                    response_text = parts[1].strip()

            events = json.loads(response_text)

            # 验证格式
            if not isinstance(events, list):
                log(f"  [WARN] 返回的不是数组格式，重试中... (attempt {attempt + 1})")
                continue

            # 清理数据：移除time_end为None的字段
            cleaned_events = []
            for event in events:
                cleaned = {
                    "time": event.get("time", ""),
                    "description": event.get("description", ""),
                    "approximate": event.get("approximate", False),
                }
                if event.get("time_end"):
                    cleaned["time_end"] = event["time_end"]
                    # 确保包含time_end的事件，time_end在time之后的位置
                    cleaned = {
                        "time": cleaned["time"],
                        "time_end": cleaned["time_end"],
                        "description": cleaned["description"],
                        "approximate": cleaned["approximate"],
                    }
                cleaned_events.append(cleaned)

            return cleaned_events

        except json.JSONDecodeError as e:
            log(f"  [WARN] JSON解析失败 (attempt {attempt + 1}): {e}")
            log(f"  Response preview: {response_text[:300]}")
            if attempt < max_retries - 1:
                time.sleep(2)
            continue
        except Exception as e:
            log(f"  [ERROR] API调用失败 (attempt {attempt + 1}): {e}")
            if attempt < max_retries - 1:
                time.sleep(5)
            continue

    log(f"  [ERROR] 所有重试均失败")
    return []


def process_category(category_key, category_path):
    """处理一个类别下的所有院校"""
    result = {}

    if not os.path.exists(category_path):
        log(f"[WARN] 路径不存在: {category_path}")
        return result

    university_folders = sorted([
        d for d in os.listdir(category_path)
        if os.path.isdir(os.path.join(category_path, d)) and not d.startswith(".")
    ])

    total = len(university_folders)
    for idx, folder_name in enumerate(university_folders, 1):
        university_id = get_university_id(folder_name)
        if university_id is None:
            log(f"[WARN] 无法找到院校ID: {folder_name}，跳过")
            continue

        folder_path = os.path.join(category_path, folder_name)
        target_file = find_main_brochure(folder_path)

        if target_file is None:
            log(f"[{idx}/{total}] {folder_name} - 没有找到文档文件，跳过")
            result[university_id] = []
            continue

        filepath = os.path.join(folder_path, target_file)
        log(f"[{idx}/{total}] 处理: {folder_name} (ID:{university_id}) - {target_file}")

        # 提取文本
        try:
            text = extract_text(filepath)
        except Exception as e:
            log(f"  [ERROR] 文本提取失败: {e}")
            result[university_id] = []
            continue

        if not text.strip():
            log(f"  [WARN] 文件中没有提取到文本内容")
            result[university_id] = []
            continue

        log(f"  提取到 {len(text)} 字符的文本")

        # 如果文本过长，截取前面部分（Kimi API有token限制）
        if len(text) > 30000:
            text = text[:30000]
            log(f"  [INFO] 文本过长，已截取前30000字符")

        # 调用Kimi API提取事件
        events = call_kimi_api(text, folder_name, category_key)
        result[university_id] = events

        log(f"  ✓ 提取到 {len(events)} 个事件")

        # 控制请求频率，避免触发API限流
        time.sleep(1)

    return result


def main():
    # 清空日志文件
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("")

    log("=" * 60)
    log("开始处理招生简章文档，提取事件数据...")
    log(f"输出文件: {OUTPUT_FILE}")
    log("=" * 60)

    output = {}

    for category_key, category_path in CATEGORY_PATHS.items():
        log(f"\n{'=' * 50}")
        log(f"处理类别: {CATEGORY_NAMES[category_key]} ({category_key})")
        log(f"路径: {category_path}")
        log(f"{'=' * 50}")

        output[category_key] = process_category(category_key, category_path)

    # 保存结果
    with open(OUTPUT_FILE, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=4)

    # 统计
    total_universities = sum(len(v) for v in output.values())
    total_events = sum(
        len(events)
        for category in output.values()
        for events in category.values()
    )

    log(f"\n{'=' * 60}")
    log(f"处理完成！")
    log(f"共处理 {total_universities} 所院校，提取 {total_events} 个事件")
    log(f"数据已保存到: {OUTPUT_FILE}")
    log(f"日志已保存到: {LOG_FILE}")
    log(f"{'=' * 60}")


if __name__ == "__main__":
    main()
