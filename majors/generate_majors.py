#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
从数据文件夹中的招生简章文档（.docx/.pdf）中提取专业信息，
通过Kimi API进行文本理解，生成 majors.json 格式的数据。

用法:
    python generate_majors.py              # 处理所有院校
    python generate_majors.py --category qiangji   # 只处理强基计划
    python generate_majors.py --university 北京大学  # 只处理指定院校
    python generate_majors.py --merge              # 与现有majors.json合并
"""

import os
import json
import time
import re
import sys
import argparse

from docx import Document
import pdfplumber
from openai import OpenAI

# ---- 路径配置 ----
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "数据")
API_KEY_FILE = os.path.join(BASE_DIR, "apikey")
OUTPUT_FILE = os.path.join(BASE_DIR, "majors_output.json")
EXISTING_FILE = os.path.join(BASE_DIR, "majors.json")
LOG_FILE = os.path.join(BASE_DIR, "generate_majors.log")

# 读取 API Key
with open(API_KEY_FILE, "r", encoding="utf-8") as f:
    API_KEY = f.read().strip()

# Kimi API 客户端
client = OpenAI(
    api_key=API_KEY,
    base_url="https://api.moonshot.cn/v1",
)

# ---- 院校名称 → 院校ID 映射 ----
# 自行分配唯一4位ID，不依赖 majors.json 中可能有误的编号
UNIVERSITY_NAME_TO_ID = {
    # 强基计划院校 (招生简章) — 31xx
    "北京大学": "3101",
    "清华大学": "3102",
    "中国人民大学": "3103",
    "北京师范大学": "3104",
    "北京航空航天大学": "3105",
    "南京大学": "3106",
    "东南大学": "3107",
    "复旦大学": "3108",
    "上海交通大学": "3109",
    "同济大学": "3110",
    "浙江大学": "3111",
    "中国科学技术大学": "3112",
    "南开大学": "3113",
    "天津大学": "3114",
    "武汉大学": "3115",
    "华中科技大学": "3116",
    "西安交通大学": "3117",
    "哈尔滨工业大学": "3118",
    "吉林大学": "3119",
    "四川大学": "3120",
    "中山大学": "3121",
    "山东大学": "3122",
    "厦门大学": "3123",
    "华南理工大学": "3124",
    "兰州大学": "3125",
    "重庆大学": "3126",
    "大连理工大学": "3127",
    "电子科技大学": "3128",
    "东北大学": "3129",
    "湖南大学": "3130",
    "华东师范大学": "3131",
    "中国农业大学": "3132",
    "中国海洋大学": "3133",
    "中南大学": "3134",
    "中央民族大学": "3135",
    "西北工业大学": "3136",
    "西北农林科技大学": "3137",
    "国防科技大学": "3138",
    # 综评A类院校 — 41xx
    "北京外国语大学": "4101",
    "昆山杜克大学": "4102",
    "南方科技大学": "4103",
    "上海科技大学": "4104",
    "上海纽约大学": "4105",
    "深圳北理莫斯科大学": "4106",
    "西湖大学": "4107",
    "香港中文大学（深圳）": "4108",
    "中国科学院大学": "4109",
    # 综评B类院校 — 51xx
    "江苏大学": "5101",
    "江苏师范大学": "5102",
    "南京工业大学": "5103",
    "南京林业大学": "5104",
    "南京师范大学": "5105",
    "南京信息工程大学": "5106",
    "南京医科大学": "5107",
    "南京邮电大学": "5108",
    "南京中医药大学": "5109",
    "南通大学": "5110",
    "扬州大学": "5111",
}

# ---- 文件夹分类路径 ----
CATEGORY_PATHS = {
    "qiangji": os.path.join(DATA_DIR, "招生简章"),
    "cqa_a": os.path.join(DATA_DIR, "综评院校", "综评A类"),
    "cqa_b": os.path.join(DATA_DIR, "综评院校", "综评B类"),
}

CATEGORY_NAMES = {
    "qiangji": "强基计划",
    "cqa_a": "综合素质评价A类",
    "cqa_b": "综合素质评价B类",
}

# channels 映射：文件夹类别 → channels 列表
CATEGORY_CHANNELS = {
    "qiangji": ["qiangji"],
    "cqa_a": ["cqa", "cqa_a"],
    "cqa_b": ["cqa", "cqa_b"],
}

# ---- 选科要求映射 ----
SUBJECT_REQUIREMENT_MAP = {
    "不限": 0,
    "物理": 4,
    "物理或化学": 5,
    "历史": 1,
    "历史或地理": 2,
    "物理+化学": 5,
    "物理和化学": 5,
    "物理或历史": 0,  # 3+1+2模式下物理和历史互斥，"物理或历史"等同于"不限"
    "思想政治": 16,
    "政治": 16,
    "地理": 32,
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
    """从文件夹名称获取院校ID"""
    if folder_name in UNIVERSITY_NAME_TO_ID:
        return UNIVERSITY_NAME_TO_ID[folder_name]
    clean_name = re.sub(r'[（(].+?[）)]', '', folder_name).strip()
    if clean_name in UNIVERSITY_NAME_TO_ID:
        return UNIVERSITY_NAME_TO_ID[clean_name]
    return None


def get_university_name(folder_name):
    """从文件夹名称获取标准院校名称"""
    if folder_name in UNIVERSITY_NAME_TO_ID:
        return folder_name
    clean_name = re.sub(r'[（(].+?[）)]', '', folder_name).strip()
    if clean_name in UNIVERSITY_NAME_TO_ID:
        return clean_name
    return folder_name


def find_all_docs(folder_path):
    """在文件夹中找到所有招生简章相关文件"""
    all_files = [
        f for f in os.listdir(folder_path)
        if (f.endswith(".docx") or f.endswith(".pdf"))
        and not f.startswith("~")
    ]
    if not all_files:
        return []

    # 优先选择包含"招生简章"或"招生"的文件
    priority = []
    others = []
    for f in all_files:
        if "招生简章" in f or "招生" in f:
            priority.append(f)
        else:
            others.append(f)
    return priority + others


def parse_subject_requirement(text):
    """将选科要求文本转换为数字编码"""
    text = text.strip()
    if text in SUBJECT_REQUIREMENT_MAP:
        return SUBJECT_REQUIREMENT_MAP[text]
    # 尝试模糊匹配
    if "不限" in text:
        return 0
    if "物理" in text and "化学" in text:
        return 5
    if "物理" in text and "历史" in text:
        return 0  # 3+1+2模式下物理和历史互斥，等同于不限
    if "历史" in text and "地理" in text:
        return 2
    if "物理" in text:
        return 4
    if "历史" in text:
        return 1
    if "政治" in text or "思想政治" in text:
        return 16
    if "地理" in text:
        return 32
    return 0


def repair_truncated_json(text):
    """尝试修复被截断的JSON数组，返回已解析的对象列表或None"""
    # 找到最后一个完整的 }, 然后关闭数组
    last_brace = text.rfind("}")
    if last_brace == -1:
        return None
    truncated = text[:last_brace + 1].rstrip().rstrip(",") + "\n]"
    try:
        result = json.loads(truncated)
        if isinstance(result, list) and len(result) > 0:
            return result
    except json.JSONDecodeError:
        pass
    return None


def call_kimi_extract_majors(text, university_name, category_key, max_retries=3):
    """调用Kimi API从招生简章文本中提取专业信息"""
    category_desc = CATEGORY_NAMES[category_key]

    prompt = f"""从"{university_name}"的{category_desc}招生简章中提取所有招生专业。

输出要求：严格JSON数组，每项格式：
{{"name":"专业名","code":"专业代码(没有则空串)","category_name":"大类名","subject_requirement":"选科要求"}}

选科要求只能用以下值之一：不限、物理、物理或化学、历史、历史或地理、思想政治、地理
注意：在3+1+2高考模式下，物理和历史是互斥的首选科目，"物理或历史均可"等同于"不限"。没写选科要求则根据专业性质推断。每个专业方向作为单独一项。只输出JSON数组，不加任何其他文字。

原文：
{text}"""

    for attempt in range(max_retries):
        try:
            completion = client.chat.completions.create(
                model="moonshot-v1-32k",
                messages=[
                    {
                        "role": "system",
                        "content": "你是信息提取助手。从招生简章中提取专业信息，以紧凑JSON数组输出。不要markdown代码块。"
                    },
                    {
                        "role": "user",
                        "content": prompt
                    }
                ],
                temperature=0.1,
                max_tokens=16384,
            )

            response_text = completion.choices[0].message.content.strip()

            # 清理markdown代码块包装
            if "```json" in response_text:
                response_text = response_text.split("```json")[1].split("```")[0].strip()
            elif "```" in response_text:
                parts = response_text.split("```")
                if len(parts) >= 3:
                    response_text = parts[1].strip()

            try:
                majors = json.loads(response_text)
            except json.JSONDecodeError:
                # 尝试修复被截断的JSON：找到最后一个完整对象并截断
                repaired = repair_truncated_json(response_text)
                if repaired:
                    majors = repaired
                    log(f"  [INFO] 已修复被截断的JSON，得到 {len(majors)} 条记录")
                else:
                    raise

            if not isinstance(majors, list):
                log(f"  [WARN] 返回的不是数组格式，重试中... (attempt {attempt + 1})")
                continue

            # 验证并清理每一条
            cleaned = []
            for m in majors:
                if not isinstance(m, dict):
                    continue
                name = m.get("name", "").strip()
                if not name:
                    continue
                cleaned.append({
                    "name": name,
                    "code": m.get("code", "").strip(),
                    "category_name": m.get("category_name", "").strip(),
                    "subject_requirement": m.get("subject_requirement", "不限").strip(),
                })
            return cleaned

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


def build_category_code_lookup(existing_data):
    """从现有majors.json中构建 category_name → category_code 映射"""
    lookup = {}
    if existing_data and "majors" in existing_data:
        for m in existing_data["majors"].values():
            cname = m.get("category_name", "")
            ccode = m.get("category_code", "")
            if cname and ccode:
                lookup[cname] = ccode
    return lookup


def process_university(folder_path, folder_name, category_key, existing_data, category_code_lookup):
    """处理一个院校的文档，返回专业列表"""
    university_id = get_university_id(folder_name)
    university_name = get_university_name(folder_name)

    if university_id is None:
        log(f"  [WARN] 无法找到院校ID: {folder_name}，跳过")
        return None, None, []

    doc_files = find_all_docs(folder_path)
    if not doc_files:
        log(f"  没有找到文档文件，跳过")
        return university_id, university_name, []

    # 合并所有文档的文本
    all_text = ""
    for doc_file in doc_files:
        filepath = os.path.join(folder_path, doc_file)
        try:
            text = extract_text(filepath)
            if text.strip():
                all_text += f"\n\n--- 文件: {doc_file} ---\n\n{text}"
        except Exception as e:
            log(f"  [ERROR] 提取文本失败 ({doc_file}): {e}")

    if not all_text.strip():
        log(f"  [WARN] 所有文件中未提取到文本内容")
        return university_id, university_name, []

    log(f"  提取到 {len(all_text)} 字符的文本")

    # 截取过长的文本
    if len(all_text) > 30000:
        all_text = all_text[:30000]
        log(f"  [INFO] 文本过长，已截取前30000字符")

    # 调用Kimi API提取专业
    raw_majors = call_kimi_extract_majors(all_text, university_name, category_key)

    if not raw_majors:
        return university_id, university_name, []

    # 构建结构化专业数据
    channels = CATEGORY_CHANNELS[category_key]
    result_majors = []

    for idx, raw in enumerate(raw_majors, 1):
        suffix = f"{idx:02d}"
        major_id = f"{university_id}{suffix}"

        # 解析选科要求
        subject_req = parse_subject_requirement(raw.get("subject_requirement", "不限"))

        # 查找或生成 category_code
        cat_name = raw.get("category_name", "")
        cat_code = category_code_lookup.get(cat_name, "")

        major_entry = {
            "id": major_id,
            "university_id": university_id,
            "university_name": university_name,
            "name": raw["name"],
            "code": raw.get("code", ""),
            "category_code": cat_code,
            "category_name": cat_name,
            "subject_requirement": subject_req,
            "channels": channels,
        }
        result_majors.append(major_entry)

    return university_id, university_name, result_majors


def process_category(category_key, category_path, existing_data, category_code_lookup,
                     target_university=None):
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
        # 如果指定了目标院校，跳过其他
        if target_university:
            clean_name = re.sub(r'[（(].+?[）)]', '', folder_name).strip()
            if folder_name != target_university and clean_name != target_university:
                continue

        folder_path = os.path.join(category_path, folder_name)
        university_name = get_university_name(folder_name)
        log(f"\n[{idx}/{total}] 处理: {folder_name}")

        uid, uname, majors = process_university(
            folder_path, folder_name, category_key,
            existing_data, category_code_lookup
        )

        if uid is None:
            continue

        result[uid] = majors
        log(f"  ✓ 提取到 {len(majors)} 个专业")

        # 控制请求频率
        time.sleep(1)

    return result


def merge_with_existing(new_data, existing_data):
    """将新提取的数据与现有majors.json合并"""
    if not existing_data:
        existing_data = {"majors": {}, "university_majors_index": {}}

    majors = dict(existing_data.get("majors", {}))
    index = dict(existing_data.get("university_majors_index", {}))

    for category_key, universities in new_data.items():
        for uid, major_list in universities.items():
            if not major_list:
                continue

            # 如果该院校+渠道已存在，先检查是否需要更新
            existing_ids = index.get(uid, [])
            existing_channels = set()
            for mid in existing_ids:
                if mid in majors:
                    existing_channels.update(majors[mid].get("channels", []))

            new_channels = CATEGORY_CHANNELS[category_key]

            # 判断是否已有该渠道的数据
            if any(ch in existing_channels for ch in new_channels):
                log(f"  [INFO] 院校 {uid} 已有 {new_channels} 渠道数据，"
                    f"将覆盖该渠道的专业")
                # 移除旧渠道数据
                ids_to_remove = []
                for mid in existing_ids:
                    if mid in majors:
                        old_ch = set(majors[mid].get("channels", []))
                        if old_ch == set(new_channels):
                            ids_to_remove.append(mid)
                for mid in ids_to_remove:
                    del majors[mid]
                existing_ids = [mid for mid in existing_ids if mid not in ids_to_remove]

            # 重新编号，从现有最大后缀+1开始
            max_suffix = 0
            for mid in existing_ids:
                try:
                    s = int(mid[len(uid):])
                    if s > max_suffix:
                        max_suffix = s
                except ValueError:
                    pass

            new_ids = []
            for i, major in enumerate(major_list):
                new_suffix = max_suffix + i + 1
                new_id = f"{uid}{new_suffix:02d}"
                major["id"] = new_id
                majors[new_id] = major
                new_ids.append(new_id)

            index[uid] = existing_ids + new_ids

    return {"majors": majors, "university_majors_index": index}


def build_fresh_output(new_data):
    """不合并，直接构建新的输出"""
    majors = {}
    index = {}

    for category_key, universities in new_data.items():
        for uid, major_list in universities.items():
            if not major_list:
                continue

            # 计算当前该院校已有的最大后缀，避免ID冲突
            max_suffix = 0
            for existing_id in index.get(uid, []):
                try:
                    s = int(existing_id[len(uid):])
                    if s > max_suffix:
                        max_suffix = s
                except ValueError:
                    pass

            ids = []
            for i, major in enumerate(major_list):
                new_suffix = max_suffix + i + 1
                new_id = f"{uid}{new_suffix:02d}"
                major["id"] = new_id
                majors[new_id] = major
                ids.append(new_id)
            if uid in index:
                index[uid].extend(ids)
            else:
                index[uid] = ids

    return {"majors": majors, "university_majors_index": index}


def main():
    parser = argparse.ArgumentParser(description="从招生简章提取专业数据生成majors.json")
    parser.add_argument("--category", choices=["qiangji", "cqa_a", "cqa_b"],
                        help="只处理指定类别")
    parser.add_argument("--university", type=str,
                        help="只处理指定院校（院校名称）")
    parser.add_argument("--merge", action="store_true",
                        help="与现有majors.json合并，否则独立输出")
    parser.add_argument("--output", type=str, default=OUTPUT_FILE,
                        help="输出文件路径")
    args = parser.parse_args()

    # 清空日志
    with open(LOG_FILE, "w", encoding="utf-8") as f:
        f.write("")

    log("=" * 60)
    log("开始处理招生简章文档，提取专业数据...")
    log(f"输出文件: {args.output}")
    log("=" * 60)

    # 加载现有数据（用于 category_code 查找和合并）
    existing_data = None
    if os.path.exists(EXISTING_FILE):
        with open(EXISTING_FILE, "r", encoding="utf-8") as f:
            existing_data = json.load(f)
        log(f"已加载现有数据: {len(existing_data.get('majors', {}))} 个专业")

    category_code_lookup = build_category_code_lookup(existing_data)
    log(f"已构建 category_code 映射: {len(category_code_lookup)} 个类别")

    # 确定要处理的类别
    if args.category:
        categories = {args.category: CATEGORY_PATHS[args.category]}
    else:
        categories = CATEGORY_PATHS

    new_data = {}
    for category_key, category_path in categories.items():
        log(f"\n{'=' * 50}")
        log(f"处理类别: {CATEGORY_NAMES[category_key]} ({category_key})")
        log(f"路径: {category_path}")
        log(f"{'=' * 50}")

        new_data[category_key] = process_category(
            category_key, category_path,
            existing_data, category_code_lookup,
            target_university=args.university
        )

    # 构建输出
    if args.merge and existing_data:
        output = merge_with_existing(new_data, existing_data)
        log("\n已与现有数据合并")
    else:
        output = build_fresh_output(new_data)

    # 保存结果
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)

    # 统计
    total_majors = len(output.get("majors", {}))
    total_unis = len(output.get("university_majors_index", {}))

    log(f"\n{'=' * 60}")
    log(f"处理完成！")
    log(f"共 {total_unis} 所院校，{total_majors} 个专业")
    log(f"数据已保存到: {args.output}")
    log(f"日志已保存到: {LOG_FILE}")
    log(f"{'=' * 60}")


if __name__ == "__main__":
    main()
