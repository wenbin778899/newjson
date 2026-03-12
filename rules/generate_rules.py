"""
从 A类院校要求.xlsx 和 B类院校成绩要求（更新版）.xlsx 读取数据，
按照 rules.json 的格式生成规则 JSON 文件。

规则参考 rules.md：
- cqaa_contest: A类院校竞赛规则
- cqaa_mock_exam: A类院校模考成绩规则
- cqab_contest: B类院校竞赛规则（从已有 rules.json 中保留）
- cqab_mock_exam: B类院校平时成绩规则
"""

import json
import re
import openpyxl

# ============================================================
# 院校名称 → 院校ID 映射
# ============================================================
SCHOOL_ID_MAP = {
    # A类院校
    "南京大学": "1101",
    "东南大学": "1102",
    "中国科学院大学": "3156",
    "南方科技大学": "5455",
    "上海科技大学": "2129",
    "华南理工大学": "5402",
    "北京外国语大学": "3116",
    "西湖大学": "8055",
    "香港中文大学（深圳）": "9102",
    "上海纽约大学": "2168",
    "昆山杜克大学": "1922",
    "深圳北理莫斯科大学": "5480",
    # B类院校
    "南京师范大学": "1108",
    "南京信息工程大学": "1106",
    "南京工业大学": "1110",
    "南京邮电大学": "1111",
    "南京医科大学": "1112",
    "南京中医药大学": "1113",
    "南京林业大学": "1115",
    "江苏师范大学": "1222",
    "南通大学": "1301",
    "扬州大学": "1381",
    "江苏大学": "1401",
}

# ============================================================
# A类竞赛列 → 竞赛ID（参考 contests.json 中的编号）
# ============================================================
# Excel列索引(1-based): B=2, C=3, D=4, E=5, F=6
A_CLASS_CONTEST_COLUMNS = {
    2: "24",   # B列: 全国中学生数学奥林匹克竞赛
    3: "25",   # C列: 全国中学生物理奥林匹克竞赛
    4: "26",   # D列: 全国中学生化学奥林匹克竞赛
    5: "27",   # E列: 全国中学生生物学奥林匹克竞赛
    6: "28",   # F列: 全国中学生信息学奥林匹克竞赛
}

# ============================================================
# 竞赛获奖等级文字 → 数值映射
# ============================================================
CONTEST_LEVEL_MAP = {
    "省三": 6,
    "省二": 7,
    "省一": 8,
    "国三": 9,
    "国二": 10,
    "国一": 11,
}

# ============================================================
# B类考试列 → 考试ID
# ============================================================
# B=2(高一下期末), C=3(高二上期末), D=4(高二下期末),
# E=5(高三上期末), F=6(一模), G=7(二模)
B_CLASS_EXAM_COLUMNS = {
    2: "g1s2",   # 高一下期末
    3: "g2s1",   # 高二上期末
    4: "g2s2",   # 高二下期末
    5: "g3s1",   # 高三上期末
    6: "m1",     # 一模
    7: "m2",     # 二模
}

# ============================================================
# B类学校等级列 → rank_requirements 键
# ============================================================
# H=8(高品质示范高中), I=9(建设立项高中), J=10(四星高中), K=11(其他中学)
B_CLASS_LEVEL_COLUMNS = {
    8:  "high_school_level_1",   # 高品质示范高中
    9:  "high_school_level_3",   # 建设立项高中（首批建设培育学校）
    10: "high_school_level_2",   # 四星高中
    11: "high_school_level_0",   # 其他中学
}


def parse_a_class(filepath):
    """
    解析 A类院校要求.xlsx，生成 cqaa_contest 和 cqaa_mock_exam。

    A类Excel结构 (第1行为表头，第2行起为数据)：
    - A列: 院校名称
    - B-F列: 五大学科竞赛要求（"省一"/"省二"/... 或 "建议"）
    - H列: 一模分数/排名
    - I列: 二模分数/排名
    - 值 >= 1 表示裸分, 值 < 1 表示排名百分比
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    cqaa_contest = {}
    cqaa_mock_exam = {}

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        name = row[0].value  # A列: 院校名称
        if not name:
            continue
        name = str(name).strip()

        school_id = SCHOOL_ID_MAP.get(name)
        if not school_id:
            print(f"[A类] 警告: 未找到院校 '{name}' 的ID映射，跳过")
            continue

        # ---------- 竞赛规则 ----------
        contests = {}
        for col_idx, contest_id in A_CLASS_CONTEST_COLUMNS.items():
            cell_value = row[col_idx - 1].value
            if cell_value and str(cell_value).strip() in CONTEST_LEVEL_MAP:
                contests[contest_id] = CONTEST_LEVEL_MAP[str(cell_value).strip()]
        # 只有存在具体竞赛要求（非"建议"）的院校才加入
        if contests:
            cqaa_contest[school_id] = {
                "name": name,
                "contests": contests,
            }

        # ---------- 模考成绩规则 ----------
        m1_value = row[7].value   # H列: 一模
        m2_value = row[8].value   # I列: 二模

        if m1_value is not None or m2_value is not None:
            school_exam = {"name": name}

            if m1_value is not None:
                if m1_value >= 1:
                    school_exam["m1"] = {"score": int(m1_value)}
                else:
                    school_exam["m1"] = {"rank": int(round(m1_value * 100))}

            if m2_value is not None:
                if m2_value >= 1:
                    school_exam["m2"] = {"score": int(m2_value)}
                else:
                    school_exam["m2"] = {"rank": int(round(m2_value * 100))}

            cqaa_mock_exam[school_id] = school_exam

    wb.close()
    return cqaa_contest, cqaa_mock_exam


def parse_b_class(filepath):
    """
    解析 B类院校成绩要求（更新版）.xlsx，生成 cqab_mock_exam。

    B类Excel结构 (第2行为表头，第3行起为数据)：
    - A列: 院校名称
    - B-G列: 考试勾选（"√" 表示需要参考）
    - H-K列: 不同学校等级的排名百分比要求（小数，如 0.3 = 30%）
    - L列: 备注（含"选其中N个"时，out_of_rank_allowed = 总考试数 - N）
    """
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active

    cqab_mock_exam = {}

    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        name = row[0].value  # A列: 院校名称
        if not name:
            continue
        name = str(name).strip()

        school_id = SCHOOL_ID_MAP.get(name)
        if not school_id:
            print(f"[B类] 警告: 未找到院校 '{name}' 的ID映射，跳过")
            continue

        # ---------- 需要参考的考试 ----------
        required_exams = []
        for col_idx, exam_id in B_CLASS_EXAM_COLUMNS.items():
            cell_value = row[col_idx - 1].value
            if cell_value and str(cell_value).strip() == "√":
                required_exams.append(exam_id)

        # ---------- 排名百分比要求 ----------
        rank_requirements = {}
        for col_idx, level_key in B_CLASS_LEVEL_COLUMNS.items():
            cell_value = row[col_idx - 1].value
            if cell_value is not None:
                rank_requirements[level_key] = int(round(float(cell_value) * 100))
            else:
                rank_requirements[level_key] = 0

        # ---------- 允许超出排名区间的次数 ----------
        note = row[11].value  # L列: 备注
        out_of_rank_allowed = 0
        if note:
            match = re.search(r"选其中(\d+)个", str(note))
            if match:
                required_count = int(match.group(1))
                out_of_rank_allowed = len(required_exams) - required_count

        cqab_mock_exam[school_id] = {
            "name": name,
            "required_exams": required_exams,
            "rank_requirements": rank_requirements,
            "out_of_rank_allowed": out_of_rank_allowed,
        }

    wb.close()
    return cqab_mock_exam


def main():
    # 解析两个 Excel 文件
    cqaa_contest, cqaa_mock_exam = parse_a_class("A类院校要求.xlsx")
    cqab_mock_exam = parse_b_class("B类院校成绩要求（更新版）.xlsx")

    # 从已有 rules.json 中保留 cqab_contest（B类竞赛规则不在 Excel 中）
    with open("rules.json", "r", encoding="utf-8") as f:
        existing_rules = json.load(f)

    # 构建完整 rules 结构
    rules = {
        "cqaa_contest": cqaa_contest,
        "cqaa_mock_exam": cqaa_mock_exam,
        "cqab_contest": existing_rules.get("cqab_contest", {}),
        "cqab_mock_exam": cqab_mock_exam,
    }

    # 输出 JSON 文件
    output_path = "rules_generated.json"
    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(rules, f, ensure_ascii=False, indent=2)

    print(f"成功生成 {output_path}")
    print(f"  cqaa_contest:   {len(cqaa_contest)} 所院校")
    print(f"  cqaa_mock_exam: {len(cqaa_mock_exam)} 所院校")
    print(f"  cqab_contest:   {len(existing_rules.get('cqab_contest', {}))} 所院校")
    print(f"  cqab_mock_exam: {len(cqab_mock_exam)} 所院校")


if __name__ == "__main__":
    main()
