# Events 数据处理说明

## 数据来源

原始数据为各高校的招生简章文档（`.docx` / `.pdf`），存放在 `数据/` 目录下，按类别和院校分文件夹组织：

```
数据/
├── 招生简章/          → 强基计划（qiangji），共 38 所院校
├── 综评院校/
│   ├── 综评A类/       → 综合素质评价A类（cqaa），共 12 所院校
│   └── 综评B类/       → 综合素质评价B类（cqab），共 11 所院校
```

每个院校文件夹下包含对应的招生简章 Word/PDF 文件。

## 处理思路

### 1. 文本提取

- 使用 `python-docx` 库读取 `.docx` 文件中的段落文本和表格内容
- 使用 `pdfplumber` 库读取 `.pdf` 文件中的文本
- 对于每个院校文件夹，优先选取文件名包含"招生简章"或"招生"的文件作为主文档

### 2. AI 文本理解（Kimi API）

由于招生简章是非结构化的自然语言文本，时间信息散布在各段落中，直接用正则提取不够准确。因此调用 **Kimi（Moonshot）大模型 API** 进行语义理解和结构化提取：

- 模型：`moonshot-v1-auto`
- 将提取到的文本连同提取规则一起发送给 API
- API 返回结构化的 JSON 数组，包含时间、描述、是否近似等字段

### 3. 提取规则

提示词中要求 API 按以下规则提取：

- 提取报名、截止、考试、公布结果、打印准考证、确认、缴费、体测等关键时间节点
- 精确日期 → `approximate: false`
- 模糊表述（如"X月中旬"、"高考后"）→ `approximate: true`，同时估计一个合理日期
- 有明确日期范围的事件 → 同时设置 `time` 和 `time_end`
- 按时间先后排序

### 4. 数据组织

最终按 `events.json` 的格式组织输出：

```json
{
    "qiangji": {
        "院校ID": [
            {
                "time": "2025-04-23",
                "time_end": "2025-05-10",
                "description": "强基计划网上报名",
                "approximate": false
            }
        ]
    },
    "cqaa": { ... },
    "cqab": { ... }
}
```

院校名称到院校 ID 的映射通过 `majors.json` 中的数据和现有 `events.json` 中的记录整理得出。

## 处理结果

- 共处理 **61 所院校**，提取 **322 个事件**
- 输出文件：`events_output.json`
- 处理脚本：`process_events.py`
- 运行日志：`process_events.log`

## 依赖

```
python-docx
pdfplumber
openai
```

API Key 存放在项目根目录的 `apikey` 文件中，调用 Kimi（Moonshot）API。
