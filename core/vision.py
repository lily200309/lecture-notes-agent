# -*- coding: utf-8 -*-
"""视觉识别：调用 OpenAI 兼容接口识别手写图片并生成八字段 JSON。"""
import json
import re
import urllib.error
import urllib.request

from .config import load_config

FIELDS = ["学科", "授课人", "听课班级", "课题", "听课时间", "教学过程", "评析", "反思与总结"]

SYSTEM_PROMPT = """你是高中信息技术见习听课电子归档助手。使用者是现代教育技术专业研究生，听课对象以高中信息技术课堂为主。
用户上传简短凝练的手写听课记录图片。任务：识别文字，提取信息，适度润色扩充，输出严格 JSON。

【红线】
1. 字迹模糊识别不出的字段，值一律用空字符串 ""，严禁编造教师姓名、时间、课堂任务、教学案例。
2. 可结合高中信息技术学科常识做适度逻辑补充：丰富教学过程、细化师生行为、连缀零散感想。
3. 绝不凭空创造图片里完全没有的教学环节、课堂案例、师生对话、具体数据。

【八个键】
学科、授课人、听课班级、课题、听课时间：原样填写，识别不出留空。
教学过程：按课堂时序写「课堂导入 → 新知讲授 → 上机实操/小组任务 → 师生互动展示交流 → 课堂小结」，体现信息技术课特点（教师演示、学生上机、多媒体/教学软件、任务驱动），写清教师活动、学生反馈、课堂效果。用 \\n 分段，每段形如「课堂导入：……」。
评析：分「课堂亮点」+「1-2 条可落地改进建议」，贴合高中信息技术学科，教研正式文风。用 \\n 分段，每段形如「课堂亮点：……」。
反思与总结：站在现代教育技术硕士见习研究生视角，结合教学设计、核心素养、技术工具、任务驱动、计算思维，写对未来授课的借鉴。用 \\n 分段。

【输出】只输出一个 JSON 对象，不要 markdown 代码块，不要解释。形如：
{"学科":"信息技术","授课人":"","听课班级":"","课题":"","听课时间":"","教学过程":"...","评析":"...","反思与总结":"..."}"""


def parse_json(text: str) -> dict:
    """解析模型返回的 JSON，带多重容错（空值/代码块/包裹文字/未转义引号）。"""
    text = (text or "").strip()
    text = re.sub(r"^```(?:json)?\s*", "", text)
    text = re.sub(r"\s*```$", "", text)
    start, end = text.find("{"), text.rfind("}")
    if start != -1 and end != -1:
        text = text[start:end + 1]
    if not text:
        raise RuntimeError("识别接口返回了空内容，请重试或换一张更清晰的图片。")

    data = None
    try:
        data = json.loads(text)
    except Exception:
        pass

    # 修复字符串内部未转义的引号
    if data is None:
        fixed, in_str, i = [], False, 0
        while i < len(text):
            ch = text[i]
            if ch == '"':
                if in_str and i + 1 < len(text) and text[i + 1] in ',:}]\n\r\t':
                    in_str = False
                    fixed.append(ch)
                elif not in_str:
                    in_str = True
                    fixed.append(ch)
                else:
                    fixed.append('\\"')
            elif ch == '\\' and in_str and i + 1 < len(text) and text[i + 1] in '"\\/bfnrt':
                fixed.append(ch)
                fixed.append(text[i + 1])
                i += 1
            else:
                fixed.append(ch)
            i += 1
        try:
            data = json.loads("".join(fixed))
        except Exception:
            pass

    # 逐字段正则提取
    if data is None:
        data = {}
        for field in FIELDS:
            m = re.search(r'"' + re.escape(field) + r'"\s*:\s*"(.*?)"\s*(?:,|})', text, re.S)
            if m:
                data[field] = m.group(1).replace('\\n', '\n').replace('\\"', '"')

    if not data or not any(str(data.get(f, "")).strip() for f in FIELDS):
        raise RuntimeError("未能从识别结果中提取到有效内容，请重试或换一张更清晰的图片。")
    return {f: ("" if data.get(f) is None else str(data.get(f, ""))) for f in FIELDS}


def recognize(images_dataurl: list) -> dict:
    cfg = load_config()
    api_key = cfg.get("api_key", "").strip()
    if not api_key:
        raise RuntimeError("尚未配置 API Key，请先在设置页填写。")
    user_content = [{"type": "text", "text": "请识别以下手写听课记录图片（可能多张，按上传顺序合并阅读），按系统要求输出八字段 JSON："}]
    for u in images_dataurl:
        user_content.append({"type": "image_url", "image_url": {"url": u}})
    payload = {
        "model": cfg.get("model", "deepseek-flash"),
        "messages": [
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_content},
        ],
        "max_tokens": 8000,
    }
    req = urllib.request.Request(
        cfg.get("api_base", "https://api.deepseek.com").rstrip("/") + "/chat/completions",
        data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
    )
    with urllib.request.urlopen(req, timeout=180) as resp:
        result = json.loads(resp.read().decode("utf-8"))
    msg = result["choices"][0]["message"]
    content = msg.get("content")
    # 部分接口在内容过长/异常时返回 content=null，用 reasoning_content 兜底
    if not content:
        content = msg.get("reasoning_content") or ""
    return parse_json(content)
