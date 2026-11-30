# -*- coding: utf-8 -*-
import requests


def expand_with_llm(short_text: str) -> dict:
    # 万能版提示词：不限主题，只要求结构完整、语体规范
    prompt = f"""你是一名专业的文字编辑。请将用户输入的简短文字，扩写为一篇结构完整的文章。
【文本结构要求】（请严格遵守）：
1. 第一行必须输出文章标题（不要加“标题：”两个字）。
2. 第二行必须输出主送机关（以全角冒号结尾，如“各有关单位：”）。
3. 中间部分输出正文，正文必须分条列出，用“一、”“二、”作为段落标号。
4. 最后两行必须输出落款单位和日期。注意：直接写单位名称（如“××办公室”）和日期（如“2024年×月×日”），绝对不要写“落款单位：”或“日期：”等前缀。
5. 直接输出纯文本，绝对不能使用任何 Markdown 格式（如 **、# 等）。

用户输入：{short_text}
"""
    resp = requests.post("http://localhost:11434/api/generate", json={
        "model": "qwen2.5:7b",
        "prompt": prompt,
        "stream": False,
        "options": {"temperature": 0.4, "top_p": 0.9}  # 稍微调高一点温度，让文字更生动
    })

    result_text = resp.json()["response"]
    # 按行切分，过滤空行
    lines = [line.strip() for line in result_text.split('\n') if line.strip()]
    return {"lines": lines}# -*- coding: utf-8 -*-
import requests

def expand_with_llm(short_text: str) -> dict:
    # 模型只负责扩写，排版是在docx_formatter里
    prompt = f"""你是一名专业的文字编辑。请将用户输入的简短文字，扩写为一篇结构完整的文章。
要求：
1. 必须包含：一个合适的标题、正文（要有详细的论述和分条说明）。
2. 文章语体要正式、规范、流畅（类似公文或正式报告的风格）。
3. 正文部分要有层次，请使用“一、”“二、”等作为段落标号。
4. 结尾请随意编造一个落款单位和日期。
5. 绝对不要输出Markdown格式（不要用**、#等符号），直接输出纯文本，段落之间用换行符隔开。

用户输入：{short_text}
"""
    resp = requests.post("http://localhost:11434/api/generate", json={
        "model": "qwen2.5:7b",
        "prompt": prompt,
        "stream": False,
        "options": {"temperature": 0.4, "top_p": 0.9} # 稍微调高一点温度，让文字更生动
    })

    result_text = resp.json()["response"]
    # 按行切分，过滤空行
    lines = [line.strip() for line in result_text.split('\n') if line.strip()]
    return {"lines": lines}