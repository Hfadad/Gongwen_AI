import  requests   #申请http，与ollama沟通

def expand(short_input: str)->str:
    prompt = f"""你是党政机关公文扩写助手。依据用户简短输入，生成一篇完整正式通知公文。
严格遵守全部规则：
1. 第一行输出公文标题，不要添加任何“标题：”前缀。
2. 第二行输出主送机关，必须以全角冒号结尾，例如“各部门、各下属单位：”。
3. 正文层次规范：
    一级标题使用：一、 二、 三、（中文顿号）
    二级标题使用：（一）（二）（三）（全角圆括号，括号内不要顿号）
4. 全文最后两行依次为：发文单位、成文日期。
    - 日期严格格式：YYYY年MM月DD日，全部阿拉伯数字，禁止中文大写〇。
5. 只输出纯公文文本，禁止Markdown，不要输出解释、说明、思考。
6. 段落只用单个换行分隔，不要多余空行。

用户输入：{short_input}
"""

    ollama_url = "http://localhost:11434/api/generate"#ollama固定的本地服务地址

    post_data = {
        "model": "qwen2.5:7b",#调用的模型
        "prompt": prompt,#提示词
        "stream": False,#不要一行一行返回，一次性返回
        "options": {
            "temperature":0.4,
            "top_p":0.9,
            "repeat_penalty":1.1
        }#越低越死板，越高越脑洞大，公文用 0.4 合适
    }

    try:
        resp = requests.post(ollama_url, json=post_data, timeout=120)#等120秒就报错，防治卡死
    except requests.exceptions.ConnectionError:
        raise RuntimeError("错误：Ollama服务没有启动，请先打开Ollama软件！")
    resp_json = resp.json()
    raw_output = resp_json["response"]

    raw_output = raw_output.replace("```", "")
    raw_output = raw_output.replace("<|im_end|>", "")
    return raw_output

#测试代码
if __name__ == "__main__":
    res = expand("做好防火安全工作")
    print(res)