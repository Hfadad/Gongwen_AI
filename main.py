# main.py
from expander import expand
from formatter import plaintext_to_gov_docx

def main():
    user_input = input("请输入50字以内公文描述：")
    if len(user_input) > 50:
        print("超过50字！")
        return

    print("正在调用模型扩写……")
    text = expand(user_input)
    print("开始生成Word")
    plaintext_to_gov_docx(text, "output.docx")
    print("完成")

if __name__ == "__main__":
    main()
