# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import messagebox
import os
from expander import expand_with_llm
from docx_formatter import build_docx


def generate_doc():
    # 1. 获取输入内容
    text = input_text.get("1.0", "end-1c").strip()

    # 2. 校验
    if not text:
        messagebox.showwarning("提示", "请输入文字！")
        return
    if len(text) >= 50:
        messagebox.showwarning("提示", f"字数超限！当前{len(text)}字，请控制在50字以内。")
        return

    # 3. 禁用按钮，防止重复点击
    btn_generate.config(state=tk.DISABLED, text="AI 疯狂扩写中，请稍候...")
    root.update()

    try:
        # 调用本地 AI
        doc_data = expand_with_llm(text)
        # 生成 Word
        out_name = f"公文生成_{text[:10]}.docx"  # 取前10个字做文件名
        build_docx(doc_data, out_name)

        messagebox.showinfo("成功", f"公文已生成！\n文件保存在当前目录：{out_name}")
    except Exception as e:
        messagebox.showerror("错误", f"生成失败，请确保本地 Ollama 已启动。\n错误信息：{e}")
    finally:
        # 恢复按钮
        btn_generate.config(state=tk.NORMAL, text="一键扩写并排版")


# --- 构建界面 ---
root = tk.Tk()
root.title("基于本地AI的公文扩写排版系统 (完全离线版)")
root.geometry("500x400")
root.configure(padx=20, pady=20)

# 标签
label = tk.Label(root, text="请输入50字以内的核心内容：", font=("微软雅黑", 12, "bold"))
label.pack(anchor="w", pady=(0, 10))

# 文本框
input_text = tk.Text(root, height=6, font=("微软雅黑", 12), wrap="word")
input_text.pack(fill=tk.X, pady=(0, 15))

# 按钮
btn_generate = tk.Button(root, text="一键扩写并排版", font=("微软雅黑", 12), bg="#4CAF50", fg="white",
                         command=generate_doc)
btn_generate.pack(fill=tk.X, ipady=5)

# 说明
info_label = tk.Label(root, text="注意：请在断网状态下运行，本程序已连接本地 Qwen2.5:7b 模型", fg="gray")
info_label.pack(side=tk.BOTTOM, pady=10)

# 运行
root.mainloop()