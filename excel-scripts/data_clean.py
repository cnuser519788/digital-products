# -*- coding: utf-8 -*-
"""数据清洗工具：去除空格、空行、重复数据"""
import pandas as pd
import os

print("="*40)
print("数据清洗工具")
print("="*40)
f = input("请输入Excel文件路径: ").strip().strip('"').strip("'")
if not os.path.exists(f): print("文件不存在！"); input(); exit()
df = pd.read_excel(f)
print(f"原始数据：{len(df)}行 x {len(df.columns)}列")
df = df.dropna(how='all')
df = df.map(lambda x: x.strip() if isinstance(x, str) else x)
df = df.drop_duplicates()
name, ext = os.path.splitext(f)
out = f"{name}_已清洗{ext}"
df.to_excel(out, index=False)
print(f"✅ 清洗完成：{len(df)}行 x {len(df.columns)}列")
print(f"   已保存: {os.path.basename(out)}")
input("按回车退出...")
