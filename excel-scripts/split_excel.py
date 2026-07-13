# -*- coding: utf-8 -*-
"""按行数拆分Excel文件"""
import pandas as pd
import os

print("="*40)
print("Excel文件拆分工具")
print("="*40)
f = input("请输入Excel文件路径: ").strip().strip('"').strip("'")
if not os.path.exists(f): print("文件不存在！"); input(); exit()
rows = int(input("每个文件保留多少行？(不含表头): ").strip())
df = pd.read_excel(f)
total = len(df)
name, ext = os.path.splitext(f)
os.makedirs(f"{name}_拆分结果", exist_ok=True)
for i in range(0, total, rows):
    part = df.iloc[i:i+rows]
    out = f"{name}_拆分结果/第{i//rows+1}部分{ext}"
    part.to_excel(out, index=False)
    print(f"  ✓ 第{i//rows+1}部分 ({len(part)}行)")
print(f"✅ 拆分完成！共 {(total + rows - 1)//rows} 个文件")
input("按回车退出...")
