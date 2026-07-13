# -*- coding: utf-8 -*-
"""合并多个Excel文件到同一个文件"""
import pandas as pd
import os, glob

print("="*40)
print("Excel文件合并工具")
print("="*40)
path = input("请输入Excel文件所在文件夹路径（直接回车用当前目录）: ").strip()
if not path: path = "."
pattern = input("请输入文件名匹配模式（如 *.xlsx，直接回车默认 *.xlsx）: ").strip()
if not pattern: pattern = "*.xlsx"

files = glob.glob(os.path.join(path, pattern))
if not files:
    print("未找到匹配的Excel文件！")
    input("按回车退出...")
    exit()

print(f"找到 {len(files)} 个文件，正在合并...")
all_data = []
for f in files:
    try:
        df = pd.read_excel(f)
        df['来源文件'] = os.path.basename(f)
        all_data.append(df)
        print(f"  ✓ {os.path.basename(f)} ({len(df)}行)")
    except Exception as e:
        print(f"  ✗ {os.path.basename(f)} 读取失败: {e}")

if all_data:
    result = pd.concat(all_data, ignore_index=True)
    output = "合并结果.xlsx"
    result.to_excel(output, index=False)
    print(f"\n✅ 合并完成！共 {len(result)} 行数据")
    print(f"   输出文件: {output}")
else:
    print("没有成功读取任何文件！")
input("按回车退出...")
