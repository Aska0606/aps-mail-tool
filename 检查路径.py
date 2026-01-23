# -*- coding: utf-8 -*-
"""
检查打包路径配置
"""
import os
import sys

script_dir = os.path.dirname(os.path.abspath(__file__))
print(f"脚本目录: {script_dir}")

main_script = os.path.join(script_dir, "APS郵件工具v05.py")
print(f"主脚本: {main_script}")
print(f"主脚本存在: {os.path.exists(main_script)}")

resource_dir = os.path.join(script_dir, "Resource")
print(f"\nResource文件夹: {resource_dir}")
print(f"Resource文件夹存在: {os.path.exists(resource_dir)}")

if os.path.exists(resource_dir):
    contents = os.listdir(resource_dir)
    print(f"Resource文件夹内容 ({len(contents)} 项):")
    for item in contents[:10]:
        print(f"  - {item}")
    if len(contents) > 10:
        print(f"  ... 还有 {len(contents) - 10} 项")

# 检查 --add-data 参数格式
if sys.platform == 'win32':
    add_data_sep = ';'
else:
    add_data_sep = ':'

resource_data = f'{resource_dir}{add_data_sep}Resource'
print(f"\n--add-data 参数: {resource_data}")

print("\n路径检查完成！")

