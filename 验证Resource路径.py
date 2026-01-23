# -*- coding: utf-8 -*-
"""
验证Resource文件夹路径配置
"""
import os
import sys

# 获取脚本目录
script_dir = os.path.dirname(os.path.abspath(__file__))
print(f"脚本目录: {script_dir}")

# Resource文件夹路径
resource_dir = os.path.join(script_dir, "Resource")
print(f"Resource文件夹路径: {resource_dir}")

# 检查是否存在
exists = os.path.exists(resource_dir)
print(f"是否存在: {exists}")

if exists:
    is_dir = os.path.isdir(resource_dir)
    print(f"是文件夹: {is_dir}")
    
    if is_dir:
        try:
            contents = os.listdir(resource_dir)
            print(f"文件夹内容数量: {len(contents)}")
            if contents:
                print("前10项内容:")
                for item in contents[:10]:
                    print(f"  - {item}")
        except Exception as e:
            print(f"无法列出内容: {e}")
else:
    print("\n警告: Resource文件夹不存在！")
    print("将创建空文件夹...")
    try:
        os.makedirs(resource_dir, exist_ok=True)
        print("Resource文件夹已创建")
    except Exception as e:
        print(f"创建失败: {e}")

# 检查 --add-data 参数格式
if sys.platform == 'win32':
    add_data_sep = ';'
else:
    add_data_sep = ':'

resource_data = f'{resource_dir}{add_data_sep}Resource'
print(f"\n--add-data 参数格式: {resource_data}")

print("\n路径验证完成！")

