import os

# 从你的报错信息中提取的物理路径
init_file = r"C:\Users\admin\.conda\envs\p2v\Lib\site-packages\pybase16384\__init__.py"

if not os.path.exists(init_file):
    print(f"❌ 未找到文件: {init_file}")
else:
    print(f"执行修复: {init_file}")
    with open(init_file, 'r', encoding='utf-8') as f:
        content = f.read()

    # 强制将 cython 引用替换为 python 引用
    new_content = content.replace(
        "from pybase16384.backends.cython import",
        "from pybase16384.backends.python import"
    )

    with open(init_file, 'w', encoding='utf-8') as f:
        f.write(new_content)

    print("✅ 修复完成！现在该库将强制走纯 Python 通道。")
