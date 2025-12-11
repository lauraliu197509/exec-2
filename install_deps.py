import subprocess
import sys

# 安装依赖包
deps = [
    "Flask==2.3.3",
    "openpyxl==3.1.2",
    "python-dotenv==1.0.0"
]

try:
    for dep in deps:
        print(f"正在安装 {dep}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", dep])
    print("所有依赖安装完成！")
except Exception as e:
    print(f"安装失败: {e}")
