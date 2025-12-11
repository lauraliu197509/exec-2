import sys

try:
    import flask
    print(f"Flask版本: {flask.__version__}")
except ImportError:
    print("Flask未安装")
    
try:
    import openpyxl
    print(f"openpyxl版本: {openpyxl.__version__}")
except ImportError:
    print("openpyxl未安装")

print(f"Python版本: {sys.version}")
print("当前工作目录:", sys.path[0])
