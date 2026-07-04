# 内置依赖

本目录内置了程序运行所需的 Python 依赖：

- `openpyxl`
- `et_xmlfile`

主程序会优先从这里加载依赖，因此拷贝整个文件夹到其他电脑后，一般不需要联网安装依赖。

如果希望使用虚拟环境，可以运行：

```bash
python3 setup_environment.py
```

Windows 可以运行：

```bat
py setup_environment.py
```
