# 数据治理价格匹配小工具 v1.2.0

price.py 是程序入口，包含界面、批量匹配和结果写入。validator.py 包含交付格式校验规则。

## 在 Windows 上重新打包

安装 64 位 Python 3.12，保留 Python Launcher 和 Tcl/Tk。解压后双击 build.bat，首次安装依赖需要联网。生成的单文件程序位于 dist 目录。交付时只需发送 EXE。

构建脚本使用 requirements.txt 中的版本。原构建生成的 价格匹配.spec 另附备查，使用该配置直接构建时输出名为价格匹配.exe。

## 开发运行

在源码目录执行以下命令。

    py -3.12 -m venv .venv
    .venv\Scripts\python.exe -m pip install -r requirements.txt
    .venv\Scripts\python.exe price.py

源码包不包含业务表格、虚拟环境或 EXE。
