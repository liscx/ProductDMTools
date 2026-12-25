# 数据治理价格匹配小工具 v1.3.1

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

## 单价核验

匹配价格后追加单价、核验结果和是否需要人工核验。取内包装规格开头的正数作为除数，多级包装只取第一层。缺列、无有效入数或无有效价格时跳过。按同表同小类和基础单位比较，优先同规格，至少需要 5 条其他样本。低于中位价的一半或高于两倍时标记，结果仅供核查。

单价偏高、单价偏低或样本不足时，是否需要人工核验填“是”。正常填“否”，跳过的行留空。
