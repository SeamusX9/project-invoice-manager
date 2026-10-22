# 电子发票管理助手

拖放 / 浏览加载 PDF 电子发票，解析票面信息并导出 Excel；支持打开国家税务总局发票查验平台。

## 功能

- 拖放或选择多个 PDF 发票批量解析
- 展示发票汇总与明细行
- 导出 Excel（汇总 + 明细）
- 一键打开发票查验网站，双击表格字段可复制粘贴查验
- 兼容**单页**与**多页 / 多行**全电发票（跨页明细自动拼接，合计与小计区分）

## 环境要求

- Windows
- Python 3.10+（开发运行）

## 安装与运行

```bash
pip install -r requirements.txt
python run.py
```

建议使用独立虚拟环境，避免本机其它大型库（如 torch）干扰打包。

## 打包独立 exe

```bash
# 方式一：一键脚本（推荐）
build_exe.bat

# 方式二：手动
python -m venv .venv_build
.venv_build\Scripts\pip install -r requirements.txt
.venv_build\Scripts\python -m PyInstaller --noconfirm --clean build_exe.spec
```

产物：`dist\电子发票管理助手.exe`（单文件、无控制台窗口）。

> 请用项目内 `.venv_build` 打包，不要用装有 torch / pandas 等大型库的全局 Python，否则分析阶段会极慢甚至卡住。

## 依赖

见 `requirements.txt`：

- CustomTkinter、tkinterdnd2（界面与拖放）
- PyMuPDF `>=1.24,<2`（PDF 文字提取；勿用 2.x，会额外拉取 onnxruntime）
- openpyxl（Excel 导出）
- PyInstaller（可选，仅打包需要）
