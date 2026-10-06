# 电子发票管理助手

拖放 / 浏览加载 PDF 电子发票，解析票面信息并导出 Excel；支持打开国家税务总局发票查验平台。

## 功能

- 拖放或选择多个 PDF 发票批量解析
- 展示发票汇总与明细行
- 导出 Excel（汇总 + 明细）
- 一键打开发票查验网站，双击表格字段可复制粘贴查验

## 环境要求

- Windows
- Python 3.10+

## 安装与运行

```bash
pip install -r requirements.txt
python run.py
```

## 依赖

见 `requirements.txt`（CustomTkinter、PyMuPDF、openpyxl、tkinterdnd2 等）。
