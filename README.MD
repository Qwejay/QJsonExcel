# 📊 QJsonExcel

**通用 JSON 结构化数据提取与表格转换工具**

[![Python](https://img.shields.io/badge/Python-3.8+-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![PySide6](https://img.shields.io/badge/PySide6-6.0+-41CD52?style=flat-square&logo=qt&logoColor=white)](https://pypi.org/project/PySide6/)
[![Pandas](https://img.shields.io/badge/Pandas-2.0+-150458?style=flat-square&logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![License](https://img.shields.io/badge/License-Apache_2.0-blue.svg?style=flat-square)](LICENSE)
[![Version](https://img.shields.io/badge/Version-v3.7.0-blue?style=flat-square)]()

*一款基于 PySide6 构建的高性能、桌面级 JSON 数据清洗、树形展平与 Excel / CSV 转换工作站。*

[特性亮点](#-特性亮点) •
[快速开始](#-快速开始) •
[使用指南](#-使用指南) •
[单文件打包](#-单文件打包) •
[开源协议](#-开源协议)

</div>

---

## 📖 简介

在处理复杂网络抓包、REST API 响应或数据库导出文件时，JSON 数据往往存在**多层树形嵌套、层级脱节错位、全空列泛滥、包含敏感/冗余哈希**等痛点。

**QJsonExcel** 专为高效数据清洗与表格转换而生。它能够智能下发父级上下文、强力剔除全空与纯空格列、自动转换 Unix 时间戳，并提供 **Excel 级原位内联编辑** 体验，帮助开发者与数据分析师秒级生成干净、标准的表格文件。

---

## ✨ 特性亮点

### 🔀 1. 三合一全能输入工作区
* **文件拖拽**：支持直接拖入 `.json` / `.jsonl` / `.txt` 文件。
* **剪贴板粘贴**：支持粘贴任意 JSON 字符串并提供一键【格式化 JSON】功能。
* **API 接口直拉**：输入 `http(s)://` API 链接，自动直接抓取网络数据并解析。

### 🌲 2. 父子层级上下文穿透 (Parent-Context Propagation)
* 自动解决嵌套 JSON 中“部门-人员”、“订单-商品”等父子层级割裂问题。递归解析时，**父节点的关键属性会自动下发并绑定至子节点记录**，保证导出表格 100% 对齐不错位。

### 🚫 3. 严苛验空与智能降噪算法
* **绝对数学验空**：自动扫描全数据集，100% 擦除包含纯空格 `" "`、`null`、`""` 的全空列。
* **通用系统降噪**：智能匹配并过滤 `password`、`token`、`secret`、`hash` 等内部技术冗余字段。
* **数据去重**：支持一键开启行数据自动去重。

### ✏️ 4. 原生 Excel 级原位内联编辑 (Zero-Popup)
* **表头原位编辑**：双击预览表格表头，直接在表头位置出现输入框修改导出列名，**无任何弹窗打扰**。
* **单元格 100% 满格编辑**：36px 舒适行高，双击单元格高亮蓝色内联框无缝覆盖，大字号清晰不挤压。
* **高对比度视觉**：选中行/列采用深高光蓝与纯白字体，高对比度绝不模糊。

### 🕒 5. 数据智能格式化与自适应列宽
* **时间戳感应**：自动识别 10 位/13 位毫秒级 Unix 时间戳，转换为 `YYYY-MM-DD HH:MM:SS` 标准日期。
* **数组平铺**：将 JSON 数组自动转为逗号分隔字符串。
* **Excel 列宽自适应**：导出 `.xlsx` 时按最长内容智能缩放列宽，绝不截断文本。

### 🔇 6. 极客静默状态栏与自由调比例
* **双向 QSplitter**：支持上下（输入框 vs 预览区）与左右（Schema vs 表格）自由拖拽调节比例。
* **静默状态栏**：彻底废除中断式弹窗，所有解析、格式化与导出反馈均在状态栏温和流转。

---

## 🚀 快速开始

### 前置要求
* **Python**: `3.8` 或更高版本

### 安装步骤

1. **克隆仓库**
   ```bash
   git clone https://github.com/QwejayHuang/QJsonExcel.git
   cd QJsonExcel
   ```

2. **安装依赖**
   ```bash
   pip install PySide6 pandas openpyxl
   ```

3. **运行程序**
   ```bash
   python main.py
   ```

---

## 📖 使用指南

1. **载入数据**：
   * 将 JSON 文件直接拖入上方输入框；或粘贴 JSON 代码/API 链接。
2. **Schema 治理**：
   * 左侧列表实时显示识别出的字段与**数据充实率**。
   * 可通过勾选【隐藏全空列】或【过滤系统冗余字段】进行动态降噪。
3. **表头重命名与编辑**：
   * 在右侧表格中**双击任意表头**，可直接修改导出到 Excel 里的列标题。
   * 在表格单元格上**双击**可直接修改临时预览内容。
4. **数据导出**：
   * 点击底部 `导出数据` 按钮，选择保存为 `.xlsx` (Excel)、`.csv` 或清洗后的 `.json`。

---

## 📦 单文件打包

推荐使用配套的桌面打包工具 [QPyPack](https://github.com/Qwejay/QPyPack) 或 PyInstaller，将本程序打包为独立单文件可执行程序：

```bash
pip install pyinstaller
pyinstaller --noconsole --onefile --name=QJsonExcel QJsonExcel.py
```

---

## 🛠️ 技术栈

* **GUI 框架**: [PySide6](https://pypi.org/project/PySide6/) (Qt for Python 6)
* **数据处理**: [Pandas](https://pandas.pydata.org/)
* **Excel 引擎**: [OpenPyXL](https://openpyxl.readthedocs.io/)
* **矢量渲染**: `QtSvg` (Material Vector Icons)

---

## 📄 开源协议

本项目基于 [Apache License 2.0](LICENSE) 协议开源。你可以自由地使用、修改和商业分发。

```text
Copyright (C) 2026 QwejayHuang

Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

    http://www.apache.org/licenses/LICENSE-2.0
```

---

<div align="center">

**[QJsonExcel](https://github.com/QwejayHuang/QJsonExcel)** • Crafted with ❤️ by [QwejayHuang](https://github.com/QwejayHuang)

</div>
```

---