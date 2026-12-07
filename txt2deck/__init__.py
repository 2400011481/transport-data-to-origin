# -*- coding: utf-8 -*-
"""txt2deck —— 配置驱动的「text 数据 → Origin 工程 + PPT」

一句话：给它一份 spec（数据在哪、什么结构、做什么处理、画什么图、PPT 哪页放什么），
它就产出 .opju + png/emf + 组会 pptx。

设计原则
- **spec 是唯一真相来源**：页序、列公式、轴策略全在配置里，改版式不用改代码。
- **每个派生量算两遍**：一遍写成 LabTalk（Origin 里看得见、能手改），一遍纯 Python 镜像
  （供 check 无 Origin 预演、算坐标轴、构建后抽检）。
- **import 时不碰 Origin/PowerPoint**：各模块只在函数内部 import
  `originpro` / `win32com`，所以 check / verify 在没有 Origin 的机器上也能跑。

入口：`python -m txt2deck <check|run|deck|verify> <spec>`
"""
__version__ = '0.3.7'
