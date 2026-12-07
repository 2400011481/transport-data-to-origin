# 超导输运数据自动绘图与组会报告生成

中文 · [English](README.en.md)

把 LabVIEW 导出的输运测量文本整理成 Origin 工作表、曲线和组会 PowerPoint。每张图用哪个通道、怎样换算单位、放到哪一页，都写在同一份 YAML 配置里。桌面版通过 OLE 嵌入 Origin 图对象，方便在 PPT 中双击编辑。

![两次合成电流扫描的原始数据与计算曲线](examples/preview.png)

图中展示两组**合成数据**。每组扫描从 −50 到 +50 µA，共 101 个点。左侧摘录 60 K 的原始行，右侧比较两组数据按第二通道电压算出的电阻。零电流点的电阻留空。预览将两条曲线放在同一坐标系中便于比较，示例 PPT 配置则把两张图并排放在一页。

## 运行示例

在仓库根目录用 Python 3.11–3.13 执行：

```shell
python -m pip install -e .
python -m txt2deck check examples/transport.yaml
python -m examples.check_hall_pair
```

第一条检查命令会读取两个八列 TSV 文件，计算工作表中的电流、电压和电阻，并列出 **2 张工作表、2 张图、2 页幻灯片**。输出中的零电流提示对应扫描中点。可以改动 [示例配置](examples/transport.yaml) 中的列映射、图例或分页，再运行一次比较结果。

第二条命令演示一个输运分析中容易忽略的问题。两条 Hall 曲线的角度分别为 0° 和 180°，温度、磁场、电流和采样序号相同。第一次给它们相同的重测编号，程序接受配对。第二次只改变重测编号，程序拒绝配对并打印原因。[示例代码](examples/check_hall_pair.py) 调用实际使用的 [配对检查函数](txt2deck/analysis.py)。

## 导出 Origin 工程和 PPT

在装有 Origin 和 Microsoft PowerPoint 的 Windows 桌面环境中，关闭已有 Origin 会话，从仓库根目录执行：

```powershell
python -m pip install -e ".[desktop]"
python -m txt2deck run examples/transport.yaml
python -m txt2deck verify examples/transport.yaml
```

默认配置使用 Origin 的 line 图模板，产物写入 `out/`。工作表同时保存原始列和 Origin 计算公式，程序用 Python 独立计算派生列并核对数值。PPT 按配置中的图名取图，导出后可检查页序和嵌入对象。

## 版本范围

此版本提供实验室工具的命令行核心与合成示例。原实验室版本的一次历史验收记录为 62 页 PPT、236 个嵌入图对象。当前示例已验证数据读取、数值计算、分页计划和 Hall 配对规则。当前运行环境在初始化 Origin COM 时失败，仍需在可用的 Windows 桌面会话复核此示例的原生导出。
