<p><img src="docs/media/cover.png" alt="XB Workbench 实际界面与工作流程"></p>

# XB Workbench · 审计出稿

把 Excel 底稿变成 Word 报告。Word 模板 + Excel 底稿 → Word / 精排 PDF。

[下载 Windows 版](https://github.com/Aiys-explore/xb-workbench/releases) · [交互式界面介绍](https://aiys-explore.github.io/xb-workbench/#xb) · [截图与操作步骤](docs/workflow.md)

## 功能亮点

- **模板随事件锁定**　每个产品可按年报、季报等类型配置自己的 Word 模板。事件沿用创建时的字段和规则。
- **底稿可追溯**　工作簿保留原有工作表，input_data 按 Field ID 取数，Source 可指向底稿。
- **差异在出稿前显现**　支持表内合计、主表与附注、跨期勾稽、条件必填与阻断。编辑草稿后可重跑 Check。

## 上手流程

1. 从 Releases 下载 Windows x64 便携包，解压到可写目录。
2. 双击 `Start XB Workbench.cmd` 启动普通工作台，或双击 `Start XB Demo.cmd` 打开隔离的 Harbor 虚构示例。
3. 在事件管理打开「Harbor 2026 年报演示」，选择 `examples/Harbor - input TEST.xlsx`。核对 12 个字段和 6 条 Check。
4. 进入章节预览。按字段或文字直接编辑，重跑 Check，通过后下载 Word 或精排 PDF。

现实工作簿请从当前事件下载空表，保留 `AFS_Meta`，在 `input_data` 填写 `Value` 与可选 `Source`。公开示例的 Excel 与便携包内的演示事件配对。新建事件使用它自己生成的空表。

## 无网络与无管理员权限

模板扫描、Excel 导入、校验、章节编辑、Word 导出可以在断网时使用。便携包自带运行时，使用普通账户即可启动。精排 PDF 需要已安装的桌面 Word。Copilot、云盘同步与获取更新需要各自的网络或账户。

## 从源码运行

准备 Python 3.14 和依赖，执行 `python -m pip install -r requirements.txt`，再运行 `python app/workbench.py`。程序监听 `127.0.0.1`。用户数据写在独立工作台目录，个别功能需对应 Office。

## 界面预览

![配置模板](docs/media/template.png)
