# Monthly Attendance Generator

一个通用的月度考勤生成工具：根据交接班记录和 Excel 考勤模板，自动生成当月考勤表、统计报告、运行日志，并可选接入 DeepSeek API 做 AI 辅助复核。

## 隐私原则

本 GitHub 版本不包含真实员工姓名、员工号、交接班记录或考勤结果。

程序真正执行时需要人员姓名，但人员姓名应放在你自己的 Excel 模板里，而不是写进公开仓库：

- 默认读取 `考勤表` 工作表。
- 默认读取 `C5:C40` 的人员姓名。
- 如果模板里没有人员姓名，程序会停止并提示。

## 目录

```text
01_模板/          放本地 Excel 考勤模板
02_交接班记录/    放本地当月交接班记录
03_生成结果/      程序输出的考勤表
04_统计报告/      统计 Excel、CSV、AI 检查报告
05_运行日志/      JSON 运行日志
```

真实业务数据默认被 `.gitignore` 排除。

## 快速开始

1. 把自己的 Excel 模板放入 `01_模板/`，默认文件名为：

```text
考勤表模板.xlsx
```

2. 模板中按配置填写人员姓名。默认配置读取：

```text
工作表：考勤表
姓名列：C
人员行：5-40
日期列：D-AH
```

3. 把当月交接班记录放入 `02_交接班记录/`。

4. 运行：

```bash
python3 generate_attendance.py --handover "2026年6月交接班记录.xlsx"
```

Windows 可用：

```bat
py generate_attendance.py --handover "2026年6月交接班记录.xlsx"
```

也可以双击：

- `运行_考勤生成_Mac.command`
- `运行_考勤生成_Windows.bat`

## DeepSeek AI 检查

默认关闭，不联网。启用方式见 `attendance_config.json` 中的 `deepseek_check`。

建议使用环境变量保存 API Key，不要把 Key 提交到 GitHub：

```bash
export DEEPSEEK_API_KEY="your-api-key"
```

## 配置

主要配置在 `attendance_config.json`：

- `sheet_name`：考勤工作表名称
- `target`：姓名列、日期列、人员行范围
- `source_columns`：交接班记录中的日期、班次、当班人员、备班人员列
- `admin_names`：行政班/专工人员名单，建议仅在本地私有配置中填写真实姓名
- `holidays` / `extra_workdays`：节假日和调休上班日

完整中文说明见：

[README_考勤生成.md](README_考勤生成.md)

## 开发者与联系

- 开发者：杨霖明
- 联系邮箱：[likingsexual@outlook.com](mailto:likingsexual@outlook.com)

## 支持项目

如果本项目对您有所帮助，欢迎通过支付宝口令红包给予自愿赞赏。您可以将红包口令发送至上述联系邮箱。赞赏完全出于自愿，不构成付费服务、技术支持或功能更新承诺。
