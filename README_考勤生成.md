# 月度考勤生成工具使用说明

## 必须准备什么

程序运行必须有两个 Excel 文件：

1. 考勤模板
2. 当月交接班记录

其中，人员姓名必须写在考勤模板里。默认读取：

```text
工作表：考勤表
姓名列：C
人员行：5-40
日期列：D-AH
```

如果你的模板不同，请修改 `attendance_config.json`。

## 文件应该放哪里

```text
01_模板/          放考勤模板
02_交接班记录/    放当月交接班记录
03_生成结果/      自动生成的考勤表
04_统计报告/      统计报告和 AI 检查报告
05_运行日志/      运行日志
```

默认模板文件名：

```text
考勤表模板.xlsx
```

## 每月怎么用

1. 把模板放到 `01_模板/`。
2. 把当月交接班记录放到 `02_交接班记录/`。
3. 双击运行脚本，或使用命令行：

```bash
python3 generate_attendance.py --handover "2026年6月交接班记录.xlsx"
```

4. 生成结果会进入 `03_生成结果/对应月份/`。
5. 统计报告会进入 `04_统计报告/对应月份/`。

## 人员姓名怎么处理

为了避免泄露企业敏感信息，GitHub 仓库不保存真实人员姓名。

实际使用时，请在本地模板中填写人员姓名。程序会根据模板姓名去交接班记录里查找：

- 当班人员：填 `夜`、`白`、`中`
- 备班人员：填 `√`
- 没有排班也没有备班：填 `休`

行政班/专工人员可在本地 `attendance_config.json` 的 `admin_names` 中填写。

## DeepSeek API 检查

默认不启用，不会联网。

启用需要：

1. `attendance_config.json` 中设置：

```json
"enabled": true
```

2. 填写 API Key，推荐用环境变量：

```bash
export DEEPSEEK_API_KEY="your-api-key"
```

Windows PowerShell：

```powershell
$env:DEEPSEEK_API_KEY="your-api-key"
```

AI 检查只做辅助，最终仍需人工确认。
