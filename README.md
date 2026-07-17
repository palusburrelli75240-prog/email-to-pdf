# 邮件转 PDF（MSG / EML）

一款完全在本机运行的邮件归档工具。支持将 Outlook `.msg` 和通用 `.eml` 邮件批量转换为 PDF，同时把附件按邮件单独保存。

## 功能

- MSG 与 EML 混合批量选择
- 扫描文件夹及全部子文件夹
- 邮件主题、发件人、收件人、抄送、时间和正文生成 A4 PDF
- 附件原名提取到每封邮件的 `附件` 子目录
- SHA-256 内容级重复识别，改名后的相同邮件仍能识别
- 记录重复邮件和转换失败邮件
- 保存上次输出位置，可在同一窗口连续转换
- 本地处理，不上传、不修改原始邮件
- 中文 Claude 风格界面

## 下载使用（推荐）

普通用户无需安装 Python。请进入 [Releases 下载页](https://github.com/palusburrelli75240-prog/email-to-pdf/releases/latest)，下载对应系统：

- [macOS 版本](https://github.com/palusburrelli75240-prog/email-to-pdf/releases/latest/download/EmailToPDF-macOS.zip)
- [Windows 版本](https://github.com/palusburrelli75240-prog/email-to-pdf/releases/latest/download/EmailToPDF-Windows.zip)

解压后：

- macOS：打开 `邮件转PDF.app`
- Windows：双击 `邮件转PDF.exe`

未签名应用首次运行时，系统可能显示安全提示。macOS 可在“系统设置 → 隐私与安全性”中确认打开；Windows 可在 SmartScreen 中选择“更多信息 → 仍要运行”。公开正式分发建议后续增加代码签名。

## 使用方法

1. 点击“多选邮件”选择一封或多封 MSG/EML，或点击“扫描文件夹”。
2. 选择保存位置。
3. 点击“开始转换”。
4. 每封邮件会生成一个独立文件夹，内含 PDF 和 `附件` 子目录。

重复邮件不会再次生成。输出目录中会保存 `.email_conversion_index.json` 用于以后识别已转换邮件，请勿随意删除。

## 从源码运行

需要 Python 3.10 或以上：

```bash
python -m pip install -r requirements.txt
python email_to_pdf.py
```

## 隐私说明

程序不包含网络上传功能。邮件正文、联系人、附件和生成的 PDF 均只保存在用户选择的本机目录中。程序仅在用户配置目录保存“上次输出位置”。

## 开源许可

本项目使用 MIT License。第三方依赖遵循各自许可证。
