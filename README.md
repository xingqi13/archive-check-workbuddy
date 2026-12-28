# 工程资料归档查漏助手 1.0.0

按清单分组检查工程归档目录，标出疑似缺件、份数不足、重复文件和同名异版，提供相对路径、Excel 核查表及 Markdown 摘要。需本机 Python 和 openpyxl。

[下载 WorkBuddy 安装包](https://github.com/xingqi13/archive-check-workbuddy/releases/download/v1.0.0/openbox-archive-check-workbuddy-1.0.0.zip)。请选用文件名以 -workbuddy-1.0.0.zip 结尾的附件，GitHub 自动生成的源码压缩包不能直接导入。

## 在 WorkBuddy 中使用

导入上述 ZIP，在本机准备 Python 3.10 或更高版本及 openpyxl 3.1。仅对有权限的文件副本操作。用 Excel 或 UTF-8 CSV 写明分组、资料项、关键词，指定要检查的目录与份数。

> 按交付清单分项目检查合同、交底和验收资料，列出未检出项及对应目录。

## 试跑虚构样例

在解压的源码仓库根目录运行以下命令。示例生成器将创建 demo 文件夹，结果保存到新目录 result。再次运行请使用独立的工作目录。

```sh
python -m pip install -r requirements.txt
python -B examples/make_demo.py
python -B openbox-archive-check/scripts/check.py --root demo/交付副本 --list demo/清单.xlsx --out result
```

4 项清单中有 1 项未检出、1 项份数不足、1 项待复核、1 项候选足数。两份同内容的照片清单只计一份。

## 使用边界

文件名和内容摘要只能帮助查漏，签字、盖章与正文是否符合要求仍需人工判断。 详见 [技能说明](openbox-archive-check/SKILL.md)。请勿在公开问题区提交项目原件、合同或收款流水。

## 下载校验

SHA-256 `565fb244c39fb36ff4f210136d2ae735716d03eb568693e0e3960cdeba9fd7d4`

版权归开箱工场所有。源码和安装包可公开查看、下载，其他权利见 [LICENSE](LICENSE)。
