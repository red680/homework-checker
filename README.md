# 作业自动点名脚本 (homework-checker)

收作业时自动对照班级名单点名:谁没交、谁的文件名写错了,一秒出结果,不用再人工数文件。

## 它能做什么

- 读取班级名单 Excel(需包含"学号""姓名"两列)
- 扫描提交文件夹里的全部文件,从文件名中提取学号和姓名(支持 `学号-姓名.docx` 和 `姓名-学号.docx` 两种格式)
- 输出点名报告:应交/实交人数、未交名单、异常文件(学号写错、重复提交、文件名缺学号等)
- 报告同时保存为 `点名结果.txt`

## 怎么用

```bash
pip install -r requirements.txt
python homework_checker.py --roster 名单.xlsx --folder 提交文件夹
```

仓库里带了 `示例名单.xlsx` 和 `sample_submissions/` 示例文件夹,可以先拿它试跑:

```bash
python homework_checker.py --roster 示例名单.xlsx --folder sample_submissions
```

## 注意

- 真实班级名单含有同学隐私,**切勿上传到公开仓库**。本仓库的示例名单是虚构的。
- 文件名里的学号位数在 8~12 位之间都能识别。

## 后续计划

- [ ] 支持一次检查多个作业文件夹
- [ ] 导出成 Excel 点名表
- [ ] 拖拽式图形界面
