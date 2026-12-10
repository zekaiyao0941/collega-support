# 报告、打印与收尾

## 运行与证据

- 从本人原图或文字回复转录程序语句、已有注释、缩进、交互输入及实际输出。图中显示 `3.000000` 就照录六位小数，同时保留原提示词与输出顺序。教师要求程序有注释时，为没有注释的程序补一句说明逻辑的注释。图中代码看不全时请学生提供源码。
- 优先用学生电脑已有的 C 编译器，每题选少量代表性输入实跑。小修以学生当次授权为准。题目要求与原提交不一致时，保留原始证据，说明差异并让学生选用哪一版。用修订版进报告时，运行实际进报告的同一份代码。在聊天中逐题说明修改、输入、实际输出和验证范围。
- 保留教师 A4 模板的页面和表头。教师规定四号黑体标题、五号宋体正文时，同时应用东亚和西文字体，标题 14 pt，正文和代码 10.5 pt。基本知识留 10 行、每题流程图留 12 行、总结留 12 行是本模板的默认值，按本班教师要求调整。代码保留缩进，图居中并等比缩放。教师允许文字转录时使用可编辑文字。导出后逐页检查字体、分页、题目和手写空间。

## 可选的 Word 脚本

脚本支持五段落的下划线表头模板，会验证字段标签和下划线。其他结构用客户端的 Word、WPS 或文档工具按实际模板填写。具有 Python 3.9 或更新版本及 `python-docx` 时，可以调用 `scripts/build_reports.py`。全部来源已核实并经学生确认或明确免人工核对后，才传 `--confirmed`。清单由助手在任务临时目录生成。

```text
python <技能目录>/scripts/build_reports.py --template <官方模板.docx> --manifest <临时清单.json> --output-dir <临时Word目录> --confirmed
```

以下是合成清单。学号用字符串。每个实验的 `tasks` 只列已核实、可以交付的题目。`code` 是将印入报告的版本。日期要有依据。可选的 `handwriting_lines` 包含 `knowledge`、`flowchart`、`summary`，按教师要求传入相应行数。

```json
{
  "student": {
    "name": "示例同学", "student_id": "00000000", "college": "某学院",
    "department": "某系", "major": "某专业", "location": "实验楼2层", "teacher": "某老师"
  },
  "experiments": [
    {
      "id": "2", "name": "基本循环结构",
      "date": {"year": "2026", "start_month": "10", "start_day": "20", "start_period": "上", "end_month": "10", "end_day": "20", "end_period": "上"},
      "tasks": [
        {
          "index": 1, "title": "示例题", "requirements": "打印示例输出。",
          "code": "#include <stdio.h>\nint main(void) {\n    puts(\"Hello\");\n    return 0;\n}",
          "result": {"text": "Hello", "source": "本人截图转录"}
        }
      ]
    }
  ]
}
```

图片模式使用 `"result": {"images": ["raw/demo-reply_0.png"], "source": "本人上传截图"}`，将图片副本存到清单所在临时目录内并使用相对路径。文字要按列对齐时，在 `result` 里给出厘米数值，例如 `"tab_stops_cm": [3, 6]`，在 `text` 中按原输出保留行列。`source` 用来追溯来源，提交正文只呈现结果。

## 导出和收尾

1. 每个实验导出一份同名 A4 PDF。Word 选择导出文档正文。WPS 文字用「文件」中的「输出为 PDF」，检查批注、修订和附加信息的选项。逐页检查表头、程序、数值、小数位、分页与全部手写区。 [WPS 官方导出说明](https://help.wps.cn/c/docs-ksrm/2104741989903355905)
2. 核对每个实验的 Word 和 PDF 成对且可以打开，再放进专用成果文件夹。已有同名文件或文件正在编辑时，就用新成果文件夹，保留其他文件。验收后关闭本次独立浏览器会话和预览。核验绝对路径和归属，只清理本次助手创建的临时目录。学生提供的模板、证据、原程序、已有项目文件、浏览器个人资料和已安装技能均保留。
3. 使用客户端的本机工具实际打开成果文件夹。能用本机 PowerShell 时，令 `$final` 为已校验的成果文件夹路径，执行下面的命令。无法访问本机文件管理器时，给出本地路径和具体原因。

```powershell
Start-Process -FilePath explorer.exe -ArgumentList ('"{0}"' -f (Get-Item -LiteralPath $final).FullName)
```
