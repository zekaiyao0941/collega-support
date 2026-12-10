"""Build the confirmed, local Word reports from a supported A4 template."""

import argparse
import json
import re
import shutil
from datetime import date
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.image.image import Image
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


LABELS = (
    {0: '课程名称', 4: '实验项目名称'},
    {0: '实验项目编号', 4: '实验地点', 11: '成绩评定'},
    {0: '学生姓名', 2: '学号', 4: '学院', 6: '系', 8: '专业', 10: '实验时间',
     12: '年', 14: '月', 16: '日', 18: '午～', 20: '月', 22: '日', 24: '午指导教师'},
)
SLOTS = ({6}, {2, 6, 7, 8}, {1, 3, 5, 7, 9, 11, 13, 15, 17, 19, 21, 23, 26})
LINES = {'knowledge': 10, 'flowchart': 12, 'summary': 12}


def required_text(fields, key):
    value = fields[key]
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f'{key} 必须是有效文字')
    return value


def validate_template(doc):
    if len(doc.paragraphs) != 5 or doc.tables or len(doc.sections) != 1:
        raise ValueError('模板的五段下划线表头结构不匹配，请用 Word 或 WPS 按实际模板填写')
    section = doc.sections[0]
    if abs(section.page_width.cm - 21) > 0.2 or abs(section.page_height.cm - 29.7) > 0.2:
        raise ValueError('模板须为纵向 A4')
    for p, labels, slots, size in zip(doc.paragraphs[1:4], LABELS, SLOTS, (7, 13, 28)):
        if len(p.runs) != size:
            raise ValueError('模板字段分段与脚本不匹配，请按实际模板填写')
        for index, label in labels.items():
            if ''.join(p.runs[index].text.split()) != label:
                raise ValueError(f'模板缺少预期标签“{label}”')
        if not all(p.runs[index].underline for index in slots):
            raise ValueError('模板字段的下划线与脚本不匹配')


def fill_header(doc, student, experiment):
    validate_template(doc)
    p1, p2, p3 = doc.paragraphs[1:4]
    name = required_text(experiment, 'name')
    p1.runs[6].text = f'{name}   '
    p2.runs[2].text = required_text(experiment, 'id')
    place = required_text(student, 'location')
    parts = re.fullmatch(r'(.+?)(\d+)(.*)', place)
    for index, value in enumerate(parts.groups() if parts else (place, '', ''), start=6):
        p2.runs[index].text = value

    timing = experiment['date']
    year = required_text(timing, 'year')
    periods = {'上': 0, '下': 1}
    order = []
    for endpoint in ('start', 'end'):
        day = date(int(year), int(timing[f'{endpoint}_month']), int(timing[f'{endpoint}_day']))
        order.append((day, periods[timing[f'{endpoint}_period']]))
    if order[0] > order[1]:
        raise ValueError('实验结束时间早于开始时间')

    personal = ('name', 'student_id', 'college', 'department', 'major')
    dates = ('year', 'start_month', 'start_day', 'start_period', 'end_month', 'end_day', 'end_period')
    for index, field in zip((1, 3, 5, 7, 9), personal):
        value = required_text(student, field).strip()
        suffix = '\n' if index in (5, 9) else ''
        p3.runs[index].text = f' {value} {suffix}'
    for index, field in zip((11, 13, 15, 17, 19, 21, 23), dates):
        p3.runs[index].text = '\u200a' + required_text(timing, field).strip() + '\u200a'
    teacher = required_text(student, 'teacher').strip()
    if len(teacher) > 2:
        p3.runs[24].text = re.sub(r'\s*指导教师', '\n指导教师', p3.runs[24].text)
    p3.runs[26].text = teacher


def paragraph(doc, text, size=10.5, font='SimSun', spacing=14):
    p = doc.add_paragraph()
    fmt = p.paragraph_format
    fmt.line_spacing = Pt(spacing)
    fmt.first_line_indent = Pt(0)
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    grid = OxmlElement('w:snapToGrid')
    grid.set(qn('w:val'), '0')
    p._p.get_or_add_pPr().insert_element_before(grid, 'w:spacing')
    run = p.add_run(text)
    run.font.name = font
    run.font.size = Pt(size)
    fonts = run._r.get_or_add_rPr().rFonts
    for name in ('eastAsia', 'ascii', 'hAnsi'):
        fonts.set(qn(f'w:{name}'), font)
    return p


def heading(doc, value):
    p = paragraph(doc, value, size=14, font='SimHei', spacing=19)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)


def handwriting(doc, lines):
    for index in range(lines):
        p = paragraph(doc, '', spacing=15)
        p.paragraph_format.keep_with_next = index + 1 < lines


def add_result(doc, result, manifest_dir):
    required_text(result, 'source')
    if ('text' in result) == ('images' in result):
        raise ValueError('每题的运行结果只能选文字或图片其中一种')
    if 'text' in result:
        p = paragraph(doc, required_text(result, 'text'))
        positions = result.get('tab_stops_cm', [])
        for width in positions:
            if not 0 < width <= 13.5:
                raise ValueError('结果的制表位置超出可用宽度')
            p.paragraph_format.tab_stops.add_tab_stop(Cm(width))
        p.paragraph_format.keep_together = True
        return

    paths = result['images']
    if not isinstance(paths, list) or not paths:
        raise ValueError('找不到核实过的运行结果图片')
    section = doc.sections[0]
    available_cm = section.page_width.cm - section.left_margin.cm - section.right_margin.cm
    for relative in paths:
        path = (manifest_dir / relative).resolve()
        if Path(relative).is_absolute() or not path.is_relative_to(manifest_dir):
            raise ValueError('请把结果图片副本放在清单所在的临时目录内')
        image = Image.from_file(str(path))
        aspect = image.px_width / image.px_height
        width = min(available_cm, 13.5, 16 * aspect)
        p = paragraph(doc, '')
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.runs[0].add_picture(str(path), width=Cm(width), height=Cm(width / aspect))


def save_report(doc, template, destination):
    # Keep each template part as provided, except for the edited body and any image additions.
    generated = BytesIO()
    replacements = {'word/document.xml': doc.part.blob}
    if doc.inline_shapes:
        doc.save(generated)
        with ZipFile(generated) as package:
            for path in package.namelist():
                if path.startswith('word/media/') or path in (
                    '[Content_Types].xml', 'word/_rels/document.xml.rels',
                ):
                    replacements[path] = package.read(path)
    with ZipFile(template) as original, ZipFile(destination, 'w') as result:
        for part in original.infolist():
            content = replacements.pop(part.filename) if part.filename in replacements else original.read(part)
            result.writestr(part, content)
        for path, content in replacements.items():
            result.writestr(path, content)


def build_reports(template, manifest, output):
    data = json.loads(manifest.read_text(encoding='utf-8-sig'))
    line_counts = data.get('handwriting_lines', {})
    lines = {key: line_counts.get(key, count) for key, count in LINES.items()}
    if any(type(count) is not int or not 0 <= count <= 50 for count in lines.values()):
        raise ValueError('手写区行数应为 0 到 50 的整数')
    experiments = data['experiments']
    if not isinstance(experiments, list) or not experiments:
        raise ValueError('没有需要交付的实验')
    if output.exists() and (not output.is_dir() or any(output.iterdir())):
        raise ValueError('请选择新的或空的临时 Word 输出文件夹')
    output.parent.mkdir(parents=True, exist_ok=True)
    names = set()
    with TemporaryDirectory(prefix='lab-word-', dir=output.parent) as temporary:
        staged = []
        for experiment in experiments:
            number = required_text(experiment, 'id')
            name = required_text(experiment, 'name')
            filename = re.sub(r'[\x00-\x1f<>:"/\\|?*]', '_', f'实验{number}_{name}').rstrip('. ') + '.docx'
            if filename.casefold() in names:
                raise ValueError('有两个实验会生成相同的文件名')
            names.add(filename.casefold())
            tasks = experiment['tasks']
            if not isinstance(tasks, list) or not tasks:
                raise ValueError(f'实验 {number} 缺少已核实的题目')
            doc = Document(template)
            fill_header(doc, data['student'], experiment)
            heading(doc, '一、基本知识')
            handwriting(doc, lines['knowledge'])
            heading(doc, '二、实验内容')
            seen = set()
            for task in tasks:
                index = task['index']
                if type(index) is not int or index < 1 or index in seen:
                    raise ValueError(f'实验 {number} 有无效或重复的题号')
                seen.add(index)
                heading(doc, f'实验题目 {index}　{required_text(task, "title")}')
                prompt = paragraph(doc, required_text(task, 'requirements'), spacing=15)
                prompt.paragraph_format.keep_with_next = True
                heading(doc, '（1）实验框架或流程图')
                handwriting(doc, lines['flowchart'])
                heading(doc, '（2）程序')
                listing = paragraph(doc, required_text(task, 'code'), spacing=12)
                listing.paragraph_format.keep_together = True
                heading(doc, '（3）运行结果')
                add_result(doc, task['result'], manifest.parent)
            heading(doc, '三、实验总结')
            handwriting(doc, lines['summary'])
            path = Path(temporary) / filename
            save_report(doc, template, path)
            staged.append(path)
        output.mkdir(exist_ok=True)
        for path in staged:
            destination = output / path.name
            with destination.open('xb') as target, path.open('rb') as source:
                shutil.copyfileobj(source, target)
            print(destination)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--template', required=True, type=Path)
    parser.add_argument('--manifest', required=True, type=Path)
    parser.add_argument('--output-dir', required=True, type=Path)
    parser.add_argument('--confirmed', action='store_true')
    args = parser.parse_args()
    if not args.confirmed:
        parser.error('先核实资料和回复来源，并取得学生确认或明确免核对的指示')
    try:
        build_reports(args.template.resolve(), args.manifest.resolve(), args.output_dir.resolve())
    except (OSError, KeyError, TypeError, ValueError) as error:
        parser.exit(1, f'无法生成 Word：{error}\n')
