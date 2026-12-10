"""Build the confirmed, local Word reports from a supported A4 template."""

import argparse
import json
import re
import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

try:
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.image.image import Image
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
except ImportError:
    sys.exit('当前 Python 无法加载 python-docx。请用 Word/WPS 打开内置 A4 模板 assets/A4-lab-report.docx 的副本套版，先核验本人提交，再导出 Word 和 PDF。')


LABELS = (
    {0: '课程名称', 4: '实验项目名称'},
    {0: '实验项目编号', 4: '实验地点', 11: '成绩评定'},
    {0: '学生姓名', 2: '学号', 4: '学院', 6: '系', 8: '专业', 10: '实验时间',
     12: '年', 14: '月', 16: '日', 18: '午～', 20: '月', 22: '日', 24: '午指导教师'},
)
SLOTS = ({6}, {2, 6, 7, 8, 12}, {1, 3, 5, 7, 9, 11, 13, 15, 17, 19, 21, 23, 26})
LINES = {'knowledge': 8, 'flowchart': 8, 'summary': 14}
BLANK_FIELDS = {1: 6, 3: 11, 5: 11, 7: 8, 9: 12, 11: 5, 13: 2,
                15: 2, 17: 2, 19: 2, 21: 2, 23: 2}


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


def fill_header(doc, experiment):
    validate_template(doc)
    p1, p2, p3 = doc.paragraphs[1:4]
    name = required_text(experiment, 'name')
    p1.runs[6].text = f'{name}   '
    p2.runs[2].text = required_text(experiment, 'id')
    if not p2.runs[12].text.isspace():
        p2.runs[12].text = ' ' * 8
    if 'location' in experiment:
        place = required_text(experiment, 'location')
        parts = re.fullmatch(r'(.+?)(\d+)(.*)', place)
        for index, value in enumerate(parts.groups() if parts else (place, '', ''), start=6):
            p2.runs[index].text = value
    p3.runs[26].text = '潘萌'
    for index, width in BLANK_FIELDS.items():
        run = p3.runs[index]
        if not run.text.isspace():
            run.text = ' ' * width


def set_font(run, font, size):
    run.font.name = font
    run.font.size = Pt(size)
    fonts = run._r.get_or_add_rPr().rFonts
    for name in ('eastAsia', 'ascii', 'hAnsi'):
        fonts.set(qn(f'w:{name}'), font)


def add_continuation_header(doc):
    section = doc.sections[0]
    standard = '暨南大学本科实验报告专用纸'
    if doc.paragraphs[0].text.strip() != standard:
        raise ValueError('请按教师模板设置附页页眉，或关闭脚本的标准附页页眉')
    section.different_first_page_header_footer = True
    header = section.header
    if any(p.text.strip() for p in section.first_page_header.paragraphs):
        raise ValueError('模板已有首页页眉，请用 Word 或 WPS 保留原样')
    if any(p.text.strip() for p in header.paragraphs):
        raise ValueError('模板已有附页页眉，请关闭脚本的标准附页页眉以保留它')
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title = p.add_run(standard)
    title.bold = True
    set_font(title, '楷体_GB2312', 26)
    set_font(p.add_run('(附页)'), '楷体_GB2312', 15)
    borders = OxmlElement('w:pBdr')
    line = OxmlElement('w:bottom')
    for key, value in {'val': 'single', 'sz': '6', 'space': '4', 'color': '000000'}.items():
        line.set(qn(f'w:{key}'), value)
    borders.append(line)
    p._p.get_or_add_pPr().insert_element_before(borders, 'w:jc')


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
    set_font(p.add_run(text), font, size)
    return p


def heading(doc, value, *, small=False):
    p = (paragraph(doc, value, spacing=15) if small
         else paragraph(doc, value, size=14, font='SimHei', spacing=19))
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(2)
    return p


def handwriting(doc, lines):
    for index in range(lines):
        p = paragraph(doc, '', spacing=15)
        p.paragraph_format.keep_with_next = index + 1 < lines


def add_result(doc, result, manifest_dir):
    required_text(result, 'source')
    if 'text' not in result and 'images' not in result:
        raise ValueError('每题至少提供一项结果文字或经核实的截图')
    if 'text' in result:
        positions = result.get('tab_stops_cm', [])
        if any(not 0 < width <= 13.5 for width in positions):
            raise ValueError('结果的制表位置超出可用宽度')
        for line in required_text(result, 'text').splitlines():
            p = paragraph(doc, line)
            p.paragraph_format.keep_together = True
            for width in positions:
                p.paragraph_format.tab_stops.add_tab_stop(Cm(width))
    if 'images' not in result:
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
            fill_header(doc, experiment)
            if data.get('continuation_header', True):
                add_continuation_header(doc)
            heading(doc, '一、基本知识')
            handwriting(doc, lines['knowledge'])
            heading(doc, '二、实验内容')
            seen = set()
            for task in tasks:
                index = task['index']
                if type(index) is not int or index < 1 or index in seen:
                    raise ValueError(f'实验 {number} 有无效或重复的题号')
                seen.add(index)
                heading(doc, f'实验题目{index}')
                prompt = paragraph(doc, required_text(task, 'requirements'), spacing=15)
                prompt.paragraph_format.keep_with_next = True
                heading(doc, '（1）实验框架或流程图', small=True)
                handwriting(doc, lines['flowchart'])
                heading(doc, '（2）程序', small=True)
                for line in required_text(task, 'code').splitlines():
                    paragraph(doc, line, spacing=12).paragraph_format.keep_together = True
                heading(doc, '（3）运行结果', small=True)
                add_result(doc, task['result'], manifest.parent)
            summary = heading(doc, '三、实验总结')
            summary.paragraph_format.page_break_before = data.get('summary_new_page', True)
            handwriting(doc, lines['summary'])
            path = Path(temporary) / filename
            doc.save(path)
            staged.append(path)
        output.mkdir(exist_ok=True)
        for path in staged:
            destination = output / path.name
            with destination.open('xb') as target, path.open('rb') as source:
                shutil.copyfileobj(source, target)
            print(destination)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--template', type=Path, default=Path(__file__).resolve().parents[1] / 'assets' / 'A4-lab-report.docx')
    parser.add_argument('--manifest', required=True, type=Path)
    parser.add_argument('--output-dir', required=True, type=Path)
    parser.add_argument('--confirmed', action='store_true')
    args = parser.parse_args()
    if not args.confirmed:
        parser.error('先核实资料和本人回复来源；存在疑点时取得学生确认')
    try:
        build_reports(args.template.resolve(), args.manifest.resolve(), args.output_dir.resolve())
    except (OSError, KeyError, TypeError, ValueError) as error:
        parser.exit(1, f'无法生成 Word：{error}\n')
