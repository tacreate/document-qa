"""Local document preflight. No network calls or edits to source files."""
import argparse
import json
import subprocess
import tempfile
from collections import Counter, defaultdict
from pathlib import Path


def font_info(font):
    try:
        color = str(font.color.rgb) if font.color.rgb else None
    except (ValueError, AttributeError):
        color = None
    return dict(font=font.name, size=font.size.pt if font.size else None, color=color)


def rows(path, targets=None):
    if path.suffix.lower() == '.docx':
        from docx import Document
        doc = Document(path)
        if targets is not None:
            targets[None] = doc
        for i, section in enumerate(doc.sections, 1):
            yield f'Section {i}', 'section', '', {
                edge: round(value.pt, 1) for edge in ('left', 'right', 'top', 'bottom')
                if (value := getattr(section, edge + '_margin')) is not None}
        paras = [(f'P{i}', p) for i, p in enumerate(doc.paragraphs, 1)]
        paras.extend((f'T{t} R{i}C{j} P{k}', p)
                     for t, table in enumerate(doc.tables, 1)
                     for i, row in enumerate(table.rows, 1)
                     for j, cell in enumerate(row.cells, 1)
                     for k, p in enumerate(cell.paragraphs, 1))
        for loc, p in paras:
            for n, run in enumerate(p.runs, 1):
                if run.text.strip():
                    data = font_info(p.style.font)
                    data.update({k:v for k,v in font_info(run.font).items() if v is not None})
                    align = p.alignment if p.alignment is not None else p.style.paragraph_format.alignment
                    if targets is not None:
                        targets[f'{loc} run{n}'] = run
                    yield f'{loc} run{n}', p.style.name, run.text, dict(
                        data, align=align.name if align is not None else None,
                        indent=p.paragraph_format.left_indent.pt if p.paragraph_format.left_indent is not None else None)
            yield loc, '_text', p.text, {}
    elif path.suffix.lower() == '.xlsx':
        import openpyxl
        book = openpyxl.load_workbook(path, keep_links=False)
        if targets is not None:
            targets[None] = book
        for sheet in book:
            m = sheet.page_margins
            yield sheet.title, 'sheet', '', {k:round(getattr(m,k)*72,1) for k in ('left','right','top','bottom')}
            for row in sheet:
                for c in row:
                    if c.value is None:
                        continue
                    f = c.font
                    role = 'header' if c.row == 1 else 'column-' + c.column_letter
                    if targets is not None:
                        targets[f'{sheet.title}!{c.coordinate}'] = c
                    yield f'{sheet.title}!{c.coordinate}', role, str(c.value), dict(
                        font=f.name, size=f.sz, align=c.alignment.horizontal,
                        color=f.color.rgb[-6:] if f.color and f.color.type == 'rgb' else None,
                        indent=c.alignment.indent, error=c.data_type == 'e')
    elif path.suffix.lower() == '.pptx':
        from pptx import Presentation
        deck = Presentation(path)
        if targets is not None:
            targets[None] = deck
        for i, slide in enumerate(deck.slides, 1):
            for shape in slide.shapes:
                loc = f'Slide {i} #{shape.shape_id} {shape.name}'
                role = shape.placeholder_format.type.name if shape.is_placeholder else 'textbox'
                frames = [('', shape.text_frame)] if shape.has_text_frame else []
                if shape.has_table:
                    frames = [(f' R{r}C{j}', cell.text_frame)
                              for r,row in enumerate(shape.table.rows,1)
                              for j,cell in enumerate(row.cells,1)]
                    role = 'table'
                for cell, frame in frames:
                    for j,p in enumerate(frame.paragraphs,1):
                        where = f'{loc}{cell} P{j}'
                        yield where, '_text', p.text, {}
                        for k,run in enumerate(p.runs,1):
                            if run.text.strip():
                                if targets is not None:
                                    targets[f'{where} run{k}'] = run
                                yield f'{where} run{k}', role, run.text, dict(
                                    font_info(run.font), left=round(frame.margin_left.pt,1),
                                    align=p.alignment.name if p.alignment is not None else None,
                                    x=round(shape.left.pt,1), y=round(shape.top.pt,1))
    else:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            for i,page in enumerate(pdf.pages,1):
                yield f'Page {i}', '_text', page.extract_text() or '', {}
                for w in page.extract_words(extra_attrs=['fontname','size','non_stroking_color']):
                    size = round(w['size'],1)
                    role = 'heading' if size >= 16 else 'body'
                    yield f"Page {i} ({w['x0']:.0f},{w['top']:.0f})", role, w['text'], dict(
                        font=w['fontname'].split('+')[-1], size=size, color=str(w['non_stroking_color']))


def render(path, out):
    import pdfplumber
    with tempfile.TemporaryDirectory() as folder:
        if path.suffix.lower() != '.pdf':
            subprocess.run(['soffice', '-env:UserInstallation=' + Path(folder).as_uri() + '/profile',
                            '--headless', '--convert-to', 'pdf', '--outdir', folder, str(path)],
                           check=True, timeout=120, capture_output=True)
            path = Path(folder)/(path.stem + '.pdf')
        with pdfplumber.open(path) as pdf:
            for i,page in enumerate(pdf.pages,1):
                page.to_image(resolution=130).save(out/f'page-{i:04}.png')
            return len(pdf.pages)


def inspect(path, rules, targets=None):
    groups = defaultdict(list)
    issues, missing, texts = [], Counter(), []
    for loc, role, content, props in rows(path, targets):
        texts.append(content)
        if role == '_text':
            continue
        if props.pop('error', False):
            issues.append([loc, role, 'cell error', content, 'review'])
        for key,value in props.items():
            if value is None:
                missing[role + '.' + key] += 1
            else:
                groups[role,key].append((loc,value))
    fixed = rules.get('roles', {})
    for role,fields in fixed.items():
        for key in fields:
            if (role,key) not in groups:
                missing.setdefault(role + '.' + key, 1)
    for (role,key), values in groups.items():
        if key in fixed.get(role, {}):
            expected = fixed[role][key]
        else:
            if key in ('x','y'):
                continue
            expected,count = Counter(v for _,v in values).most_common(1)[0]
            if count <= len(values)/2:
                missing[role + '.' + key + ' (no majority)'] += 1
                continue
        issues.extend([loc,role,key,v,expected] for loc,v in values if v != expected)
    return dict(findings=issues, unknown=dict(missing),
                required={s:any(s in t for t in texts) for s in rules.get('required',[])},
                observed={r+'.'+k:len(v) for (r,k),v in groups.items()})


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('source', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--rules', type=Path)
    parser.add_argument('--render', action='store_true')
    args = parser.parse_args()
    path = args.source.resolve(strict=True)
    if path.suffix.lower() not in ('.pdf','.pptx','.xlsx','.docx'):
        parser.error('Expected docx/xlsx/pptx/pdf')
    report = inspect(path, json.loads(args.rules.read_text('utf8')) if args.rules else {})
    args.output.mkdir(parents=True, exist_ok=False)
    report.update(visual_review='未確認', rendered_pages=0)
    if args.render:
        try:
            report['rendered_pages'] = render(path, args.output)
        except Exception as exc:
            report['render_error'] = type(exc).__name__
    (args.output/'report.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),'utf8')
