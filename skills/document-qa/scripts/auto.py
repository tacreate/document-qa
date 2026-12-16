"""One bounded repair pass on a copy followed by independent inspection."""
import argparse
import json
import re
from collections import Counter
from copy import copy
from pathlib import Path

from qa import inspect, render


def apply(target, ext, key, value):
    if key == 'size' and (type(value) not in (int, float) or not 1 <= value <= 400):
        return False
    if key == 'color' and not re.fullmatch('[A-Fa-f0-9]{6}', str(value)):
        return False
    if key == 'font' and (not isinstance(value, str) or not value.strip()):
        return False
    if ext == '.xlsx':
        font = copy(target.font)
        setattr(font, {'font':'name', 'size':'sz', 'color':'color'}[key], value)
        target.font = font
    else:
        if ext == '.docx':
            from docx.shared import Pt, RGBColor
        else:
            from pptx.util import Pt
            from pptx.dml.color import RGBColor
        if key == 'size':
            target.font.size = Pt(value)
        elif key == 'font':
            target.font.name = value
        else:
            target.font.color.rgb = RGBColor.from_string(value.upper())
    return True


def check(path, out, rules):
    out.mkdir(parents=True, exist_ok=False)
    refs = {}
    ext = path.suffix.lower()
    before = inspect(path, rules, refs)
    edits = []
    counts = Counter((role,key) for _,role,key,_,_ in before['findings'])
    for issue in before['findings']:
        loc, role, key, old, expected = issue
        if loc not in refs or key not in ('font','size','color'):
            continue
        explicit = key in rules.get('roles', {}).get(role, {})
        if not explicit:
            # Limit inferred edits to a single, modest size outlier.
            if (key != 'size' or counts[role,key] != 1 or abs(old-expected) > 2
                    or before['observed'][role+'.'+key] < 3 or role in ('header','TITLE','table')):
                continue
            font = refs[loc].font
            if font.bold or font.italic or font.underline:
                continue
        if apply(refs[loc], ext, key, expected):
            edits.append(issue)
    candidate = path
    if edits:
        candidate = out/('corrected'+ext)
        refs[None].save(candidate)
    after = inspect(candidate, rules)
    def delta(a,b):
        return [x for x in a['findings'] if x not in b['findings']]
    result = dict(before=before, after=after, edits=edits, resolved=delta(before,after),
                  new=delta(after,before), visual_review='未確認', rendered_pages=0,
                  candidate=candidate.name if edits else None)
    try:
        result['rendered_pages'] = render(candidate,out)
    except Exception as exc:
        result['render_error'] = type(exc).__name__
    result['status'] = ('要修正' if after['findings'] or not all(after['required'].values())
                        else '目視・要件の確認待ち')
    (out/'report.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),'utf8')
    return result


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('source',type=Path)
    parser.add_argument('output',type=Path)
    parser.add_argument('--rules',type=Path)
    args = parser.parse_args()
    if args.source.suffix.lower() not in ('.docx','.pptx','.xlsx','.pdf'):
        parser.error('Unsupported format')
    print(check(args.source.resolve(),args.output,
                json.loads(args.rules.read_text('utf8')) if args.rules else {})['status'])
