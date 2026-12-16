"""Install scoped user hooks and the skill on macOS/Linux. Preserve unrelated settings."""
import argparse
import json
import os
import shlex
import shutil
import sys
from pathlib import Path


def install(host, scope, remove=False, rules=None):
    home = Path.home()
    config, skills = {
        'codex': (Path(os.environ.get('CODEX_HOME',home/'.codex'))/'hooks.json', home/'.agents/skills'),
        'claude': (home/'.claude/settings.json', home/'.claude/skills')
    }[host]
    src = Path(__file__).resolve().parent/'skills/document-qa'
    dst = skills/'document-qa'
    if config.is_symlink() or dst.is_symlink():
        raise ValueError('Refusing symlink destination')
    data = json.loads(config.read_text('utf8')) if config.exists() else {}
    hooks = data.setdefault('hooks',{})
    marker = 'DOCUMENT_QA_AUTO=1 '
    command = marker + shlex.join([os.path.abspath(sys.executable),str(dst/'scripts/hook.py'),
                                    str(scope.resolve())]+([str(rules.resolve())] if rules else []))
    for event in ('UserPromptSubmit','Stop'):
        groups = hooks.setdefault(event,[])
        groups[:] = [g for g in groups if not (len(g.get('hooks',[])) == 1 and
                    g['hooks'][0].get('command','').startswith(marker))]
        if not remove:
            groups.append({'hooks':[{'type':'command','command':command,'timeout':180}]})
        elif not groups:
            del hooks[event]
    if not remove:
        if dst.exists() and not (dst/'.document-qa-managed').exists():
            raise FileExistsError(dst)
        shutil.copytree(src,dst,dirs_exist_ok=True,ignore=shutil.ignore_patterns('__pycache__'))
        (dst/'.document-qa-managed').touch()
    config.parent.mkdir(parents=True,exist_ok=True)
    temp = config.with_name(config.name+'.document-qa.tmp')
    with temp.open('x',encoding='utf8') as f:
        temp.chmod(0o600)
        json.dump(data,f,indent=2,ensure_ascii=False)
    temp.replace(config)
    print(host, 'hooks removed' if remove else 'registered',scope)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('host',choices=['codex','claude'])
    parser.add_argument('scope',type=Path)
    parser.add_argument('--remove',action='store_true')
    parser.add_argument('--rules',type=Path)
    args = parser.parse_args()
    if os.name != 'posix' or not args.scope.is_dir():
        parser.error('Specify an existing trusted directory on macOS/Linux')
    if args.rules:
        json.loads(args.rules.read_text('utf8'))
    install(args.host,args.scope,args.remove,args.rules)
