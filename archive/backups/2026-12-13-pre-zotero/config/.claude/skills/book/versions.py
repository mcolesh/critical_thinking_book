"""Project-local, append-only workspace allocator. Python 3.8+; standard library only."""
import argparse
import datetime
import json
import hashlib
from pathlib import Path
import re
import shutil
import stat
import zipfile
import xml.etree.ElementTree as ET
import sys

ROOT = Path(__file__).resolve().parents[3]
BOOK = ROOT / 'book'
ACTIONS = ('start','continue','write','review','verify','status','build','versions')
CHAPTER = ('write','review','verify')
ID = re.compile(r'[1-9][0-9]{0,17}')
RUN = re.compile(r'([0-9]{6,18})-(start|continue|write|review|verify|build|fork)(?:-ch[0-9]+)?')

def require(ok, msg):
    if not ok:
        raise ValueError(msg)

def number(s):
    if not ID.fullmatch(s):
        raise argparse.ArgumentTypeError('Use a positive decimal integer, no leading zeros.')
    return int(s)

def kind(p):
    try:
        info = p.lstat()
    except FileNotFoundError:
        return None
    require(not stat.S_ISLNK(info.st_mode) and not (getattr(info,'st_file_attributes',0) & 1024),
            'Refusing link or junction: '+str(p))
    if stat.S_ISDIR(info.st_mode):
        return 'dir'
    require(stat.S_ISREG(info.st_mode), 'Refusing special file: '+str(p))
    return 'file'

def directory(p,create=False):
    k=kind(p)
    if not k and create:
        p.mkdir(exist_ok=True)
        k=kind(p)
    require(k=='dir', 'Missing or invalid directory: '+str(p))
    return p

def inspect_tree(p):
    for entry in p.iterdir():
        if kind(entry)=='dir':
            inspect_tree(entry)

def now():
    return datetime.datetime.now(datetime.timezone.utc).isoformat()

def create_record(p,record):
    with p.open('x',encoding='utf-8') as f:
        json.dump(record,f,ensure_ascii=False,indent=2)
        f.write('\n')

def project_inputs():
    """Read-only setup check. Never create an input folder or select an old specification."""
    folder=ROOT/'book instructions'
    master=folder/'critical_thinking_book_master_final_v4.md'
    pdf=master.with_suffix('.pdf')
    template=folder/'חשיבה ביקורתית - תבנית ספר.docx'
    return {'root':str(ROOT),
            'CLAUDE.md':(ROOT/'CLAUDE.md').is_file(),
            'book instructions':folder.is_dir(),
            'master':master.name if master.is_file() else pdf.name if pdf.is_file() else None,
            'word_template':template.name if template.is_file() else None,
            'legacy_nested_claude':(folder/'CLAUDE.md').is_file()}

def indexed():
    if kind(BOOK) is None:
        return []
    directory(BOOK)
    return sorted(int(p.name) for p in BOOK.iterdir() if ID.fullmatch(p.name))

def history(v):
    r=v/'runs'
    if not kind(r):
        return []
    directory(r)
    rows=[]
    for p in r.iterdir():
        m=RUN.fullmatch(p.name)
        if not m:
            continue
        directory(p)
        done=kind(p/'done.json')=='file'
        if done:
            with (p/'done.json').open(encoding='utf-8') as f:
                require(json.load(f).get('closed') is True, 'Invalid completion marker')
        rows.append((int(m[1]),p.name,done))
    return sorted(rows)

def inventory(v,skip=None):
    files={}
    for item in v.iterdir():
        if item.name in ('copied.json','fork.json'):
            continue
        def visit(path):
            if path==skip:
                return
            if kind(path)=='dir':
                for child in path.iterdir():
                    visit(child)
                return
            key=path.relative_to(v).as_posix()
            if path.name=='done.json' and path.parent.parent==v/'runs' and RUN.fullmatch(path.parent.name):
                return
            h=hashlib.sha256()
            with path.open('rb') as f:
                for chunk in iter(lambda:f.read(1024*1024), b''):
                    h.update(chunk)
            files[key]=h.hexdigest()
        visit(item)
    return files

def digest(files):
    return hashlib.sha256(json.dumps(files,sort_keys=True,ensure_ascii=True).encode()).hexdigest()

def summary(v):
    directory(v)
    rows=history(v)
    completed=[name for _,name,d in rows if d]
    before={}
    if completed:
        with (v/'runs'/completed[-1]/'done.json').open(encoding='utf-8') as f:
            before=json.load(f)['snapshot']
    current=inventory(v)
    changes={
        'added':sorted(current.keys()-before.keys()),
        'removed':sorted(before.keys()-current.keys()),
        'changed':sorted(k for k in current.keys()&before.keys() if current[k]!=before[k])
    }
    return dict(version=int(v.name),directory=str(v),completed=completed,
                unfinished=[name for _,name,d in rows if not d],
                incomplete_copy=bool(kind(v/'fork.json') and not kind(v/'copied.json')),
                pending_changes=changes,needs_consultation=any(changes.values()),
                fingerprint=digest(current))

def reserve_new(explicit=None):
    directory(BOOK,True)
    while True:
        i=explicit if explicit is not None else max(indexed(),default=0)+1
        require(ID.fullmatch(str(i)), 'Version number outside supported range')
        v=BOOK/str(i)
        try:
            v.mkdir()
            return v
        except FileExistsError:
            if explicit is not None:
                raise ValueError('Version already exists. No files changed.')
            raise ValueError('Version number reserved concurrently. Run start again.')

def reserve_run(v,action,ch,fingerprint,adopted):
    r=directory(v/'runs',True)
    n=max([i for i,_,_ in history(v)]+[0])+1
    suffix='-ch'+str(ch) if ch else ''
    run=r/('%06d-%s%s'%(n,action,suffix))
    run.mkdir()
    create_record(run/'request.json',dict(created=now(),version=int(v.name),action=action,chapter=ch,base_hash=fingerprint,adopted=adopted))
    (run/'work').mkdir()
    (run/'output').mkdir()
    return run

def check_output(folder):
    directory(folder)
    for p in folder.rglob('*'):
        if kind(p)!='file':
            continue
        require(p.suffix.lower()=='.docx' and not p.name.startswith('~$'),
                'Only Word .docx deliverables belong in output: '+str(p))
        require(zipfile.is_zipfile(p),'Invalid Word archive: '+str(p))
        with zipfile.ZipFile(p) as doc:
            require({'word/document.xml','[Content_Types].xml','_rels/.rels'}<=set(doc.namelist()),
                    'Missing DOCX components')
            require(doc.testzip() is None,'Damaged DOCX')
            require(ET.fromstring(doc.read('word/document.xml')).tag.endswith('}document'),'Invalid Word XML')

def main():
    ap=argparse.ArgumentParser(allow_abbrev=False)
    ap.add_argument('action',choices=ACTIONS+('finish',))
    ap.add_argument('chapter',nargs='?',type=number)
    ap.add_argument('--version','-v',action='append',type=number)
    ap.add_argument('--from',dest='base',type=number,action='append')
    ap.add_argument('--run')
    ap.add_argument('--accept-edits',action='append')
    a=ap.parse_args()
    act=a.action
    require(len(a.accept_edits or [])<=1,'Supply one approval fingerprint')
    token=a.accept_edits[0] if a.accept_edits else None
    require(token is None or act in ('continue','write','review','verify','build'),'No approval token allowed here')
    require(len(a.version or [])<=1 and len(a.base or [])<=1,'Supply each version flag once')
    version=a.version[0] if a.version else None
    base=a.base[0] if a.base else None
    require((a.chapter is not None)==(act in CHAPTER),'Chapter required only for write, review or verify')
    require(a.chapter is None or 1<=a.chapter<=28,'Chapter must be 1..28')
    require(base is None or act=='start','--from is only valid for start')
    require((a.run is not None)==(act=='finish'),'--run is for internal finish only')
    if act=='versions':
        require(version is None,'versions takes no arguments')
        return dict(versions=indexed(),location=str(BOOK),inputs=project_inputs())
    if act=='start':
        source=None
        if base is None:
            cfg=project_inputs()
            require(cfg['CLAUDE.md'] and cfg['master'] and cfg['word_template'],
                    'Missing project inputs. Run /book versions. No version was created.')
        if base is not None:
            directory(BOOK)
            source=directory(BOOK/str(base))
            info=summary(source)
            require(not info['incomplete_copy'],'Source has an incomplete copy')
            inspect_tree(source)
        v=reserve_new(version)
        if source is not None:
            create_record(v/'fork.json',dict(source=base,created=now()))
            # Copy ordinary files, never link versions. Keep the previous fork metadata in its source.
            for e in source.iterdir():
                if e.name in ('fork.json','copied.json'):
                    continue
                if kind(e)=='dir':
                    shutil.copytree(e,v/e.name,symlinks=True)
                else:
                    with e.open('rb') as src,(v/e.name).open('xb') as dst:
                        shutil.copyfileobj(src,dst)
            inspect_tree(v)
            require(info['fingerprint']==digest(inventory(source))==digest(inventory(v)),'Copy verification failed')
            create_record(v/'copied.json',dict(source=base,created=now()))
            return dict(action='fork',source=base,**summary(v))
    else:
        require(version is not None,'Explicit --version N required. No action performed.')
        directory(BOOK)
        v=directory(BOOK/str(version))
    info=summary(v)
    if act=='status':
        return dict(inputs=project_inputs(),**info)
    require(not info['incomplete_copy'],'Incomplete copy. Do not use this version.')
    if act=='finish':
        require(a.run in info['unfinished'],'Unknown run, or already closed')
        r=directory(v/'runs'/a.run)
        require(kind(r/'request.json')=='file','Missing request record')
        require(kind(r/'state.md')=='file' and (r/'state.md').stat().st_size>0,'Write state.md before finish')
        with (r/'request.json').open(encoding='utf-8') as f:
            req=json.load(f)
        require(req.get('version')==version and req.get('base_hash')==digest(inventory(v,skip=r)),
                'Input changed during execution. Do not finalize. Run status and consult author.')
        require(not any(i>int(a.run.split('-')[0]) for i,_,_ in history(v)), 'Newer operation detected')
        inspect_tree(r)
        check_output(r/'output')
        snapshot=inventory(v)
        require(req['base_hash']==digest({k:x for k,x in snapshot.items() if not k.startswith('runs/'+a.run+'/')}),
                'Previous files changed during finalization')
        create_record(r/'done.json',dict(closed=True,at=now(),snapshot=snapshot))
        return dict(closed=a.run,version=version)
    inspect_tree(v)
    if info['needs_consultation'] and token is None:
        print(json.dumps(info,ensure_ascii=False,indent=2))
        raise ValueError('Changes detected. Ask author before adopting files. No new run created.')
    if token is not None:
        require(info['needs_consultation'] and token==info['fingerprint'],'Approval missing, stale or wrong')
    run=reserve_run(v,act,a.chapter,info['fingerprint'],info['pending_changes'] if token else None)
    return dict(action=act,chapter=a.chapter,new_run=run.name,write_only_here=str(run),**info)

if __name__=='__main__':
    if hasattr(sys.stdout,'reconfigure'):
        sys.stdout.reconfigure(encoding='utf-8')
    try:
        print(json.dumps(main(),ensure_ascii=False,indent=2))
    except (ValueError,OSError,shutil.Error,KeyError,ET.ParseError,zipfile.BadZipFile) as error:
        print('STOP: '+str(error),file=sys.stderr)
        sys.exit(2)
