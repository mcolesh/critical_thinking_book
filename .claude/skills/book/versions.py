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
RUN = re.compile(r'([0-9]{6,18})-(start|continue|write|review|verify|build|fork|zotero-migrate|zotero-sync)(?:-ch[0-9]+)?')
ZOTERO_SUBS = ('check','migrate','sync','audit')
REGISTRY = 'work/sources/sources.json'
# Author decision 14.12.2026: Google Drive pointer files are not book content and are skipped by the inventory.
DRIVE_SHORTCUTS = {'.gdoc','.gsheet','.gslides','.gdraw','.gform','.gmap','.gsite','.gjam','.gscript','.gtable','.gnote'}
# Author decision 14.12.2026: each run keeps a WhatsApp-style summary of the conversation (chat.py). It is a log,
# not book content, and may grow after the run is closed, so it is left out of the inventory.
CHAT_FILES = ('chat.json','chat.html')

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
            if (path.name=='done.json' or path.name in CHAT_FILES) and path.parent.parent==v/'runs' and RUN.fullmatch(path.parent.name):
                return
            if path.suffix.lower() in DRIVE_SHORTCUTS:
                return  # Google Drive pointer files (e.g. .gdoc): no content, not readable as files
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

def latest_registry(v):
    """Newest sources registry in a completed run of this version (runs are append-only)."""
    for _,name,done in reversed(history(v)):
        p=v/'runs'/name/REGISTRY
        if done and kind(p)=='file':
            with p.open(encoding='utf-8') as f:
                return name,json.load(f)
    return None,None

def evidence_inputs(v):
    """Evidence maps and manuscripts in completed runs that a Zotero migration must cover."""
    found=[]
    for _,name,done in history(v):
        if not done:
            continue
        w=v/'runs'/name/'work'
        for pat in ('agents/01-evidence-*.md','evidence/*.md','evidence/*.json'):
            found+=[ (name,p.relative_to(v).as_posix()) for p in sorted(w.glob(pat)) if kind(p)=='file']
        found+=[(name,p.relative_to(v).as_posix()) for p in sorted((v/'runs'/name/'output').glob('*.docx'))
                if re.search(r'(פרק|chapter)',p.name) and 'מפת' not in p.name and not p.name.startswith('~$')]
    return found

def zotero_state(v):
    reg_run,reg=latest_registry(v)
    inputs=evidence_inputs(v)
    covered=set((reg or {}).get('covers',[]))
    todo=[p for _,p in inputs if p not in covered]
    srcs=(reg or {}).get('sources',[])
    # Author decision 14.12.2026: every source cited in the manuscript goes to Zotero (tagged with its review
    # status, Needs Review until the author verifies it there); uncited sources go only once Verified.
    pending=[s['id'] for s in srcs if s.get('status')!='Rejected' and (s.get('cited') or s.get('status')=='Verified')
             and not (s.get('zotero') or {}).get('item_key')]
    return dict(registry_run=reg_run,evidence_inputs=[p for _,p in inputs],migration_todo=todo,
                sources=len(srcs),pending_sync=pending,
                by_status={t:sum(1 for s in srcs if s.get('status')==t) for t in ('Verified','Needs Review','Candidate','Rejected')})

def audit(reg):
    issues=[]
    srcs=(reg or {}).get('sources',[])
    seen={}
    for s in srcs:
        c=s.get('csl',{})
        for k in ('DOI','ISBN'):
            val=(c.get(k) or '').lower().strip()
            if val:
                if (k,val) in seen: issues.append(dict(kind='duplicate',ids=[seen[(k,val)],s['id']],field=k))
                seen[(k,val)]=s['id']
        t=re.sub(r'\W+',' ',(c.get('title') or '').lower()).strip()
        if t:
            if ('title',t) in seen: issues.append(dict(kind='possible_duplicate',ids=[seen[('title',t)],s['id']]))
            seen[('title',t)]=s['id']
        missing=[f for f in ('title','author','issued') if not c.get(f)]
        if missing: issues.append(dict(kind='missing_fields',id=s['id'],fields=missing))
        if s.get('status') not in ('Verified','Needs Review','Candidate','Rejected'):
            issues.append(dict(kind='bad_status',id=s['id']))
        if s.get('cited') and s.get('status')!='Verified':
            issues.append(dict(kind='cited_but_not_verified',id=s['id'],status=s.get('status')))
        z=s.get('zotero') or {}
        if z.get('item_key') and not (z.get('library_type') and z.get('library_id')):
            issues.append(dict(kind='incomplete_zotero_mapping',id=s['id']))
    ids={s['id'] for s in srcs}
    for cl in (reg or {}).get('claims',[]):
        for sid in cl.get('sources',[]):
            if sid not in ids: issues.append(dict(kind='claim_references_unknown_source',claim=cl.get('id'),source=sid))
    return issues

def zotero_main(argv):
    ap=argparse.ArgumentParser(prog='versions.py zotero',allow_abbrev=False)
    ap.add_argument('sub',choices=ZOTERO_SUBS)
    ap.add_argument('--version','-v',action='append',type=number)
    ap.add_argument('--accept-edits',action='append')
    a=ap.parse_args(argv)
    require(len(a.version or [])<=1,'Supply each version flag once')
    version=a.version[0] if a.version else None
    sys.path.insert(0,str(Path(__file__).resolve().parent))
    import zotero
    if a.sub=='check':
        require(version is None and not a.accept_edits,'zotero check takes no version')
        return dict(action='zotero check',inputs=project_inputs(),zotero=zotero.check())
    require(version is not None,'Explicit --version N required. No action performed.')
    directory(BOOK)
    v=directory(BOOK/str(version))
    info=summary(v)
    require(not info['incomplete_copy'],'Incomplete copy. Do not use this version.')
    inspect_tree(v)
    state=zotero_state(v)
    if a.sub=='audit':
        require(not a.accept_edits,'audit is read-only')
        _,reg=latest_registry(v)
        return dict(action='zotero audit',version=version,**state,issues=audit(reg),pending_changes=info['pending_changes'])
    token=a.accept_edits[0] if a.accept_edits else None
    require(len(a.accept_edits or [])<=1,'Supply one approval fingerprint')
    if a.sub=='migrate' and not state['migration_todo']:
        return dict(action='zotero migrate',version=version,nothing_to_do=True,**state)
    if a.sub=='sync':
        chk=zotero.check()
        if not state['pending_sync']:
            return dict(action='zotero sync',version=version,nothing_to_do=True,**state)
        if not chk['can_write']:
            return dict(action='zotero sync',version=version,nothing_to_do=True,blocked='no Zotero write access',
                        zotero=dict(can_search=chk['can_search'],can_write=False),**state)
    if info['needs_consultation'] and token is None:
        print(json.dumps(info,ensure_ascii=False,indent=2))
        raise ValueError('Changes detected. Ask author before adopting files. No new run created.')
    if token is not None:
        require(info['needs_consultation'] and token==info['fingerprint'],'Approval missing, stale or wrong')
    run=reserve_run(v,'zotero-'+a.sub,None,info['fingerprint'],info['pending_changes'] if token else None)
    return dict(action='zotero '+a.sub,new_run=run.name,write_only_here=str(run),**state,**info)

def main():
    if len(sys.argv)>1 and sys.argv[1]=='zotero':
        return zotero_main(sys.argv[2:])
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
        return dict(inputs=project_inputs(),sources=zotero_state(v),**info)
    require(not info['incomplete_copy'],'Incomplete copy. Do not use this version.')
    if act=='finish':
        require(a.run in info['unfinished'],'Unknown run, or already closed')
        r=directory(v/'runs'/a.run)
        require(kind(r/'request.json')=='file','Missing request record')
        require(kind(r/'state.md')=='file' and (r/'state.md').stat().st_size>0,'Write state.md before finish')
        try:
            with (r/'chat.json').open(encoding='utf-8') as f:
                who={m.get('who') for m in json.load(f).get('messages',[])}
        except FileNotFoundError:
            who=set()
        require({'author','claude'}<=who,'Write the run chat summary (chat.py add) before finish')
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
