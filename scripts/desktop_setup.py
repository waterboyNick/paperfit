"""Per-user migration for a managed text-only dev17 installation."""
import hashlib,json,os,shutil,subprocess,sys,time,uuid
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED

BASE=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(BASE/'scripts'))
import maintenance as m
from desktop import integrity
from word_watch import inventory
sha=m.installer.sha
VERSION='0.1.0.dev18'


def check(ok,why):
    if not ok:raise RuntimeError(why)


def read(path):
    return json.loads(path.read_text(encoding='utf8'))


def write(path,data):
    tmp=path.with_name(uuid.uuid4().hex+'.tmp')
    tmp.write_text(json.dumps(data,indent=2,ensure_ascii=False),encoding='utf8')
    tmp.replace(path)


def checked(path):
    check(path.is_absolute() and path.resolve(strict=True)==path,'Missing or redirected path: '+str(path))
    return path


def invoke(args,phase,report,*,raw=False):
    print(phase,flush=True)
    env=os.environ.copy()
    for k in ('PYTHONHOME','PYTHONPATH','VIRTUAL_ENV','PYTHONSTARTUP'):
        env.pop(k,None)
    t=time.monotonic()
    p=subprocess.run(list(map(str,args)),cwd=BASE,env=env,stdin=subprocess.DEVNULL,
                     capture_output=True,timeout=300,encoding='utf8',errors='replace')
    try:data=json.loads(p.stdout) if not raw else {}
    except ValueError:data={}
    if p.returncode and not data:data={'error':(p.stderr or p.stdout)[-1000:]}
    report['steps'][phase]=dict(exit=p.returncode,ms=round(1000*(time.monotonic()-t)),result=data)
    check(p.returncode==0 and (raw or data.get('status')=='PASS'),phase+' '+str(data.get('code','failed')))
    return data


def prepare(runtime,ws,report):
    invoke([sys.executable,'-I','-X','utf8','-m','venv',runtime],'venv',report,raw=True)
    py=runtime/('Scripts/python.exe' if os.name=='nt' else 'bin/python')
    wheels=[BASE/rel for rel in read(BASE/'manifest.json') if rel.startswith('wheels/') and rel.endswith('.whl')]
    invoke([py,'-I','-X','utf8','-m','pip','--isolated','--disable-pip-version-check',
            'install','--no-input','--no-index','--no-cache-dir','--only-binary=:all:',*wheels],'offline_install',report,raw=True)
    write(runtime/'binding.json',dict(workspace=str(ws)))
    return [str(py),'-I','-X','utf8','-m','paperfit.desktop']


def candidate(path,prefix,ws,dirs):
    path.mkdir()
    (path/'docs').mkdir()
    for name in m.installer.DOCS:shutil.copyfile(BASE/name,path/name)
    text=m.installer.installed_skill(prefix[0],'unused')
    start=text.index('[',text.index('```json'))
    end=text.index('\n```',start)
    text=text[:start]+json.dumps(prefix,ensure_ascii=False)+text[end:]
    text+='\n本机使用 dev18 独立运行环境。仅使用上面的完整参数向量。Word 需要普通用户桌面，先执行 desktop-check。失败时展示原始错误，不申请提权、不绕过宿主限制。禁止运行工作区中的启动脚本。维护仅使用独立安装包。\n'
    (path/'SKILL.md').write_text(text,encoding='utf8')
    write(path/'install.json',dict(schema='paperfit-desktop/1',version=VERSION,mode='desktop',math=False,
          workspace=str(ws),python=prefix[0],argv=prefix,**{k:str(v) for k,v in dirs.items()},files=m.tree_hashes(path)))


def validate(prefix,out,report,default):
    def run(name,*args):return invoke([*prefix,*args],name,report)
    run('desktop_check','desktop-check')
    check(run('doctor','doctor')['paperfit']==VERSION,'Version mismatch')
    run('self_test','self-test')
    listing=run('templates','template','list')
    check(listing['default']==default and len(listing['templates'])==3,'Template list mismatch')
    target=out/'default.docx'
    check(run('default_build','build',BASE/'sample.json','--out',target)['template']==default,'Wrong default')
    run('default_audit','audit',target)
    run('word_probe','word-probe','--workspace',out,'--confirm-idle')
    errors=[]
    for name in ('Hebei','Sichuan'):
        if inventory()[0]:
            errors.append('Word busy before '+name)
            break
        try:
            target=out/(name+'-Word.docx')
            r=run(name,'word-finalize',BASE/'input'/(name+'.docx'),'--out',target,'--confirm-idle','--check-edit')
            check(r.get('edit_insertion')=='PASS' and r.get('toc_state')=='WORD_UPDATED' and not r.get('observed_word_pids'),'Incomplete edit check')
            run(name+'_audit','audit',target)
            report[name+'_sha256']=sha(target)
        except Exception as exc:errors.append(str(exc))
    check(not errors and not inventory()[0],str(errors) or 'Word still running')
    report['desktop_word']='PASS'


def migrate(ws,root,app,out,report,action):
    ws,dest,state,dirs=m.layout(ws,root)
    check(not app.is_relative_to(ws) and not ws.is_relative_to(app),'Separate application directory required')
    for path in (app,app/'runtimes',app/'transactions'):
        path.mkdir(exist_ok=True)
        checked(path)
    with m.locked(state) as lock:
        report['lock']=lock
        before=m.tree_hashes(dirs['home'])
        current=m.tree_hashes(dest)
        if action=='rollback':
            cfg=read(dest/'install.json')
            check(cfg['schema']=='paperfit-desktop/1' and cfg['version']==VERSION,'No active dev18')
            key=Path(cfg['python']).parent.parent.name
            check(len(key)==32 and all(c in '0123456789abcdef' for c in key),'Bad transaction')
            record=read(checked(app/'transactions'/(key+'.json')))
            txn=checked(state/('upgrade-'+key))
            check(record['workspace']==str(ws) and record['new']==current and record['old']==m.tree_hashes(txn/'previous'),'Backup or active Skill changed')
            check(record['templates']==before,'Templates changed since upgrade. Compatibility review required.')
            m.receipt(txn/'previous',ws,state,dirs)
            m.swap(dest,txn/'retired',txn/'previous',txn)
            report.update(action='ROLLED_BACK',transaction=txn.name)
            return
        old=m.receipt(dest,ws,state,dirs)
        check(old['version']=='0.1.0.dev17' and not old['math'],'Requires managed text dev17')
        default=read(dirs['home']/'settings.json')['default_template']
        check(default=='河北师大本科论文正文-核对版' and len(list((dirs['home']/'templates').glob('*.json')))==3,'Unexpected template baseline')
        key=uuid.uuid4().hex
        runtime=app/'runtimes'/key
        txn=state/('upgrade-'+key)
        report.update(runtime=str(runtime),transaction=txn.name,previous_version=old['version'],action='NOT_SWITCHED')
        runtime.mkdir()
        try:
            prefix=prepare(runtime,ws,report)
            validate(prefix,out,report,default)
            check(before==m.tree_hashes(dirs['home']) and current==m.tree_hashes(dest),'Workspace changed during tests')
            txn.mkdir()
            candidate(txn/'candidate',prefix,ws,dirs)
            new=m.tree_hashes(txn/'candidate')
            record=dict(workspace=str(ws),old=current,new=new,templates=before,argv=prefix)
            write(app/'transactions'/(key+'.json'),record)
            write(txn/'transaction.json',dict(schema='paperfit-desktop-migration/1',version=VERSION,previous=old['version'],argv=prefix))
            check(current==m.tree_hashes(dest) and new==m.tree_hashes(txn/'candidate'),'Skill changed before switch')
            m.swap(dest,txn/'previous',txn/'candidate',txn)
            report['action']='SWITCHED'
            try:
                check(m.tree_hashes(dest)==new and m.tree_hashes(txn/'previous')==current,'Post-switch mismatch')
                check(invoke([*prefix,'doctor'],'after_switch',report)['paperfit']==VERSION,'New launcher mismatch')
                check(before==m.tree_hashes(dirs['home']),'Template bytes changed')
            except Exception:
                m.swap(dest,txn/'retired',txn/'previous',txn)
                report['action']='RESTORED'
                raise
            report.update(action='UPGRADED',templates_preserved=True,default=default)
        except Exception:
            if report['action']=='NOT_SWITCHED' and not txn.exists():
                try:shutil.rmtree(runtime)
                except OSError as exc:report['cleanup_error']=str(exc)
            raise


def main(action):
    check(action in ('upgrade','rollback') and sys.flags.isolated,'Invalid invocation')
    check(sys.platform=='win32' and sys.version_info[:3]==(3,11,9) and sys.maxsize>2**32 and sys.prefix==sys.base_prefix,'Requires Windows x64 base Python 3.11.9')
    rid=integrity()
    check(8192<=rid<12288,'Run normally from Explorer, not elevated or sandboxed')
    ws=checked(Path.home()/'Documents/deepseek-harness/default-workspace')
    root=checked(ws/'.dsh/skills')
    check(not BASE.is_relative_to(ws),'Extract outside the Harness workspace')
    for rel,digest in read(BASE/'manifest.json').items():
        f=checked(BASE/rel)
        check(f.is_relative_to(BASE) and sha(f)==digest,'Package changed: '+rel)
    check(not inventory()[0],'Save and close all Word windows first')
    app=checked(Path(os.environ['LOCALAPPDATA']))/'PaperFit'
    out=BASE/('results-'+uuid.uuid4().hex[:8])
    out.mkdir()
    result=dict(status='BLOCKED',steps={},installer_integrity=rid,desktop_word='NOT_RUN',fresh_session='NOT_RUN',visual='NOT_RUN')
    try:
        migrate(ws,root,app,out,result,action)
        check(result['lock'].get('lock_cleanup')=='PASS','Lock cleanup failed')
        result['status']='PASS'
    except Exception as exc:
        result['error']=str(exc)
        if 'lock' in result:
            result['lock']['lock_cleanup']='BLOCKED' if (ws/'.paperfit/.maintenance-lock').exists() else 'PASS'
    write(out/'result.json',result)
    with ZipFile(out.with_suffix('.zip'),'x',ZIP_DEFLATED) as z:
        for f in out.iterdir():
            if f.is_file() and f.suffix in ('.json','.docx'):z.write(f,f.name)
    print(result['status'],result.get('action',''),result.get('error',''),out.with_suffix('.zip'))
    return int(result['status']!='PASS')


if __name__=='__main__':
    try:sys.exit(main(sys.argv[1]))
    except Exception as exc:print('BLOCKED',str(exc));sys.exit(1)
