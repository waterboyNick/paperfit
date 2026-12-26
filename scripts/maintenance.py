"""Explicit side-by-side upgrade and rollback for managed created PaperFit skills.

No template migration, runtime deletion, global settings, or concurrent-user
support. Stop other PaperFit tasks before executing maintenance.
"""
from __future__ import annotations
import argparse
from contextlib import contextmanager
import importlib.util
import json
import os
from pathlib import Path
import re
import shutil
import stat
import uuid
from zipfile import ZipFile

_spec=importlib.util.spec_from_file_location('paperfit_bootstrap',Path(__file__).with_name('install.py'))
installer=importlib.util.module_from_spec(_spec);_spec.loader.exec_module(installer)
Blocked=installer.Blocked


def require(ok,code,detail):
    if not ok:raise Blocked(code,detail)


def _has_symlink_component(path):
    """Reject real link/junction components while accepting Windows aliases.

    Path.resolve() also canonicalizes harmless Windows spelling differences,
    including short names and case. Comparing that result with the original
    string therefore rejects valid runner paths. Walking each component keeps
    the redirect protection without treating an equivalent spelling as a link.
    """
    path=Path(path)
    if not path.is_absolute():
        return True
    current=Path(path.anchor)
    for part in path.parts[1:]:
        current=current/part
        try:
            if current.is_symlink() or getattr(current,'is_junction',lambda:False)():
                return True
        except OSError:
            return True
    return False


def real(path):
    path=Path(path)
    require(not _has_symlink_component(path),'PATH_REDIRECTED','维护路径被重定向。')
    return path


def tree_hashes(root):
    """Small regular-file tree only; directories and bytes are both checked."""
    real(root);require(root.is_dir(),'MISSING_DIRECTORY','维护目录不存在。')
    result={};total=0
    def onerror(exc):raise exc
    for directory,dirs,files in os.walk(root,followlinks=False,onerror=onerror):
        for name in dirs+files:
            p=real(Path(directory)/name);rel=p.relative_to(root).as_posix()
            mode=p.stat().st_mode
            if stat.S_ISDIR(mode):result[rel+'/']='directory'
            else:
                require(stat.S_ISREG(mode),'UNSUPPORTED_TREE','维护目录含非普通文件。')
                total+=p.stat().st_size
                require(total<=64*1024*1024,'TREE_TOO_LARGE','本地模板或技能文件超过维护检查上限。')
                result[rel]=installer.sha(p)
            require(len(result)<=5000,'TREE_TOO_LARGE','本地模板或技能文件数量超过维护检查上限。')
    return result


def layout(workspace,skill_root):
    workspace=installer.existing_dir(workspace);root=installer.existing_dir(skill_root)
    state=real(workspace/'.paperfit');require(state.is_dir(),'NOT_INSTALLED','没有现有 PaperFit 运行目录。')
    require(root!=state and state not in root.parents,'INVALID_SKILL_ROOT','技能发现目录不能位于 PaperFit 维护目录内。')
    dirs={k:real(state/k) for k in ('work','home','cache','temp')}
    require(all(p.is_dir() for p in dirs.values()),'NOT_INSTALLED','现有 PaperFit 目录不完整。')
    return workspace,root/'paperfit',state,dirs


def receipt(bundle,workspace,state,dirs):
    """Check the old receipt without requiring current-version SKILL text.

    Receipt hashes protect against accidental edits in the trusted local
    workspace; they are not a signature or adversarial integrity guarantee.
    """
    files=tree_hashes(bundle)
    expected={'install.json','docs/',*installer.MANAGED_FILES}
    require(set(files)==expected,'SKILL_COLLISION','现有技能含非托管文件或缺少文件，保留原样。')
    cfg=json.loads((bundle/'install.json').read_text(encoding='utf-8'))
    require(isinstance(cfg,dict) and cfg.get('schema')==installer.SCHEMA and cfg.get('workspace')==str(workspace)
            and cfg.get('mode')=='created' and type(cfg.get('math')) is bool,
            'SKILL_COLLISION','仅支持同一工作区内由安装器创建的独立运行环境。')
    require(all(cfg.get(k)==str(v) for k,v in dirs.items()),'SKILL_COLLISION','本地数据目录与安装回执不匹配。')
    require(isinstance(cfg.get('files'),dict) and set(cfg['files'])==installer.MANAGED_FILES
            and all(files[k]==v for k,v in cfg['files'].items()),'SKILL_COLLISION','现有技能文件已改变，停止维护。')
    require((bundle/'launch.py').read_text(encoding='utf-8')==installer.LAUNCHER,'SKILL_COLLISION','现有 launcher 不匹配。')
    py=Path(cfg['python']);runtime=py.parent.parent
    require(py.is_absolute() and runtime.parent==state and re.fullmatch(r'runtime-[0-9a-f]{32}',runtime.name)
            and py.parent.name==('Scripts' if os.name=='nt' else 'bin')
            and py.name==('python.exe' if os.name=='nt' else 'python'), 'SKILL_COLLISION','现有解释器位置不受支持。')
    real(runtime);real(py.parent)
    require(py.is_file(),'MISSING_RUNTIME','回执中的旧运行环境不存在。')
    require(isinstance(cfg.get('version'),str) and re.fullmatch(r'0\.1\.0\.dev[0-9]+',cfg['version']),
            'UNSUPPORTED_VERSION','仅支持当前开发版安装回执。')
    return cfg


@contextmanager
def locked(state):
    lock=state/'.maintenance-lock'
    try:lock.mkdir()
    except FileExistsError as exc:raise Blocked('MAINTENANCE_BUSY','已有维护锁；核对没有正在执行的维护任务后由用户处理。') from exc
    status={}
    try:yield status
    except Exception as exc:
        try:lock.rmdir()
        except OSError as cleanup:
            raise Blocked(getattr(exc,'code','MAINTENANCE_FAILED'),str(exc),**{**getattr(exc,'context',{}),'lock_cleanup':'BLOCKED','lock_cleanup_detail':str(cleanup)[:300]}) from exc
        raise
    else:
        try:lock.rmdir();status['lock_cleanup']='PASS'
        except OSError as cleanup:status.update(lock_cleanup='BLOCKED',lock_cleanup_detail=str(cleanup)[:300])


def check_templates(py,env):
    obj=json.loads(installer.run([py,'-I','-m','paperfit','template','list'],env,phase='template_compatibility',timeout=60))
    require(obj.get('status')=='PASS' and isinstance(obj.get('templates'),list),
            'TEMPLATE_COMPATIBILITY','模板列表读取失败。')
    return {'names':sorted(x['name'] for x in obj['templates']),'default':obj.get('default')}


def probe_file(work):
    # dev8 self-test -> build -> word writer each add a .paperfit-UUID directory.
    return work.joinpath(*(['.paperfit-'+'0'*32]*3),'staged.docx')


def path_units(path):
    return len(str(path).encode('utf-16-le'))//2


def probe_trial_work(work):
    target=probe_file(work)
    units=path_units(target)
    # Use the conservative legacy Windows budget regardless of registry policy.
    if os.name=='nt' and units>=260:
        raise Blocked('PATH_BUDGET_EXCEEDED','当前授权工作区无法容纳旧版自检的已知嵌套路径。请选择宿主明确授权的更短工作区；不修改系统长路径设置。',phase='maintenance_path_probe',path_units=units)
    top=work/('.paperfit-'+'0'*32)
    try:
        target.parent.mkdir(parents=True)
        target.write_bytes(b'paperfit path probe')
        require(target.read_bytes()==b'paperfit path probe','PATH_PROBE_FAILED','维护路径读回不一致。')
        target.replace(target.with_name('check.docx'))
    except Exception as exc:
        failure=Blocked('PATH_PROBE_FAILED',str(exc)[:500],phase='maintenance_path_probe',path_units=units)
        raise installer.with_cleanup(failure,[top]) from exc
    errors=installer.cleanup([top])
    if errors:raise Blocked('CLEANUP_FAILED','维护路径探针清理受阻。',phase='maintenance_path_probe',path_units=units,cleanup_errors=errors)


def verified_copy(txn,dirs,before):
    """Keep temporary engine work shallow; the transaction retains only backups."""
    trial=txn.parent/('.v-'+uuid.uuid4().hex[:16]);trial.mkdir()
    try:
        trial_dirs={k:trial/v for k,v in (('work','w'),('home','h'),('cache','c'),('temp','t'))}
        for k in ('work','cache','temp'):trial_dirs[k].mkdir()
        probe_trial_work(trial_dirs['work'])
        shutil.copytree(dirs['home'],trial_dirs['home'])
        require(tree_hashes(trial_dirs['home'])==before and tree_hashes(dirs['home'])==before,
                'DATA_CHANGED','模板或设置在复制期间发生变化，停止维护。')
        return trial,trial_dirs,installer.runtime_env(**trial_dirs)
    except Exception as exc:
        updated=installer.with_cleanup(exc,[trial])
        if updated is exc:raise
        raise updated from exc


def validate_runtime(cfg,trial_dirs,env):
    installer.probe(cfg['python'],env,cfg['version'],cfg['math'],trial_dirs['work'],trial_dirs['home'])
    listing=check_templates(cfg['python'],env)
    if listing['default'] is not None:
        # Exercise the actual existing default profile using synthetic prose,
        # never the user's manuscript. Verify a real generated DOCX package.
        token=uuid.uuid4().hex;source=trial_dirs['work']/(token+'.json');out=source.with_suffix('.docx')
        source.write_text(json.dumps({'title':'PaperFit compatibility test','blocks':[{'type':'heading','level':1,'text':'Synthetic heading'},
                           {'type':'paragraph','content':'Synthetic text for checking the existing default template.'}]},ensure_ascii=False),encoding='utf-8')
        report=json.loads(installer.run([cfg['python'],'-I','-m','paperfit','build',source,'--out',out],env,phase='default_template_build',timeout=120))
        require(report.get('status')=='PASS' and report.get('template')==listing['default'] and out.is_file(),
                'TEMPLATE_COMPATIBILITY','旧默认模板实际生成测试未通过。')
        with ZipFile(out) as doc:
            require(doc.testzip() is None and 'word/document.xml' in doc.namelist(),'TEMPLATE_COMPATIBILITY','默认模板生成的 DOCX 无效。')
    return listing


def write_record(txn,record):
    p=txn/'transaction.json';temp=txn/('record-'+uuid.uuid4().hex+'.json')
    temp.write_text(json.dumps(record,ensure_ascii=False,indent=2),encoding='utf-8');temp.replace(p)


def move(src,dst):
    require(not dst.exists() and not dst.is_symlink(),'SWAP_COLLISION','切换目标已存在，停止维护。')
    src.rename(dst)


def swap(active,backup,candidate,txn):
    """Two renames with compensating rollback; not a concurrent atomic switch."""
    move(active,backup)
    try:move(candidate,active)
    except Exception as original:
        try:move(backup,active)
        except Exception as restore:
            raise Blocked('RECOVERY_REQUIRED','技能目录切换及自动恢复均受阻。保留旧运行环境和备份；停止所有任务，使用明确的恢复流程。',
                          transaction=txn.name,backup=str(backup),primary_error=str(original)[:300],restore_error=str(restore)[:300]) from original
        raise Blocked('SWITCH_FAILED','切换失败，原技能目录已恢复。',transaction=txn.name,primary_error=str(original)[:300]) from original


def upgrade(args,workspace,dest,state,dirs):
    old=receipt(dest,workspace,state,dirs);new_version=installer.version()
    old_n=int(old['version'].rsplit('dev',1)[1]);new_n=int(new_version.rsplit('dev',1)[1])
    require(8<=old_n<new_n,'UNSUPPORTED_VERSION','只允许显式升级 dev8 或更新的旧版到更高开发版本。')
    before=tree_hashes(dirs['home']);original=tree_hashes(dest)
    txn=state/('upgrade-'+uuid.uuid4().hex);txn.mkdir()
    owned=state/('runtime-'+uuid.uuid4().hex);trial=None;switch_started=False
    try:
        trial,trial_dirs,env=verified_copy(txn,dirs,before)
        # The old runtime and new runtime see only a disposable copy of data.
        old_list=validate_runtime(old,trial_dirs,env)
        require(tree_hashes(trial_dirs['home'])==before,'DATA_CHANGED','旧版验证修改了模板副本，停止维护。')
        wheelhouse=installer.existing_dir(args.wheelhouse) if args.wheelhouse else None
        py=installer.prepare_runtime(owned,env,old['math'],wheelhouse)
        new_cfg={**old,'python':str(py),'version':new_version}
        new_list=validate_runtime(new_cfg,trial_dirs,env)
        require(old_list==new_list and tree_hashes(trial_dirs['home'])==before,
                'TEMPLATE_COMPATIBILITY','新版未保持旧模板列表、默认模板或副本内容。')
        errors=installer.cleanup([trial]);require(not errors,'CLEANUP_FAILED','验证副本清理受阻；不切换技能。')
        trial=None
        candidate=txn/'candidate';installer.write_bundle(candidate,dest,workspace,py,new_version,old['math'],dirs,'created')
        receipt(candidate,workspace,state,dirs)
        require(tree_hashes(dirs['home'])==before and tree_hashes(dest)==original,
                'DATA_CHANGED','模板或现有技能已改变，停止维护。')
        record={'schema':'paperfit-upgrade/1','workspace':str(workspace),'skill':str(dest),
                'old_version':old['version'],'new_version':new_version,
                'previous_receipt_sha256':installer.sha(dest/'install.json'),
                'candidate_receipt_sha256':installer.sha(candidate/'install.json')}
        write_record(txn,record)
        switch_started=True
        swap(dest,txn/'previous',candidate,txn)
        # The backup and both runtimes are deliberately retained. The record
        # already exists if a later report/inspection is interrupted.
        receipt(dest,workspace,state,dirs)
        require(tree_hashes(dirs['home'])==before,'DATA_CHANGED','切换后检测到模板变化；旧运行环境和备份保留，须人工核查。')
        return {'status':'PASS','action':'UPGRADED','version':new_version,'previous_version':old['version'],
                'transaction':txn.name,'templates_preserved':True,'template_count':len(new_list['names']),
                'default_preserved':True,'skill_discovery':'NOT_RUN','desktop_word':'NOT_RUN'}
    except Exception as exc:
        # Once swapping is attempted, retain all recovery evidence. Before
        # that, only our own unique candidate and scratch can be removed.
        if switch_started:
            if getattr(exc,'context',{}).get('transaction'):raise
            raise Blocked(getattr(exc,'code','MAINTENANCE_FAILED'),str(exc),**{**getattr(exc,'context',{}),'transaction':txn.name,'active_skill_state':'RECHECK_REQUIRED'}) from exc
        updated=installer.with_cleanup(exc,[trial,owned,txn])
        if updated is exc:raise
        raise updated from exc


def rollback(args,workspace,dest,state,dirs):
    require(isinstance(args.transaction,str) and re.fullmatch(r'upgrade-[0-9a-f]{32}',args.transaction),
            'INVALID_TRANSACTION','请选择实际升级记录的事务编号。')
    txn=real(state/args.transaction);record=json.loads(real(txn/'transaction.json').read_text(encoding='utf-8'))
    require(record.get('schema')=='paperfit-upgrade/1' and record.get('workspace')==str(workspace) and record.get('skill')==str(dest),
            'INVALID_TRANSACTION','升级记录与当前工作区不一致。')
    previous=txn/'previous';old=receipt(previous,workspace,state,dirs)
    require(installer.sha(previous/'install.json')==record.get('previous_receipt_sha256') and old['version']==record.get('old_version'),
            'INVALID_TRANSACTION','旧版备份回执与升级记录不符。')
    previous_tree=tree_hashes(previous)
    missing=not dest.exists() and not dest.is_symlink()
    active_tree=None
    if not missing:
        active=receipt(dest,workspace,state,dirs)
        require(installer.sha(dest/'install.json')==record.get('candidate_receipt_sha256') and active['version']==record.get('new_version'),
                'INVALID_TRANSACTION','当前安装与该升级事务不一致。')
        active_tree=tree_hashes(dest)
    before=tree_hashes(dirs['home']);trial=None
    try:
        trial,trial_dirs,env=verified_copy(txn,dirs,before)
        # Old versions must be able to read the CURRENT template data, even
        # if more templates have been created since upgrading.
        listing=validate_runtime(old,trial_dirs,env)
        require(tree_hashes(trial_dirs['home'])==before and tree_hashes(dirs['home'])==before,
                'DATA_CHANGED','当前模板数据未通过旧版只读兼容性检查。')
        errors=installer.cleanup([trial]);require(not errors,'CLEANUP_FAILED','验证副本清理受阻；不切换技能。')
        trial=None
        require(tree_hashes(previous)==previous_tree and (not dest.exists() and not dest.is_symlink() if missing else tree_hashes(dest)==active_tree),
                'DATA_CHANGED','回退验证期间技能目录发生变化，停止维护。')
        if missing:move(previous,dest)
        else:swap(dest,txn/'retired',previous,txn)
        receipt(dest,workspace,state,dirs)
        require(tree_hashes(dirs['home'])==before,'DATA_CHANGED','回退后模板变化，须人工核查。')
        return {'status':'PASS','action':'ROLLED_BACK','version':old['version'],'transaction':txn.name,
                'templates_preserved':True,'template_count':len(listing['names']),'skill_discovery':'NOT_RUN','desktop_word':'NOT_RUN'}
    except Exception as exc:
        updated=installer.with_cleanup(exc,[trial])
        if updated is exc:raise
        raise updated from exc


def setup(args):
    require(args.confirm_idle,'CONFIRM_IDLE_REQUIRED','请先结束其它 PaperFit 文档任务并明确确认维护。')
    workspace,dest,state,dirs=layout(args.workspace,args.skill_root)
    with locked(state) as lock_status:
        result=(upgrade if args.action=='upgrade' else rollback)(args,workspace,dest,state,dirs)
    return {**result,**lock_status}


def main(argv=None):
    p=argparse.ArgumentParser(description='Explicit PaperFit maintenance; no concurrent tasks')
    p.add_argument('action',choices=('upgrade','rollback'));p.add_argument('--workspace',required=True);p.add_argument('--skill-root',required=True)
    p.add_argument('--wheelhouse');p.add_argument('--transaction');p.add_argument('--confirm-idle',action='store_true');a=p.parse_args(argv)
    try:
        result=setup(a)
    except Exception as exc:
        result={'status':'BLOCKED','code':getattr(exc,'code','MAINTENANCE_FAILED'),'detail':str(exc)[:500],**getattr(exc,'context',{})}
    print(json.dumps(result,ensure_ascii=True,indent=2));return int(result['status']!='PASS')

if __name__=='__main__':raise SystemExit(main())
