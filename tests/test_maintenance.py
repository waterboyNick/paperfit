"""Maintenance failure injection and local filesystem invariants, no real host data."""
import argparse
import importlib.util
import json
from pathlib import Path
import os
import subprocess
import tempfile
import unittest
from unittest.mock import patch

spec=importlib.util.spec_from_file_location('paperfit_maintenance',Path(__file__).resolve().parents[1]/'scripts/maintenance.py')
m=importlib.util.module_from_spec(spec);spec.loader.exec_module(m)
i=m.installer


class Bootstrap(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup);self.root=Path(t.name).resolve()
        self.dirs={k:self.root/k for k in ('work','home','cache','temp')}
        for p in self.dirs.values():p.mkdir()
        self.env=i.runtime_env(**self.dirs)

    def test_real_base_preflight(self):
        self.assertEqual(i.base_preflight(self.env)['status'],'PASS')
        self.assertEqual(list(self.dirs['temp'].iterdir()),[])

    def test_preflight_block_before_venv(self):
        denied=subprocess.CompletedProcess([],0,stdout='{"status":"BLOCKED","code":"TEMP_ACCESS"}',stderr='')
        with patch.object(i.subprocess,'run',return_value=denied),patch.object(i,'run') as runner:
            with self.assertRaises(i.Blocked) as e:i.prepare_runtime(self.root/'new',self.env,False)
        self.assertEqual(e.exception.code,'BASE_PREFLIGHT_FAILED');runner.assert_not_called()
        self.assertEqual(e.exception.context['probe']['code'],'TEMP_ACCESS')

    def test_two_phase_online_commands(self):
        commands=[];owned=self.root/'runtime'
        def run(args,env,*,phase,timeout):
            commands.append((phase,args,timeout))
            if phase=='venv':owned.mkdir()
            return ''
        with patch.object(i,'base_preflight'),patch.object(i,'run',side_effect=run):i.prepare_runtime(owned,self.env,False)
        self.assertEqual([c[0] for c in commands],['venv','wheel_acquisition','pip_install'])
        self.assertIn('--only-binary=:all:',commands[1][1]);self.assertIn('--retries',commands[1][1]);self.assertIn('--no-index',commands[2][1])
        self.assertNotIn(i.MATH_WHEEL,commands[1][1]);self.assertEqual(commands[1][2],300)

    def test_explicit_wheelhouse_never_downloads(self):
        wh=self.root/'wheelhouse';wh.mkdir();calls=[]
        with patch.object(i,'base_preflight'),patch.object(i,'run',side_effect=lambda args,env,**kw:calls.append((args,kw['phase']))):
            i.prepare_runtime(self.root/'new',self.env,True,wh)
        self.assertEqual([x[1] for x in calls],['venv','pip_install']);self.assertIn('--no-index',calls[1][0]);self.assertIn(wh,calls[1][0]);self.assertTrue(str(calls[1][0][-1]).endswith('[math]'))

    def test_primary_error_not_hidden_by_cleanup(self):
        owned=self.root/'runtime';owned.mkdir()
        exc=i.Blocked('TIMEOUT','pip timed out',phase='pip_install')
        with patch.object(i.shutil,'rmtree',side_effect=PermissionError('cleanup denied')):r=i.with_cleanup(exc,[owned])
        self.assertEqual(r.code,'TIMEOUT');self.assertEqual(r.context['phase'],'pip_install');self.assertEqual(r.context['cleanup_status'],'BLOCKED');self.assertIn('cleanup denied',r.context['cleanup_errors'][0]);self.assertEqual(str(r),'pip timed out')

    def test_failure_category_without_raw_logs(self):
        failed=subprocess.CompletedProcess([],1,stdout='',stderr='PermissionError: permission denied SECRET_TEST_TOKEN')
        with patch.object(i.subprocess,'run',return_value=failed):
            with self.assertRaises(i.Blocked) as e:i.run(['pip'],self.env,phase='pip_install',timeout=1)
        self.assertEqual(e.exception.context['failure_hint'],'PERMISSION');self.assertNotIn('SECRET_TEST_TOKEN',str(e.exception))


class Maintenance(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory();self.addCleanup(t.cleanup);self.ws=Path(t.name).resolve()/'中文 workspace';self.ws.mkdir()
        self.root=self.ws/'.dsh'/'skills';self.root.mkdir(parents=True);self.dest=self.root/'paperfit'
        self.state=self.ws/'.paperfit';self.state.mkdir();self.dirs={k:self.state/k for k in ('work','home','cache','temp')}
        for p in self.dirs.values():p.mkdir()
        self.home=self.dirs['home'];(self.home/'templates').mkdir();(self.home/'templates'/'旧模板.json').write_text('{"synthetic":true}',encoding='utf-8');(self.home/'settings.json').write_text('{"default_template":"旧模板"}',encoding='utf-8')
        self.old_runtime=self.state/('runtime-'+'a'*32);self.old_py=self.fake_runtime(self.old_runtime)
        i.write_bundle(self.dest,self.dest,self.ws,self.old_py,'0.1.0.dev8',False,self.dirs,'created')
        # Simulate an earlier skill instruction file, with a valid old receipt.
        (self.dest/'SKILL.md').write_text('old instructions\n',encoding='utf-8');r=json.loads((self.dest/'install.json').read_text(encoding='utf-8'));r['files']['SKILL.md']=i.sha(self.dest/'SKILL.md');(self.dest/'install.json').write_text(json.dumps(r),encoding='utf-8')
        self.old=m.tree_hashes(self.dest);self.data=m.tree_hashes(self.home)
        self.args=argparse.Namespace(action='upgrade',workspace=self.ws,skill_root=self.root,confirm_idle=True,wheelhouse=None,transaction=None)
        self.new=None
        self.patches=[patch.object(i,'version',return_value='0.1.0.dev10'),patch.object(i,'prepare_runtime',side_effect=self.prepare),patch.object(m,'validate_runtime',side_effect=self.validate)]
        for p in self.patches:p.start();self.addCleanup(p.stop)

    def fake_runtime(self,path):
        py=path/('Scripts/python.exe' if os.name=='nt' else 'bin/python');py.parent.mkdir(parents=True);py.write_bytes(b'fixture only');return py

    def prepare(self,path,env,math,wheelhouse):
        self.assertFalse(math);self.assertNotEqual(Path(env['PAPERFIT_HOME']),self.home);self.new=path;return self.fake_runtime(path)

    def validate(self,cfg,dirs,env):
        self.assertNotEqual(dirs['home'],self.home)
        self.assertEqual(Path(env['PAPERFIT_HOME']),dirs['home']);self.assertTrue(Path(cfg['python']).is_file())
        names=sorted(p.stem for p in (dirs['home']/'templates').glob('*.json'))
        return {'names':names,'default':json.loads((dirs['home']/'settings.json').read_text(encoding='utf-8'))['default_template']}

    def assert_old(self):
        self.assertEqual(m.tree_hashes(self.dest),self.old);self.assertEqual(m.tree_hashes(self.home),self.data);self.assertTrue(self.old_py.is_file())

    def test_upgrade_then_rollback_and_new_template_preserved(self):
        result=m.setup(self.args);txn=self.state/result['transaction'];self.assertEqual(result['action'],'UPGRADED');self.assertEqual(result['template_count'],1)
        self.assertEqual(m.tree_hashes(txn/'previous'),self.old);self.assertEqual(m.tree_hashes(self.home),self.data)
        self.assertEqual(list(self.root.iterdir()),[self.dest]);self.assertTrue(self.old_py.is_file());self.assertTrue(self.new.is_dir())
        new_skill=m.tree_hashes(self.dest)
        (self.home/'templates'/'新增.json').write_text('{}',encoding='utf-8');current=m.tree_hashes(self.home)
        self.args.action='rollback';self.args.transaction=txn.name
        result=m.setup(self.args);self.assertEqual(result['action'],'ROLLED_BACK');self.assertEqual(result['template_count'],2)
        self.assertEqual(m.tree_hashes(self.dest),self.old);self.assertEqual(m.tree_hashes(txn/'retired'),new_skill)
        self.assertEqual(m.tree_hashes(self.home),current);self.assertTrue(self.new.is_dir());self.assertTrue(self.old_py.is_file())

    def test_shallow_trial_and_actual_nested_probe(self):
        txn=self.state/('upgrade-'+'b'*32);txn.mkdir()
        trial,dirs,env=m.verified_copy(txn,self.dirs,self.data)
        self.assertEqual(trial.parent,self.state)
        self.assertEqual(dirs['work'],trial/'w')
        self.assertEqual(len(trial.name),19)
        self.assertEqual(list(dirs['work'].iterdir()),[])
        self.assertEqual(m.tree_hashes(dirs['home']),self.data)
        self.assertEqual(m.tree_hashes(self.home),self.data)

    def test_nested_probe_failure_preserves_old_and_cleans_trial(self):
        with patch.object(m,'probe_trial_work',side_effect=i.Blocked('PATH_PROBE_FAILED','synthetic failure',phase='maintenance_path_probe')):
            with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'PATH_PROBE_FAILED');self.assert_old()
        self.assertFalse(list(self.state.glob('.v-*')))
        self.assertFalse(list(self.state.glob('upgrade-*')))

    def test_candidate_failure_preserves_old(self):
        def fail(path,*args):self.fake_runtime(path);raise i.Blocked('TIMEOUT','pip timed out',phase='pip_install')
        with patch.object(i,'prepare_runtime',side_effect=fail):
            with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'TIMEOUT');self.assert_old();self.assertEqual(list(self.state.glob('runtime-*')),[self.old_runtime]);self.assertFalse(list(self.state.glob('upgrade-*')))

    def test_candidate_template_mismatch(self):
        def mismatch(cfg,dirs,env):
            return self.validate(cfg,dirs,env) if cfg['version']=='0.1.0.dev8' else {'names':[],'default':None}
        with patch.object(m,'validate_runtime',side_effect=mismatch):
            with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'TEMPLATE_COMPATIBILITY');self.assert_old();self.assertFalse(self.new.exists())

    def test_candidate_copy_modified(self):
        def modify(cfg,dirs,env):
            result=self.validate(cfg,dirs,env)
            if cfg['version']=='0.1.0.dev10':(dirs['home']/'settings.json').write_text('{}')
            return result
        with patch.object(m,'validate_runtime',side_effect=modify):
            with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'TEMPLATE_COMPATIBILITY');self.assert_old()

    def test_switch_failure_restores_original(self):
        original=m.move
        def fail(src,dst):
            if src.name=='candidate':raise PermissionError('rename denied')
            original(src,dst)
        with patch.object(m,'move',side_effect=fail):
            with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'SWITCH_FAILED');self.assert_old();self.assertTrue(self.new.is_dir())
        self.assertTrue((self.state/e.exception.context['transaction']/'transaction.json').is_file())

    def test_recovery_when_both_switch_and_restore_blocked(self):
        original=m.move
        def fail(src,dst):
            if src.name in ('candidate','previous'):raise PermissionError('rename denied')
            original(src,dst)
        with patch.object(m,'move',side_effect=fail):
            with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'RECOVERY_REQUIRED');self.assertFalse(self.dest.exists());self.assertTrue(self.old_py.is_file())
        self.args.action='rollback';self.args.transaction=e.exception.context['transaction']
        r=m.setup(self.args);self.assertEqual(r['action'],'ROLLED_BACK');self.assert_old()

    def test_tampered_or_extra_skill_files_block(self):
        p=self.dest/'SKILL.md';old=p.read_bytes();p.write_text('tampered')
        with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'SKILL_COLLISION');self.assertEqual(p.read_text(),'tampered');p.write_bytes(old)
        (self.dest/'personal.txt').write_text('keep')
        with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'SKILL_COLLISION');self.assertEqual((self.dest/'personal.txt').read_text(),'keep')

    def test_explicit_idle_and_maintenance_lock(self):
        self.args.confirm_idle=False
        with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'CONFIRM_IDLE_REQUIRED');self.args.confirm_idle=True
        lock=self.state/'.maintenance-lock';lock.mkdir()
        with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'MAINTENANCE_BUSY');self.assertTrue(lock.is_dir());self.assert_old()

    def test_rollback_incompatible_new_template_keeps_new_version(self):
        result=m.setup(self.args);new=m.tree_hashes(self.dest);self.args.action='rollback';self.args.transaction=result['transaction']
        with patch.object(m,'validate_runtime',side_effect=i.Blocked('TEMPLATE_COMPATIBILITY','old profile unsupported')):
            with self.assertRaises(i.Blocked):m.setup(self.args)
        self.assertEqual(m.tree_hashes(self.dest),new);self.assertEqual(m.tree_hashes(self.home),self.data)

    def test_wrong_transaction_never_switches(self):
        self.args.action='rollback';self.args.transaction='../elsewhere'
        with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'INVALID_TRANSACTION');self.assert_old()

    def test_redirected_data_blocks(self):
        target=self.ws/'target';target.mkdir()
        try:(self.home/'redirect').symlink_to(target,target_is_directory=True)
        except (OSError,NotImplementedError):self.skipTest('symlink unavailable')
        with self.assertRaises(i.Blocked) as e:m.setup(self.args)
        self.assertEqual(e.exception.code,'PATH_REDIRECTED');self.assertEqual(m.tree_hashes(self.dest),self.old)

    def test_normalized_absolute_path_is_not_redirected(self):
        alias=self.home.parent/'..'/self.home.parent.name/self.home.name
        self.assertEqual(m.real(alias),alias)


if __name__=='__main__':unittest.main()
