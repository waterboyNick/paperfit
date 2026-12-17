import json
import os
from pathlib import Path
import tempfile
import unittest
from unittest.mock import Mock, patch
from paperfit import word_desktop as wd


class Watch(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.events = self.root/'events'
        self.proc = Mock(returncode=0)
        self.proc.poll.return_value = None
        self.t = 0
        self.event('activate')

    def event(self, phase, primary=None):
        self.events.write_text(json.dumps(dict(phase=phase, host_context={'session_id':1}, primary=primary))+'\n')

    def watch(self, pids=(), dialogs=()):
        def advance(x):
            self.t += x
        with patch.object(wd,'inventory',return_value=(list(pids),list(dialogs))):
            return wd._watch(self.proc,self.events,35,'probe',lambda:self.t,advance)

    def test_timeout_uses_current_phase(self):
        result = self.watch([12])
        self.assertEqual(result['code'],'WORD_TIMEOUT')
        self.assertLess(self.t,16)
        self.assertEqual(result['phase'],'activate')
        self.assertEqual(result['observed_word_pids'],[12])
        self.proc.kill.assert_called_once()

    def test_dialog_early_stop(self):
        result = self.watch([42],[42])
        self.assertEqual(result['code'],'WORD_DIALOG')
        self.assertLess(self.t,2)
        self.assertEqual(result['dialog_pids'],[42])

    def test_cleanup_does_not_mask_primary(self):
        self.event('cleanup',dict(status='BLOCKED',phase='save',code='WORD_COM_FAILED',hresult='0x80004005'))
        result = self.watch([10],[10])
        self.assertEqual(result['phase'],'save')
        self.assertEqual(result['hresult'],'0x80004005')
        self.assertEqual(result['cleanup_failure']['code'],'WORD_DIALOG')

    def test_exited_worker_telemetry(self):
        self.proc.poll.return_value = 0
        (self.root/'stdout').write_text(json.dumps(dict(status='PASS',phase='reopen')))
        self.assertEqual(self.watch()['status'],'PASS')
        self.assertEqual(self.watch([23])['code'],'WORD_STILL_RUNNING')
        self.proc.kill.assert_not_called()

    def test_temp_is_scoped_and_cleaned(self):
        (self.root/'Temp').mkdir()
        with patch.dict(os.environ,{'LOCALAPPDATA':str(self.root),'TEMP':'old'}):
            env = wd._worker_env('probe',self.root/"a'b.docx",self.events)
            self.assertEqual(os.environ['TEMP'],'old')
            self.assertEqual({env[k] for k in ('TMP','TEMP','TMPDIR')},{str(self.root/'Temp')})
            self.assertEqual(list((self.root/'Temp').iterdir()),[])
            self.assertNotIn(str(self.root),wd.SCRIPT)

    def test_failed_probe_does_not_start_worker(self):
        with patch.dict(os.environ,{'LOCALAPPDATA':str(self.root)}),patch.object(wd.subprocess,'Popen') as popen:
            self.assertEqual(wd._invoke('probe',self.root/'a.docx',self.root,35)['code'],'WORD_TEMP_UNUSABLE')
            popen.assert_not_called()

    def test_existing_word_stops_before_com(self):
        (self.root/'Temp').mkdir()
        with patch.dict(os.environ,{'LOCALAPPDATA':str(self.root),'SystemRoot':str(self.root)}),patch.object(Path,'is_file',return_value=True),patch.object(wd,'inventory',return_value=([88],[])),patch.object(wd.subprocess,'Popen') as popen:
            self.assertEqual(wd._invoke('probe',self.root/'a.docx',self.root,35)['code'],'WORD_ALREADY_RUNNING')
            popen.assert_not_called()

    def test_delayed_exit(self):
        self.proc.poll.return_value=0
        (self.root/'stdout').write_text('{"status":"PASS"}')
        def advance(t):
            self.t+=t
        with patch.object(wd,'inventory',side_effect=lambda:([123] if self.t<4.7 else [],[])):
            r=wd._watch(self.proc,self.events,120,'edit',lambda:self.t,advance)
        self.assertEqual(r['status'],'PASS')
        self.assertTrue(4700<=r['exit_wait_ms']<=5000)

    def test_decimal_default_keeps_restart(self):
        self.assertEqual(wd.page_policy(None),wd.page_policy(wd.sx.elt('pgNumType',{'fmt':'decimal'})))
        self.assertNotEqual(wd.page_policy(None),wd.page_policy(wd.sx.elt('pgNumType',{'start':'1'})))

    def test_worker_path(self):
        with patch.object(wd.sys,'prefix','venv'),patch.object(wd.sys,'platform','win32'),patch.object(Path,'is_file',return_value=True),patch.object(wd.subprocess,'run',return_value=Mock(returncode=0,stdout=b'{"status":"PASS"}')) as run:
            result=wd._desktop_host('edit',self.root/'roundtrip.docx',self.root,120)
        self.assertEqual(result['host_python'],'base')
        self.assertEqual(run.call_args.args[0][1:3],['-I','-S'])

    def test_windows_uppercase_environment_copy(self):
        for key in ('SYSTEMROOT', 'SystemRoot'):
            with self.subTest(key=key), patch.object(wd,'_worker_env',return_value={key:str(self.root)}), patch.object(Path,'is_file',return_value=True), patch.object(wd,'inventory',return_value=([88],[])):
                self.assertEqual(wd._invoke('probe',self.root/'a.docx',self.root,35)['code'],'WORD_ALREADY_RUNNING')

    def test_no_windows_root(self):
        with patch.object(wd,'_worker_env',return_value={}),patch.object(wd.subprocess,'Popen') as proc:
            self.assertEqual(wd._invoke('probe',self.root/'a.docx',self.root,35)['code'],'WINDOWS_ROOT_UNAVAILABLE')
            proc.assert_not_called()

    def test_edit_failure_waits_without_losing_error(self):
        self.proc.poll.return_value=0
        data=dict(status='BLOCKED',code='PF_EDIT_WRONG_LEVEL',cleanup_steps=['application-quit'])
        (self.root/'stdout').write_text(json.dumps(data))
        def advance(t):
            self.t+=t
        with patch.object(wd,'inventory',side_effect=lambda:([42] if self.t<3 else [],[])):
            r=wd._watch(self.proc,self.events,120,'edit',lambda:self.t,advance)
        self.assertEqual(r['code'],data['code'])
        self.assertEqual(r['observed_word_pids'],[])
        self.assertGreaterEqual(r['exit_wait_ms'],3000)

    def test_opt_in_edit_evidence(self):
        from docx import Document
        from types import SimpleNamespace
        source=self.root/'original.docx'
        Document().save(source)
        def fake(mode,staged,folder,timeout):
            (folder/'edit.docx').write_bytes(staged.read_bytes())
            return wd.blocked('PF_EDIT_NOT_SEQUENTIAL','edit-insert')
        out=self.root/'out.docx'
        with patch.object(wd,'os',SimpleNamespace(name='nt')),patch.object(wd,'_desktop_host',side_effect=fake):
            r=wd.run('edit',source=source,out=out,confirm_idle=True,keep_evidence=True)
        self.assertFalse(out.exists())
        self.assertEqual(len(r['evidence']),2)
        for name in r['evidence']:
            self.assertEqual((self.root/name).read_bytes(),source.read_bytes())
