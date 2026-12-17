import importlib.util
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

file = Path(__file__).resolve().parents[1]/'scripts'/'paperfit_word_trial16.py'
spec = importlib.util.spec_from_file_location('trial16',file)
probe = importlib.util.module_from_spec(spec)
spec.loader.exec_module(probe)


class Standalone(unittest.TestCase):
    def test_isolated_no_packages_no_consent(self):
        p = subprocess.run([sys.executable,'-I','-S',str(file)],capture_output=True)
        self.assertEqual(p.returncode,1)
        self.assertEqual(json.loads(p.stdout)['code'],'CONFIRM_IDLE_REQUIRED')

    def test_existing_process(self):
        state={}
        with patch.object(probe,'inventory',return_value=([42],[])),patch.object(probe,'worker') as w:
            probe.trial(Path('absent'),state)
            self.assertEqual(state['code'],'WORD_ALREADY_RUNNING')
            w.assert_not_called()

    def test_real_temp_simulated_word(self):
        def fake(folder,temp):
            with ZipFile(folder/'probe.docx','w') as z:
                z.writestr('word/document.xml','<w:t xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">PaperFit Word desktop probe</w:t>')
            return dict(status='PASS',pages=1,save_reopen='PASS')
        with tempfile.TemporaryDirectory() as root,patch.object(probe,'inventory',return_value=([],[])),patch.object(probe,'worker',side_effect=fake):
            state={}
            probe.trial(Path(root),state)
            self.assertEqual(state['status'],'PASS')
            self.assertEqual(list(Path(root).iterdir()),[])

    def test_wrong_content_blocked(self):
        with tempfile.TemporaryDirectory() as root:
            with ZipFile(Path(root)/'probe.docx','w') as z:
                z.writestr('word/document.xml','<wrong/>')
            with self.assertRaises(ValueError):
                probe.verify(Path(root),dict(save_reopen='PASS',pages=1))

    def test_failed_temp_prevents_worker(self):
        with tempfile.TemporaryDirectory() as root,patch.object(probe,'inventory',return_value=([],[])),patch.object(probe,'worker') as w,patch.object(Path,'open',side_effect=PermissionError('denied')):
            state={}
            with self.assertRaises(PermissionError):
                probe.trial(Path(root),state)
            self.assertEqual(state['temp_step'],'create')
            w.assert_not_called()

    def test_cleanup_contract_for_both_workers(self):
        from paperfit import word_desktop
        for script in (probe.SCRIPT, word_desktop.SCRIPT):
            self.assertNotIn('$app.Quit(0)',script)
            self.assertIn('$app.Quit([ref]$noSave)',script)
            self.assertLess(script.index('if ($remaining -eq 0)'),script.index('$app.Quit('))
            for step in ('document-close','restore-security','count-documents','application-quit'):
                self.assertIn(step,script)
