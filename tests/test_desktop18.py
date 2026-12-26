import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
from paperfit import desktop


class DesktopChecks(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.base=Path(t.name).resolve()
        self.ws=self.base/'workspace'
        for name in ('home','work','cache'):
            (self.ws/'.paperfit'/name).mkdir(parents=True)
        self.root=self.base/'runtime'
        self.root.mkdir()
        (self.root/'binding.json').write_text(json.dumps(dict(workspace=str(self.ws))))

    def invoke(self,rid):
        from types import SimpleNamespace
        with patch.object(sys,'prefix',str(self.root)),patch.object(sys,'argv',['entry','desktop-check']),patch.object(desktop,'integrity',return_value=rid),patch.dict(os.environ),patch('paperfit.word_desktop._worker_env') as temp:
            with patch.object(sys,'flags',SimpleNamespace(isolated=1)):
                code=desktop.main()
            return code,temp.call_count

    def test_standard_and_restricted(self):
        self.assertEqual(self.invoke(8192),(0,1))
        self.assertEqual(self.invoke(4096),(1,0))
        self.assertEqual(self.invoke(12288),(1,0))

    def test_desktop_status_reports_deferred_without_starting_word(self):
        from types import SimpleNamespace
        with patch.object(sys,'prefix',str(self.root)),patch.object(sys,'argv',['entry','desktop-status']),patch.object(desktop,'integrity',return_value=4096),patch.dict(os.environ):
            with patch.object(sys,'flags',SimpleNamespace(isolated=1)):
                with patch('builtins.print') as emit:
                    code=desktop.main()
        self.assertEqual(code,0)
        payload=json.loads(emit.call_args.args[0])
        self.assertEqual(payload['status'],'DEFERRED')
        self.assertEqual(payload['code'],'NORMAL_USER_SESSION_REQUIRED')
        self.assertFalse(payload['required'])

    def test_workspace_runtime_rejected(self):
        self.root=self.root.rename(self.ws/'runtime')
        with self.assertRaisesRegex(ValueError,'binding'):
            self.invoke(8192)

    def test_missing_workspace_data(self):
        (self.ws/'.paperfit/home').rmdir()
        with self.assertRaises(FileNotFoundError):
            self.invoke(8192)
