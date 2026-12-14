"""Regression of the legacy Windows-length failure, without changing host ACLs."""
import json
from pathlib import Path, PureWindowsPath
import subprocess
import unittest
from unittest.mock import patch

from test_maintenance import m, i


class ShortMaintenancePaths(unittest.TestCase):
    def test_windows_path_budget(self):
        workspace=PureWindowsPath(r"C:\Users\Example\Documents\deepseek-harness\default-workspace")
        state=workspace/'.paperfit'
        legacy=state/('upgrade-'+'a'*32)/('test-'+'b'*32)/'work'
        compact=state/('.v-'+'b'*16)/'w'
        self.assertGreaterEqual(m.path_units(m.probe_file(legacy)),260)
        self.assertLess(m.path_units(m.probe_file(compact)),260)
        self.assertEqual(m.path_units(m.probe_file(legacy))-m.path_units(m.probe_file(compact)),62)

    def test_child_diagnostics_preserved(self):
        stdout=json.dumps({'status':'BLOCKED','code':'MISSING_PATH','phase':'staging','detail':'synthetic missing path'})
        failed=subprocess.CompletedProcess([],1,stdout=stdout,stderr='TOKEN_NOT_REPORTED')
        with patch.object(i.subprocess,'run',return_value=failed):
            with self.assertRaises(i.Blocked) as result:i.run(['paperfit'],{},phase='self-test',timeout=1)
        ctx=result.exception.context
        self.assertEqual(ctx['failure_hint'],'PATH_OR_MISSING_FILE')
        self.assertEqual(ctx['child_diagnostics'],[{'code':'MISSING_PATH','phase':'staging','detail':'synthetic missing path'}])
        self.assertNotIn('TOKEN_NOT_REPORTED',json.dumps(ctx))

