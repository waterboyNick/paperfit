"""Filesystem and installer policy regressions; no network or real host writes."""
import argparse
import importlib.util
import json
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

spec=importlib.util.spec_from_file_location('paperfit_install',Path(__file__).resolve().parents[1]/'scripts/install.py')
installer=importlib.util.module_from_spec(spec);spec.loader.exec_module(installer)


class Installer(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name).resolve()/'工作区 test';self.root.mkdir()
        self.skills=self.root/'.agents'/'skills';self.skills.mkdir(parents=True)
        self.dest=self.skills/'paperfit'
        self.args=argparse.Namespace(workspace=str(self.root),skill_root=str(self.skills),adopt_python=sys.executable,wheelhouse=None,math=False)

    def test_register_and_reuse_preserves_template(self):
        with patch.object(installer,'probe') as probe:
            first=installer.setup(self.args)
            home=self.root/'.paperfit'/'home';sentinel=home/'template.json';sentinel.write_text('template')
            receipt=(self.dest/'install.json').read_bytes()
            second=installer.setup(self.args)
        self.assertEqual(first['action'],'REGISTERED');self.assertEqual(first['skill_discovery'],'NOT_RUN')
        self.assertEqual(second['action'],'REUSED');self.assertEqual(probe.call_count,2)
        self.assertEqual((self.dest/'install.json').read_bytes(),receipt);self.assertEqual(sentinel.read_text(),'template')
        skill=(self.dest/'SKILL.md').read_text(encoding='utf-8')
        start=skill.index('```json')+len('```json')
        end=skill.index('\n```',start)
        vector=json.loads(skill[start:end].strip())
        self.assertEqual(Path(vector[1]),self.dest/'launch.py')
        self.assertIn('template thesis-plan-inspect',skill)
        self.assertIn('paperfit-thesis-plan/2',skill)
        self.assertIn('paperfit.desktop',installer.LAUNCHER)

    def test_unmanaged_collision_never_modified(self):
        self.dest.mkdir();p=self.dest/'SKILL.md';p.write_text('original')
        with self.assertRaises(installer.Blocked) as e:installer.setup(self.args)
        self.assertEqual(e.exception.code,'SKILL_COLLISION');self.assertEqual(p.read_text(),'original')
        self.assertFalse((self.root/'.paperfit').exists())

    def test_adopted_reuse_requires_explicit_interpreter(self):
        with patch.object(installer,'probe'):
            installer.setup(self.args);self.args.adopt_python=None
            with self.assertRaises(installer.Blocked) as e:installer.setup(self.args)
        self.assertEqual(e.exception.code,'ADOPTION_CONFIRMATION_REQUIRED')

    def test_changed_managed_file_rejected(self):
        with patch.object(installer,'probe'):
            installer.setup(self.args);p=self.dest/'launch.py';p.write_text('modified')
            with self.assertRaises(installer.Blocked) as e:installer.setup(self.args)
        self.assertEqual(e.exception.code,'SKILL_COLLISION');self.assertEqual(p.read_text(),'modified')

    def test_probe_failure_never_registers(self):
        with patch.object(installer,'probe',side_effect=installer.Blocked('STEP_FAILED','probe')):
            with self.assertRaises(installer.Blocked):installer.setup(self.args)
        self.assertFalse(self.dest.exists());self.assertFalse(list(self.skills.glob('.paperfit-stage-*')))

    def test_failed_pip_removes_only_owned_runtime(self):
        self.args.adopt_python=None;wheelhouse=self.root/'wheelhouse';wheelhouse.mkdir();self.args.wheelhouse=str(wheelhouse)
        original=self.root/'original';original.write_text('keep')
        phases=[]
        def runner(args,env,*,phase,timeout):
            phases.append(phase)
            if phase=='venv':Path(args[-1]).mkdir();return ''
            self.assertIn('--no-index',args);self.assertIn('--find-links',args)
            raise installer.Blocked('STEP_FAILED','pip')
        with patch.object(installer,'run',side_effect=runner):
            with self.assertRaises(installer.Blocked):installer.setup(self.args)
        self.assertEqual(phases,['venv','pip_install']);self.assertFalse(self.dest.exists())
        self.assertFalse(list((self.root/'.paperfit').glob('runtime-*')));self.assertEqual(original.read_text(),'keep')

if __name__=='__main__':unittest.main()
