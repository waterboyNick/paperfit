import importlib.util
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

spec=importlib.util.spec_from_file_location('agent_setup',Path(__file__).resolve().parents[1]/'scripts'/'agent_setup.py')
agent=importlib.util.module_from_spec(spec)
spec.loader.exec_module(agent)


class Onboarding(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        root=Path(tmp.name).resolve()
        self.ws=root/'新 项目'
        self.ws.mkdir()
        self.app=root/'app'
        self.app.mkdir()
        self.dest=self.ws/'.dsh/skills/paperfit'
        self.patch_store()

    def patch_store(self):
        p=patch.object(agent,'user_store',return_value=self.app)
        p.start()
        self.addCleanup(p.stop)

    def test_preserve_unmanaged(self):
        self.dest.mkdir(parents=True)
        f=self.dest/'SKILL.md'
        f.write_bytes(b'custom')
        with self.assertRaisesRegex(ValueError,'protected'):
            agent.setup(self.ws)
        self.assertEqual(f.read_bytes(),b'custom')

    def test_failed_install_unregistered(self):
        with patch.object(agent,'create',side_effect=ValueError('failed')):
            with self.assertRaisesRegex(ValueError,'failed'):
                agent.setup(self.ws)
        self.assertFalse(self.dest.exists())
        self.assertFalse((self.ws/'.paperfit/.maintenance-lock').exists())
        self.assertEqual(list((self.app/'runtimes').iterdir()),[])

    def test_no_workspace_interpreter(self):
        with self.assertRaisesRegex(ValueError,'separate'):
            agent.setup(self.app)
