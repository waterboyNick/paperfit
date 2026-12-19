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

    def seed_desktop(self):
        import json
        def create(runtime,ws,wheels):
            py=runtime/('Scripts/python.exe' if agent.os.name=='nt' else 'bin/python')
            py.parent.mkdir()
            py.touch()
            (runtime/'binding.json').write_text(json.dumps({'workspace':str(ws)}),encoding='utf8')
            return [str(py),'-I','-X','utf8','-m','paperfit.desktop']
        listing={'templates':[],'default':None}
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',return_value=listing),patch.object(agent,'run'):
            agent.setup(self.ws)
        receipt=self.dest/'install.json'
        info=json.loads(receipt.read_text(encoding='utf8'))
        del info['builtin_reformat']
        receipt.write_text(json.dumps(info),encoding='utf8')
        return create,listing,receipt

    def test_same_version_refresh_is_explicit_and_preserves_backup(self):
        create,listing,receipt=self.seed_desktop()
        before=receipt.read_bytes()
        with self.assertRaisesRegex(ValueError,'升级'):
            agent.setup(self.ws)
        self.assertEqual(before,receipt.read_bytes())
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',return_value=listing),patch.object(agent,'run'):
            result=agent.setup(self.ws,upgrade=True)
            self.assertEqual(result['action'],'UPGRADED')
            self.assertIn('reformat OLD.docx --builtin',(self.dest/'SKILL.md').read_text(encoding='utf8'))
            self.assertEqual((self.ws/'.paperfit'/result['transaction']/'previous/install.json').read_bytes(),before)
            self.assertEqual(agent.setup(self.ws,upgrade=True)['action'],'REUSED')

    def test_failed_refresh_keeps_installed_copy(self):
        create,_,receipt=self.seed_desktop()
        original=receipt.read_bytes()
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',side_effect=ValueError('failed')):
            with self.assertRaisesRegex(ValueError,'failed'):
                agent.setup(self.ws,upgrade=True)
        self.assertEqual(receipt.read_bytes(),original)
