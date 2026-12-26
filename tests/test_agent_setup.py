import importlib.util
import json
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
            instructions=(self.dest/'SKILL.md').read_text(encoding='utf8')
            self.assertIn("--diagnose --decisions",instructions)
            self.assertIn("layout 已排版.docx --case",instructions)
            self.assertIn("--candidate",instructions)
            self.assertIn("review_id",instructions)
            self.assertIn('format 稿件.docx',instructions)
            self.assertIn('format 稿件.docx --reference 模板.docx --rules 复核.json',instructions)
            self.assertEqual(result['desktop_word'],'NOT_RUN')
            self.assertEqual(result['desktop_check'],'NOT_RUN')
            self.assertEqual((self.ws/'.paperfit'/result['transaction']/'previous/install.json').read_bytes(),before)
            self.assertEqual(agent.setup(self.ws,upgrade=True)['action'],'REUSED')

    def test_upgrade_ignores_package_builtins_when_checking_user_templates(self):
        create,_,receipt=self.seed_desktop()
        home=self.ws/'.paperfit/home'
        (home/'templates').mkdir()
        (home/'templates'/'campus.json').write_text('{}',encoding='utf8')
        (home/'settings.json').write_text(json.dumps({'default_template':'campus'}),encoding='utf8')
        listing={'templates':[
            {'name':'中文课程报告','status':'BUILTIN','source':'package'},
            {'name':'中文学术论文','status':'BUILTIN','source':'package'},
            {'name':'campus','status':'EXTRACTED_REVIEW_REQUIRED','source':'user'},
        ],'default':'campus'}
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',return_value=listing),patch.object(agent,'run'):
            result=agent.setup(self.ws,upgrade=True)
        self.assertEqual(result['action'],'UPGRADED')
        self.assertTrue((self.dest/'launch.py').is_file())
        cfg=json.loads((self.dest/'install.json').read_text(encoding='utf8'))
        self.assertEqual(cfg['argv'],[cfg['python'],str(self.dest/'launch.py')])

    def test_failed_refresh_keeps_installed_copy(self):
        create,_,receipt=self.seed_desktop()
        original=receipt.read_bytes()
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',side_effect=ValueError('failed')):
            with self.assertRaisesRegex(ValueError,'failed'):
                agent.setup(self.ws,upgrade=True)
        self.assertEqual(receipt.read_bytes(),original)

    def test_previous_builtin_installs_upgrade_once_for_this_source(self):
        create,listing,receipt=self.seed_desktop()
        old=json.loads(receipt.read_text(encoding='utf8'))
        old['builtin_reformat']=True
        del old['source_id']
        receipt.write_text(json.dumps(old),encoding='utf8')
        with patch.object(agent,'create',side_effect=create) as created,patch.object(agent,'verify',return_value=listing),patch.object(agent,'run'):
            with self.assertRaisesRegex(ValueError,'升级'):
                agent.setup(self.ws)
            self.assertEqual(created.call_count,0)
            self.assertEqual(agent.setup(self.ws,upgrade=True)['action'],'UPGRADED')
            self.assertEqual(agent.setup(self.ws,upgrade=True)['action'],'REUSED')
            self.assertEqual(created.call_count,1)
            with patch.object(agent,'source_id',return_value='a'*64):
                self.assertEqual(agent.setup(self.ws,upgrade=True)['action'],'UPGRADED')
                self.assertEqual(agent.setup(self.ws,upgrade=True)['action'],'REUSED')
            self.assertEqual(created.call_count,2)

    def test_corrupt_trial_discards_copy_without_touching_original(self):
        create,listing,receipt=self.seed_desktop()
        old=receipt.read_bytes()
        home=self.ws/'.paperfit/home'
        (home/'settings.json').write_bytes(b'{}')
        def corrupt(prefix,dirs,check_default=False):
            self.assertTrue(check_default)
            self.assertNotEqual(home,dirs['home'])
            (dirs['home']/'settings.json').write_bytes(b'changed')
            return listing
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',side_effect=corrupt):
            with self.assertRaisesRegex(ValueError,'changed'):
                agent.setup(self.ws,upgrade=True)
        self.assertEqual((home/'settings.json').read_bytes(),b'{}')
        self.assertEqual(receipt.read_bytes(),old)

    def test_failed_post_switch_check_rolls_back_registration(self):
        create,listing,_=self.seed_desktop()
        old=agent.m.tree_hashes(self.dest)
        original=agent.existing
        def validate(dest,ws,runtimes):
            if dest==self.dest and agent.m.tree_hashes(dest)!=old:
                raise ValueError('invalid candidate')
            return original(dest,ws,runtimes)
        with patch.object(agent,'create',side_effect=create),patch.object(agent,'verify',return_value=listing),patch.object(agent,'existing',side_effect=validate):
            with self.assertRaisesRegex(ValueError,'invalid candidate'):
                agent.setup(self.ws,upgrade=True)
        self.assertEqual(agent.m.tree_hashes(self.dest),old)

    def test_actual_default_build_accepts_report_and_thesis_profiles(self):
        from paperfit import cli,templates,thesis_plan
        from test_thesis_plan import PlannedThesis
        from test_thesis_structure import StructureV2
        from test_cover_and_word import CoverRegression
        for fixture in (PlannedThesis,StructureV2,CoverRegression):
            with self.subTest(fixture=fixture.__name__):
                case=fixture()
                self.addCleanup(case.doCleanups)
                case.setUp()
                thesis_plan.learn(case.ref,'base','planned',case.review,case.home)
                with tempfile.TemporaryDirectory() as td:
                    for name in ('base','planned'):
                        templates.set_default(name,case.home)
                        before=agent.m.tree_hashes(case.home)
                        src=Path(td)/(name+'.json')
                        src.write_text(json.dumps(dict(title='测试稿件',blocks=[
                            dict(type='heading',level=1,text='研究背景'),
                            dict(type='paragraph',content='测试正文。')])),encoding='utf8')
                        agent.default_sample(src,case.home,name)
                        out=src.with_suffix('.docx')
                        result=cli.build_document(src,out,root=case.home)
                        self.assertEqual(result['template'],name)
                        self.assertEqual(cli.audit_document(out)['status'],'PASS')
                        if name=='planned':
                            self.assertEqual(result['thesis']['plan_audit']['status'],'PASS')
                        self.assertEqual(before,agent.m.tree_hashes(case.home))
