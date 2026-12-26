import importlib.util
import json
from pathlib import Path
import tempfile
import unittest

spec = importlib.util.spec_from_file_location(
    'paperfit_harness_smoke', Path(__file__).resolve().parents[1] / 'scripts' / 'harness_smoke.py')
smoke = importlib.util.module_from_spec(spec)
spec.loader.exec_module(smoke)


class HarnessDiscovery(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)

    def make_skill(self, rel):
        skill = self.root / rel
        skill.mkdir(parents=True)
        (skill / 'SKILL.md').write_text('```json\n["python", "launch.py"]\n```', encoding='utf8')
        (skill / 'launch.py').write_text('', encoding='utf8')
        (skill / 'install.json').write_text(json.dumps({}), encoding='utf8')

    def test_default_is_managed_dsh_only(self):
        self.make_skill(smoke.SIDECAR_MARKER)
        with self.assertRaisesRegex(RuntimeError, 'INSTALLED_SKILL_NOT_FOUND'):
            smoke.locate_skill(self.root)

    def test_sidecar_requires_explicit_flag(self):
        self.make_skill(smoke.SIDECAR_MARKER)
        self.assertEqual(smoke.locate_skill(self.root, sidecar=True),
                         self.root / smoke.SIDECAR_MARKER)

    def test_managed_skill_is_default(self):
        self.make_skill(smoke.MANAGED_MARKER)
        self.assertEqual(smoke.locate_skill(self.root),
                         self.root / smoke.MANAGED_MARKER)


if __name__ == '__main__':
    unittest.main()
