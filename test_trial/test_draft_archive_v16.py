"""Stage 3 archive integration tests with synthetic Excel generator output."""
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import openpyxl
import chatgpt_script_bridge as bridge
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as ui_alt

class DraftArchiveTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        p = patch.object(bridge, 'desktop_folder', return_value=self.root / 'Desktop')
        p.start(); self.addCleanup(p.stop)
        self.folder = self.root / 'Desktop' / '보완결과서 집합'
        self.draft = self.root / '(007)보완결과서_기후_1차.xlsx'
        self.write_book('draft')

    def write_book(self, value):
        w = openpyxl.Workbook(); w.active['A1'] = value
        w.save(self.draft); w.close()

    def test_archive_separation_and_duplicate(self):
        a = bridge.archive_completed_report(self.draft, draft=True)
        self.assertEqual(a.parent, self.folder / '보완결과서 초안')
        self.assertEqual(a.name, self.draft.name)
        self.assertEqual(a.read_bytes(), self.draft.read_bytes())
        self.assertEqual(bridge.archive_completed_report(self.draft, draft=True), a)
        self.assertEqual(bridge.archive_completed_report(self.draft).parent, self.folder)
        self.assertEqual(bridge.archive_completed_report(self.draft, final=True).parent, self.folder/'보완_1차_결과서')
        original = a.read_bytes()
        self.write_book('changed')
        b = bridge.archive_completed_report(self.draft, draft=True)
        self.assertEqual(b.name, self.draft.stem+' (2).xlsx')
        self.assertEqual(a.read_bytes(), original)
        self.assertEqual(b.read_bytes(), self.draft.read_bytes())
        with self.assertRaises(ValueError):
            bridge.archive_completed_report(self.draft, draft=True, final=True)

    def run_ui(self, module, error=None):
        def generate_report(inspection_file, round_no, progress=None):
            if progress: progress(4, '원본 구문규칙 시트 복원 중')
            if error: raise error
            if progress: progress(5, '생성기 완료')
            return dict(path=str(self.draft), project_id='007', groups=5, issues=3, generator_version='fixture')
        spec = SimpleNamespace(loader=SimpleNamespace(exec_module=lambda _: None))
        fake = SimpleNamespace(generate_report=generate_report)
        with patch.object(module.importlib.util, 'spec_from_file_location', return_value=spec), patch.object(module.importlib.util, 'module_from_spec', return_value=fake):
            return list(module.stream_report('inspection.xlsx', 1))

    def test_both_ui_success(self):
        for module in (ui, ui_alt):
            result = self.run_ui(module)
            self.assertTrue(all('aria-valuenow="100"' not in r[0] for r in result[:-1]))
            html, status, path = result[-1]
            self.assertIn('aria-valuenow="100"', html)
            self.assertIn('자동 보관 완료', status)
            self.assertIn(str(self.folder/'보완결과서 초안'/self.draft.name), status)
            self.assertEqual(path, str(self.draft))

    def test_archive_failure_preserves_stage4_input(self):
        for module in (ui, ui_alt):
            with patch.object(bridge, 'archive_completed_report', side_effect=PermissionError('denied')):
                result = self.run_ui(module)
            html, status, path = result[-1]
            self.assertNotIn('aria-valuenow="100"', html)
            self.assertIn('#b91c1c', html)
            self.assertIn('자동 보관 실패', status)
            self.assertEqual(path, str(self.draft))
            self.assertTrue(Path(path).is_file())

    def test_failed_generation_no_archive(self):
        for module in (ui, ui_alt):
            with patch.object(bridge, 'archive_completed_report') as archive:
                result = self.run_ui(module, ValueError('generation failed'))[-1]
            archive.assert_not_called()
            self.assertIsNone(result[2]); self.assertIn('생성 실패', result[1])

    def test_partial_copy_cleanup(self):
        def interrupted(src, dst, **kwargs):
            dst.write(b'partial'); raise OSError('interrupted')
        with patch.object(bridge.shutil, 'copyfileobj', side_effect=interrupted):
            with self.assertRaises(OSError): bridge.archive_completed_report(self.draft, draft=True)
        self.assertEqual(list((self.folder/'보완결과서 초안').iterdir()), [])
        self.assertTrue(self.draft.is_file())

if __name__ == '__main__': unittest.main()
