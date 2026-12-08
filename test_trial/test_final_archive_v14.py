"""Run with python -m unittest test_final_archive_v14 -v."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import chatgpt_script_bridge as bridge
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as ui_alt
from dataguard_full_dataset import sha256

class ArchiveTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        p = patch.object(bridge, 'desktop_folder', return_value=self.root / 'Desktop')
        p.start(); self.addCleanup(p.stop)
        self.folder = self.root / 'Desktop' / '보완결과서 집합' / '보완_1차_결과서'

    def test_separate_and_duplicates(self):
        source = self.root / '보완결과서.xlsx'; source.write_bytes(b'fixture')
        stage4 = bridge.archive_completed_report(source)
        stage6 = bridge.archive_completed_report(source, final=True)
        self.assertEqual(stage4.parent, self.folder.parent)
        self.assertEqual(stage6.parent, self.folder)
        self.assertEqual(stage6.name, source.name)
        self.assertEqual(sha256(source), sha256(stage6))
        self.assertEqual(bridge.archive_completed_report(source, final=True), stage6)
        source.write_bytes(b'changed')
        second = bridge.archive_completed_report(source, final=True)
        self.assertEqual(second.name, '보완결과서 (2).xlsx')
        self.assertEqual(stage6.read_bytes(), b'fixture')
        self.assertEqual(second.read_bytes(), b'changed')

    def test_partial_copy_cleanup(self):
        source = self.root / 'report.xlsx'; source.write_bytes(b'fixture')
        def interrupted(src, dst, **kwargs):
            dst.write(b'partial'); raise OSError('copy interrupted')
        with patch.object(bridge.shutil, 'copyfileobj', side_effect=interrupted):
            with self.assertRaisesRegex(OSError, 'copy interrupted'):
                bridge.archive_completed_report(source, final=True)
        self.assertEqual(list(self.folder.iterdir()), [])
        self.assertEqual(source.read_bytes(), b'fixture')

    def test_ui_archive(self):
        source = self.root / '(007)최종.xlsx'; source.write_bytes(b'fixture')
        for module in (ui,ui_alt):
            with patch('csv_row_mapping.resolve_mode',return_value='csv_row'), patch('dataguard_report_data_editor._project_id',return_value='007'), patch('dataguard_full_dataset.verify_run',return_value=self.root), patch('dataguard_csv_report_editor.finalize_excel',return_value={'path':str(source),'completed':3}):
                result = list(module.stream_finalize_from_report(str(source),'verified.csv',str(self.root)))[-1]
                self.assertIn('100%',result[0]); self.assertIn('자동 보관 완료',result[1]); self.assertIn('재검증 완료 3건',result[1]); self.assertEqual(sha256(result[2]),sha256(self.folder/source.name))
                with patch.object(bridge,'archive_completed_report',side_effect=PermissionError('Desktop denied')):
                    failure = list(module.stream_finalize_from_report(str(source),'verified.csv',str(self.root)))[-1]
                self.assertIn('#b91c1c',failure[0]); self.assertNotIn('aria-valuenow="100"',failure[0]); self.assertIn('자동 보관 실패',failure[1]); self.assertTrue(Path(failure[2]).is_file())

    def test_invalid_input_no_archive(self):
        for module in (ui,ui_alt):
            result = list(module.stream_finalize_from_report(None,None,None))[-1]
            self.assertIsNone(result[2]); self.assertFalse(self.folder.exists())

if __name__ == '__main__': unittest.main()
