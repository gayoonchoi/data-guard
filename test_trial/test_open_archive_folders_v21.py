import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import chatgpt_script_bridge as bridge
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as alt

class OpenArchiveFoldersTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.desktop = Path(tmp.name) / 'Desktop'
        self.desktop.mkdir()
        self.scripts = self.desktop / '파이썬 코드'
        self.reports = self.desktop / '보완결과서 집합'
        p = patch.object(bridge, 'desktop_folder', return_value=self.desktop)
        p.start(); self.addCleanup(p.stop)
    def test_script_folder(self):
        self.scripts.mkdir()
        (self.scripts / 'test.py').write_text('pass')
        with patch.object(bridge.sys, 'platform', 'win32'), patch.object(bridge.os, 'startfile', create=True) as start:
            self.assertIn('열었습니다', bridge.open_saved_script_folder())
            start.assert_called_once_with(str(self.scripts))
        self.assertEqual((self.scripts / 'test.py').read_text(), 'pass')
    def test_report_folder(self):
        self.reports.mkdir()
        (self.reports / '보완결과서 초안').mkdir()
        (self.reports / '보완_1차_결과서').mkdir()
        with patch.object(bridge.sys, 'platform', 'win32'), patch.object(bridge.os, 'startfile', create=True) as start:
            self.assertIn('열었습니다', bridge.open_archived_report_folder())
            start.assert_called_once_with(str(self.reports))
    def test_missing_and_invalid(self):
        with patch.object(bridge.sys, 'platform', 'win32'), patch.object(bridge.os, 'startfile', create=True) as start:
            self.assertIn('아직 없습니다', bridge.open_saved_script_folder())
            self.assertIn('아직 없습니다', bridge.open_archived_report_folder())
            self.assertIn('지원하지 않는', bridge._open_desktop_archive_folder('..'))
            start.assert_not_called()
        self.assertFalse(self.scripts.exists()); self.assertFalse(self.reports.exists())
    def test_non_windows_and_errors(self):
        self.scripts.mkdir(); self.reports.mkdir()
        for fn in (bridge.open_saved_script_folder, bridge.open_archived_report_folder):
            with patch.object(bridge.sys, 'platform', 'linux'), patch.object(bridge.os, 'startfile', create=True) as start:
                self.assertIn('직접 여세요', fn()); start.assert_not_called()
            with patch.object(bridge.sys, 'platform', 'win32'), patch.object(bridge.os, 'startfile', create=True, side_effect=OSError('denied')):
                self.assertIn('열기 실패', fn())
        with patch.object(bridge, 'desktop_folder', side_effect=OSError('desktop missing')):
            self.assertIn('열기 실패', bridge.open_saved_script_folder())
    def test_ui_both_versions(self):
        for mod in (ui, alt):
            demo = mod.build_app()
            try:
                cfg = demo.config
                components = {c['id']: c for c in cfg['components']}
                for label, func in [('파이썬 코드 폴더 열기', 'open_saved_script_folder'), ('보완결과서 집합 폴더 열기', 'open_archived_report_folder')]:
                    matches = [c for c in components.values() if c['type'] == 'button' and label in str(c['props'].get('value'))]
                    self.assertEqual(len(matches), 1)
                    dep = next(d for d in cfg['dependencies'] if [matches[0]['id'], 'click'] in [list(t) for t in d['targets']])
                    self.assertEqual(dep['inputs'], [])
                    self.assertEqual(len(dep['outputs']), 1)
                    self.assertEqual(components[dep['outputs'][0]]['type'], 'markdown')
                    self.assertFalse(dep['queue'])
                    self.assertEqual(dep['api_name'], func)
            finally: demo.close()
if __name__ == '__main__': unittest.main()
