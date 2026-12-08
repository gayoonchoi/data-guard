import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import chatgpt_script_bridge as bridge
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as alt

class OpenFinalFolderTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.desktop = Path(tmp.name) / 'Desktop'
        self.folder = self.desktop / '보완결과서 집합' / '보완_1차_결과서'
        p = patch.object(bridge, 'desktop_folder', return_value=self.desktop)
        p.start(); self.addCleanup(p.stop)

    def test_windows_open_exact_directory(self):
        self.folder.mkdir(parents=True)
        for module in (ui, alt):
            with patch.object(module.sys, 'platform', 'win32'), patch.object(module.os, 'startfile', create=True) as start:
                self.assertIn('폴더를 열었습니다', module.dg_open_final_report_folder())
                start.assert_called_once_with(str(self.folder))

    def test_missing_folder_does_not_open_or_create(self):
        for module in (ui, alt):
            with patch.object(module.sys, 'platform', 'win32'), patch.object(module.os, 'startfile', create=True) as start:
                self.assertIn('아직 없습니다', module.dg_open_final_report_folder())
                start.assert_not_called()
                self.assertFalse(self.folder.exists())

    def test_non_windows(self):
        self.folder.mkdir(parents=True)
        for module in (ui, alt):
            with patch.object(module.sys, 'platform', 'linux'), patch.object(module.os, 'startfile', create=True) as start:
                self.assertIn(str(self.folder), module.dg_open_final_report_folder())
                start.assert_not_called()

    def test_open_failure(self):
        self.folder.mkdir(parents=True)
        for module in (ui, alt):
            with patch.object(module.sys, 'platform', 'win32'), patch.object(module.os, 'startfile', create=True, side_effect=OSError('denied')):
                self.assertIn('폴더 열기 실패', module.dg_open_final_report_folder())

    def test_ui_button_connection(self):
        for module in (ui, alt):
            demo = module.build_app()
            config = demo.config
            buttons = [c for c in config['components'] if c['type']=='button' and '최종 보완결과서 폴더 열기' in str(c['props'].get('value'))]
            self.assertEqual(len(buttons),1)
            target = buttons[0]['id']
            self.assertTrue(any([target,'click'] in [list(t) for t in d['targets']] and not d['inputs'] for d in config['dependencies']))
            demo.close()

if __name__ == '__main__': unittest.main()
