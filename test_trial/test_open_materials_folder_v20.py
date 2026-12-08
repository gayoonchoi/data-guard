import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import chatgpt_script_bridge as bridge
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as alt

class OpenMaterialsFolderTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name) / 'project'
        self.root.mkdir()
        self.base = self.root.parent / 'ChatGPT 보완 후 상태'
        self.folder = self.base / '007_20261208_160633_35b3e2'
        self.folder.mkdir(parents=True)
        (self.folder / '업로드_전_보안확인.txt').touch()
        p = patch.object(bridge, 'ROOT', self.root)
        p.start(); self.addCleanup(p.stop)
    def test_open_current_folder(self):
        with patch.object(bridge.sys,'platform','win32'), patch.object(bridge.os,'startfile',create=True) as start:
            self.assertIn('열었습니다',bridge.open_materials_folder(str(self.folder)))
            start.assert_called_once_with(str(self.folder.resolve()))
    def test_empty_missing_or_outside(self):
        with patch.object(bridge.sys,'platform','win32'), patch.object(bridge.os,'startfile',create=True) as start:
            self.assertIn('먼저',bridge.open_materials_folder(''))
            self.assertIn('찾을 수 없습니다',bridge.open_materials_folder(str(self.base/'missing')))
            self.assertIn('만 열 수',bridge.open_materials_folder(str(self.root)))
            self.assertIn('만 열 수',bridge.open_materials_folder(str(self.base)))
            start.assert_not_called()
    def test_incomplete_folder(self):
        (self.folder/'업로드_전_보안확인.txt').unlink()
        with patch.object(bridge.sys,'platform','win32'), patch.object(bridge.os,'startfile',create=True) as start:
            self.assertIn('다시 생성',bridge.open_materials_folder(self.folder))
            start.assert_not_called()
    def test_non_windows_and_open_error(self):
        with patch.object(bridge.sys,'platform','linux'), patch.object(bridge.os,'startfile',create=True) as start:
            self.assertIn('직접 여세요',bridge.open_materials_folder(self.folder))
            start.assert_not_called()
        with patch.object(bridge.sys,'platform','win32'), patch.object(bridge.os,'startfile',create=True,side_effect=OSError('denied')):
            self.assertIn('열기 실패',bridge.open_materials_folder(self.folder))
    def test_both_ui_connections(self):
        for mod in (ui,alt):
            demo=mod.build_app()
            try:
                cfg=demo.config
                components={c['id']:c for c in cfg['components']}
                button=next(c for c in components.values() if c['type']=='button' and '생성된 자료 폴더 열기' in str(c['props'].get('value')))
                dep=next(d for d in cfg['dependencies'] if [button['id'],'click'] in [list(t) for t in d['targets']])
                self.assertEqual(len(dep['inputs']),1)
                self.assertIn('생성된 자료 폴더',components[dep['inputs'][0]]['props']['label'])
                self.assertEqual(components[dep['outputs'][0]]['type'],'markdown')
                zipbutton=next(c for c in components.values() if c['type']=='button' and c['props'].get('value')=='전달용 ZIP 생성')
                zipdep=next(d for d in cfg['dependencies'] if [zipbutton['id'],'click'] in [list(t) for t in d['targets']])
                self.assertEqual(len(zipdep['inputs']),2)
                self.assertEqual(components[zipdep['inputs'][1]]['type'],'checkbox')
            finally: demo.close()
if __name__=='__main__': unittest.main()
