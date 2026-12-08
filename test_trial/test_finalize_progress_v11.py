"""Run in project root: python -m unittest test_finalize_progress_v11 -v."""
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as ui_alt
import test_apply_progress_v10 as fixtures
from dataguard_full_dataset import sha256

class FinalProgressTests(unittest.TestCase):
    def run_case(self,mode):
        fixture=fixtures.ApplyProgressTests(); fixture.setUp()
        self.addCleanup(fixture.tearDown)
        report,src,normal=fixture.fixture(mode)
        hashes={p:sha256(p) for p in (report,src,normal)}
        for n,module in enumerate((ui,ui_alt)):
            with patch.object(module,'__file__',str(fixture.root/'fake_ui.py')):
                prepared=module.dg_prepare_approval(str(report),str(fixture.src))
            self.assertTrue(prepared[3],prepared[0])
            dest=fixture.root/f'dest{n}'
            applied=list(module.stream_apply_with_approval(prepared[3],None,'all',str(fixture.src),str(dest),True,str(report)))[-1]
            self.assertTrue(applied[2],applied[1]); verified=applied[2]
            result=list(module.stream_finalize_from_report(str(report),verified,str(dest)))
            self.assertTrue(all(len(r)==3 for r in result)); self.assertIsNone(result[0][2]); self.assertIn('0%',result[0][0]); self.assertIn('100%',result[-1][0],result[-1][1]); self.assertIn('#15803d',result[-1][0]); self.assertTrue(all('aria-valuenow="100"' not in r[0] for r in result[:-1]))
            for stage in (20,40,60,80): self.assertTrue(any(f'aria-valuenow="{stage}"' in r[0] for r in result))
            self.assertTrue(any('보완본 무결성 확인' in r[0] for r in result)); self.assertTrue(any(mode.upper() in r[0] for r in result)); self.assertIn('재검증 완료 1건',result[-1][1]); self.assertTrue(Path(result[-1][2]).is_file())
            wb=openpyxl.load_workbook(result[-1][2]); self.assertIn('재검증 완료',wb['1. 형식 보완 목록'].cell(2,5).value); wb.close()
            self.assertEqual({p:sha256(p) for p in hashes},hashes)
            # Tampering must fail at verification; previous Excel must not be offered as the new result.
            corrected=Path(applied[4])/src.relative_to(fixture.src).with_stem(src.stem+'_1차'); corrected.write_bytes(b'tampered')
            failed=list(module.stream_finalize_from_report(str(report),verified,str(dest)))
            self.assertIn('#b91c1c',failed[-1][0]); self.assertIsNone(failed[-1][2]); self.assertIn('보완본 변경 감지',failed[-1][1]); self.assertTrue(all('aria-valuenow="100"' not in r[0] for r in failed))
    def test_csv(self): self.run_case('csv')
    def test_json(self): self.run_case('json')
    def test_missing(self):
        for module in (ui,ui_alt):
            result=list(module.stream_finalize_from_report(None,None,None))
            self.assertIn('#b91c1c',result[-1][0]); self.assertIsNone(result[-1][2]); self.assertIn('지정하세요',result[-1][1])
    def test_heartbeat_failure(self):
        def fake(*args,**kwargs):
            kwargs['progress'](4,'저장 중'); time.sleep(1.1); raise RuntimeError('저장 실패')
        with patch.object(ui,'dg_finalize_from_report',fake): result=list(ui.stream_finalize_from_report(None,None,None))
        self.assertTrue(any('경과시간 00:01' in r[0] for r in result)); self.assertIn('#b91c1c',result[-1][0]); self.assertIn('저장 실패',result[-1][1]); self.assertIsNone(result[-1][2]); self.assertTrue(all('aria-valuenow="100"' not in r[0] for r in result))
    def test_ui(self):
        for module in (ui,ui_alt):
            app=module.build_app(); cfg=app.get_config_file(); self.assertTrue(any(c.get('props',{}).get('elem_id')=='stage6-final-progress' for c in cfg['components']))
            deps=[d for d in cfg['dependencies'] if 'stream_finalize_from_report' in str(d.get('api_name'))]; self.assertEqual(len(deps),1); self.assertEqual(len(deps[0]['outputs']),3); self.assertEqual(deps[0]['show_progress'],'hidden')
if __name__=='__main__': unittest.main()
