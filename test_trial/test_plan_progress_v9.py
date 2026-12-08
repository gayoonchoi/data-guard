"""Run from DataGuard root: python -m unittest test_plan_progress_v9 -v."""
import json
import re
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as ui_alt
from dataguard_csv_report_editor import make_plan as csv_plan
from dataguard_report_data_editor import make_plan as json_plan

class PlanProgressTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.src = self.root / 'source'
        self.src.mkdir()
    def tearDown(self): self.tmp.cleanup()
    def fixture(self, mode):
        wb = openpyxl.Workbook(); wb.remove(wb.active)
        if mode == 'csv':
            report = self.root / '(007)구문정확성_보완결과서_기후_1차_261208.xlsx'
            src = self.src / '개인' / 'Chestnut.csv'; src.parent.mkdir()
            src.write_text('Age\n100\n', encoding='utf-8')
            ws = wb.create_sheet('1. 검사 구문규칙')
            ws.append(['항목']); ws.append(['설정']); ws.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N'])
            ws = wb.create_sheet('1. 형식 보완 목록')
            data = ['개인/Chestnut/Chestnut_1.json','value 유효범위 오류','Age','검사 당시 오류: 100','"100" → "90" 수정 필요 (미적용)']
        else:
            rule=wb.create_sheet('1. 검사 구문규칙'); rule.append(['항목']); rule.append(['설정']); rule.append(['name',None,None,None,'string','Y','new',None,None,None,None,'N'])
            report = self.root / '(017)구문정확성_보완결과서_터널_1차_261208.xlsx'
            src = self.src / 'a.json'; src.write_text(json.dumps({'name':'old'}),encoding='utf-8')
            ws = wb.create_sheet('1. 형식 보완 목록')
            data = ['a.json','형식 오류','name','검사 당시 오류: old','"old" → "new" 수정 필요 (미적용)']
        ws.append(['파일명','오류 유형','프로퍼티','보완 전','보완 후']); ws.append(data)
        wb.save(report); wb.close()
        return report,src
    def verify(self,mode):
        report,src=self.fixture(mode)
        original=src.read_bytes(); report_bytes=report.read_bytes()
        fn=csv_plan if mode=='csv' else json_plan
        events=[]
        plain=fn(report,self.src,self.root/'plain')
        monitored=fn(report,self.src,self.root/'monitored',progress=lambda n,m:events.append((n,m)))
        self.assertEqual(plain['rows'],monitored['rows']); self.assertEqual(plain['counts'],monitored['counts'])
        self.assertEqual(monitored['counts']['수정 후보'],1)
        self.assertEqual(sorted(n for n,m in events),[n for n,m in events]); self.assertEqual(events[-1][0],4)
        for module in (ui,ui_alt):
            with patch.object(module,'__file__',str(self.root/'fake_ui.py')):
                results=list(module.stream_plan_preparation(str(report),str(self.src)))
            self.assertTrue(all(len(r)==9 for r in results)); self.assertIn('0%',results[0][0]); self.assertIn('100%',results[-1][0]); self.assertIn('#15803d',results[-1][0]); self.assertIsNotNone(results[-1][4]); self.assertFalse(results[-1][6]); self.assertTrue(Path(results[-1][2]).is_file())
            self.assertTrue(all('aria-valuenow="100"' not in r[0] for r in results[:-1]))
        self.assertEqual(src.read_bytes(),original); self.assertEqual(report.read_bytes(),report_bytes)
    def test_csv(self): self.verify('csv')
    def test_json(self): self.verify('json')
    def test_failure(self):
        for module in (ui,ui_alt):
            rows=list(module.stream_plan_preparation(None,'')); self.assertIn('#b91c1c',rows[-1][0]); self.assertNotIn('aria-valuenow="100"',rows[-1][0]); self.assertIsNone(rows[-1][2]); self.assertIsNone(rows[-1][4]); self.assertFalse(rows[-1][6])
            self.assertEqual(len(module.dg_clear_generated_plan()),9); self.assertEqual(module.dg_clear_generated_plan()[-1],'')
    def test_ui(self):
        for module in (ui,ui_alt):
            app=module.build_app(); cfg=app.get_config_file(); self.assertTrue(any(c.get('props',{}).get('elem_id')=='stage5-plan-progress' for c in cfg['components']))
            deps=[d for d in cfg['dependencies'] if 'stream_plan_preparation' in str(d.get('api_name'))]; self.assertEqual(len(deps),1); self.assertEqual(len(deps[0]['outputs']),9)
    def test_heartbeat(self):
        import time
        def fake(*a, **kw):
            kw['progress'](2,'테스트 대조 중'); time.sleep(1.15)
            return ('실패',None,None,None,None,False,None,'')
        with patch.object(ui,'dg_prepare_approval',fake): rows=list(ui.stream_plan_preparation('a','b'))
        self.assertTrue(any('경과시간 00:01' in r[0] for r in rows[:-1]))

if __name__=='__main__': unittest.main()
