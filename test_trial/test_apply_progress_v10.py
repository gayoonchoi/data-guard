"""Run in project root: python -m unittest test_apply_progress_v10 -v."""
import csv
import json
import tempfile
import time
import unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as ui_alt
from dataguard_full_dataset import verify_run, sha256

class ApplyProgressTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(); self.root=Path(self.tmp.name)
        self.src=self.root/'source'; self.src.mkdir()
    def tearDown(self): self.tmp.cleanup()
    def fixture(self, mode):
        wb=openpyxl.Workbook(); wb.remove(wb.active)
        if mode=='csv':
            report=self.root/'(007)구문정확성_보완결과서_기후_1차_261208.xlsx'
            src=self.src/'개인'/'Chestnut.csv'; src.parent.mkdir()
            src.write_text('Age\n100\n',encoding='utf-8')
            normal=src.parent/'Normal.csv'; normal.write_text('Age\n55\n',encoding='utf-8')
            ws=wb.create_sheet('1. 검사 구문규칙'); ws.append(['항목']); ws.append(['설정']); ws.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N'])
            data=['개인/Chestnut/Chestnut_1.json','value 유효범위 오류','Age','검사 당시 오류: 100','"100" → "90" 수정 필요 (미적용)']
        else:
            rule=wb.create_sheet('1. 검사 구문규칙'); rule.append(['항목']); rule.append(['설정']); rule.append(['name',None,None,None,'string','Y','new',None,None,None,None,'N'])
            report=self.root/'(017)구문정확성_보완결과서_터널_1차_261208.xlsx'
            src=self.src/'a.json'; src.write_text(json.dumps({'name':'old'}),encoding='utf-8')
            normal=self.src/'normal.json'; normal.write_text(json.dumps({'name':'normal'}),encoding='utf-8')
            data=['a.json','형식 오류','name','검사 당시 오류: old','"old" → "new" 수정 필요 (미적용)']
        ws=wb.create_sheet('1. 형식 보완 목록'); ws.append(['파일명','오류 유형','프로퍼티','보완 전','보완 후']); ws.append(data); wb.save(report); wb.close()
        return report,src,normal
    def run_case(self, mode):
        report,src,normal=self.fixture(mode)
        hashes={p:sha256(p) for p in (report,src,normal)}
        for n,module in enumerate((ui,ui_alt)):
            with patch.object(module,'__file__',str(self.root/'fake_ui.py')):
                prepared=module.dg_prepare_approval(str(report),str(self.src))
            self.assertTrue(prepared[3],prepared[0])
            destination=self.root/f'dest{n}'
            results=list(module.stream_apply_with_approval(prepared[3],None,'all',str(self.src),str(destination),True,str(report)))
            self.assertTrue(all(len(r)==7 for r in results)); self.assertIn('0%',results[0][0]); self.assertIn('100%',results[-1][0],results[-1][1]); self.assertIn('#15803d',results[-1][0]); self.assertFalse(results[-1][6]); self.assertIsNone(results[0][3]); self.assertTrue(all('aria-valuenow="100"' not in r[0] for r in results[:-1]))
            for stage in (20,40,60,80): self.assertTrue(any(f'aria-valuenow="{stage}"' in r[0] for r in results))
            self.assertTrue(any('전체 보완 데이터셋 구성 중' in r[0] for r in results)); self.assertTrue(any('원본 무결성 재검증 중' in r[0] for r in results)); self.assertTrue(any(('CSV' if mode=='csv' else 'JSON') in r[0] and 'aria-valuenow="40"' in r[0] for r in results))
            final=results[-1]; verify_run(report,final[2]); out=Path(final[4]); mod=out/src.relative_to(self.src).with_stem(src.stem+'_1차'); copy=out/normal.relative_to(self.src).with_stem(normal.stem+'_1차')
            self.assertTrue(mod.exists()); self.assertEqual(normal.read_bytes(),copy.read_bytes()); self.assertEqual(len(list(out.rglob('*'+src.suffix))),2)
            if mode=='csv':
                with mod.open(encoding='utf-8-sig',newline='') as f: self.assertEqual(list(csv.reader(f)),[['Age'],['90']])
            else: self.assertEqual(json.loads(mod.read_text()),{'name':'new'})
            self.assertEqual({p:sha256(p) for p in hashes},hashes)
    def test_csv(self): self.run_case('csv')
    def test_json(self): self.run_case('json')
    def test_no_approval(self):
        for module in (ui,ui_alt):
            results=list(module.stream_apply_with_approval(None,None,'all','a','b',False,'c'))
            self.assertIn('#b91c1c',results[-1][0]); self.assertNotIn('aria-valuenow="100"',results[-1][0]); self.assertIsNone(results[-1][3]); self.assertFalse(results[-1][6]); self.assertIn('승인 체크박스',results[-1][1])
    def test_heartbeat_and_failure(self):
        def fake(*args,**kw):
            kw['progress'](3,'복사 중'); time.sleep(1.15); raise RuntimeError('테스트 중단')
        with patch.object(ui,'dg_apply_with_approval',fake): results=list(ui.stream_apply_with_approval(None,None,'all','a','b',True,'c'))
        self.assertTrue(any('경과시간 00:01' in r[0] for r in results)); self.assertIn('#b91c1c',results[-1][0]); self.assertNotIn('aria-valuenow="100"',results[-1][0]); self.assertIn('테스트 중단',results[-1][1])
    def test_ui(self):
        for module in (ui,ui_alt):
            app=module.build_app(); cfg=app.get_config_file(); self.assertTrue(any(c.get('props',{}).get('elem_id')=='stage5-apply-progress' for c in cfg['components']))
            deps=[d for d in cfg['dependencies'] if 'stream_apply_with_approval' in str(d.get('api_name'))]; self.assertEqual(len(deps),1); self.assertEqual(len(deps[0]['outputs']),7); self.assertEqual(deps[0]['show_progress'],'hidden')
if __name__=='__main__': unittest.main()
