import tempfile
import unittest
from pathlib import Path
import gradio as gr
import chatgpt_script_bridge as bridge
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as alt

class RemoveReviewCSVTests(unittest.TestCase):
    def test_two_existing_excel_inputs(self):
        with tempfile.TemporaryDirectory() as tmp:
            a, b = Path(tmp)/'inspection.xlsx', Path(tmp)/'draft.xlsx'
            a.touch(); b.touch()
            result = bridge.load_current_excel(a,b,matcher_folder=tmp)
            self.assertEqual(len(result),4)
            self.assertEqual(result[0]['value'],str(a))
            self.assertEqual(result[1]['value'],str(b))
            self.assertEqual(result[2],tmp)
            self.assertIn('불러오기 완료',result[3])
            self.assertNotIn('CSV',result[3])
    def test_missing_excel_only(self):
        result = bridge.load_current_excel(None,None)
        self.assertIsNone(result[0]['value'])
        self.assertIsNone(result[1]['value'])
        self.assertIn('검사결과서',result[3])
        self.assertNotIn('CSV',result[3])
    def test_fallback_existing_excel(self):
        with tempfile.TemporaryDirectory() as tmp:
            a,b = Path(tmp)/'inspection.xlsx',Path(tmp)/'draft.xlsx'
            a.touch(); b.touch()
            result=bridge.load_current_excel(Path(tmp)/'missing.xlsx',b,a,Path(tmp)/'missing2.xlsx')
            self.assertEqual(result[0]['value'],str(a))
            self.assertEqual(result[1]['value'],str(b))
    def test_both_full_uis(self):
        for module in (ui,alt):
            with self.subTest(module=module.__name__):
                demo=module.build_app()
                try:
                    config=demo.config
                    components=config['components']
                    self.assertFalse(any('보완 전후 검토 CSV (참고용)' in str(c['props'].get('label','')) for c in components))
                    button=next(c for c in components if c['type']=='button' and c['props'].get('value')=='현재 ③·④ 결과 불러오기')
                    dep=next(d for d in config['dependencies'] if [button['id'],'click'] in [list(t) for t in d['targets']])
                    self.assertEqual(len(dep['inputs']),5)
                    self.assertEqual(len(dep['outputs']),4)
                    outputs=[next(c for c in components if c['id']==i) for i in dep['outputs']]
                    self.assertEqual([c['type'] for c in outputs],['file','file','textbox','markdown'])
                    self.assertTrue(any(c['type']=='button' and '재검증 완료 건만 최종 Excel 반영' in str(c['props'].get('value')) for c in components))
                finally: demo.close()
    def test_standalone_tab(self):
        with gr.Blocks() as demo:
            bridge.build_script_help_tab()
        try:
            button=next(c for c in demo.config['components'] if c['type']=='button' and c['props'].get('value')=='현재 ③·④ 결과 불러오기')
            dep=next(d for d in demo.config['dependencies'] if [button['id'],'click'] in [list(t) for t in d['targets']])
            self.assertEqual(len(dep['outputs']),4)
        finally: demo.close()

if __name__=='__main__': unittest.main()
