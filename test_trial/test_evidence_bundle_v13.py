import unittest
from pathlib import Path
from unittest.mock import patch
import test_residual_v12 as fixtures
import dataguard_gradio_ui_v3 as ui
import dataguard_gradio_ui_v3_1 as ui_alt
import dataguard_csv_report_editor as editor
from dataguard_full_dataset import verify_bundle, verify_run, MANIFEST_NAME, INVENTORY_NAME, sha256

class BundleTests(unittest.TestCase):
    def setUp(self):
        fixture=fixtures.ResidualTests(); fixture.setUp(); self.addCleanup(fixture.doCleanups)
        self.f=fixture; fixture.workbook(include_missing=False)
        self.plan=editor.make_plan(fixture.report,fixture.source,fixture.root/'plans')['path']
    def run_apply(self, dest):
        return editor.apply_complete_dataset(self.plan,self.f.source,self.f.root/dest,True,report_file=self.f.report)
    def test_no_mutations_complete_bundle(self):
        before=sha256(self.f.csv); result=self.run_apply('out')
        folder, manifest=verify_bundle(self.f.report,result['csv'])
        self.assertEqual(folder,Path(result['manifest']).parent)
        self.assertEqual(manifest['counts']['실제 수정 파일'],0)
        self.assertEqual(manifest['counts'][editor.EXISTING],3)
        self.assertEqual(manifest['counts']['수정 보류'],1)
        for name in (MANIFEST_NAME,INVENTORY_NAME,'승인된_수정계획.csv','수정승인이력.json'):
            self.assertTrue((folder/name).is_file())
        final=editor.finalize_excel(self.f.report,result['csv'],verify_run(self.f.report,result['csv']))
        self.assertEqual(final['completed'],3)
        self.assertEqual(sha256(self.f.csv),before)
    def test_missing_manifest_blocks_stage5_and6(self):
        result=self.run_apply('out'); Path(result['manifest']).unlink()
        for module in (ui,ui_alt):
            with patch.object(editor,'apply_complete_dataset',return_value=result):
                applied=module.dg_apply_report_plan(self.plan,str(self.f.source),str(self.f.root/'out'),True,str(self.f.report))
            self.assertIsNone(applied[2]); self.assertIn('검증요약.json 누락',applied[0]); self.assertNotIn('생성 완료',applied[0])
            imported=module.dg_import_final_evidence(None,str(self.f.report),result['csv'])
            self.assertIsNone(imported[1]['value']); self.assertIn('검증기록 누락',imported[2])
            final=module.dg_finalize_from_report(str(self.f.report),result['csv'],None)
            self.assertIsNone(final[1]); self.assertIn('검증요약.json 누락',final[0])
    def test_inventory_missing(self):
        result=self.run_apply('out'); Path(result['manifest']).with_name(INVENTORY_NAME).unlink()
        with self.assertRaisesRegex(ValueError,'전체파일_검증목록.csv 누락'):
            verify_bundle(self.f.report,result['csv'])
    def test_wrong_run_log(self):
        r1=self.run_apply('out'); r2=self.run_apply('out')
        self.assertNotEqual(Path(r1['csv']).parent,Path(r2['csv']).parent)
        wrong=Path(r2['csv']).parent/Path(r1['csv']).name
        wrong.write_bytes(Path(r1['csv']).read_bytes())
        with self.assertRaisesRegex(ValueError,'검증로그 파일명이 일치하지 않습니다'):
            verify_bundle(self.f.report,wrong)
    def test_success_passes_bundle_path_to_stage6(self):
        for i,module in enumerate((ui,ui_alt)):
            r=module.dg_apply_report_plan(self.plan,str(self.f.source),str(self.f.root/f'out{i}'),True,str(self.f.report))
            self.assertTrue(r[2],r[0]); self.assertIn('검증기록 확인 완료',r[0])
            imp=module.dg_import_final_evidence(None,str(self.f.report),r[2]); self.assertEqual(imp[1]['value'],r[2])
            final=module.dg_finalize_from_report(str(self.f.report),r[2],None); self.assertTrue(final[1],final[0]); self.assertIn('재검증 완료 3건',final[0])
if __name__=='__main__': unittest.main()
