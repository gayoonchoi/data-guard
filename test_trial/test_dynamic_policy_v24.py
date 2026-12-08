import json, tempfile, unittest
from pathlib import Path
import openpyxl
from dataguard_stage4_policy import normalize_report
from dataguard_output_policy import existing_detail, Status, proposal_text, final_text
from dataguard_full_dataset import prepare_approved_plan, verify_run, sha256
import dataguard_report_data_editor as je
from dataguard_value_rules import read_string_rules, string_spec

class DynamicTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup); self.root=Path(self.tmp.name)
    def fixture(self, value='유사 백화', category_id=14, proposed='"유사 백화" → "백태" 수정 필요 (미적용)', notes=True):
        src=self.root/'source';src.mkdir();f=src/'a.json'; f.write_text(json.dumps({'annotations':[{'category_id':category_id,'category_name':value}]},ensure_ascii=False),encoding='utf-8')
        w=openpyxl.Workbook();s=w.active;s.title='1. 검사 구문규칙';s.append(['항목']);s.append(['설정']);s.append(['annotations',None,None,None,'array','Y',None,1,None,None,None,'N']);s.append([None,'{}',None,None,'object','Y',None,None,None,None,False,'N']);s.append([None,None,'category_id',None,'int','Y','13, 14',None,None,None,None,'N']);s.append([None,None,'category_name',None,'string','Y','"백태", "유사 백태"',None,None,None,None,'N',None,'13=백태 / 14=유사 백태' if notes else None]);s=w.create_sheet('1. 형식 보완 목록');s.append(['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고']);s.append(['a.json','value 유효값 누락','annotations[0].category_name','검사 당시 annotations[0].category_name = 유사 백화 / 위반 규칙: 유효값: 백태, 유사 백태','초안','비고']);draft=self.root/'draft.xlsx';w.save(draft);s['E2']=proposed;gen=self.root/'generated.xlsx';w.save(gen);w.close();report=self.root/'(017)구문정확성_보완결과서_터널_1차_261208.xlsx';res=normalize_report(draft,gen,report,src,'direct');return src,f,report,res
    def wording(self,path):
        w=openpyxl.load_workbook(path,read_only=True);text=w['1. 형식 보완 목록']['E2'].value;w.close();return text
    def finish(self,src,f,report):
        original=sha256(f);plan=je.make_plan(report,src,self.root/'plan');approved=prepare_approved_plan(plan['path'],None,'all',True,self.root/'approved',sha256(plan['path']));applied=je.apply_plan(approved['path'],src,self.root/'out',True,report_file=report);result=je.finalize_excel(report,applied['csv'],verify_run(report,applied['csv']));self.assertEqual(sha256(f),original);return result
    def test_mapping_overrides_invalid_llm_choice_and_end_to_end(self):
        src,f,report,res=self.fixture();self.assertEqual(res['counts'],{'MODIFY_REQUIRED':1});self.assertEqual(self.wording(report),'"유사 백화" → "유사 백태" 수정 필요 (미적용)');result=self.finish(src,f,report);self.assertEqual(result['completed'],1);self.assertEqual(self.wording(result['path']),'"유사 백화" → "유사 백태" 수정 및 재검증 완료')
    def test_already_corrected_end_to_end(self):
        src,f,report,res=self.fixture(value='유사 백태');self.assertEqual(res['counts'],{'ALREADY_CORRECTED':1});self.assertEqual(self.wording(report),existing_detail(old='유사 백화',current='유사 백태'));result=self.finish(src,f,report);self.assertEqual(result['completed'],1);self.assertEqual(self.wording(result['path']),existing_detail(final=True,old='유사 백화',current='유사 백태'))
    def test_unknown_id_holds(self):
        src,f,report,res=self.fixture(category_id=99);self.assertEqual(res['counts'],{'REVIEW_REQUIRED':1});self.assertEqual(self.wording(report),proposal_text(Status.REVIEW_REQUIRED));self.assertEqual(je.make_plan(report,src,self.root/'plan')['counts']['수정 후보'],0)
    def test_unambiguous_llm_target_required_when_no_id_mapping(self):
        src,f,report,res=self.fixture(notes=False,proposed='근거 불명확');self.assertEqual(res['counts'],{'REVIEW_REQUIRED':1})
    def test_other_valid_values_not_automatically_used(self):
        src,f,report,res=self.fixture(value='백태');self.assertEqual(res['counts'],{'REVIEW_REQUIRED':1});self.assertEqual(je.make_plan(report,src,self.root/'plan')['counts']['수정 후보'],0)
    def test_reject_tampered_proposal(self):
        src,f,report,res=self.fixture();w=openpyxl.load_workbook(report);w['1. 형식 보완 목록']['E2']='"유사 백화" → "백태" 수정 필요 (미적용)';w.save(report);w.close();self.assertEqual(je.make_plan(report,src,self.root/'plan')['counts']['수정 후보'],0)
    def test_csv_specific_existing_evidence(self):
        import dataguard_csv_report_editor as ce
        src=self.root/'source';d=src/'개인';d.mkdir(parents=True);f=d/'Chestnut.csv';f.write_text('Age\n58\n',encoding='utf-8')
        w=openpyxl.Workbook();s=w.active;s.title='1. 검사 구문규칙';s.append(['항목']);s.append(['설정']);s.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N']);head=['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고'];s=w.create_sheet('1. 구조 보완 목록');s.append(head);s.append(['개인/Chestnut/Chestnut_1.json','정의되지 않은 Key','No','검사 당시 오류: No','초안','비고']);s=w.create_sheet('1. 형식 보완 목록');s.append(head);s.append(['개인/Chestnut/Chestnut_1.json','value 유효범위 오류','Age','검사 당시 오류: 100','초안','비고']);draft=self.root/'draft.xlsx';w.save(draft);w.close();report=self.root/'(007)구문정확성_보완결과서_기후_1차_261208.xlsx';normalize_report(draft,draft,report,src,'csv_row');self.assertEqual(self.wording(report),existing_detail(old='100',current='58',reference=True));before=sha256(f);plan=ce.make_plan(report,src,self.root/'plan');approved=prepare_approved_plan(plan['path'],None,'all',True,self.root/'approved',sha256(plan['path']));applied=ce.apply_plan(approved['path'],src,self.root/'out',True,report_file=report);result=ce.finalize_excel(report,applied['csv'],verify_run(report,applied['csv']));self.assertEqual(result['completed'],2);self.assertEqual(sha256(f),before);self.assertEqual(self.wording(result['path']),existing_detail(final=True,old='100',current='58',reference=True));w=openpyxl.load_workbook(result['path'],read_only=True);self.assertEqual(w['1. 구조 보완 목록']['E2'].value,existing_detail(final=True,columns=['No']));w.close()
if __name__=='__main__':unittest.main()
