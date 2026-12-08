"""Synthetic 007 / 013 reference cases; no proprietary data required."""
import tempfile, unittest, json
from pathlib import Path
import openpyxl
from dataguard_output_policy import Status, final_text, completed_actions, PROMPT_POLICY, existing_detail
from dataguard_full_dataset import prepare_approved_plan, verify_run, sha256
import dataguard_csv_report_editor as ce
import dataguard_report_data_editor as je
from chatgpt_script_bridge import make_prompt

HEAD=['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고']

class OutputPolicyTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup);self.root=Path(self.tmp.name)
    def test_exact_policy(self):
        self.assertEqual(final_text(Status.ALREADY_CORRECTED),'기존 보완 상태 확인 · 해당 오류 미잔존 (재검증 완료)')
        self.assertEqual(final_text(Status.VALUE_MODIFIED,old='100',new='90'),'"100" → "90" 수정 및 재검증 완료')
        self.assertEqual(final_text(Status.FILE_EXCLUDED,file_type='JSON'),'기존 삭제·제외 간주 (실제 JSON 부재 재검증 완료)')
        self.assertEqual(final_text(Status.REVIEW_REQUIRED),'확인 필요 (미적용 · 재검증 미완료)')
        self.assertEqual(completed_actions([(Status.COLUMN_REMOVED,'No',None),(Status.COLUMN_RENAMED,'Sigun','Sigungu')]),'"No" 컬럼 제거; "Sigun" → "Sigungu" 컬럼명 변경 및 재검증 완료')
        with self.assertRaises(ValueError): final_text(Status.FILE_EXCLUDED)
    def test_prompt_modes(self):
        for mode in ('csv_row','direct'):
            p=make_prompt('(007)검사결과서_기후.xlsx' if mode=='csv_row' else '(013)검사결과서_음성.xlsx','초안.xlsx','', '문구 자유 작성',mode)
            self.assertTrue(p.endswith(PROMPT_POLICY));self.assertIn('파일 미존재 · 기존 삭제·제외 확인 필요 (미적용)',p);self.assertIn('"기존 컬럼명" 컬럼 제거 필요 (미적용)',p)
    def finish(self,engine,report,source,root,exclude):
        plan=engine.make_plan(report,source,root/'plans',exclude_missing=exclude)
        approved=prepare_approved_plan(plan['path'],None,'all',True,root/'approved',sha256(plan['path']))
        applied=engine.apply_plan(approved['path'],source,root/'out',True,report_file=report)
        output=engine.finalize_excel(report,applied['csv'],verify_run(report,applied['csv']))
        return output
    def csv_run(self,tag,proposal):
        root=self.root/tag;root.mkdir();src=root/'source';d=src/'개인';d.mkdir(parents=True);p=d/'Chestnut.csv';p.write_text('Age\n58\n',encoding='utf-8')
        report=root/'(007)구문정확성_보완결과서_기후_1차_261208.xlsx'
        w=openpyxl.Workbook();s=w.active;s.title='1. 검사 구문규칙';s.append(['항목']);s.append(['설정']);s.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N']);s=w.create_sheet('1. 구조 보완 목록');s.append(HEAD);s.append(['개인/Chestnut/Chestnut_1.json','정의되지 않은 Key','No','검사 당시 오류: No',proposal,'현재 헤더 확인']);s.append(['','정의되지 않은 Key','No','검사 당시 오류: No','임의 완료 문구: 재검증 완료','']);s=w.create_sheet('1. 보완 종합 현황');s.append(['2026-12-08 / 1차 보완(검토 초안)']);w.save(report);w.close();hashes=[sha256(p),sha256(report)]
        r=self.finish(ce,report,src,root,False);self.assertEqual(r['completed'],1);self.assertEqual([sha256(p),sha256(report)],hashes)
        w=openpyxl.load_workbook(r['path']);s=w['1. 구조 보완 목록'];result=[s['E2'].value,s['E3'].value];self.assertIn('현재 헤더 확인',s['F2'].value);self.assertIn('임의 완료 문구',s['F3'].value);self.assertIn('보완(최종 결과)',w['1. 보완 종합 현황']['A1'].value);w.close();return result
    def test_csv_same_evidence_same_wording(self):
        a=self.csv_run('a','현재 해당 오류 미재현 · 변경 이력 확인 필요 (미적용)');b=self.csv_run('b','기존 보완 상태 확인 · 재검증 필요 (미적용)')
        self.assertEqual(a,b);self.assertEqual(a,[existing_detail(final=True,columns=["No"]),final_text(Status.REVIEW_REQUIRED)])
    def json_run(self,tag,proposal):
        root=self.root/tag;root.mkdir();src=root/'2.라벨링데이터_1차';src.mkdir();p=src/'a_1차.json';p.write_text(json.dumps({'words':[{'word':'hello'}]},ensure_ascii=False),encoding='utf-8')
        report=root/'(013)구문정확성_보완결과서_음성_1차_261208.xlsx'
        w=openpyxl.Workbook();s=w.active;s.title='1. 검사 구문규칙';s.append(['항목']);s.append(['설정']);s.append(['words',None,None,None,'array','Y',None,1,None,None,None,'N']);s.append([None,'{}',None,None,'object','Y',None,None,None,None,False,'N']);s.append([None,None,'word',None,'string','Y',None,1,None,None,None,'N']);s=w.create_sheet('1. 형식 보완 목록');s.append(HEAD);s.append(['a.json','value 유효범위 오류','words','검사 당시 오류: []',proposal,'']);s.append(['missing.json','value 유효범위 오류','words','검사 당시 오류: []','파일 미존재 · 기존 삭제·제외 확인 필요 (미적용)','']);s.append(['','value 유효범위 오류','words','검사 당시 오류: []','허위 보완 완료','']);w.save(report);w.close();hashes=[sha256(p),sha256(report)]
        r=self.finish(je,report,src,root,True);self.assertEqual(r['completed'],2);self.assertEqual([sha256(p),sha256(report)],hashes);w=openpyxl.load_workbook(r['path']);s=w['1. 형식 보완 목록'];result=[s['E2'].value,s['E3'].value,s['E4'].value];self.assertIn('현재 확인값',s['F2'].value);self.assertIn('hello',s['F2'].value);w.close();return result
    def test_json_same_evidence_same_wording(self):
        a=self.json_run('j1','현재 배열 정상 · 재검증 필요 (미적용)');b=self.json_run('j2','기존 보완 상태 확인 · 재검증 필요 (미적용)');self.assertEqual(a,b);self.assertEqual(a,[existing_detail(final=True,array_count=1),final_text(Status.FILE_EXCLUDED,file_type='JSON'),final_text(Status.REVIEW_REQUIRED)])

if __name__=='__main__': unittest.main()
