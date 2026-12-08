import csv, tempfile, unittest
from pathlib import Path
import openpyxl
from dataguard_csv_report_editor import make_plan, apply_plan, finalize_excel, read_table, CHECK, ABSENCE, CANDIDATE, EXISTING, ABSENT
from dataguard_full_dataset import verify_run, sha256, prepare_approved_plan

class ResidualTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory(); self.addCleanup(self.tmp.cleanup); self.root=Path(self.tmp.name)
        self.source=self.root/'src'; self.folder=self.source/'임산물생산조사'/'1.데이터'/'개인'; self.folder.mkdir(parents=True)
        self.csv=self.folder/'Chestnut_1차.csv'; self.csv.write_text('Age,Sigungu\n58,a\n76,b\n',encoding='utf-8')
        self.report=self.root/'(007)구문정확성_보완결과서_기후_1차_261208.xlsx'
    def workbook(self, include_missing=True):
        w=openpyxl.Workbook(); w.remove(w.active); s=w.create_sheet('1. 검사 구문규칙');s.append(['항목']);s.append(['설정']);s.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N']);s.append(['Sigungu',None,None,None,'string','Y',None,None,None,None,None,'N'])
        cols=['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고']
        s=w.create_sheet('1. 구조 보완 목록');s.append(cols)
        for n in [1,500]:s.append([f'임산물생산조사/개인/Chestnut/Chestnut_{n}.json','정의되지 않은 Key','No, Sigun','검사 당시 오류','현재 해당 오류 미재현 · 변경 이력 확인 필요 (미적용)',''])
        if include_missing:s.append(['임산물생산조사/개인/Jujube/Jujube_1.json','정의되지 않은 Key','No','검사 당시 오류','수정값 확인 필요 (미적용)',''])
        s.append(['','정의되지 않은 Key','No','검사 당시 오류','수정값 확인 필요 (미적용)',''])
        s=w.create_sheet('1. 형식 보완 목록');s.append(cols);s.append(['임산물생산조사/개인/Chestnut/Chestnut_500.json','value 유효범위 오류','Age','검사 당시 오류: 100','현재 값은 검사 범위 충족 · 변경 이력 확인 필요 (미적용)',''])
        w.save(self.report);w.close()
    def test_existing_missing_end_to_end(self):
        self.workbook(); originals=(sha256(self.csv),sha256(self.report)); result=make_plan(self.report,self.source,self.root/'plans',exclude_missing=True)
        self.assertEqual(result['counts'],{'전체 오류행':5,'수정 후보':0,'확인 필요':1,'기존 보완 확인':3,'기존 파일 부재 확인':1,'수정 작업':0})
        again=make_plan(self.report,self.source,self.root/'plans2',exclude_missing=True);self.assertEqual(result['rows'],again['rows'])
        self.assertEqual(sum(int(r['관련 오류행 수']) for r in result['rows'] if r['현재 상태']==CHECK),3)
        self.assertEqual(sum(int(r['관련 오류행 수']) for r in result['rows'] if r['현재 상태']==ABSENCE),1)
        approved=prepare_approved_plan(result['path'],None,'all',True,self.root/'approved',sha256(result['path']))
        self.assertTrue(all(r['수정 승인']=='N' for r in read_table(approved['path'])))
        applied=apply_plan(approved['path'],self.source,self.root/'out',True,report_file=self.report)
        self.assertEqual(applied['counts']['실제 수정·재검증 완료'],0);self.assertEqual(applied['counts'][EXISTING],3);self.assertEqual(applied['counts'][ABSENT],1);self.assertEqual(applied['counts']['수정 보류'],1)
        self.assertEqual(applied['counts']['실제 수정 파일'],0);self.assertEqual(applied['counts']['제외 파일'],1)
        self.assertEqual(len(list(Path(applied['output_dir']).rglob('*.csv'))),1)
        self.assertEqual(next(Path(applied['output_dir']).rglob('*.csv')).read_bytes(),self.csv.read_bytes())
        run=verify_run(self.report,applied['csv']);final=finalize_excel(self.report,applied['csv'],run);self.assertEqual(final['completed'],4)
        w=openpyxl.load_workbook(final['path']);self.assertIn('해당 오류 미잔존',w['1. 구조 보완 목록']['E3'].value);self.assertIn('기존 삭제·제외 간주',w['1. 구조 보완 목록']['E4'].value);self.assertIn('미적용',w['1. 구조 보완 목록']['E5'].value);w.close()
        self.assertEqual((sha256(self.csv),sha256(self.report)),originals)
    def test_unconfirmed_and_residual(self):
        self.workbook(); self.csv.write_text('Age,No,Sigungu\n58,1,a\n100,2,b\n',encoding='utf-8')
        r=make_plan(self.report,self.source,self.root/'plans');self.assertEqual(r['counts']['기존 보완 확인'],0);self.assertEqual(r['counts']['기존 파일 부재 확인'],0);self.assertEqual(r['counts']['확인 필요'],5)
    def test_ambiguous_not_deleted(self):
        self.workbook(); (self.folder/'Jujube_1차.csv').write_text('Age\n50\n');(self.folder/'Jujube.csv').write_text('Age\n50\n')
        r=make_plan(self.report,self.source,self.root/'plans',exclude_missing=True);self.assertEqual(r['counts']['기존 파일 부재 확인'],0);self.assertTrue(any('복수 후보' in x['현재 상태'] for x in r['rows']))
    def test_repeat_after_real_fix(self):
        self.workbook(include_missing=False)
        self.csv.write_text('Age,Sigungu\n100,a\n76,b\n',encoding='utf-8')
        w=openpyxl.load_workbook(self.report); ws=w['1. 형식 보완 목록'];ws['A2']='임산물생산조사/개인/Chestnut/Chestnut_1.json';ws['E2']='"100" → "90" 수정 필요 (미적용)';w.save(self.report);w.close()
        r=make_plan(self.report,self.source,self.root/'plans');self.assertEqual(r['counts']['수정 후보'],1);self.assertEqual(r['counts']['기존 보완 확인'],2)
        approved=prepare_approved_plan(r['path'],None,'all',True,self.root/'approved',sha256(r['path']))
        applied=apply_plan(approved['path'],self.source,self.root/'out',True,report_file=self.report)
        self.assertEqual(applied['counts']['실제 수정·재검증 완료'],1);self.assertEqual(applied['counts'][EXISTING],2)
        rerun=make_plan(self.report,applied['output_dir'],self.root/'plans2');self.assertEqual(rerun['counts']['수정 후보'],0);self.assertEqual(rerun['counts']['기존 보완 확인'],3)
    def test_changed_after_plan(self):
        self.workbook();r=make_plan(self.report,self.source,self.root/'plans',exclude_missing=True);self.csv.write_text('Age,No\n100,1\n');
        with self.assertRaises(ValueError):apply_plan(r['path'],self.source,self.root/'out',True,report_file=self.report)
if __name__=='__main__':unittest.main()
