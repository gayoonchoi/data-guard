"""Run from project root: python -m unittest test_csv_report_editor -v."""
import csv, tempfile, unittest
from pathlib import Path
import openpyxl
from dataguard_csv_report_editor import make_plan,apply_plan,finalize_excel,read_table,write_table,COLS,load_csv

class TestCSVEditor(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(); self.root=Path(self.temp.name); self.src=self.root/'source'; self.dest=self.root/'destination'; self.report=self.root/'(007)보완결과서.xlsx'
        self.p=self.src/'임산물생산조사'/'1.데이터'/'개인'/'Chestnut.csv'; self.p.parent.mkdir(parents=True)
        self.p.write_text('Year,No,Age,Yield1\n2020,1,100,8\n2021,2,70,9\n',encoding='utf-8'); self.original=self.p.read_bytes()
        w=openpyxl.Workbook(); w.remove(w.active)
        s=w.create_sheet('1. 검사 구문규칙'); s.append(['항목']); s.append(['설정']);
        for key,typ,lo,hi in [('Year','integer',2018,2024),('Age','integer',0,99),('Yield_1','number',0,None)]: s.append([key,None,None,None,typ,'Y',None,lo,hi,None,None,'N'])
        s=w.create_sheet('1. 구조 보완 목록'); s.append(['보완 항목별 건수']); s.append(['오류 유형','오류 수','보완 수']); s.append(['정의되지 않은 Key',2,0]); s.append([]); s.append(['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고'])
        for n in [1,2]: s.append([f'임산물생산조사/개인/Chestnut/Chestnut_{n}.json','정의되지 않은 Key','No, Yield1','검사 당시 오류: No, Yield1','"No" 컬럼 제거 검토; "Yield1" → "Yield_1" 컬럼명 변경 검토 (미적용)',''])
        s=w.create_sheet('1. 형식 보완 목록'); s.append(['보완 항목별 건수']); s.append(['오류 유형','오류 수','보완 수']); s.append(['value 유효범위 오류',1,0]); s.append([]); s.append(['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고']); s.append(['임산물생산조사/개인/Chestnut/Chestnut_1.json','value 유효범위 오류','Age','검사 당시 오류: 100','"100" → "90" 수정 필요 (미적용)',''])
        s=w.create_sheet('1. 보완 종합 현황'); s.append(['구분','전체 건수',None,'오류 건수',None,'보완 건수','비고']); s.append(['구조 오류(항목)',2,None,2,None,0,'']); s.append(['형식 오류',1,None,1,None,0,'']); w.save(self.report)
    def tearDown(self): self.temp.cleanup()
    def plan(self, approve=True):
        p=make_plan(self.report,self.src,self.root/'plans'); self.assertEqual(p['counts']['전체 오류행'],3); self.assertEqual(p['counts']['수정 작업'],3); self.assertEqual(p['counts']['수정 후보'],3)
        rows=read_table(p['path']);
        if approve:
            for r in rows:r['수정 승인']='Y'
        write_table(p['path'],rows,COLS); return p['path']
    def test_end_to_end(self):
        p=self.plan(); r=apply_plan(p,self.src,self.dest,True,self.report); self.assertEqual(r['counts']['실제 수정·재검증 완료'],3); self.assertEqual(len(r['created_files']),1); self.assertEqual(self.p.read_bytes(),self.original)
        target=Path(r['created_files'][0]); self.assertEqual(target.name,'Chestnut_1차.csv'); h,rows,*_=load_csv(target); self.assertEqual(h,['Year','Age','Yield_1']); self.assertEqual(rows,[['2020','90','8'],['2021','70','9']]); final=finalize_excel(self.report,r['csv'],Path(r['csv']).parent); self.assertEqual(final['completed'],3)
        w=openpyxl.load_workbook(final['path']); self.assertEqual(w['1. 구조 보완 목록']['C3'].value,2); self.assertEqual(w['1. 형식 보완 목록']['C3'].value,1); self.assertEqual(w['1. 보완 종합 현황']['F2'].value,2); w.close()
        target.write_text('Year,Age,Yield_1\n2020,91,8\n2021,70,9\n'); self.assertEqual(finalize_excel(self.report,r['csv'],Path(r['csv']).parent)['completed'],0)
    def test_no_approval(self):
        p=self.plan(False); r=apply_plan(p,self.src,self.dest,True,self.report); self.assertEqual(r['created_files'],[])
        with self.assertRaises(ValueError):apply_plan(p,self.src,self.dest,False,self.report)
    def test_stale_plan(self):
        p=self.plan(); self.p.write_text('Year,No,Age,Yield1\n2020,1,101,8\n2021,2,70,9\n');
        with self.assertRaises(ValueError): apply_plan(p,self.src,self.dest,True,self.report)
    def test_partial_approval(self):
        p=self.plan(); rows=read_table(p)
        for r in rows:
            if r['작업']=='컬럼 제거':r['수정 승인']='N'
        write_table(p,rows,COLS); r=apply_plan(p,self.src,self.dest,True,self.report); self.assertEqual(r['counts']['실제 수정·재검증 완료'],1); h,data,*_=load_csv(Path(r['created_files'][0])); self.assertEqual(h,['Year','No','Age','Yield1']); self.assertEqual(data[0][2],'90')
    def test_existing_output(self):
        p=self.plan(); r=apply_plan(p,self.src,self.dest,True,self.report); saved=Path(r['created_files'][0]); old=saved.read_bytes(); r2=apply_plan(p,self.src,self.dest,True,self.report); self.assertEqual(r2['created_files'],[]); self.assertEqual(saved.read_bytes(),old)
if __name__=='__main__': unittest.main()
