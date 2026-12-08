import tempfile, unittest, zipfile, json
from pathlib import Path
import openpyxl
from dataguard_stage4_policy import normalize_report
from dataguard_output_policy import Status, proposal_text, initial_error_text, existing_detail
from dataguard_full_dataset import sha256
HEAD=['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고']
class Stage4PolicyTests(unittest.TestCase):
    def setUp(self):
        t=tempfile.TemporaryDirectory(); self.addCleanup(t.cleanup); self.root=Path(t.name)
    def fixture(self):
        root=self.root/'source'; root.mkdir()
        w=openpyxl.Workbook();w.remove(w.active)
        for g,group in [(1,'개인'),(2,'시군구(당해년도)'),(3,'시군구(차년도)')]:
            d=root/group;d.mkdir();(d/'Chestnut_1차.csv').write_text('Age\n58\n',encoding='utf-8')
            s=w.create_sheet(f'{g}. 검사 구문규칙');s.append(['항목']);s.append(['설정']);s.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N'])
            s=w.create_sheet(f'{g}. 구조 보완 목록');s.append(HEAD);s.append([f'{group}/Chestnut/Chestnut_99.json','정의되지 않은 Key','No','검사결과서: 정의되지 않은 Key / No','초안','비고']);
            if g==2:s.append([' ','정의되지 않은 Key','No','검사결과서: 정의되지 않은 Key / No','초안','비고'])
        s=w.create_sheet('1. 형식 보완 목록');s.append(HEAD);s.append(['개인/Chestnut/Chestnut_1.json','value 유효범위 오류','Age','검사 당시 Age = 100.0 / 위반 규칙: 최댓값: 99','초안','비고'])
        draft=self.root/'draft.xlsx';w.save(draft);w.close();return draft,root
    def read(self,p):
        w=openpyxl.load_workbook(p,read_only=True);result={s.title:list(s.values) for s in w if '보완 목록' in s.title};w.close();return result
    def test_same_data_same_text_and_group(self):
        draft,root=self.fixture();original=sha256(draft);out=[]
        for i,word in enumerate(['수정값 확인 필요 (미적용)','완료라고 주장하는 자유 문구']):
            w=openpyxl.load_workbook(draft)
            for s in w:
                if '보완 목록' in s.title:
                    for row in s.iter_rows(min_row=2):row[3].value='오류 유형 중복';row[4].value=word;row[5].value='잘못된 D1 그룹'
            p=self.root/f'generated{i}.xlsx';w.save(p);w.close();dest=self.root/f'normalized{i}.xlsx'
            res=normalize_report(draft,p,dest,root,'csv_row');self.assertEqual(res['counts'],{'ALREADY_CORRECTED':4,'REVIEW_REQUIRED':1});out.append(self.read(dest))
            with zipfile.ZipFile(draft) as a,zipfile.ZipFile(dest) as b:
                for n in ('xl/styles.xml','xl/worksheets/sheet1.xml','xl/worksheets/sheet3.xml','xl/worksheets/sheet5.xml'):self.assertEqual(a.read(n),b.read(n))
        self.assertEqual(out[0],out[1]);self.assertEqual(sha256(draft),original)
        self.assertEqual(out[0]['1. 형식 보완 목록'][1][3],'검사 당시 오류: 100')
        self.assertIn('58',out[0]['1. 형식 보완 목록'][1][5]);self.assertIn('D3',out[0]['3. 구조 보완 목록'][1][5]);self.assertEqual(out[0]['2. 구조 보완 목록'][2][4],proposal_text(Status.REVIEW_REQUIRED))
    def test_changed_row_rejected(self):
        draft,root=self.fixture();w=openpyxl.load_workbook(draft);w['1. 구조 보완 목록']['A2']='다른 파일.json';p=self.root/'bad.xlsx';w.save(p);w.close()
        with self.assertRaisesRegex(ValueError,'오류행'):normalize_report(draft,p,self.root/'out.xlsx',root,'csv_row')
        self.assertFalse((self.root/'out.xlsx').exists())
    def test_residual_not_claimed_completed(self):
        draft,root=self.fixture();(root/'개인'/'Chestnut_1차.csv').write_text('Age,No\n100,1\n',encoding='utf-8');p=self.root/'out.xlsx'
        normalize_report(draft,draft,p,root,'csv_row');r=self.read(p);self.assertEqual(r['1. 구조 보완 목록'][1][4],proposal_text(Status.REVIEW_REQUIRED));self.assertEqual(r['1. 형식 보완 목록'][1][4],proposal_text(Status.REVIEW_REQUIRED))
    def test_candidate_kept_if_valid(self):
        draft,root=self.fixture();(root/'개인'/'Chestnut_1차.csv').write_text('Age\n100\n',encoding='utf-8');w=openpyxl.load_workbook(draft);w['1. 형식 보완 목록']['E2']='"100" → "90" 수정 필요 (미적용)';p=self.root/'proposal.xlsx';w.save(p);w.close();d=self.root/'out.xlsx'
        normalize_report(draft,p,d,root,'csv_row');self.assertEqual(self.read(d)['1. 형식 보완 목록'][1][4],'"100" → "90" 수정 필요 (미적용)')
    def test_bridge_normalizes_before_archive(self):
        from unittest.mock import patch
        import chatgpt_script_bridge as bridge
        draft,labels=self.fixture()
        inspection=self.root/'(007)검사결과서_테스트.xlsx';inspection.write_bytes(draft.read_bytes())
        script=self.root/'test.py';script.write_text('import argparse\nimport shutil\np=argparse.ArgumentParser()\nfor k in ("inspection","data-dir","draft","output"): p.add_argument("--"+k, required=True)\na=p.parse_args()\nshutil.copyfile(a.draft,a.output)\n',encoding='utf-8')
        review=bridge.preview_script(script)[2];desktop=self.root/'desktop';desktop.mkdir()
        with patch.object(bridge,'LOCAL_RUNS',self.root/'runs'),patch.object(bridge,'desktop_folder',return_value=desktop):
            msg,out,log=bridge.run_uploaded_script(script,review,True,inspection,str(labels),draft,1)
        self.assertIsNotNone(out,msg);self.assertIn('표준 출력 정책 v1.2',msg)
        self.assertEqual(self.read(out)['1. 형식 보완 목록'][1][4],existing_detail(old='100',current='58',reference=True))
        archived=list((desktop/'보완결과서 집합').glob('*.xlsx'));self.assertEqual(len(archived),1);self.assertEqual(sha256(archived[0]),sha256(out))
        self.assertEqual(len(list(Path(out).parent.glob('LLM원본_*.xlsx'))),1)
    def test_json_array_and_missing(self):
        root=self.root/'source';root.mkdir();(root/'a_1차.json').write_text(json.dumps({'words':[{'word':'hello'}]}),encoding='utf-8');w=openpyxl.Workbook();s=w.active;s.title='1. 검사 구문규칙';s.append(['항목']);s.append(['설정']);s.append(['words',None,None,None,'array','Y',None,1,None,None,None,'N']);s.append([None,'{}',None,None,'object','Y',None,None,None,None,False,'N']);s.append([None,None,'word',None,'string','Y',None,1,None,None,None,'N']);s=w.create_sheet('1. 형식 보완 목록');s.append(HEAD);s.append(['a.json','value 유효범위 오류','words','검사 당시 words = [] / 위반 규칙: 최소 1','아무 문구','비고']);s.append(['missing.json','value 유효범위 오류','words','검사 당시 오류: []','허위 완료','비고']);p=self.root/'draft.xlsx';w.save(p);w.close();out=self.root/'out.xlsx';normalize_report(p,p,out,root,'direct');r=self.read(out)['1. 형식 보완 목록'];self.assertEqual(r[1][4],existing_detail(array_count=1));self.assertEqual(r[2][4],proposal_text(Status.FILE_EXCLUDED))
if __name__=='__main__':unittest.main()
