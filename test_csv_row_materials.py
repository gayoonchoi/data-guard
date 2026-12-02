import csv, tempfile, unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
from csv_row_mapping import parse_reference, resolve_mode, find_csv
from chatgpt_material_collector import collect_materials, scan_label_folder
from chatgpt_script_bridge import make_prompt, build_script_help_tab

class TestCSVRowMaterials(unittest.TestCase):
    def test_mapping_policy(self):
        self.assertEqual(parse_reference('임산물생산조사/개인/Chestnut/Chestnut_30622.json'),('임산물생산조사/개인/Chestnut','Chestnut.csv',30622))
        self.assertEqual(parse_reference('Chestnut_SG(L)_076.json')[2],76)
        self.assertIsNone(parse_reference('Chestnut_0.json'))
        self.assertEqual(resolve_mode('(007)검사.xlsx'),'csv_row')
        self.assertEqual(resolve_mode('(017)검사.xlsx'),'direct')
        self.assertEqual(resolve_mode('(007)검사.xlsx','direct'),'direct')
        self.assertIn('iloc[n-1]',make_prompt('(007)검사.xlsx','draft.xlsx','labels',''))
        self.assertNotIn('iloc[n-1]',make_prompt('(017)검사.xlsx','draft.xlsx','labels',''))
    def test_collection(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td); labels=root/'labels'; out=root/'out'
            for group, base in [('개인',10),('시군구(당해년도)',20),('시군구(차년도)',30)]:
                p=labels/group/'Chestnut.csv';p.parent.mkdir(parents=True)
                with p.open('w',encoding='cp949',newline='') as f:
                    w=csv.writer(f);w.writerow(['YEAR','NO','AGE','메모']);w.writerows([[2024,base+i,100+i,'테스트'] for i in range(1,5)])
            wb=openpyxl.Workbook();wb.remove(wb.active)
            for i, group in enumerate(['개인','시군구(당해년도)','시군구(차년도)'],1):
                ws=wb.create_sheet(f'{i}. 구조 오류 목록');ws.append(['파일명','검사 항목','오류 메시지'])
                for n in [3,1,2,4,9]: ws.append([f'임산물생산조사/{group}/Chestnut/Chestnut_{n}.json','정의되지 않은 Key','No'])
                if i==2:ws.append([None,'정의되지 않은 Key','No'])
            inspection=root/'(007)검사.xlsx';wb.save(inspection);draft=root/'draft.xlsx';wb.save(draft)
            original={p:p.read_bytes() for p in labels.rglob('*.csv')}
            result=collect_materials(inspection,draft,labels,out,per_group=3)
            self.assertEqual(result['checked_error_rows'],16);self.assertEqual(result['valid_error_rows'],12)
            self.assertEqual(result['sample_files'],9);self.assertEqual(result['group_count'],3)
            with result['manifest'].open(encoding='utf-8-sig',newline='') as f: rows=list(csv.DictReader(f))
            selected=[r for r in rows if r['패키지내파일명']]
            for r in selected:
                n=int(r['데이터행순서']);self.assertEqual(int(r['Excel행번호']),n+1)
                with (result['folder']/r['패키지내파일명']).open(encoding='utf-8-sig',newline='') as f: vals=list(csv.reader(f))
                self.assertEqual(vals[0],['YEAR','NO','AGE','메모']);self.assertEqual(int(vals[1][1]),int(r['데이터그룹'][1])*10+n)
            self.assertEqual(original,{p:p.read_bytes() for p in labels.rglob('*.csv')})
            self.assertEqual(draft.read_bytes(),(result['folder']/'2_보완결과서'/draft.name).read_bytes())
    def test_ambiguous_and_wrong_group(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td)
            for path in ['개인/a/Chestnut.csv','개인/b/Chestnut.csv','시군구(차년도)/Chestnut.csv']:
                p=root/path;p.parent.mkdir(parents=True,exist_ok=True);p.write_text('A,B\n1,2')
            index,_=scan_label_folder(root)
            self.assertIsNone(find_csv('개인/Chestnut','Chestnut.csv',index,root,'D1')[0])
            self.assertIsNone(find_csv('시군구(당해년도)/Chestnut','Chestnut.csv',index,root,'D2')[0])
            self.assertEqual(find_csv('시군구(차년도)/Chestnut','Chestnut.csv',index,root,'D3')[0].parent.name,'시군구(차년도)')
    def test_direct_unchanged(self):
        with tempfile.TemporaryDirectory() as td:
            root=Path(td); data=root/'data';data.mkdir(); (data/'a_1.json').write_text('{}')
            wb=openpyxl.Workbook();ws=wb.active;ws.title='1. 구조 오류 목록';ws.append(['파일명','검사 항목','오류 메시지']);ws.append(['a_1.json','오류','No'])
            p=root/'(017)검사.xlsx';wb.save(p);d=root/'draft.xlsx';wb.save(d)
            r=collect_materials(p,d,data,root/'out');self.assertEqual(r['sample_files'],1)
            self.assertTrue((r['folder']/'3_대표_라벨링데이터'/'a_1.json').is_file())
    def test_ui_build(self):
        import gradio as gr
        with gr.Blocks(): build_script_help_tab()

if __name__=='__main__':unittest.main()
