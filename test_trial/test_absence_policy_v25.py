import json
import tempfile
import unittest
from pathlib import Path
import openpyxl
import dataguard_csv_report_editor as ce
import dataguard_report_data_editor as je
from dataguard_absence_policy import ABSENCE,CHECK,ATTESTATION_LABEL,can_verify_absence
from dataguard_full_dataset import prepare_approved_plan,verify_run,sha256,read_csv

HEAD=['파일경로','파일명','오류 유형','프로퍼티','보완 전','보완 후','비고']

class CommonAbsenceTests(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory();self.addCleanup(self.tmp.cleanup)
        self.root=Path(self.tmp.name);self.source=self.root/'actual_source';self.source.mkdir()
    def report(self,project,rows,kind='형식'):
        p=self.root/f'({project})구문정확성_보완결과서_테스트_1차_261208.xlsx'
        w=openpyxl.Workbook();s=w.active;s.title='1. 검사 구문규칙';s.append(['항목']);s.append(['설정'])
        if project=='007':s.append(['Age',None,None,None,'integer','Y',None,0,99,None,None,'N'])
        else:
            s.append(['words',None,None,None,'array','Y',None,1,None,None,None,'N'])
            s.append([None,'{}',None,None,'object','Y',None,None,None,None,False,'N'])
            s.append([None,None,'word',None,'string','Y',None,1,None,None,None,'N'])
        s=w.create_sheet(f'1. {kind} 보완 목록');s.append(HEAD)
        for r in rows:s.append(r)
        w.save(p);w.close();return p
    def json_file(self,rel):
        p=self.source/rel;p.parent.mkdir(parents=True,exist_ok=True);p.write_text(json.dumps({'words':[{'word':'hello'}]}));return p
    def json_row(self,name,folder='',proposal='다른 표현'):
        return [folder,name,'value 유효범위 오류','words','검사 당시 오류: []',proposal,'']
    def csv_file(self,rel):
        p=self.source/rel;p.parent.mkdir(parents=True,exist_ok=True);p.write_text('Age\n58\n');return p
    def csv_row(self,name,folder=''):
        return [folder,name,'정의되지 않은 Key','No','검사 당시 오류: No','임의 문구','']
    def finish(self,engine,report,plan,mode='all'):
        a=prepare_approved_plan(plan['path'],plan['path'] if mode=='manual' else None,mode,True,self.root/'approved',sha256(plan['path']))
        result=engine.apply_plan(a['path'],self.source,self.root/'output',True,report_file=report)
        return a,result,engine.finalize_excel(report,result['csv'],verify_run(report,result['csv']))
    def test_json_independent_of_llm_and_folder_name(self):
        f=self.json_file('group/keep.json');r=self.report('013',[self.json_row('keep.json','group'),self.json_row('missing.json','group','아무 문장'),self.json_row('other.json','group','삭제하지 마세요')])
        h=(sha256(f),sha256(r));a=je.make_plan(r,self.source,self.root/'no');b=je.make_plan(r,self.source,self.root/'yes',exclude_missing=True)
        self.assertEqual(a['counts']['기존 파일 부재 확인'],0);self.assertEqual(b['counts']['기존 파일 부재 확인'],2)
        self.assertEqual([x['현재 상태'] for x in b['rows']],[CHECK,ABSENCE,ABSENCE]);self.assertEqual(b['counts']['수정 후보'],0)
        approved,out,final=self.finish(je,r,b,mode='manual');self.assertTrue(all(x['수정 승인']=='N' for x in read_csv(approved['path'])[1]));self.assertEqual(final['completed'],3);self.assertEqual(out['counts']['실제 수정 파일'],0);self.assertEqual((sha256(f),sha256(r)),h)
    def test_json_unverified_scope_and_unsupported_type(self):
        self.json_file('group/keep.json');self.json_file('elsewhere/exists.json');self.json_file('group/dup.json');self.json_file('elsewhere/dup_1차.json')
        r=self.report('013',[self.json_row('missing.json','wrong'),self.json_row('missing.json'),self.json_row('exists.json','group'),self.json_row('dup.json','group'),self.json_row('file.txt','group'),self.json_row('../bad.json'),self.json_row('group/missing.json','wrong')])
        b=je.make_plan(r,self.source,self.root/'yes',exclude_missing=True);self.assertEqual(b['counts']['기존 파일 부재 확인'],0);self.assertEqual(b['counts']['확인 필요'],7)
    def test_empty_folder_is_not_exclusion_evidence(self):
        r=self.report('013',[self.json_row('missing.json')]);b=je.make_plan(r,self.source,self.root/'yes',exclude_missing=True);self.assertEqual(b['counts']['기존 파일 부재 확인'],0)
    def test_csv_scope_and_row_identity(self):
        self.csv_file('개인/Chestnut_1차.csv');self.csv_file('시군당해/Else.csv')
        r=self.report('007',[self.csv_row('개인/Chestnut/Chestnut_500.json'),self.csv_row('개인/Jujube/Jujube_1.json'),self.csv_row('개인/Else/Else_1.json'),self.csv_row('개인/wrong/Jujube/Jujube_1.json'),self.csv_row('개인/Jujube/Jujube_1.json','wrong'),self.csv_row('개인/Jujube/Jujube_0.json')],kind='구조')
        b=ce.make_plan(r,self.source,self.root/'yes',exclude_missing=True);self.assertEqual(b['counts']['기존 파일 부재 확인'],1);self.assertEqual(b['counts']['기존 보완 확인'],1);self.assertEqual(b['counts']['확인 필요'],4);self.assertEqual(b['counts']['수정 후보'],0)
    def test_json_changed_after_plan_refused(self):
        self.json_file('group/keep.json');r=self.report('013',[self.json_row('missing.json','group')]);b=je.make_plan(r,self.source,self.root/'yes',exclude_missing=True)
        a=prepare_approved_plan(b['path'],None,'all',True,self.root/'approved',sha256(b['path']));self.json_file('group/missing_1차.json')
        with self.assertRaises(ValueError):je.apply_plan(a['path'],self.source,self.root/'output',True,report_file=r)
    def test_ui_common_attestation(self):
        import dataguard_gradio_ui_v3 as ui,dataguard_gradio_ui_v3_1 as alt
        for module in (ui,alt):
            app=module.build_app();components=app.get_config_file()['components'];matching=[c for c in components if c.get('props',{}).get('label')==ATTESTATION_LABEL]
            self.assertEqual(len(matching),1);self.assertFalse(matching[0]['props']['value'])
    def test_attestation_gate(self):
        self.assertFalse(can_verify_absence(attested=False,evidence=True));self.assertFalse(can_verify_absence(attested=True,evidence=False));self.assertTrue(can_verify_absence(attested=True,evidence=True))

if __name__=='__main__':unittest.main()
