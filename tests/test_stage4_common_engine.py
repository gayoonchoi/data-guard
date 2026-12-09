"""Synthetic regression tests; no company data. Run from project root."""
import ast
import hashlib
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
import openpyxl
import dataguard_stage4_core as core
from dataguard_stage4_policy import normalize_report
import chatgpt_script_bridge as bridge

ROOT = Path(__file__).resolve().parent.parent

def make_fixture(root, project):
    root=Path(root)
    labels=root/'labels';labels.mkdir()
    inspection=root/f'({project})검사결과서_테스트.xlsx';draft=root/f'({project})보완결과서_테스트_1차.xlsx'
    if project=='007':
        (labels/'개인').mkdir();(labels/'개인'/'Chestnut_1차.csv').write_text('Age,Tree_Name\n58,a\n',encoding='utf-8')
        rules=[['항목'],['설정'],['Age',None,None,None,'integer','Y',None,0,99,None,None,'N'],['TreeName',None,None,None,'string','Y',None,None,None,None,None,'N']]
        name='개인/Chestnut/Chestnut_1.json';prop='Age';error='value 유효범위 오류';rule='최댓값: 99';msg='100'
    else:
        (labels/'a_1차.json').write_text(json.dumps({'words':[{'word':'hello'}]}),encoding='utf-8')
        rules=[['항목'],['설정'],['words',None,None,None,'array','Y',None,1,None,None,None,'N'],[None,'{}',None,None,'object','Y',None,None,None,None,False,'N'],[None,None,'word',None,'string','Y',None,1,None,None,None,'N']]
        name='a.json';prop='words';error='value 유효범위 오류';rule='최소 인덱스 개수: 1';msg='[]'
    for path,is_draft in [(inspection,False),(draft,True)]:
        w=openpyxl.Workbook();ws=w.active;ws.title='1. 검사 구문규칙'
        for row in rules:ws.append(row)
        s=w.create_sheet('1. 형식 '+('보완' if is_draft else '오류')+' 목록')
        if is_draft:
            s.append(['파일명','오류 유형','프로퍼티','보완 전','보완 후','비고'])
            s.append([name,error,prop,'검사 당시 오류: '+msg,'초안','초안 비고'])
        else:
            s.append(['파일명','검사 항목','검사 규칙','검사 프로퍼티','오류 메시지'])
            s.append([name,error,rule,prop,msg])
        w.save(path);w.close()
    return inspection,draft,labels

class CommonEngineTests(unittest.TestCase):
    def test_csv_and_json(self):
        for project in ("007","013"):
            with self.subTest(project=project), tempfile.TemporaryDirectory() as t:
                rt=Path(t); insp,draft,labels=make_fixture(rt,project)
                output=rt/"out.xlsx"; normalized=rt/"normalized.xlsx"
                before={p:hashlib.sha256(p.read_bytes()).hexdigest() for p in [insp,draft]+[x for x in labels.rglob("*") if x.is_file()]}
                plugin=ROOT/"examples_stage4_plugins"/f"project_{project}_plugin.py"
                core.run(plugin,insp,labels,draft,output)
                self.assertEqual(normalize_report(draft,output,normalized,labels,"csv_row" if project=="007" else "direct")["counts"],{"ALREADY_CORRECTED":1})
                self.assertTrue(all(hashlib.sha256(p.read_bytes()).hexdigest()==h for p,h in before.items()))
                with open(output.with_name("out_검증요약.json"),encoding="utf-8") as f:
                    self.assertEqual(json.load(f)["실제수정건수"],0)
    def test_contract_rejects_io(self):
        tree=ast.parse('DATAGUARD_PLUGIN_VERSION=1\nPROJECT_ID="013"\nMAPPING_MODE="direct"\nimport os\ndef propose(entry,rules,data):\n    return {}')
        with self.assertRaises(ValueError):
            core.plugin_contract(tree)
    def test_mismatch_rejected(self):
        with tempfile.TemporaryDirectory() as t:
            rt=Path(t); insp,draft,labels=make_fixture(rt,"013")
            w=openpyxl.load_workbook(draft);w["1. 형식 보완 목록"]["A2"]="wrong.json";w.save(draft);w.close()
            with self.assertRaisesRegex(ValueError,"불일치"):
                core.run(ROOT/"examples_stage4_plugins/project_013_plugin.py",insp,labels,draft,rt/"out.xlsx")
            self.assertFalse((rt/"out.xlsx").exists())
    def test_prompt_and_review(self):
        text=bridge.make_prompt("(007)검사결과서_테스트.xlsx","(007)보완결과서_테스트.xlsx","C:/local","", "auto")
        self.assertIn('PROJECT_ID = "007"',text)
        self.assertIn('MAPPING_MODE = "csv_row"',text)
        self.assertNotIn("C:/local",text)
        _,_,state=bridge.preview_script(ROOT/"examples_stage4_plugins/project_013_plugin.py")
        self.assertTrue(state["plugin"]);self.assertFalse(state["blocked"])
        self.assertIsNone(bridge.run_uploaded_script(None,state,False,None,None,None,1)[1])
    def test_bridge_plugin_and_legacy(self):
        with tempfile.TemporaryDirectory() as t:
            rt=Path(t); insp,draft,labels=make_fixture(rt,"013")
            desktop=rt/"desktop";desktop.mkdir()
            plugin=ROOT/"examples_stage4_plugins/project_013_plugin.py"
            legacy=rt/"legacy.py";legacy.write_text('import argparse, shutil\np=argparse.ArgumentParser()\nfor k in ("inspection","data-dir","draft","output"): p.add_argument("--"+k,required=True)\na=p.parse_args()\nshutil.copyfile(a.draft,a.output)\n',encoding="utf-8")
            with patch.object(bridge,"LOCAL_RUNS",rt/"runs"),patch.object(bridge,"desktop_folder",return_value=desktop):
                for source in (plugin,legacy):
                    state=bridge.preview_script(source)[2]
                    result,output,log=bridge.run_uploaded_script(source,state,True,insp,str(labels),draft,1)
                    self.assertIsNotNone(output,result)
                    self.assertIn("표준 출력 정책",result)
                    audit=json.loads((Path(output).parent/"run_audit.json").read_text(encoding="utf-8"))
                    self.assertEqual(audit["execution_mode"],"plugin_v1" if source==plugin else "legacy")

if __name__=="__main__":
    unittest.main()
