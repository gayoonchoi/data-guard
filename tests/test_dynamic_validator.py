"""Offline integration tests: no Ollama required and no original data edits."""
import csv
from pathlib import Path
import importlib.util
import subprocess
import sys
import tempfile
import unittest

MODULE = Path(__file__).resolve().parents[1] / 'patch_files' / 'dynamic_validator_codegen.py'
spec = importlib.util.spec_from_file_location('dg_codegen_test', MODULE)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

class DynamicGenerationTests(unittest.TestCase):
    def setup_csv(self, root):
        path = root / 'evidence.csv'
        fields = sorted(mod.MANDATORY) + ['검사 항목', '보완 완료 여부']
        row = {k: '' for k in fields}
        row.update({'사업ID': '013', '규칙그룹': '1',
                    '파일명(원문)': 'test.json',
                    '검사 프로퍼티': 'Segmentation.eojeols',
                    '검사 규칙': '최소 인덱스 개수: 1',
                    '매칭상태': '일치', mod.STATE: '현재 규칙 위반',
                    mod.BEFORE: '[]', mod.AFTER: '기존 일반 템플릿',
                    '검사 항목':'value 유효범위 오류'})
        with path.open('w', encoding='utf-8-sig', newline='') as f:
            writer=csv.DictWriter(f, fieldnames=fields)
            writer.writeheader(); writer.writerow(row)
        return path

    def test_local_model_result_generates_python_and_step5_csv(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d)
            source=self.setup_csv(root)
            prior=source.read_bytes()
            def fake_model(summary, model):
                group=next(iter(summary['groups']))[:12]
                return [{'group_id':group, 'after':'원천자료를 확인하여 배열 원소를 최소 1개 이상 추가하도록 보완 필요.',
                         'reason':'검사 규칙의 최소 인덱스 개수 1 위반', 'requires_review':True}]
            res=mod.generate(source, root/'out', infer=fake_model)
            self.assertEqual(res['generated'],1)
            self.assertEqual(source.read_bytes(),prior)
            self.assertTrue(Path(res['script']).exists())
            with open(res['csv'],encoding='utf-8-sig',newline='') as f:
                row=list(csv.DictReader(f))[0]
            self.assertIn('최소 1개',row[mod.AFTER])
            self.assertEqual(row['로컬LLM 결과'],'제안 생성 · 미승인')
            self.assertEqual(row['보완 완료 여부'],'미완료')
            another=root/'again.csv'
            ran=subprocess.run([sys.executable,res['script'],'--input-csv',str(source),
                                '--output',str(another)], capture_output=True,text=True)
            self.assertEqual(ran.returncode,0,ran.stderr)
            with another.open(encoding='utf-8-sig',newline='') as f:
                other=list(csv.DictReader(f))[0]
            self.assertEqual(other[mod.AFTER],row[mod.AFTER])

    def test_does_not_make_up_when_files_unmatched(self):
        with tempfile.TemporaryDirectory() as d:
            root=Path(d)
            source=self.setup_csv(root)
            text=source.read_text(encoding='utf-8-sig').replace('일치','파일 없음')
            source.write_text(text,encoding='utf-8-sig')
            result=mod.generate(source,root/'out',infer=lambda *_args,**_kw: self.fail('Must not call Ollama'))
            self.assertEqual(result['generated'],0)
            self.assertIsNone(result['script'])

    def test_rejects_non_korean_and_claim_of_completion(self):
        with tempfile.TemporaryDirectory() as d:
            source=self.setup_csv(Path(d))
            groups=mod.summarize_csv(source)['groups']
            gid=next(iter(groups))[:12]
            plans=[{'group_id':gid,'after':'Correct this value','reason':'unknown','requires_review':True},
                   {'group_id':gid,'after':'필드를 수정 완료 처리하였습니다.',
                    'reason':'필드 정합성 검사','requires_review':False}]
            accepted,rejected=mod.validate_proposals(plans,groups)
            self.assertEqual(len(accepted),0)
            self.assertEqual(len(rejected),2)

if __name__=='__main__': unittest.main()
