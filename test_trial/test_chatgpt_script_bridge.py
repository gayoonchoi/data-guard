import tempfile
from pathlib import Path
import unittest
from unittest.mock import patch
import chatgpt_script_bridge as b

class Tests(unittest.TestCase):
    def test_prompt(self):
        prompt=b.make_prompt('inspection.xlsx','draft.xlsx',r'C:\\labels','JSON parent text vs nested text')
        self.assertIn('--inspection',prompt)
        self.assertIn('--draft',prompt)
        self.assertIn('실제 라벨링데이터',prompt)
        self.assertIn('JSON parent text',prompt)
        self.assertNotIn('https://api.openai.com',prompt)
    def test_preview_safe_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'job.py'; p.write_text('import argparse\nprint("hi")\n',encoding='utf-8')
            msg,source,state=b.preview_script(p)
            self.assertIn('파일 검토 완료',msg)
            self.assertIn('print',source)
            self.assertFalse(state['blocked'])
    def test_unsafe_blocked(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'job.py'; p.write_text('import os\nos.remove("x")',encoding='utf-8')
            msg,_,state=b.preview_script(p)
            self.assertTrue(state['blocked'])
            self.assertIn('os.remove',msg)
    def test_no_approval_no_run(self):
        msg,output,log=b.run_uploaded_script(None,{},False,None,'',None,10)
        self.assertIn('실행 중단',msg)
        self.assertIsNone(output)
    def test_syntax_error_handled(self):
        with tempfile.TemporaryDirectory() as tmp:
            p=Path(tmp)/'x.py'; p.write_text('def f(:', encoding='utf-8')
            msg,src,state=b.preview_script(p)
            self.assertIn('파일 확인 실패',msg)
            self.assertFalse(state)

if __name__ == '__main__': unittest.main()
