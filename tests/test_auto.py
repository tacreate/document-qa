import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from test_qa import QA, sample
sys.path.insert(0, str(QA.parent))
from auto import check
from hook import handle


class Automatic(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name).resolve()

    def test_roundtrip(self):
        for ext in ['pptx','docx','xlsx','pdf']:
            with self.subTest(ext=ext):
                path = self.root/('sample.'+ext)
                sample(path,13)
                original = path.read_bytes()
                report = check(path,self.root/ext,{'required':['Budget','Absent']})
                self.assertEqual(path.read_bytes(),original)
                self.assertGreater(report['rendered_pages'],0)
                self.assertEqual(report['status'],'要修正')
                self.assertEqual(report['visual_review'],'未確認')
                self.assertEqual(report['new'],[])
                self.assertEqual(len(report['resolved']),int(ext!='pdf'))
                self.assertEqual(len(report['after']['findings']),int(ext=='pdf'))
                self.assertEqual(report['candidate'] is None,ext=='pdf')

    @patch('auto.render',side_effect=RuntimeError)
    def test_policy_and_failure(self,render):
        path = self.root/'a.docx'
        sample(path,16)
        r = check(path,self.root/'a',{})
        self.assertFalse(r['edits'])
        self.assertEqual(r['render_error'],'RuntimeError')
        r = check(path,self.root/'b',{'roles':{'Normal':{'size':12}}})
        self.assertEqual(len(r['resolved']),3)
        self.assertFalse(r['after']['findings'])

    def test_events(self):
        def event(name):
            return handle(dict(hook_event_name=name,cwd=str(self.root),session_id='abc'),
                          self.root/'cache', self.root)
        sample(self.root/'old.docx',13)
        event('UserPromptSubmit')
        folder = self.root/'outputs'
        folder.mkdir()
        sample(folder/'新規.docx',13)
        (folder/'linked.docx').symlink_to(self.root/'old.docx')
        (folder/'broken.pdf').write_bytes(b'invalid')
        r = event('Stop')
        self.assertEqual(r['decision'],'block')
        self.assertNotIn('old.docx',r['reason'])
        self.assertNotIn('linked.docx',r['reason'])
        self.assertIn('新規.docx',r['reason'])
        self.assertIn('broken.pdf',r['reason'])
        self.assertEqual(len(list(self.root.glob('work/*/review/corrected.docx'))),1)
        self.assertIsNone(event('Stop'))
        event('UserPromptSubmit')
        self.assertIsNone(event('Stop'))

    def test_installer(self):
        import os
        import subprocess
        from install import install
        home = self.root/'home'
        scope = self.root/'project'
        scope.mkdir()
        with patch.dict(os.environ,HOME=str(home),CODEX_HOME=str(home/'.codex')):
            for host, cfg in [('codex','.codex/hooks.json'),('claude','.claude/settings.json')]:
                path = home/cfg
                path.parent.mkdir(exist_ok=True,parents=True)
                path.write_text('{"other":true}')
                for _ in range(2):
                    install(host,scope)
                data = json.loads(path.read_text())
                self.assertTrue(data['other'])
                for event in ('UserPromptSubmit','Stop'):
                    self.assertEqual(len(data['hooks'][event]),1)
                    if event == 'Stop':
                        sample(scope/(host+'.xlsx'),13)
                    cmd = data['hooks'][event][0]['hooks'][0]['command']
                    r = subprocess.run(cmd,shell=True,check=True,text=True,capture_output=True,
                                       input=json.dumps(dict(hook_event_name=event,cwd=str(scope),session_id=host)))
                    if event == 'Stop':
                        self.assertEqual(json.loads(r.stdout)['decision'],'block')
                install(host,scope,True)
                self.assertEqual(json.loads(path.read_text()),{'other':True,'hooks':{}})
