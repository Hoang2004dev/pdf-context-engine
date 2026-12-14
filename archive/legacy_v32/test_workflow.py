import tempfile
import unittest
from pathlib import Path
import pymupdf
from archive.legacy_v32 import pdf_engine as e

class WorkflowTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.root = Path(self.temp.name)
        self.input = self.root / 'input'
        self.output = self.root / 'output'
        self.scratch = self.root / 'scratch'
        self.pdf = self.make_pdf('Long Bình Tân/2025/1-2.pdf', 345)
    def tearDown(self):
        self.temp.cleanup()
    def make_pdf(self, rel, count):
        path = self.input / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        with pymupdf.open() as doc:
            for _ in range(count):
                doc.new_page(width=300, height=420)
            doc.save(path)
        return path
    def advance(self, pdf=None, **kw):
        return e.advance(pdf or self.pdf, self.scratch, self.input, self.output, **kw)
    def worker(self, t, code='1,Đơn xin,3', empty=False):
        p = Path(t['output_tsv'])
        rows = [] if empty else [['', '001/GBT-UBND', '06/01/2025', 'Về việc cấp giấy báo tử', 'UBND', '001', 'không được xuất G', code]]
        e.atomic_write(p, ('\t'.join(e.HEADERS)+'\n'+''.join('\t'.join(row)+'\n' for row in rows)).encode())
    def test_classification_and_waves(self):
        first = e.start(self.pdf, self.scratch, self.input, self.output)
        self.assertEqual(first['state'], 'CLASSIFY')
        self.assertTrue(Path(first['images'][0]).exists())
        self.assertEqual(first['pages'], 345)
        with self.assertRaises(e.EngineError):self.advance()
        plan = self.advance(kind='tu-phap')
        self.assertEqual(Path(plan['prompt']).name, 'tu_phap.txt')
        self.assertEqual(len(plan['tasks']), 8)
        self.assertEqual(plan['tasks'][-1]['end'], 160)
        self.assertEqual(e.start(self.pdf,self.scratch,self.input,self.output)['state'], 'ROUTED')
        with self.assertRaises(e.EngineError):self.advance(kind='van-ban-di')
        # Finish 7 tasks; the remaining one must not be replaced by a new wave.
        for t in plan['tasks'][:-1]:self.worker(t)
        retry = self.advance()
        self.assertEqual(len(retry['tasks']), 1)
        self.assertEqual(retry['tasks'][0]['start'],141)
        self.worker(retry['tasks'][0], empty=True)
        next_wave = self.advance()
        self.assertEqual(next_wave['tasks'][0]['start'],161)
        for t in next_wave['tasks']:self.worker(t, code='')
        final_wave = self.advance()
        self.assertEqual(len(final_wave['tasks']),2)
        self.assertEqual(final_wave['tasks'][-1]['end'],345)
        for t in final_wave['tasks']:self.worker(t)
        done = self.advance()
        self.assertEqual(done['state'],'DONE')
        self.assertEqual(done['rows'],17)
        out = Path(done['output'])
        self.assertEqual(out,self.output/'Long Bình Tân/2025/1-2.tsv')
        raw = out.read_text().splitlines()
        self.assertEqual(len(raw[0].split('\t')),8)
        self.assertEqual(raw[1].split('\t')[7], '1,Đơn xin,3')
        self.assertTrue(all(r.split('\t')[6]=='' for r in raw[1:]))
        self.assertEqual(raw[8].split('\t')[7], '')
        self.assertEqual(raw[-1].split('\t')[0],'17')
        self.assertEqual(self.advance(),done)
    def test_outgoing_h_blank_and_invalid_schema(self):
        pdf=self.make_pdf('Other/1-2.pdf',1)
        t=self.advance(pdf,kind='van-ban-di')['tasks'][0]
        p=Path(t['output_tsv']);p.write_text('bad\tdata\n',encoding='utf-8')
        self.assertIn('error', self.advance(pdf)['tasks'][0])
        self.worker(t,code='1,2,4')
        done=self.advance(pdf)
        self.assertEqual(Path(done['output']).read_text().splitlines()[1].split('\t')[6:], ['', ''])
        self.assertEqual(Path(done['output']).parent,self.output/'Other')
    def test_stage_and_nested_path(self):
        self.assertEqual(e.stage_pdf(self.pdf,self.input)[0],self.pdf)
        outside=self.root/'attached.pdf'; outside.write_bytes(self.pdf.read_bytes())
        dest,_=e.stage_pdf(outside,self.input,'A/B')
        self.assertEqual(dest,self.input/'A/B/attached.pdf')
        self.assertEqual(e.output_path(dest,self.input,self.output),self.output/'A/B/attached.tsv')
        with self.assertRaises(e.EngineError):e.stage_pdf(outside,self.input,'../escape')
    def test_resume_smaller_worker_limit(self):
        plan=self.advance(kind='tu-phap',workers=8)
        self.assertEqual(len(plan['tasks']),8)
        for _ in range(4):
            partial=self.advance(workers=2)
            self.assertEqual(len(partial['tasks']),2)
            for t in partial['tasks']:self.worker(t)
        self.assertEqual(self.advance(workers=2)['tasks'][0]['start'],161)

    def test_parser_fast_defaults_and_quality_override(self):
        parser = e.make_parser()
        p = parser.parse_args(['prepare', 'input/a.pdf', '--pages', '1'])
        self.assertEqual((p.dpi, p.quality), (150, 85))
        p = parser.parse_args(['crop', 'input/a.pdf', '--region', 'header', '--pages', '1'])
        self.assertEqual((p.dpi, p.quality), (280, 92))
        p = parser.parse_args(['advance', 'input/a.pdf', '--type', 'tu-phap'])
        self.assertEqual((p.workers, p.type), (8, 'tu-phap'))

if __name__=='__main__':unittest.main()
