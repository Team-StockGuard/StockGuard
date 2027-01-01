"""Run with python3 -m unittest -v. No sockets or private workbooks required."""
import base64
import json
import unittest
from email.message import Message
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import Mock
import stockguard as sg

def files():
    return {k:base64.b64encode(sg.sample_workbook(v)).decode()
            for k,v in zip(('stock','sales','suppliers','orders'),sg.SCHEMA)}

def request(path, data=None):
    h = object.__new__(sg.App)
    h.path = path
    h.server = SimpleNamespace(sample=sg.sample_products())
    h.send = Mock()
    if data is None:
        h.do_GET()
    else:
        body = json.dumps(data).encode()
        h.headers = Message()
        h.headers['Content-Type'] = 'application/json'
        h.headers['Content-Length'] = str(len(body))
        h.rfile = BytesIO(body)
        h.do_POST()
    return h.send.call_args.args[:2]

class Tests(unittest.TestCase):
    def test_roundtrip(self):
        code,body=request('/import',{'files':files()})
        self.assertEqual(code,200)
        result=json.loads(body)
        self.assertEqual(result['dateBasis'],'stock_snapshot')
        self.assertEqual(len(result['items']),12)
        pen,note=result['items'][:2]
        self.assertEqual((pen['quantity'],pen['daily'],pen['receipts'][0]['qty'],note['pack']),(80,10,200,12))
    def test_availability(self):
        book=sg.load_workbook(BytesIO(sg.sample_workbook()))
        sheet=book['Daily Sales']
        sheet['D2']='No'
        sheet['C3']=0
        buf=BytesIO()
        book.save(buf)
        self.assertAlmostEqual(sg.parse_workbook(buf.getvalue())['items'][0]['daily'],50/6)
    def test_missing(self):
        code,body=request('/import',{'files':{}})
        self.assertEqual(code,400)
        self.assertIn('Stock',json.loads(body)['error'])
    def test_bad_file(self):
        with self.assertRaisesRegex(ValueError,'Daily Sales'):
            sg.parse_four_workbooks(dict(files(),sales='!'))
    def test_samples(self):
        for k,v in zip(('stock','sales','suppliers','orders'),sg.SCHEMA):
            status,b=request('/sample/'+k+'.xlsx')
            self.assertEqual(status,200)
            self.assertEqual(sg.load_workbook(BytesIO(b)).active.title,v)
    def test_pages(self):
        for path in ['/docs/DEVELOPER_GUIDE.md','/docs/USER_GUIDE.md','/README.md','/']:
            status,b=request(path)
            self.assertEqual(status,200)
            self.assertTrue(b)
        self.assertIn(b'Help & Guide',b)
        self.assertNotIn(b'const bundledSample = null;',b)

    def test_packaged_inputs(self):
        for prefix,count in [('samples/',12),('samples/icon_test/icon_test_',6)]:
            data={key:base64.b64encode((sg.ROOT/(prefix+key+'.xlsx')).read_bytes()).decode()
                  for key in ('stock','sales','suppliers','orders')}
            self.assertEqual(len(sg.parse_four_workbooks(data)['items']),count)

    def test_duplicate_stock(self):
        book=sg.load_workbook(BytesIO(sg.sample_workbook()))
        book['Stock']['A3']='PEN-01'
        buf=BytesIO()
        book.save(buf)
        with self.assertRaisesRegex(ValueError,'Duplicate stock SKU'):
            sg.parse_workbook(buf.getvalue())
