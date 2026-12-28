"""Synthetic cases only. Exercise the same WSGI boundary as the UI."""
import base64
from concurrent.futures import ThreadPoolExecutor
from io import BytesIO
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from unittest import TestCase
from unittest.mock import patch
from zipfile import ZipFile, ZIP_DEFLATED

from openpyxl import load_workbook
import app
from test_core import book
from worker import MAX_FILE, upload


def file(raw, name='input.xlsx'):
    return dict(data=base64.b64encode(raw).decode(),name=name,sheet=0,header=1)


def post(data, path='/inspect', **kwargs):
    raw=json.dumps(data).encode()
    env=dict(PATH_INFO=path,REQUEST_METHOD='POST',CONTENT_TYPE='application/json',
             HTTP_HOST=app.url.netloc,HTTP_ORIGIN=app.ORIGIN,CONTENT_LENGTH=str(len(raw)))
    env['wsgi.input']=BytesIO(raw)
    env.update(kwargs)
    status=[]
    body=b''.join(app.application(env,lambda s,h:status.append(s)))
    return int(status[0][:3]),body


def payload(label='first'):
    files=[file(book([['ID','Amount'],[label,x]])) for x in (1,2)]
    return dict(files=files,confirmed=True,excluded=[[],[]],notes={},pairs=[
        dict(a=0,b=0,key=True,kind='text'),dict(a=1,b=1,key=False,kind='number')])


class Security(TestCase):
    def test_origin_length_and_route(self):
        for values,expected in [({'HTTP_ORIGIN':'https://invalid.example'},403),
                ({'CONTENT_LENGTH':'-1'},413),({'CONTENT_LENGTH':'32000001'},413),
                ({'CONTENT_TYPE':'text/plain'},403),({'HTTP_HOST':'other.example'},403)]:
            self.assertEqual(post({},**values)[0],expected)
        self.assertEqual(post({},'/other')[0],404)

    def test_files(self):
        p=payload()
        for name in ['../x.xlsx','C:\\f.xlsx','x.xlsm','a.xls','x.xlsx.exe','x\x00.xlsx']:
            p['files'][0]['name']=name
            self.assertEqual(post(p)[0],400)
        for data in ['', '??','YWJj']:
            p['files'][0]=dict(file(b''),data=data)
            self.assertEqual(post(p)[0],400)

    def test_size(self):
        raw=book([['a'],[1]])
        def padded(n):
            stream=BytesIO(raw)
            with ZipFile(stream,'a') as z:
                z.writestr('padding',b' ' * n)
            return stream.getvalue()
        exact=padded(MAX_FILE-len(padded(0)))
        self.assertEqual(len(upload(file(exact))),MAX_FILE)
        with self.assertRaises(ValueError):
            upload(file(exact+b' '))

    def test_content(self):
        for part,data in [('xl/vbaProject.bin',b'bad'),('../z',b''),('a',b'0'*20000001)]:
            buf=BytesIO(book([['a'],[1]]))
            with ZipFile(buf,'a',ZIP_DEFLATED) as z:
                z.writestr(part,data)
            p=payload()
            p['files'][1]=file(buf.getvalue())
            self.assertEqual(post(p)[0],400)

    def test_formula_no_cache(self):
        f=file(book([['code','amount'],['abc','=1+1']]))
        status,body=post(dict(files=[f,f]))
        self.assertEqual(status,200)
        self.assertIn('公式无可读结果',json.loads(body)['t'][0]['errors']['2']['1'])

    def test_concurrent_same_filename(self):
        def case(label):
            p=payload(label)
            status,body=post(p,'/compare')
            self.assertEqual(status,200)
            key='/'.join(json.loads(body)['items'][0]['ids'])
            p['notes'][key]=['已核实','='+label]
            status,body=post(p,'/export')
            self.assertEqual(status,200)
            w=load_workbook(BytesIO(body))
            self.assertEqual(len(w.worksheets),5)
            self.assertEqual(w.worksheets[1]['K2'].data_type,'s')
            self.assertEqual(w.worksheets[1]['K2'].value,'='+label)
            return str([list(s.values) for s in w])
        with ThreadPoolExecutor(2) as pool:
            a,b=pool.map(case,['RED_246','BLUE_369'])
        self.assertNotIn('BLUE_369',a)
        self.assertNotIn('RED_246',b)

    def test_cleanup(self):
        with tempfile.TemporaryDirectory() as td,patch.object(tempfile,'tempdir',td):
            self.assertEqual(post(payload(),'/export')[0],200)
            bad=payload()
            bad['files'][1]=file(b'damaged')
            self.assertEqual(post(bad)[0],400)
            self.assertEqual(list(Path(td).iterdir()),[])
            real=subprocess.run
            def crash(cmd,**kwargs):
                return real([sys.executable,'-c',
                    "import os;open('partial','wb').write(b'partial');os._exit(9)"],**kwargs)
            with patch.object(app.subprocess,'run',crash):
                self.assertEqual(post(payload())[0],503)
            self.assertEqual(list(Path(td).iterdir()),[])
            def slow(cmd,**kwargs):
                kwargs['timeout']=0.4
                return real([sys.executable,'-c',
                    "import time;open('partial','wb').write(b'partial');time.sleep(5)"],**kwargs)
            with patch.object(app.subprocess,'run',slow):
                self.assertEqual(post(payload())[0],504)
            self.assertEqual(list(Path(td).iterdir()),[])

    def test_active_xml_rejected(self):
        raw=book([['id'],['value']])
        buf=BytesIO()
        with ZipFile(BytesIO(raw)) as src, ZipFile(buf,'w') as dest:
            for name in src.namelist():
                data=src.read(name)
                if name=='[Content_Types].xml':
                    data=b'<!DOCTYPE Types>'+data
                dest.writestr(name,data)
        self.assertEqual(post(dict(files=[file(buf.getvalue())]*2))[0],400)

    def test_local_and_public_banner(self):
        for mode in (False,True):
            with patch.object(app,'PUBLIC',mode):
                body=app.application(dict(HTTP_HOST=app.url.netloc,REQUEST_METHOD='GET',PATH_INFO='/'),
                                     lambda status,headers:None)[0]
                self.assertEqual(b'data-mode="public"' in body,mode)
