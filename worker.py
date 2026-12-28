"""One JSON request per process. File names are labels, never paths."""
import base64
from io import BytesIO
import json
from pathlib import Path
import re
import sys
from zipfile import ZipFile, ZIP_DEFLATED, ZIP_STORED

from defusedxml import ElementTree
from core import inspect, compare, STATES, select_rows
from report import export

ROOT = Path(__file__).resolve().parent
MAX_FILE = 10_000_000
XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'


class Invalid(ValueError):
    pass


def upload(f):
    name=f['name']
    if (not isinstance(name,str) or len(name)>255 or not name.lower().endswith('.xlsx')
            or not name[:-5].strip(' .') or re.search(r'[\\/:\x00-\x1f\x7f]',name)):
        raise Invalid('请选择安全的 .xlsx 文件名 / Use a safe .xlsx filename')
    encoded=f['data']
    if not isinstance(encoded,str) or len(encoded)>4*((MAX_FILE+2)//3):
        raise Invalid('每份限 10 MB / 10 MB per file')
    data=base64.b64decode(encoded,validate=True)
    if not 0<len(data)<=MAX_FILE:
        raise Invalid('每份须非空且不超过 10 MB / Empty file or over 10 MB')
    if not data.startswith(b'PK\x03\x04'):
        raise Invalid('无法识别 .xlsx 文件 / Invalid .xlsx file')
    with ZipFile(BytesIO(data)) as z:
        parts=z.infolist()
        if len(parts)>2048 or sum(p.file_size for p in parts)>20_000_000:
            raise Invalid('工作簿解压超过 20 MB 或部件过多 / Workbook too large or too many parts')
        names=set()
        for part in parts:
            key=part.filename.lower()
            if (key in names or key.startswith('/') or '..' in key.split('/') or '\\' in key
                    or part.flag_bits & 1 or part.compress_type not in (ZIP_STORED,ZIP_DEFLATED)
                    or any(x in key for x in ('vbaproject','macrosheets/','activex/','embeddings/'))):
                raise Invalid('不支持含宏、嵌入对象或异常结构的文件 / Unsupported active or invalid content')
            names.add(key)
        manifest=ElementTree.fromstring(z.read('[Content_Types].xml'),forbid_dtd=True)
        types={x.get('PartName'):x.get('ContentType','') for x in manifest}
        if types.get('/xl/workbook.xml')!=XLSX or any(
                re.search('macro|vba|activex|oleobject',x.get('ContentType',''),re.I) for x in manifest):
            raise Invalid('仅接受无宏 .xlsx / Only macro-free .xlsx files are accepted')
        if z.testzip():
            raise Invalid('文件损坏 / Corrupt workbook')
    return data


def run(path,p):
    files=p['files']
    if not isinstance(files,list) or len(files)!=2:
        raise Invalid('请提交两份表格 / Two files required')
    tables=[]
    for side,f in zip('AB',files):
        demo=f.get('demo')
        if demo!=files[0].get('demo') or (('data' in f)!=('data' in files[0])):
            raise Invalid('两表来源不一致 / Inconsistent inputs')
        if 'data' in f and not demo:
            data=upload(f)
        elif 'data' not in f and demo in ('basic','advanced'):
            data=(ROOT/'examples'/('advanced_'*(demo=='advanced')+side+'.xlsx')).read_bytes()
        else:
            raise Invalid('请选择两份文件或示例 / Choose two files or a demo')
        try:
            table=inspect(data,f['sheet'],f['header'],f.get('end',0),f.get('start',0))
        except ValueError as exc:
            if str(exc) in ('请选择有效的工作表','数据区域过大，请清理空行空列','请检查表头和明细范围','请检查表头行、明细首行和末行'):
                raise Invalid(side+' · '+str(exc)) from exc
            raise
        tables.append(dict(table,name=f['name']))
    if path=='/inspect':
        result=dict(t=tables,states=STATES)
    else:
        if p.get('confirmed') is not True or len(p.get('excluded',[]))!=2:
            raise Invalid('请先预览并确认排除范围 / Confirm scope first')
        tables=[select_rows(t,s,e) for t,s,e in zip(tables,'AB',p['excluded'])]
        result=compare(tables,p['pairs'],preview=path=='/profile',summary_fields=p.get('summaryFields',[]))
        if path=='/export':
            for d in result['items']:
                d['status'],d['note']=p['notes'].get('/'.join(d['ids']),[STATES[0],''])
                if d['status'] not in STATES or not isinstance(d['note'],str) or len(d['note'])>1000:
                    raise Invalid('核查信息无效 / Invalid review')
            return export(tables,p['pairs'],result,p.get('lang','zh'))
    return json.dumps(result,ensure_ascii=False).encode()


if __name__=='__main__':
    if sys.platform.startswith('linux'):
        import resource
        resource.setrlimit(resource.RLIMIT_AS,(320*1024**2,)*2)
    try:
        output=run(sys.argv[1],json.load(sys.stdin.buffer))
    except Invalid as exc:
        output=('!'+str(exc)).encode()
    except Exception:
        output='!文件或参数无效，请检查工作表和 .xlsx 格式 / Invalid workbook or settings'.encode()
    sys.stdout.buffer.write(output)
