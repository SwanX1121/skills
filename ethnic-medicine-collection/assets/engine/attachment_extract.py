import os,re,hashlib
from pathlib import Path
ROOT=Path(os.environ['MED_RUN_ROOT'])

import pymupdf
import openpyxl,xlrd
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph
from openpyxl.utils import get_column_letter

def docx_blocks(p):
    d=Document(p);bs=[]
    for child in d.element.body.iterchildren():
        if child.tag.endswith('}p'):
            text=Paragraph(child,d).text
            if text.strip():bs.append(text)
        elif child.tag.endswith('}tbl'):
            tb=Table(child,d)
            bs.append('【表格】')
            for i,row in enumerate(tb.rows,1):bs.append(f'第{i}行：'+'；'.join(f'{get_column_letter(j)}列={cell.text}' for j,cell in enumerate(row.cells,1)))
    return bs

def extract(a):
    p=ROOT/a['path'];r=dict(a,status='失败',blocks=[],ocr_pages=[],page_count=None)
    if not p.exists():r['error']='官网附件未下载成功（或网页含无效本地 file 链接）';return r
    r['sha256']=hashlib.sha256(p.read_bytes()).hexdigest();r['bytes']=p.stat().st_size
    ext=p.suffix.lower()
    try:
        if ext in ['.wps','.doc']:
            p=ROOT/'audit/converted'/(p.stem+'.docx')
            if not p.exists():raise ValueError('旧格式转换未完成')
            r['blocks']=docx_blocks(p);r['method']='WPS只读打开并另存DOCX；python-docx按原顺序提取段落和表格'
        elif ext=='.docx':r['blocks']=docx_blocks(p);r['method']='python-docx段落与表格'
        elif ext in ['.xlsx','.xls','.et']:
            magic=p.read_bytes()[:4];bs=[]
            if magic==b'PK\x03\x04':
                wb=openpyxl.load_workbook(p.open('rb'),data_only=True);wf=openpyxl.load_workbook(p.open('rb'),data_only=False)
                r['sheets']=[{'name':s.title,'rows':s.max_row,'columns':s.max_column} for s in wb]
                for s in wb:
                    bs.append('【工作表：'+s.title+'】')
                    for row in s:
                        cells=[]
                        for c in row:
                            v=c.value
                            if v is None and wf[s.title][c.coordinate].data_type=='f':v='公式（无缓存值）：'+wf[s.title][c.coordinate].value
                            if v is not None:cells.append(f'{c.coordinate}={v}')
                        if cells:bs.append('；'.join(cells))
            else:
                wb=xlrd.open_workbook(p);r['sheets']=[{'name':s.name,'rows':s.nrows,'columns':s.ncols} for s in wb.sheets()]
                for s in wb.sheets():
                    bs.append('【工作表：'+s.name+'】')
                    for i in range(s.nrows):
                        cells=[]
                        for j in range(s.ncols):
                            c=s.cell(i,j);v=c.value
                            if c.ctype==xlrd.XL_CELL_DATE:v=xlrd.xldate_as_datetime(v,wb.datemode).isoformat(sep=' ')
                            elif c.ctype==xlrd.XL_CELL_NUMBER and v==int(v):v=int(v)
                            if v!='':cells.append(f'{get_column_letter(j+1)}{i+1}={v}')
                        if cells:bs.append('；'.join(cells))
            r['blocks']=bs;r['method']='openpyxl/xlrd；全部工作表，非空单元格含原坐标，空单元格由坐标保留位置'
        elif ext=='.pdf':
            d=pymupdf.open(p);r['page_count']=len(d);bs=[]
            for i,page in enumerate(d):
                bs.append(f'【第{i+1}页】');text=page.get_text('text',sort=True)
                if len(re.sub(r'\s','',text))<25 and page.get_images():
                    r['ocr_pages'].append(i+1);bs.append(f'【待OCR：原文件第{i+1}页】')
                else:
                    words=sorted(page.get_text('words'),key=lambda w:(round(w[3]/3)*3,w[0]))
                    lines=[]
                    for w in words:
                        if not lines or abs(lines[-1][0]-w[3])>3:lines.append([w[3],[w]])
                        else:lines[-1][1].append(w)
                    for y,ws in lines:
                        ws.sort(key=lambda w:w[0]);line='';right=None
                        for w in ws:
                            gap=w[0]-right if right is not None else 0
                            line+= ('\t' if gap>16 else ' ' if gap>2 else '')+w[4];right=w[2]
                        if line.strip():bs.append(line)
            r['blocks']=bs;r['method']='PyMuPDF全页文字，依纵坐标恢复同行、横坐标排列；列间大空白以制表符保留，复杂合并表需人工核对；扫描页单独OCR'
        else:raise ValueError('不支持的格式：'+ext)
        r['status']='待OCR' if r['ocr_pages'] else ('已解析（自动）' if r['blocks'] else '空文档待核查')
        r['text_chars']=sum(map(len,r['blocks']))
    except Exception as e:r['error']=type(e).__name__+': '+str(e)
    return r
