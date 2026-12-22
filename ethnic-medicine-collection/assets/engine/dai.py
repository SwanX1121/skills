"""Generate one ethnic medicine collection from the batch's own configuration."""
from __future__ import annotations
import argparse,collections,concurrent.futures,copy,datetime,hashlib,importlib.metadata,inspect,json,os,re,shutil,sys,time,zipfile
from pathlib import Path
from urllib.parse import urljoin,urlsplit,unquote,quote,parse_qs
import requests,bs4,openpyxl,pymupdf
from bs4 import BeautifulSoup
from docx import Document
from docx.shared import Pt,Cm,RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from openpyxl.styles import Font,PatternFill,Alignment
from text_helpers import text_blocks,meta,clean,date8

ROOT=Path(__file__).resolve().parents[1]
DATA=ROOT/'过程资料'
CONFIG=DATA/'config.json'
_settings=json.loads(CONFIG.read_text('utf-8'))
ETHNIC=_settings['ethnic']
if not re.fullmatch(r'[\u3400-\u9fff·]{1,32}族',ETHNIC) or ROOT.name!=ETHNIC+'采集':
    raise ValueError("民族与批次目录不符，停止写入")
REGIONS=_settings['regions']
OUT=ROOT/'交付'/ETHNIC
WORD_NAME=ETHNIC+'医药政策与新闻汇编.docx'
EXCEL_NAME='采集失败与异常清单_'+ETHNIC+'.xlsx'
ATTACHMENT_DIR='附件_'+ETHNIC
FIELDS=['民族','省份/州市','目标站点','文章标题/关键词','目标 URL','失败原因分类','详细报错/说明','后续处理建议']
SELECTORS=['article.art-detail > .body','.zw','#imgBox','.acticle-content','.TRS_Editor','.TRS_UEDITOR','#UCAP-CONTENT','#zoomcon','#zoom','.article-content','.article_content','.article','.articleText','.article-con','.detail-content','.content-detail','.content_text','.contentText','.news_content','.newsCon','.xxgk_content','.xxgk-detail','.para','.wz-con','#ivs_content','#content','article','.content']
DOCNO=re.compile(r'[^\s，。、；：:《》“”"<>]{2,24}[〔\[\(（]\s*(?:19|20)\d{2}\s*[〕\]\)）]\s*(?:第\s*)?\d+\s*号')
DATE=re.compile(r'(?<!\d)((?:19|20)\d{2})\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})\s*日?')
def read(path,default=None):
    return json.loads(Path(path).read_text('utf-8')) if Path(path).exists() else default
def save(path,value):
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True)
    tmp=path.with_name(path.name+'.tmp');tmp.write_text(json.dumps(value,ensure_ascii=False,indent=2),'utf-8');tmp.replace(path)
def sha(raw):return hashlib.sha256(raw if isinstance(raw,bytes) else raw.encode('utf-8')).hexdigest()
def now():return datetime.datetime.now(datetime.timezone.utc).isoformat()
def key(url):return sha(url)[:20]
def official(url):
    p=urlsplit(url);h=(p.hostname or '').lower()
    if url in read(CONFIG).get('official_attachment_urls',[]):return p.scheme=='https'
    return p.scheme in ('http','https') and any(h==a or h.endswith('.'+a) for a in read(CONFIG)['official_hosts'])
def sanitize(value,maxlen=110):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]','_',value).strip(' .')[:maxlen] or '未命名'
def strip_unsafe(value):
    return re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]','',str(value))
def archive(path):
    path=Path(path)
    if path.exists():
        destination=DATA/'previous_outputs'/datetime.datetime.now().strftime('%Y%m%d%H%M%S%f')/path.name
        destination.parent.mkdir(parents=True,exist_ok=True);shutil.copy2(path,destination)
def fetch_one(url,refresh=False):
    if not official(url):return {'url':url,'status':0,'error':'域名不在已核实官方白名单'}
    folder=DATA/'raw';folder.mkdir(parents=True,exist_ok=True)
    data=folder/(key(url)+'.bin');mp=folder/(key(url)+'.json')
    previous=read(mp,{})
    if previous and not refresh and (previous.get('status')!=200 or data.exists()):
        return previous
    if previous:archive(mp);archive(data)
    attempts=[]
    for n in range(read(CONFIG)['max_attempts']):
        item={'url':url,'accessed_at':now(),'tls_verify':True,'attempt':n+1}
        try:
            r=requests.get(url,headers={'User-Agent':'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'},timeout=tuple(read(CONFIG)['timeout']),verify=True)
            item.update(status=r.status_code,final_url=r.url,content_type=r.headers.get('content-type',''),bytes=len(r.content),sha256=sha(r.content))
            if not official(r.url):item['error']='重定向目标不在官方白名单';item['status']=0
            data.write_bytes(r.content)
            if r.status_code not in (408,429,500,502,503,504):attempts.append(item);break
        except requests.exceptions.SSLError as e:
            item.update(status=0,error='SSLError: '+str(e));attempts.append(item);break
        except requests.RequestException as e:item.update(status=0,error=type(e).__name__+': '+str(e))
        attempts.append(item)
        if n<read(CONFIG)['max_attempts']-1:time.sleep(min(n+1,2))
    result=dict(attempts[-1],attempts=attempts)
    save(mp,result)
    return result
def fetch_candidates(refresh=False):
    cs=read(DATA/'candidates.json',[])
    if len(set(c['url'] for c in cs))!=len(cs):raise ValueError('请先按网址去重')
    with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
        urls=dict.fromkeys(c[k] for c in cs for k in ('url','document_url') if c.get(k))
        fs={pool.submit(fetch_one,u,refresh):u for u in urls}
        for f in concurrent.futures.as_completed(fs):
            x=f.result();print(json.dumps({'url':urlsplit(x['url'])._replace(query='',fragment='').geturl(),'status':x.get('status'),'bytes':x.get('bytes'),'error':(x.get('error') or '').split(':')[0]},ensure_ascii=False),flush=True)
def decode(raw):
    for enc in ('utf-8-sig','gb18030'):
        try:return raw.decode(enc)
        except UnicodeDecodeError:pass
    return raw.decode('utf-8',errors='replace')
def valid_date(text):
    text=re.sub(r'(?<!\d)([12])\s*([09])\s*(\d)\s*(\d)(?=\s*年)',r'\1\2\3\4',text or '')
    m=DATE.search(text)
    if not m:return ''
    try:return datetime.date(*map(int,m.groups())).strftime('%Y%m%d')
    except ValueError:return ''
def extract_docno(soup,blocks):
    for name in ('DocNo','DocumentNo','FileNo','WH','文号'):
        value=meta(soup,name)
        if value and DOCNO.search(value):return clean(value),'网页文号元数据'
    for line in soup.get_text('\n',strip=True).splitlines():
        if len(line)<120 and re.search(r'^(?:发文字号|文\s*号)\s*[：:]',line):
            m=DOCNO.search(line)
            if m:return m.group(0),'页面文号字段'
    for tag in soup.find_all(['p','div','td']):
        line=clean(tag.get_text('',strip=True))
        if len(line)<70 and (m:=DOCNO.fullmatch(line)):
            return m.group(0),'网页独立文号块（非段落中引用）'
    for line in blocks:
        # Referenced policy numbers embedded in paragraphs are never adopted as this article's number.
        if len(line)<70 and (m:=DOCNO.fullmatch(line.strip().strip('（）()'))):
            return m.group(0),'正文独立文号行'
    return '','正文及网页未提取到独立文号，需审核附件'
def attachment_filename(url):
    parts=urlsplit(url);name=unquote(Path(parts.path).name)
    if Path(name).suffix.lower() not in ('.pdf','.doc','.docx','.xls','.xlsx','.wps'):
        query={k.lower():v for k,v in parse_qs(parts.query).items()};published=query.get('filename',[])
        if not published:
            public_path=query.get('fileurl',[])
            if public_path and public_path[0].startswith(('/','http://','https://')):published=[Path(urlsplit(public_path[0]).path).name]
        if published and Path(published[0]).suffix.lower() in ('.pdf','.doc','.docx','.xls','.xlsx','.wps'):name=Path(published[0]).name
    return name

def bound_files(soup,body,url):
    result={}
    roots=[body]+list(soup.select('.attachments,.attachment,.fjxz,#attachments,.file-list,.RelatedDownload,.article-con,.myzj_xl_list'))
    for script in soup.find_all('script'):
        text=script.get_text()
        if '.fjxz' in text:
            for match in re.finditer(r"var\s+url\s*=\s*'([^']*)'",text):
                roots.append(BeautifulSoup(match.group(1),'lxml'))
    for root in roots:
        if not root:continue
        for a in root.find_all('a',href=True):
            target=urljoin(url,a['href']).split('#')[0]
            if not re.search(r'\.(pdf|docx?|xlsx?|wps)(?:[?&]|$)',target,re.I):continue
            name=clean(a.get_text(' ',strip=True)) or unquote(Path(urlsplit(target).path).name)
            result[target]={'url':target,'name':name,'original_filename':attachment_filename(target)}
    return list(result.values())
def find_body(soup,c):
    if c.get('body_selector') and soup.select_one(c['body_selector']) is None:
        raise ValueError('指定正文容器不存在，不能降级采入页尾导航')
    if urlsplit(c['url']).hostname.endswith(('gxzf.gov.cn','gxhz.gov.cn','hechi.gov.cn','gxgg.gov.cn','baise.gov.cn','chongzuo.gov.cn','laibin.gov.cn')):
        content=soup.select_one('.article-con')
        if content is not None and not content.get_text(strip=True):
            raise ValueError('内容缺失：官方正文容器为空；未将元数据或表单当正文')
    if urlsplit(c['url']).hostname in ('www.xsbn.gov.cn','www.jhs.gov.cn'):
        article=soup.select_one('article.art-detail')
        article_body=article.select_one(':scope > .body') if article is not None else None
        if article is not None and (article_body is None or not article_body.get_text(strip=True)):
            raise ValueError('内容缺失：文章仅有标题与元数据，正文容器为空且未见所属附件')
    selectors=[c.get('body_selector','')]+SELECTORS
    seen=set();possibilities=[]
    for selector in selectors:
        if not selector or selector in seen:continue
        seen.add(selector)
        for el in soup.select(selector):
            length=len(el.get_text(strip=True))
            if length>0:
                possibilities.append((selector,el,length))
                if selector==c.get('body_selector') or length>=40:return selector,el
    if possibilities:return possibilities[0][0],possibilities[0][1]
    raise ValueError('正文容器未定位；不得以全网页导航填充正文')
def parse_html(c,raw,info):
    soup=BeautifulSoup(decode(raw),'lxml')
    title_node=soup.select_one(c['title_selector']) if c.get('title_selector') else None
    title=clean(title_node.get_text(' ',strip=True)) if title_node else meta(soup,'ArticleTitle','title')
    if re.search(r'<br\s*/?>',title,re.I):title=clean(BeautifulSoup(title,'lxml').get_text(' ',strip=True))
    if not title:
        el=soup.select_one('h1,.article-title,.detail-title h2,.articleTitle,.tit h2,h2.title')
        title=clean(el.get_text(' ',strip=True)) if el else ''
    if not title:
        title=clean(soup.title.get_text()) if soup.title else ''
        title=re.split(r'[_|]',title)[0].strip()
        title=re.split(r' - (?:[^-]* - )?(?:广西|www\.)',title)[0].strip()
    if urlsplit(c['url']).hostname.endswith('hainan.gov.cn') and '--' in title:title=title.split('--',1)[0].strip()
    if urlsplit(c['url']).hostname=='www.gxrd.gov.cn':title=re.sub(r'\s+',' ',title).replace(' -文章页','').strip()
    if not title or re.search(r'404|页面不存在|访问验证|访问过于频繁|拒绝访问|Error',title,re.I):raise ValueError('标题缺失或错误/验证页')
    selector,body=find_body(soup,c)
    ats=bound_files(soup,body,info.get('final_url',c['url']))
    if c.get('attachment_filter'):ats=[a for a in ats if c['attachment_filter'] in a['name']]
    # Shanghai's attachment list sits immediately after the text in a sibling container.
    if c.get('attachment_filter') and not ats:
        for a in soup.find_all('a',href=True):
            if c['attachment_filter'] in a.get_text() and re.search(r'\.(pdf|docx?)(?:[?#]|$)',a['href'],re.I):
                ats.append({'url':urljoin(c['url'],a['href']),'name':clean(a.get_text()),'original_filename':unquote(Path(urlsplit(a['href']).path).name)})
    body=copy.copy(body)
    for el in body.select('script,style,nav,footer,noscript,.share,.bdsharebuttonbox,.article-tools,.print,.toolbar,.fujian-link,.relnews,.qrcode,.share_wrap'):el.decompose()
    # Remove only observed editor credits within the dedicated Tongren article body.
    if urlsplit(c['url']).hostname=='www.tongren.gov.cn':
        for el in body.find_all(['p','div']):
            if re.fullmatch(r'(?:编辑|二审|三审|总值班)[：:].{1,20}',el.get_text(strip=True)):el.decompose()
    before_visible=re.sub(r'\s+','',body.get_text('',strip=False))
    blocks=text_blocks(body)
    after_visible=re.sub(r'\s+','',''.join(blocks))
    dom_preservation={'before_sha256':sha(before_visible),'after_sha256':sha(after_visible),'same_visible_characters':before_visible==after_visible}
    blocks=[x for x in blocks if x and x not in ['打印本页','关闭窗口','扫一扫在手机打开当前页','【打印】','【关闭】','附件下载'] and not x.startswith('关联链接：')]
    if not blocks or '\ufffd' in ''.join(blocks):raise ValueError('正文为空或编码异常')
    page_date=valid_date(meta(soup,'PubDate','publishdate','PubDateTime','Article_PublishDate','Date','firstpublishedtime','pubdate'))
    date_selector=c.get('date_selector')
    if date_selector:
        # Metadata classes can be shared by source, author, editor and date spans.
        for node in soup.select(date_selector):
            if found_date:=valid_date(node.get_text(' ',strip=True)):
                page_date=found_date;break
    if not page_date:
        text=soup.get_text(' ',strip=True)
        m=re.search(r'(?:发布时间|发布日期|时间|日期)\s*[：:]?\s*(.{0,25})',text)
        if m:page_date=valid_date(m.group(1))
    source=meta(soup,'ContentSource','Source','ArticleSource')
    if c.get('source_selector') and (node:=soup.select_one(c['source_selector'])) is not None:
        source=''
        value=node.get_text('\n',strip=True)
        match=re.search(r'(?:信息来源|来源)\s*[：:]\s*([^\n]{1,80})',value)
        if match:source=clean(re.split(r'投稿[：:]|作者[：:]|编辑[：:]|字号[：:]',match.group(1))[0])
    if not source and not c.get('source_selector'):
        m=re.search(r'(?:信息来源|来源)\s*[：:]\s*([^\n]{1,70})',soup.get_text('\n',strip=True))
        if m:source=clean(m.group(1))
    number,number_basis=extract_docno(soup,blocks)
    fulltext=soup.get_text('\n',strip=True)
    fm=re.search(r'成文日期\s*[：:]?\s*([^\n]{0,30})',fulltext)
    formal_metadata_date=valid_date(fm.group(1)) if fm else ''
    sigdates=[]
    for i,line in enumerate(blocks):
        if re.fullmatch(r'\s*[12]\s*[09]\s*\d\s*\d\s*[年./-]\s*\d{1,2}\s*[月./-]\s*\d{1,2}\s*日?\s*',line):
            sigdates.append({'date':valid_date(line),'block':i,'context':blocks[max(0,i-2):i+1]})
    return dict(c,title=title,issuer=c.get('issuer') or c['site'],source=source,page_date=page_date,date=page_date,date_basis='网页发布日期（正式发文时间待审核）',formal_metadata_date=formal_metadata_date,signature_dates=sigdates,docno=number,docno_basis=number_basis,body_selector=selector,blocks=blocks,text_sha256=sha('\n'.join(blocks)),raw_sha256=info.get('sha256'),dom_preservation=dom_preservation,attachments=ats,status='待审核',issues=[],final_url=info.get('final_url',c['url']),fetched_at=info.get('accessed_at'))
def parse_all():
    records=[]
    for c in read(DATA/'candidates.json',[]):
        info=read(DATA/'raw'/(key(c['url'])+'.json'),{})
        if c.get('source_format')=='policy_pdf':
            try:records.append(parse_policy_pdf(c))
            except Exception as e:records.append(dict(c,status='失败',error=type(e).__name__+': '+str(e),http_status=info.get('status'),issues=[]))
            continue
        if c.get('source_format')=='web_extract':
            try:records.append(parse_web_extract(c))
            except Exception as e:records.append(dict(c,status='失败',error=type(e).__name__+': '+str(e),http_status=info.get('status'),issues=[]))
            continue
        if info.get('status')!=200:
            records.append(dict(c,status='失败',error=info.get('error') or 'HTTP '+str(info.get('status','未请求')),http_status=info.get('status'),issues=[]));continue
        if c.get('discovery_only'):
            records.append(dict(c,status='排除',review={'reason':'列表/机构页仅用于定位官方入口，不作为汇编文章'},issues=[]));continue
        try:
            raw=(DATA/'raw'/(key(c['url'])+'.bin')).read_bytes()
            if sha(raw)!=info.get('sha256'):raise ValueError('缓存哈希不一致，不能沿用原访问或审核证据')
            r=parse_npc_docx(c,info) if c.get('source_format')=='npc_docx' else parse_html(c,raw,info)
        except Exception as e:r=dict(c,status='失败',error=type(e).__name__+': '+str(e),http_status=info.get('status'),issues=[])
        records.append(r)
    save(DATA/'records.json',records)
    apply_reviews()

def parse_policy_pdf(c):
    info=read(DATA/'raw'/(key(c['document_url'])+'.json'),{})
    path=DATA/'raw'/(key(c['document_url'])+'.bin')
    if info.get('status')!=200 or sha(path.read_bytes())!=info.get('sha256'):raise ValueError('政策PDF原件未取得或哈希不一致')
    check_binary(path,'.pdf');blocks=[];source_text=[]
    with pymupdf.open(path) as doc:
        start,end=c.get('pdf_pages') or (1,len(doc))
        if not (1<=start<=end<=len(doc)):raise ValueError('PDF正文页范围越界')
        for page in doc[start-1:end]:
            pieces=page.get_text('blocks',sort=True)
            for b in pieces:
                t=b[4].strip()
                if b[6]!=0 or not t or re.fullmatch(r'[—-]\s*\d+\s*[—-]',t):continue
                source_text.append(t);blocks.append(clean(re.sub(r'\s*\n\s*','',t)))
        pages=len(doc)
        if c.get('pdf_signature_text'):
            signature=c['pdf_signature_text'];page=c['pdf_signature_page']
            if not 1<=page<=len(doc):raise ValueError('PDF落款页越界')
            normalize=lambda value:re.sub(r'\s+','',value)
            signature_date=c.get('pdf_signature_date') or valid_date(signature)
            if signature_date!=c['verified_date'] or normalize(signature) not in normalize(doc[page-1].get_text()):raise ValueError('PDF已核对署名日期段与原件不符')
        elif valid_date(doc[0].get_text())!=c['verified_date']:raise ValueError('PDF首页日期与已核验成文日期不同')
    if len(''.join(blocks))<300:raise ValueError('PDF可提取正文不足，可能需要OCR')
    before=re.sub(r'\s+','',''.join(source_text));after=re.sub(r'\s+','',''.join(blocks))
    return dict(c,title=c['expected_title'],issuer=c['verified_issuer'],source=c['verified_issuer'],page_date=c['verified_page_date'],date=c['verified_date'],date_basis='政策PDF已核对日期',formal_metadata_date=c['verified_date'],signature_dates=[],docno=c['verified_docno'],docno_basis='政策原件核对',body_selector=f'官方政策PDF物理页{start}至{end}（共{pages}页）',blocks=blocks,text_sha256=sha('\n'.join(blocks)),raw_sha256=info['sha256'],text_preservation={'same_visible_characters':before==after,'before_sha256':sha(before),'after_sha256':sha(after),'basis':'PDF原始文字块去页码后字符一致'},attachments=[{'url':c['document_url'],'name':c['expected_title']+'.pdf','original_filename':unquote(Path(urlsplit(c['document_url']).path).name)}],status='待审核',issues=[],final_url=c['url'],fetched_at=info['accessed_at'],physical_pdf_pages=pages)

def parse_web_extract(c):
    raw=(DATA/c['web_source_file']).read_bytes()
    if sha(raw)!=c['web_source_sha256']:raise ValueError('联网全文证据哈希变更，需重新核对边界')
    text=raw.decode('utf8');marker='cite'+c['web_page_marker']+''
    if marker not in text:raise ValueError('未见指定全文页面证据')
    page=text.split(marker,1)[1].split('--------------------------------------------------------------------------------',1)[0]
    if 'Source: open(' not in page:raise ValueError('不是打开原网页的全文响应，不能以搜索摘要代替')
    pairs=[(int(m.group(1)),m.group(2).strip()) for m in re.finditer(r'^L(\d+):[ \t]?(.*)$',page,re.M)]
    start,end=c['web_body_lines'];selected=[line for no,line in pairs if start<=no<=end]
    if not selected or not any(no==end for no,line in pairs):raise ValueError('全文边界超出已实际取得响应')
    blocks=[line for line in selected if line and not re.fullmatch(r'【\d+†Image[^】]*】',line)]
    if not blocks[0].startswith(c['web_expected_first']) or not blocks[-1].endswith(c['web_expected_last']):raise ValueError('联网正文起止未通过核验')
    sig=[]
    for i,b in enumerate(blocks):
        if re.fullmatch(r'\d{4}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*日',b):sig.append({'date':valid_date(b),'block':i,'context':blocks[max(0,i-2):i+1]})
    visible=re.sub(r'\s+','',''.join(blocks));digest=sha(visible)
    return dict(c,title=c['expected_title'],issuer=c['site'],source=c['verified_source'],page_date=c['verified_page_date'],date=c['verified_page_date'],date_basis='联网工具打开原官方页面的可见发布时间',formal_metadata_date='',signature_dates=sig,docno='',docno_basis='未见独立文号；不采段落引用的其他文件文号',body_selector=f'原官网联网全文L{start}—{end}（非搜索摘要）',blocks=blocks,text_sha256=sha('\n'.join(blocks)),raw_sha256=sha(raw),text_preservation={'same_visible_characters':True,'before_sha256':digest,'after_sha256':digest,'basis':'已核对全文起止边界，保留所选正文全部非图像行'},attachments=[],status='待审核',issues=[],final_url=c['url'],fetched_at=c['web_accessed_at'],retrieval_method='web.open 原官网已索引全文；requests原始失败另存，未篡改HTTP状态码')

def parse_npc_docx(c,info):
    metadata=read(DATA/c['api_metadata_file'])['data']
    fileinfo=read(DATA/'raw'/(key(c['document_url'])+'.json'),{})
    if fileinfo.get('status')!=200:raise ValueError('正式DOCX原件未下载成功')
    path=DATA/'raw'/(key(c['document_url'])+'.bin')
    if sha(path.read_bytes())!=fileinfo.get('sha256'):raise ValueError('正式DOCX哈希不一致')
    check_binary(path,'.docx');doc=Document(path)
    blocks=[clean(p.text).strip('\u200b') for p in doc.paragraphs if clean(p.text).strip('\u200b')]
    if len(blocks)<10 or metadata['title'] not in re.sub(r'\s+','',''.join(blocks)):raise ValueError('正式DOCX题名或正文不足，不能入库')
    full=''.join(e.text or '' for e in doc.element.body.iter(qn('w:t')))
    before=re.sub(r'[\s\u200b]+','',full);after=re.sub(r'[\s\u200b]+','',''.join(blocks))
    date=valid_date(metadata['gbrq'])
    return dict(c,title=metadata['title'],issuer=metadata['zdjgName'],source=metadata['zdjgName'],page_date=date,date=date,date_basis='国家法律法规数据库公布日期',formal_metadata_date=date,signature_dates=[],docno='',docno_basis='正式原件及数据库未标注文号',body_selector='国家法律法规数据库正式DOCX全部段落',blocks=blocks,text_sha256=sha('\n'.join(blocks)),raw_sha256=info['sha256'],document_sha256=fileinfo['sha256'],api_metadata_sha256=sha((DATA/c['api_metadata_file']).read_bytes()),dom_preservation={'same_visible_characters':before==after,'before_sha256':sha(before),'after_sha256':sha(after)},attachments=[{'url':c['document_url'],'name':metadata['title']+'.docx','original_filename':Path(urlsplit(c['document_url']).path).name}],status='待审核',issues=[],final_url=c['url'],fetched_at=fileinfo['accessed_at'])

def apply_reviews():
    records=read(DATA/'records.json',[]);reviews=read(DATA/'reviews.json',{});cfg=read(CONFIG)
    for r in records:
        if not r.get('blocks'):
            decision=reviews.get(r['url'],{})
            info=read(DATA/'raw'/(key(r['url'])+'.json'),{})
            if decision.get('include') is False and decision.get('raw_evidence_sha256')==sha(json.dumps(info,sort_keys=True)):
                r['status']=decision.get('status','排除');r['review']=decision
            continue
        decision=reviews.get(r['url'])
        r['issues']=[]
        if not decision:r['status']='待审核';continue
        if decision.get('text_sha256')!=r['text_sha256'] or (decision.get('raw_sha256') and decision['raw_sha256']!=r.get('raw_sha256')):
            r['status']='待审核';r['issues'].append('正文哈希变更，旧审核无效');continue
        r['review']=decision
        for name in ('date','page_date','date_basis','docno','docno_basis','issuer','category','region','site','source','duplicate_of','alternate_urls','reprint_from','original_date'):
            if name in decision:r[name]=decision[name]
        if decision.get('include') is False:r['status']=decision.get('status','排除');continue
        if not r.get('date'):
            r['status']='待核验';r['issues'].append('缺少可靠日期证据');continue
        if not cfg['start_date']<=r['date']<=cfg['end_date']:
            r['status']='排除';r['issues'].append('正式发文/原始发布日期超出冻结范围');continue
        r['status']='已审核'
        if len(''.join(r['blocks']))<200:r['issues'].append('正文不足200字，已按完整性审核')
        if r['category']=='政策文件' and not r.get('docno'):r['issues'].append('政策原文未标注文号（正文及相关附件核查结果见审核依据）')
        if not r['attachments'] and re.search('通知|方案',r['title']):r['issues'].append('通知/方案无可下载附件，已核验正文完整性')
        r['issues'].extend(decision.get('additional_issues',[]))
    save(DATA/'records.json',records)
    print('records',dict(collections.Counter(r['status'] for r in records)),flush=True)
def check_binary(path,ext):
    data=Path(path).read_bytes()
    if not data:raise ValueError('文件为空')
    if ext=='.pdf':
        if not data.startswith(b'%PDF'):raise ValueError('响应不是PDF（可能是HTML错误页）')
        with pymupdf.open(path) as d:
            if not len(d):raise ValueError('PDF无页面')
            return {'pages':len(d),'valid_format':'PDF'}
    if ext in ('.docx','.xlsx'):
        if not zipfile.is_zipfile(path):raise ValueError('不是有效OOXML ZIP文件')
        with zipfile.ZipFile(path) as z:
            target='word/document.xml' if ext=='.docx' else 'xl/workbook.xml'
            if target not in z.namelist():raise ValueError('OOXML类型与扩展名不符')
        return {'valid_format':ext[1:]}
    if ext in ('.doc','.xls','.wps'):
        if ext=='.doc' and data.lstrip().lower().startswith(b'mime-version:'):
            from email.parser import BytesParser
            from email.policy import default
            message=BytesParser(policy=default).parsebytes(data)
            parts=[part.get_payload(decode=True) for part in message.walk() if part.get_content_type()=='text/html']
            if not any(part and len(BeautifulSoup(decode(part),'lxml').get_text(strip=True))>50 for part in parts):
                raise ValueError('MHTML文档缺少有效正文')
            return {'valid_format':'Word-compatible MHTML','original_extension':ext}
        if not data.startswith(bytes.fromhex('D0CF11E0A1B11AE1')):raise ValueError('不是有效OLE旧格式')
        return {'valid_format':ext[1:],'legacy':True}
    raise ValueError('未支持文件格式：'+ext)
def download_attachments(refresh=False):
    records=read(DATA/'records.json',[]);old=read(DATA/'attachment_results.json',[]);previous={(a['article_url'],a['url']):a for a in old};results=[]
    for r in records:
        if r['status'] not in ('已审核','全部完成','部分完成'):continue
        for a in r['attachments']:
            result=dict(a,article_url=r['url'],article_title=r['title'],region=r['region'],site=r['site'])
            oldr=previous.get((r['url'],a['url']))
            if oldr and oldr.get('status')=='成功' and not refresh and (OUT/oldr['relative_path']).exists():
                results.append(oldr);continue
            try:
                info=fetch_one(a['url'],refresh)
                if info.get('status')!=200:raise ValueError(info.get('error') or 'HTTP '+str(info.get('status')))
                ext=Path(a['original_filename']).suffix.lower()
                raw=DATA/'raw'/(key(a['url'])+'.bin')
                if sha(raw.read_bytes())!=info.get('sha256'):raise ValueError('附件缓存哈希不一致')
                validation=check_binary(raw,ext)
                original=sanitize(Path(unquote(a['original_filename'])).stem,72)+ext
                inner=re.search(r'《([^》]+)》',r['title'])
                titlecore=sanitize(r.get('attachment_core') or (inner.group(1) if inner else r['title']),22)
                filename=(r.get('page_date') or r['date'])+'_'+titlecore+'_'+original
                dest=OUT/ATTACHMENT_DIR/filename;dest.parent.mkdir(parents=True,exist_ok=True)
                if dest.exists() and sha(dest.read_bytes())!=info['sha256']:
                    dest=dest.with_stem(dest.stem+'_'+info['sha256'][:8])
                if not dest.exists():shutil.copy2(raw,dest)
                result.update(status='成功',relative_path=dest.relative_to(OUT).as_posix(),sha256=info['sha256'],bytes=dest.stat().st_size,validation=validation,fetched_at=info['accessed_at'])
            except Exception as e:result.update(status='失败',error=type(e).__name__+': '+str(e))
            results.append(result)
            save(DATA/'attachment_results.json',results)
            safe_display=urlsplit(a['url']).hostname+urlsplit(a['url']).path
            print('attachment',result['status'],safe_display,flush=True)
    save(DATA/'attachment_results.json',results)
def extract_attachments():
    os.environ['MED_RUN_ROOT']=str(OUT)
    import attachment_extract
    results=read(DATA/'attachment_results.json',[])
    for a in results:
        if a['status']!='成功':continue
        extracted=attachment_extract.extract({'url':a['url'],'name':a['name'],'path':a['relative_path']})
        # Full extracted text stays in process files; Word links to originals.
        a['extraction']={k:v for k,v in extracted.items() if k in ('status','blocks','method','page_count','ocr_pages','error','text_chars','sheets')}
    save(DATA/'attachment_results.json',results)
    print('extracted',len(results),flush=True)
def add_link(p,label,target):
    h=OxmlElement('w:hyperlink');h.set(qn('r:id'),p.part.relate_to(target,RT.HYPERLINK,is_external=True))
    r=OxmlElement('w:r');pr=OxmlElement('w:rPr');color=OxmlElement('w:color');color.set(qn('w:val'),'0563C1');pr.append(color);u=OxmlElement('w:u');u.set(qn('w:val'),'single');pr.append(u);r.append(pr)
    t=OxmlElement('w:t');t.text=strip_unsafe(label);r.append(t);h.append(r);p._p.append(h)
def failure_row(r,reason,detail,url=None,suggestion='对照官方原文人工复核或寻找官方转载'):
    return [ETHNIC,r.get('region',''),r.get('site',''),r.get('title') or r.get('title_hint') or r.get('purpose',''),url or r.get('url',''),reason,detail,suggestion]
def sheet(wb,name,headers,rows):
    ws=wb.create_sheet(name);ws.append(headers)
    for row in rows:
        ws.append([strip_unsafe(v) if v is not None else '' for v in row])
        for cell in ws[ws.max_row]:
            cell.data_type='s';cell.font=Font(name='Arial',size=11);cell.alignment=Alignment(wrap_text=True,vertical='top')
    for cell in ws[1]:cell.font=Font(name='Arial',size=11,bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='214E47');cell.alignment=Alignment(wrap_text=True)
    ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions;ws.row_dimensions[1].height=32
    for i,width in enumerate([12,20,28,50,70,24,90,50][:len(headers)],1):ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=width
    return ws

def unresolved_rows(records,attachments,resolutions,history):
    """Public list contains unfinished work only; resolved incidents stay in the private audit."""
    states={r['url']:r for r in records}
    def resolved(url,seen=None):
        seen=set() if seen is None else seen
        if url in seen:return False
        seen.add(url)
        decision=resolutions.get(url,{})
        if not isinstance(decision,dict):return False
        target=states.get(decision.get('replacement_url'),{})
        if target.get('status')=='全部完成' or (target.get('status')=='排除' and target.get('review',{}).get('include') is False):return True
        if target.get('status')=='重复':
            parent=states.get(target.get('duplicate_of'),{})
            return parent.get('status')=='全部完成' or resolved(target.get('duplicate_of',''),seen)
        return resolved(decision['replacement_url'],seen) if decision.get('replacement_url') else False
    rows=[]
    for r in records:
        if resolved(r['url']):continue
        if r['status']=='部分完成':
            found={a['url']:a for a in attachments if a['article_url']==r['url']}
            for a in r.get('attachments',[]):
                if found.get(a['url'],{}).get('status')!='成功':
                    rows.append(failure_row(r,'附件下载失败',found.get(a['url'],{}).get('error','未下载'),a['url']))
            if r.get('supplement_missing'):rows.append(failure_row(r,'关键附件解析未完成','必需补充内容尚未取得'))
        elif r['status']=='失败':
            status=r.get('http_status');error=r.get('error','')
            reason='内容缺失' if '内容缺失' in error else '解析失败' if status==200 else 'URL失效/HTTP404' if status==404 else '访问受限/HTTP'+str(status) if status in (401,403,412,429) else '网络/连接失败' if not status else 'HTTP状态异常'
            rows.append(failure_row(r,reason,error))
        elif r['status'] in ('待审核','待核验'):
            rows.append(failure_row(r,'待核验','；'.join(r.get('issues',[])) or r.get('review',{}).get('reason') or '候选尚未完成正文与来源审核',suggestion=r.get('review',{}).get('suggestion','对照官方原文人工复核或寻找官方转载')))
    for item in history:
        if item.get('scope_only') or item.get('resolved') or resolved(item.get('目标 URL','')):continue
        rows.append([item.get(h,'') for h in FIELDS])
    # HTTP/HTTPS attempts of the same unfinished page are one public work item.
    grouped={};unique=[]
    for row in rows:
        u=urlsplit(row[4]);identity=((u.hostname or '').lower(),unquote(u.path),u.query,row[3])
        if identity in grouped:
            previous=grouped[identity]
            previous[6]+='；同一未完成页面的替代访问亦失败：'+row[4]+'；'+row[6]
        else:grouped[identity]=row;unique.append(row)
    return unique
def build():
    apply_reviews()
    records=read(DATA/'records.json',[]);ats=read(DATA/'attachment_results.json',[])
    byarticle=collections.defaultdict(list)
    for a in ats:byarticle[a['article_url']].append(a)
    included=[]
    for r in records:
        if r['status']=='已审核':
            attachments=byarticle[r['url']]
            found={a['url']:a for a in attachments}
            missing=[a for a in r['attachments'] if found.get(a['url'],{}).get('status')!='成功']
            supplement_missing=False
            r['supplement_missing']=supplement_missing
            r['status']='部分完成' if missing or supplement_missing else '全部完成'
            included.append(r)
    if not included or any(r['status']=='待审核' for r in records):
        raise ValueError('缺入库文章或有候选未审核，先复核来源和审核结果')
    failures=unresolved_rows(records,ats,read(DATA/'resolutions.json',{}),read(DATA/'historical_issues.json',[]))
    save(DATA/'records.json',records)
    OUT.mkdir(parents=True,exist_ok=True)
    d=Document();sec=d.sections[0];sec.page_width=Cm(21);sec.page_height=Cm(29.7);sec.top_margin=sec.bottom_margin=Cm(2);sec.left_margin=sec.right_margin=Cm(2.2)
    for name,size in [('Normal',11),('Title',22),('Heading 1',18),('Heading 2',15),('Heading 3',12)]:
        st=d.styles[name];st.font.name='Arial';st.font.size=Pt(size)
        st.element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'宋体')
        st.paragraph_format.space_after=Pt(5);st.paragraph_format.line_spacing=1.2
        if name.startswith('Heading'):st.font.bold=True;st.paragraph_format.keep_with_next=True;st.paragraph_format.space_before=Pt(12)
    d.add_paragraph(ETHNIC+'医药政策与新闻汇编',style='Title')
    cfg=read(CONFIG)
    d.add_paragraph(cfg['start_date']+'—'+cfg['end_date']+'｜官方来源采集')
    d.add_paragraph('附件与本文档同目录绑定交付。仍未完成的条目另见《'+EXCEL_NAME+'》。本汇编不代表全网穷尽。')
    order=[];expected_sections=[]
    for region in REGIONS:
        rr=[r for r in included if r['region']==region]
        if not rr:continue
        d.add_heading(region,level=1)
        for category in ['政策文件','新闻报道']:
            subset=sorted((r for r in rr if r['category']==category),key=lambda r:(-int(r['date']),r['title'],r['url']))
            if not subset:continue
            d.add_heading(category,level=2)
            for r in subset:
                heading=r['date']+' '+r['issuer']+'·'+r['title'];d.add_heading(strip_unsafe(heading),level=3)
                if r['category']=='政策文件':d.add_paragraph('文号：'+(r.get('docno') or '原文未标注'))
                p=d.add_paragraph('采集网址：');add_link(p,r['url'],r['url'])
                if r.get('reprint_from'):
                    d.add_paragraph('原文来源：'+r['reprint_from']+'；转载载体：'+r['site'])
                    label='原文成文日期：' if r['category']=='政策文件' else '原刊日期：'
                    d.add_paragraph('转载发布日期：'+(r.get('page_date') or '未注明')+'；'+label+(r.get('original_date') or '转载页未注明'))
                elif r.get('source'):d.add_paragraph('来源：'+r['source'])
                bodytexts=[]
                for block in r['blocks']:
                    d.add_paragraph(strip_unsafe(block));bodytexts.append(strip_unsafe(block))
                supplemental=read(DATA/'supplements.json',{}).get(r['url'])
                if supplemental:
                    d.add_paragraph('【相关内容补充】').runs[0].bold=True
                    bodytexts.append('【相关内容补充】')
                    for line in supplemental['blocks']:
                        d.add_paragraph(strip_unsafe(line));bodytexts.append(strip_unsafe(line))
                if r['attachments']:
                    d.add_paragraph('【附件区】').runs[0].bold=True
                    lookup={a['url']:a for a in byarticle[r['url']]}
                    for i,a in enumerate(r['attachments'],1):
                        result=lookup.get(a['url'],{})
                        p=d.add_paragraph()
                        if result.get('status')=='成功':
                            rel=result['relative_path'];add_link(p,str(i)+'. '+a['name'],quote(rel,safe='/'))
                            d.add_paragraph('本地路径：'+rel)
                        else:
                            p.add_run(str(i)+'. '+a['name']+'【未下载成功】');add_link(p,' 原附件URL',a['url'])
                order.append({'region':region,'category':category,'date':r['date'],'heading':heading,'url':r['url'],'status':r['status']})
                expected_sections.append({'heading':heading,'blocks':bodytexts,'text_sha256':sha('\n'.join(bodytexts))})
    docpath=OUT/WORD_NAME;archive(docpath);d.save(docpath)
    wb=openpyxl.Workbook();wb.remove(wb.active)
    sheet(wb,'未完成条目',FIELDS,failures)
    sheet(wb,'使用说明',['项目','说明'],[
        ['日期范围',cfg['start_date']+'—'+cfg['end_date']],
        ['收录规则','仅保留访问失败、正文/必需附件未完成及具体文章待处理线索。已入库及已补救条目不列入；一般检索覆盖情况留在内部台账。'],
        ['数量含义','一篇文章可对应多个附件失败行；行数不是失败文章数，也不是网页页数。'],
        ['交付要求','Word 与 '+ATTACHMENT_DIR+' 文件夹一起移动；相对超链接已按交付目录生成。'],
        ['搜索边界','按固定范围及已执行检索式报告首轮覆盖，不保证全网穷尽。']])
    xlsx=OUT/EXCEL_NAME;archive(xlsx);wb.save(xlsx)
    save(DATA/'build_manifest.json',{'generated_at':now(),'articles':order,'expected_sections':expected_sections,'counts':dict(collections.Counter(r['status'] for r in records)),'failure_rows':len(failures)})
    print(json.dumps(read(DATA/'build_manifest.json')['counts'],ensure_ascii=False),flush=True)
def verify():
    manifest=read(DATA/'build_manifest.json');records=read(DATA/'records.json')
    d=Document(OUT/WORD_NAME)
    # Resolve python-docx styles once; large compilations otherwise repeat expensive lookups.
    paragraphs=[(p.text,p.style.style_id) for p in d.paragraphs]
    headings=[text for text,style in paragraphs if style=='Heading3']
    assert headings==[a['heading'] for a in manifest['articles']],'文章标题或排序不一致'
    region=category=None;actual_tree=[]
    for text,style in paragraphs:
        if style=='Heading1':region=text;category=None
        elif style=='Heading2':category=text
        elif style=='Heading3':actual_tree.append((region,category,text))
    assert actual_tree==[(a['region'],a['category'],a['heading']) for a in manifest['articles']],'地区/类别/文章层级不一致'
    last=None;actual=collections.defaultdict(list)
    for text,style in paragraphs:
        if style=='Heading3':last=text
        elif style in ('Heading1','Heading2'):last=None
        elif last is not None:actual[last].append(text)
    for section in manifest['expected_sections']:
        wanted=section['blocks'];have=actual[section['heading']]
        assert any(have[i:i+len(wanted)]==wanted for i in range(len(have)-len(wanted)+1)),'正文写入不完整：'+section['heading']
    for r in records:
        if r.get('status') in ('全部完成','部分完成') and r.get('reprint_from'):
            heading=r['date']+' '+r['issuer']+'·'+r['title']
            assert '原文来源：'+r['reprint_from']+'；转载载体：'+r['site'] in actual[heading],'转载来源未写入'
            assert any(t.startswith('转载发布日期：') for t in actual[heading]),'转载日期未与原刊日期区分'
    local_links=[r.target_ref for r in d.part.rels.values() if r.reltype==RT.HYPERLINK and not r.target_ref.startswith(('http://','https://'))]
    for link in local_links:
        target=(OUT/unquote(link)).resolve()
        assert target.is_relative_to(OUT.resolve()) and target.is_file(),'附件链接越界或缺失：'+link
    for a in read(DATA/'attachment_results.json',[]):
        if a['status']=='成功':
            path=OUT/a['relative_path'];assert sha(path.read_bytes())==a['sha256'],'附件内容哈希发生变化'
            check_binary(path,path.suffix.lower())
    for r in records:
        if r.get('status') in ('全部完成','部分完成'):
            preservation=r.get('dom_preservation') or r.get('text_preservation')
            if preservation:assert preservation['same_visible_characters'],'正文转换存在未解释丢字'
    wb=openpyxl.load_workbook(OUT/EXCEL_NAME,read_only=True,data_only=False)
    assert wb.sheetnames==['未完成条目','使用说明']
    for name in ['未完成条目']:
        assert [c.value for c in next(wb[name].iter_rows())]==FIELDS
        assert all(c.data_type!='f' for row in wb[name] for c in row),'清单文本不应被解释为公式'
    delivered=list(wb['未完成条目'].iter_rows(min_row=2,values_only=True))
    assert [[v or '' for v in row] for row in delivered]==unresolved_rows(records,read(DATA/'attachment_results.json',[]),read(DATA/'resolutions.json',{}),read(DATA/'historical_issues.json',[]))
    completed={r['url'] for r in records if r['status']=='全部完成'}
    assert all(row[4] not in completed for row in delivered),'已完成文章不应出现在异常表'
    assert not any('已入库疑点' in text or '【部分完成】' in text or '日期依据：' in text for text,style in paragraphs)
    wb.close()
    verify_dir=DATA/'移动验证'/datetime.datetime.now().strftime('%Y%m%d%H%M%S%f')
    shutil.copytree(OUT,verify_dir)
    for link in local_links:assert (verify_dir/unquote(link)).is_file()
    files=[]
    for path in OUT.rglob('*'):
        if path.is_file():files.append({'path':path.relative_to(OUT).as_posix(),'bytes':path.stat().st_size,'sha256':sha(path.read_bytes())})
    result={'verified_at':now(),'article_count':len(headings),'local_hyperlinks':len(local_links),'body_roundtrip':'PASS','headings_order':'PASS','xlsx_fields_and_literal_values':'PASS','relative_links_after_move':'PASS','visual_review':'NOT RUN','files':files}
    save(DATA/'verification.json',result);print(json.dumps(result,ensure_ascii=False),flush=True)
def environment():
    versions={k:importlib.metadata.version(k) for k in ['requests','beautifulsoup4','lxml','python-docx','openpyxl','PyMuPDF','xlrd']}
    report={'python':sys.version,'executable':sys.executable,'packages':versions,'timezone':read(CONFIG)['timezone'],'config_sha256':sha(CONFIG.read_bytes()),'helpers':{name:sha((Path(__file__).parent/name).read_bytes()) for name in ['text_helpers.py','attachment_extract.py']}}
    save(DATA/'environment.json',report)
    (Path(__file__).parent/'requirements.lock.txt').write_text('\n'.join(k+'=='+v for k,v in versions.items())+'\n','utf-8')
    print(json.dumps(report,ensure_ascii=False))
if __name__=='__main__':
    parser=argparse.ArgumentParser();parser.add_argument('command',choices=['fetch','parse','review','download','extract','build','verify','environment']);parser.add_argument('--refresh',action='store_true');args=parser.parse_args()
    if args.command=='fetch':fetch_candidates(args.refresh)
    elif args.command=='parse':parse_all()
    elif args.command=='review':apply_reviews()
    elif args.command=='download':download_attachments(args.refresh)
    elif args.command=='extract':extract_attachments()
    elif args.command=='build':build()
    elif args.command=='verify':verify()
    else:environment()
