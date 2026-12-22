import re
from datetime import datetime

def clean(t):return re.sub(r'[ \t\u3000\xa0]+',' ',t).strip()

def date8(t):
    m=re.search(r'((?:19|20)\d{2})\D{0,3}(\d{1,2})\D{1,3}(\d{1,2})',t)
    if not m:return ''
    try:return datetime(*map(int,m.groups())).strftime('%Y%m%d')
    except ValueError:return ''

def meta(s,*names):
    for name in names:
        n=s.find('meta',attrs={'name':re.compile('^'+name+'$',re.I)})
        if n and n.get('content'):return clean(n['content'])
    return ''

def text_blocks(el):
    if not el:return []
    for x in el.select('script,style,noscript'):x.decompose()
    for tb in el.find_all('table'):
        rows=['\t'.join(clean(c.get_text('',strip=False)) for c in tr.find_all(['td','th'],recursive=False)) for tr in tb.find_all('tr')]
        tb.replace_with('\n'+'\n'.join(rows)+'\n')
    for br in el.find_all('br'):br.replace_with('\n')
    for p in el.find_all(['p','div','li','h1','h2','h3','h4']):p.insert_after('\n')
    return [clean(t) for t in el.get_text('',strip=False).splitlines() if clean(t)]
