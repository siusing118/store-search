import openpyxl, json, collections
SRC='/workspace/store-lists/VER_20261203/全港STORE總表_VER_20261203.xlsx'
wb=openpyxl.load_workbook(SRC)
def code(v):
    return v.strip() if isinstance(v,str) else str(v)
def txt(v):
    return '' if v is None else str(v).strip()
stores=[]
ws=wb['總表']
hdr=[c.value for c in ws[1]]
assert hdr==['行政區','Channel','StoreCode','細分區','分店名稱','中文地址','營業時間'], hdr
for r in ws.iter_rows(min_row=2,values_only=True):
    if not any(x not in (None,'') for x in r): continue
    stores.append({'d':txt(r[0]),'c':r[1],'s':code(r[2]),'z':txt(r[3]),'n':txt(r[4]),'a':txt(r[5]),'h':txt(r[6]),'r':0})
main_keys=set((s['c'],s['s']) for s in stores)
rw=wb['萬屈偏遠']
rh=[c.value for c in rw[1]]
assert rh[:6]==['Channel','Store Code','分 店 名 稱','Chinese Address','細分區','行政區'], rh
remote=[]
for r in rw.iter_rows(min_row=2,values_only=True):
    if not any(x not in (None,'') for x in r): continue
    k=(r[0],code(r[1]))
    assert k not in main_keys, ('remote already in master',k)
    remote.append({'d':txt(r[5]),'c':r[0],'s':k[1],'z':txt(r[4]),'n':txt(r[2]),'a':txt(r[3]),'h':'','r':1})
stores+=remote
ro=openpyxl.load_workbook('/workspace/garden/roster/Garden_值班時期_2026-10至11.xlsx')['時段總覽']
gdn={}
for r in ro.iter_rows(min_row=5,values_only=True):
    if r[1] is None or r[3] is None: continue
    g,s=str(r[1]).strip(),str(r[3]).strip()
    if g.isdigit() and s.isdigit(): gdn[s]=g
hits=collections.Counter()
for s in stores:
    if s['s'] in gdn:
        s['g']=gdn[s['s']]; hits[s['s']]+=1
print('main',len(stores)-len(remote),'remote',len(remote),'total',len(stores))
print(collections.Counter(s['c'] for s in stores))
print('remote by channel',collections.Counter(s['c'] for s in remote))
print('gdn',len(gdn),'attached',dict(hits))
print('gdn names',[(s['s'],s['g'],s['c'],s['n']) for s in stores if 'g' in s])

# 奶粉系列：只用 MNG-美素、WTC-美素，唔用 Worksheet
# 順序：金裝、皇家、有機、Signature、媽媽奶粉、兒童奶粉、HA低敏
# y=有賣（系列入面有任何一款 A），n=冇賣（有資料但全部 C），u=未有資料
import re
MILK='/workspace/store-search/data/friso-oos.xlsx'
mwb=openpyxl.load_workbook(MILK, data_only=True)

def series_of(item):
    u=item.upper()
    if 'SIGNATURE' in u:
        return 'sig'
    if '有機' in item:
        return 'org'
    if '兒童' in item:
        return 'kid'
    if '媽咪' in item or '媽媽' in item:
        return 'mom'
    if '低敏' in item:
        return 'ha'
    if '皇家' in item:
        return 'royal'
    if '金裝' in item:
        return 'gold'
    return None

def split_store(st):
    st='' if st is None else str(st).strip()
    m=re.match(r'^(MNG|WTC|WLC|WCL|PNS)\s*-\s*(.+)$', st, re.I)
    if m:
        pfx=m.group(1).upper()
        if pfx=='WLC':
            pfx='WCL'
        return pfx, m.group(2).strip()
    return None, st

milk=collections.defaultdict(lambda: collections.defaultdict(set))

def ingest(ws, header_row):
    rows=list(ws.iter_rows(values_only=True))
    hdr=list(rows[header_row-1])
    idx={h:i for i,h in enumerate(hdr) if h}
    for r in rows[header_row:]:
        if not any(x not in (None,'') for x in r):
            continue
        ch='' if r[idx['Channel Code']] is None else str(r[idx['Channel Code']]).strip()
        st=r[idx['Store Code']]
        item='' if r[idx['Item Name']] is None else str(r[idx['Item Name']]).strip()
        ans='' if r[idx['Answer']] is None else str(r[idx['Answer']]).strip().upper()
        pfx,c=split_store(st)
        if ch=='WKD' and pfx:
            channel=pfx
        else:
            channel=ch
        if channel not in ('MNG','WTC'):
            continue
        ser=series_of(item)
        if not ser or ans not in ('A','C'):
            continue
        milk[(channel,c)][ser].add(ans)

ingest(mwb['MNG-美素'], 1)
ingest(mwb['WTC-美素'], 5)

# DATA-2：只補原本完全冇奶粉系列資料嘅店，唔改已有店嘅有賣／冇賣
milk2=collections.defaultdict(lambda: collections.defaultdict(set))
_milk_main=milk
milk=milk2
dwb=openpyxl.load_workbook('/workspace/store-search/data/friso-oos-data2.xlsx', data_only=True)
ingest(dwb['MNG'], 1)
ingest(dwb['WTC'], 1)
milk=_milk_main
filled=collections.Counter()
for key,bucket in milk2.items():
    if key in milk and any(milk[key].values()):
        continue
    milk[key]=bucket
    filled[key[0]] += 1
print('data2 filled previously empty stores', dict(filled))
ORDER=['gold','royal','org','sig','mom','kid','ha']
attached=collections.Counter()
for s in stores:
    if s['c'] not in ('MNG','WTC'):
        continue
    bucket=milk.get((s['c'], str(s['s'])))
    flags=[]
    for ser in ORDER:
        ans=None if not bucket else bucket.get(ser)
        if not ans:
            flags.append('u')
        elif 'A' in ans:
            flags.append('y')
        else:
            flags.append('n')
    s['f']=''.join(flags)
    if set(flags)!={'u'}:
        attached[s['c']] += 1
print('milk stores with data', dict(attached), 'excel keys', len(milk))

# 用戶截圖手動補系列：A=有賣 y，C=冇賣 n。空白店唔填（冇賣奶粉／結束營業）。
import csv
manual_applied=[]
manual_skipped=[]
with open('/workspace/store-search/data/manual-series.csv', encoding='utf-8') as fh:
    for row in csv.DictReader(fh):
        key=(row['channel'], str(row['store']))
        target=None
        for s in stores:
            if (s['c'], str(s['s']))==key:
                target=s
                break
        if target is None:
            manual_skipped.append((key,'not on site'))
            continue
        cur=target.get('f') or ''
        if cur and set(cur)!={'u'}:
            manual_skipped.append((key,'already has data',cur))
            continue
        target['f']=row['flags']
        manual_applied.append((key,row['flags']))
print('manual series applied', len(manual_applied))
print('manual series skipped', manual_skipped)

# DATA-3：只補呢 24 間「部分系列未有資料」嘅空白格，已有嘅有賣／冇賣唔改
TARGETS_24={
    ('MNG','BU'),('MNG','EM'),('MNG','FA'),('MNG','FU'),('MNG','GC'),('MNG','GD'),
    ('MNG','GH'),('MNG','HU'),('MNG','HZ'),('MNG','IQ'),('MNG','KX'),('MNG','KZ'),
    ('MNG','MK'),('MNG','NR'),('MNG','PJ'),('MNG','PZ'),('MNG','SS'),('MNG','SY'),
    ('MNG','WX'),
    ('WTC','302'),('WTC','374'),('WTC','378'),('WTC','403'),('WTC','473'),
}
milk3=collections.defaultdict(lambda: collections.defaultdict(set))
_milk_main=milk
milk=milk3
d3wb=openpyxl.load_workbook('/workspace/store-search/data/friso-oos-data3.xlsx', data_only=True)
ingest(d3wb['OOS Raw Oct 03, 26 - Oct 04, 26'], 5)
milk=_milk_main

def flags_of(bucket):
    out=[]
    for ser in ORDER:
        ans=None if not bucket else bucket.get(ser)
        if not ans:
            out.append('u')
        elif 'A' in ans:
            out.append('y')
        else:
            out.append('n')
    return ''.join(out)

d3_changed=[]
d3_conflict=[]
for s in stores:
    key=(s['c'], str(s['s']))
    if key not in TARGETS_24:
        continue
    cur=list(s.get('f') or 'u'*7)
    add=flags_of(milk3.get(key))
    changed=False
    for i,b in enumerate(add):
        if cur[i]=='u' and b!='u':
            cur[i]=b
            changed=True
        elif cur[i] in ('y','n') and b in ('y','n') and cur[i]!=b:
            d3_conflict.append((key, ORDER[i], cur[i], b))
    if changed:
        s['f']=''.join(cur)
        d3_changed.append((key, s['f']))
print('data3 stores updated', len(d3_changed))
print('data3 conflicts kept existing', d3_conflict)

# 用戶更正：WTC 374 海港城唔會有賣 Signature
for s in stores:
    if s['c']=='WTC' and str(s['s'])=='374':
        cur=list(s.get('f') or 'u'*7)
        cur[ORDER.index('sig')]='n'
        s['f']=''.join(cur)
        print('WTC 374 Signature set to n', s['f'])

# 用戶更正：呢 5 間列出嘅系列係有賣。冇列出、而家仲係未有資料嘅，唔改。
USER_SOLD_5={
    ('MNG','FA'): ['gold','royal','org','kid'],
    ('MNG','FU'): ['gold','royal','org','kid','sig'],
    ('MNG','PZ'): ['gold','royal','org'],
    ('MNG','SS'): ['gold','royal','org','kid'],
    ('MNG','SY'): ['gold','royal','org'],
}
for s in stores:
    key=(s['c'], str(s['s']))
    if key not in USER_SOLD_5:
        continue
    cur=list(s.get('f') or 'u'*7)
    for ser in USER_SOLD_5[key]:
        cur[ORDER.index(ser)]='y'
    s['f']=''.join(cur)
    print('user sold 5', key, s['n'], s['f'])

# 用戶更正：MNG CS 長沙灣廣場而家冇賣媽媽奶粉同 HA低敏
for s in stores:
    if s['c']=='MNG' and str(s['s'])=='CS':
        cur=list(s.get('f') or 'u'*7)
        cur[ORDER.index('mom')]='n'
        cur[ORDER.index('ha')]='n'
        s['f']=''.join(cur)
        print('MNG CS mom/ha set to n', s['f'])


data=json.dumps(stores,ensure_ascii=False,separators=(',',':')).replace('</','<\\/')
tpl=open('template.html',encoding='utf-8').read()
open('index.html','w',encoding='utf-8').write(tpl.replace('/*__DATA__*/[]',data))
