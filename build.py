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
data=json.dumps(stores,ensure_ascii=False,separators=(',',':')).replace('</','<\\/')
tpl=open('template.html',encoding='utf-8').read()
open('index.html','w',encoding='utf-8').write(tpl.replace('/*__DATA__*/[]',data))
