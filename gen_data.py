# -*- coding: utf-8 -*-
import openpyxl, re, json, os
from collections import Counter

BASE = r"C:\Users\Admin\Downloads"
alloc  = openpyxl.load_workbook(os.path.join(BASE,'Student Batch Allocation- Class of 2028.xlsx'), data_only=True)
detail = openpyxl.load_workbook(os.path.join(BASE,'Important Detail Sheet- Class of 2028.xlsx'), data_only=True)

FAM=[('MAA','MAA'),('MAI','MAI'),('ENG','ENG'),('HIN','HIN'),('FRENCH','FRENCH'),('BM','BM'),
     ('PSY','PSY'),('ECO','ECO'),('PHY','PHY'),('CHEM','CHE'),('CHE','CHE'),('BIO','BIO'),
     ('ESS','ESS'),('VA','VA'),('GLOPO','GLOPO'),('GLO','GLOPO'),('CS','CS'),('DT','DT')]
def fam_of(s):
    u=s.upper().strip()
    for k,f in FAM:
        if u.startswith(k): return f
    if 'FRENCH' in u: return 'FRENCH'
    return None
def level_of(s):
    u=s.upper()
    if 'HL' in u and 'SL' in u: return 'BOTH'
    if 'HL' in u: return 'HL'
    if 'SL' in u: return 'SL'
    return 'NA'
def initials(name):
    toks=[]
    for p in re.split(r'&|,',name):
        words=[w for w in re.split(r'\s+',p.strip()) if w]
        if words: toks.append(''.join(w[0].upper() for w in words))
    return toks
def norm(s): return re.sub(r'[^A-Z]','',s.upper())

SUBJ={'ENG SL':'English A SL','ENG HL':'English A HL','MAA HL':'Math Analysis & Approaches HL',
 'MAA SL':'Math Analysis & Approaches SL','MAI HL':'Math Applications & Interpretation HL',
 'MAI SL':'Math Applications & Interpretation SL','FRENCH':'French','HIN SL':'Hindi SL','HIN HL':'Hindi HL',
 'BM HL':'Business Management HL','BM SL':'Business Management SL','ECO HL':'Economics HL','ECO SL':'Economics SL',
 'PHY HL':'Physics HL','PHY SL':'Physics SL','CHE SL':'Chemistry SL','CHE HL':'Chemistry HL',
 'BIO HL':'Biology HL','BIO SL':'Biology SL','ESS SL':'Environmental Systems & Societies SL','ESS HL':'Environmental Systems & Societies HL',
 'VA HL':'Visual Arts HL','VA SL':'Visual Arts SL','CS SL':'Computer Science SL','CS HL':'Computer Science HL',
 'GLOPO HL':'Global Politics HL','GLOPO SL':'Global Politics SL','PSY HL':'Psychology HL','PSY SL':'Psychology SL',
 'DT HL':'Design Technology HL','DT SL':'Design Technology SL'}
def disp_subject(raw):
    key=' '.join(raw.strip().upper().split())
    if key in SUBJ: return SUBJ[key]
    f=fam_of(raw); lv=level_of(raw)
    return SUBJ.get((f or '')+' '+lv, raw)

# ---- students: (family, level, batch, raw_subject, teacher) ----
students={}
for sh in [s for s in alloc.sheetnames if s.startswith('G11_')]:
    ws=alloc[sh]
    starts=[c for c in range(1,ws.max_column+1) if str(ws.cell(2,c).value).strip()=='FSKID']
    for sc in starts:
        for r in range(3,ws.max_row+1):
            name=ws.cell(r,sc+1).value; subj=ws.cell(r,sc+2).value
            batch=ws.cell(r,sc+3).value; teach=ws.cell(r,sc+4).value
            if name and subj:
                f=fam_of(str(subj))
                if not f: continue
                b=str(batch).strip() if batch else ''
                if not re.match(r'^B\d$',b): continue
                students.setdefault(str(name).strip(),set()).add(
                    (f,level_of(str(subj)),b,str(subj).strip(),str(teach).strip() if teach else ''))

rc=Counter()
for nm,subs in students.items():
    for (f,lv,b,sr,t) in subs: rc[(f,b,t)]+=1

ss=alloc['Subject selection']
homeroom={}; asps={}
for r in range(2,ss.max_row+1):
    nm=ss.cell(r,2).value
    if nm:
        homeroom[str(nm).strip()]=str(ss.cell(r,3).value).strip() if ss.cell(r,3).value else ''
        asps[str(nm).strip()]=(str(ss.cell(r,45).value).strip().lower() if ss.cell(r,45).value else '')

ws=detail['Venue']
days={1:(2,3),2:(5,6),3:(8,9),4:(11,12),5:(14,15),6:(17,18)}
slotcols={'Slot1':3,'Slot2':4,'HMB':5,'Slot3':6,'Slot4':7,'Slot5':8,'SMB':9,'Slot6':10,'Slot7':11}
def clean_v(v):
    v=re.sub(r'\(previous.*?\)','',v,flags=re.I)
    return ' '.join(v.split()).strip()
def plines(cell):
    out=[]
    if cell is None: return out
    for ln in str(cell).split('\n'):
        ln=' '.join(ln.split())
        m=re.match(r'^(.*?)\bB(\d)\s*-\s*(\d+)\s*\((.*?)\)\s*-\s*(.*)$',ln)
        if m:
            subj=m.group(1)
            out.append({'fam':fam_of(subj),'lvl':level_of(subj),'batch':'B'+m.group(2),
                        'cnt':int(m.group(3)),'init':m.group(4).strip(),'venue':clean_v(m.group(5))})
    return out
def lvl_ok(a,b): return a=='BOTH' or b=='BOTH' or a==b
def pick(cands,teacher,fam,batch):
    if len(cands)==1: return cands[0]
    tnorm=norm(teacher); tinit=initials(teacher); best=None; bs=-1
    for ln in cands:
        sc=0
        if norm(ln['init'])==tnorm: sc+=100
        lntoks=initials(ln['init'])
        for tk in tinit:
            if tk in lntoks: sc+=30
            elif any(tk[0]==x[0] for x in lntoks): sc+=5
        if rc.get((fam,batch,teacher))==ln['cnt']: sc+=20
        if sc>bs: bs=sc; best=ln
    return best

EN_DASH='–'; EM_DASH='—'
SLOT_ORDER=['ST','Slot1','Slot2','HMB','Slot3','Slot4','Slot5','SMB','Slot6','Slot7']
def build(nm):
    subs=students.get(nm,set()); home=homeroom.get(nm) or ''
    grid=[]
    for d,(lr,vr) in days.items():
        rowcells=[]
        for sname in SLOT_ORDER:
            if sname=='ST': rowcells.append({'t':'st'}); continue
            if sname=='HMB': rowcells.append({'t':'break','label':'Home Meal Break'}); continue
            if sname=='SMB': rowcells.append({'t':'break','label':'School Meal Break'}); continue
            col=slotcols[sname]
            label=ws.cell(lr,col).value
            if label is None: rowcells.append({'t':'self','subject':'Self Study','venue':home}); continue
            L=str(label).lower()
            if 'tok' in L: rowcells.append({'t':'plain','subject':'Theory of Knowledge','venue':home}); continue
            if 'advisory' in L: rowcells.append({'t':'plain','subject':'Advisory','venue':home}); continue
            if 'playtime' in L: rowcells.append({'t':'play','subject':'Playtime','venue':EM_DASH}); continue
            if 'self study' in L: rowcells.append({'t':'self','subject':'Self Study / SA / HRM / CAS','venue':home}); continue
            if 'as/ps' in L or 'as/ ps' in L:
                if asps.get(nm)=='opt out': rowcells.append({'t':'self','subject':'Self Study','venue':home})
                else: rowcells.append({'t':'plain','subject':'AS / PS','venue':home})
                continue
            lines=plines(ws.cell(vr,col).value)
            cands=[]
            for ln in lines:
                for (f,lv,b,sr,t) in subs:
                    if ln['fam']==f and ln['batch']==b and lvl_ok(lv,ln['lvl']):
                        cands.append((ln,sr,t)); break
            if not cands:
                rowcells.append({'t':'self','subject':'Self Study','venue':home}); continue
            sr=cands[0][1]; t=cands[0][2]
            ln=cands[0][0] if len(cands)==1 else pick([c[0] for c in cands],t,cands[0][0]['fam'],cands[0][0]['batch'])
            rowcells.append({'t':'class','subject':disp_subject(sr),'teacher':t,'venue':ln['venue']})
        grid.append(rowcells)
    return {'home':home,'grid':grid}

data={'slots':[
  {'label':'9:05'+EN_DASH+'9:10','sub':'Soft Time'},
  {'label':'9:10'+EN_DASH+'9:55','sub':'Slot 1'},
  {'label':'10:00'+EN_DASH+'10:45','sub':'Slot 2'},
  {'label':'10:45'+EN_DASH+'11:05','sub':'Home Meal Break'},
  {'label':'11:05'+EN_DASH+'11:50','sub':'Slot 3'},
  {'label':'11:55'+EN_DASH+'12:40','sub':'Slot 4'},
  {'label':'12:45'+EN_DASH+'13:30','sub':'Slot 5'},
  {'label':'13:30'+EN_DASH+'14:00','sub':'School Meal Break'},
  {'label':'14:00'+EN_DASH+'14:45','sub':'Slot 6'},
  {'label':'14:50'+EN_DASH+'15:35','sub':'Slot 7'},
], 'students':{}}
for nm in sorted(students):
    data['students'][nm]=build(nm)

with open(os.path.join(BASE,'DD t2','tt_data.json'),'w',encoding='utf-8') as f:
    json.dump(data,f,ensure_ascii=False,separators=(',',':'))
print('students:',len(data['students']))
print('json bytes:',os.path.getsize(os.path.join(BASE,'DD t2','tt_data.json')))
print('Varad home:',data['students']['Varad Patel']['home'])
