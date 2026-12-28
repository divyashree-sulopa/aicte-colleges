"""Finds missing websites free of charge: tries likely addresses made from the institute name and accepts one only if the page shows the name and the place.
Results go to found_websites.jsonl; safe to run again after an interruption."""
import sys,os,re,json,socket,random,time,requests,openpyxl,urllib.robotparser as rp
from concurrent.futures import ThreadPoolExecutor
sys.dont_write_bytecode=True; sys.path[:0]=['D:/College contacts','D:/AICTE colleges']
from collect_contacts import Safe,UA
from match_aicte import W,GEN,like
def near(t,S): return t in S or len(t)>4 and any(u[0]==t[0] and abs(len(u)-len(t))<=2 and len(u)>4 and like(t,u) for u in S)
from bs4 import BeautifulSoup
socket.setdefaulttimeout(6); T=time.time()
def cands(r):
    n=W(r[3]); d=re.findall('[a-z]+',str(r[5]).lower()); own=[t for t in n if t not in GEN]; o=[]
    ini=''.join(t if len(t)<4 and t not in GEN else t[0] for t in n); raw=''.join(w[0] for w in re.findall('[a-z]+',r[3].lower()) if w not in('of','and','the','for'))
    if 'government' in n and 'polytechnic' in n:
        for p in own[-1:] or d[:1]: o+=['gp'+p,'gpc'+p,'gpt'+p]
    j=''.join(own)
    if len(j)>4: o+=[j]+[j+x for x in(['polytechnic'] if 'polytechnic' in n else ['college','engg','group'] if 'engineering' in n else ['college','degreecollege'])]
    for a in {ini,raw}:
        if len(a)>=4: o.append(a)
        if len(a)>=3 and d: o.append(a+d[0])
    return list(dict.fromkeys(x for x in o if 4<=len(x)<=40))[:8]
def dns(h):
    try: socket.getaddrinfo(h,443); return h
    except OSError: return None
def check(r,h):
    s=requests.Session(); s.headers['User-Agent']=UA; s.mount('http://',Safe()); s.mount('https://',Safe())
    for p in('https://','http://'):
        try:
            q=s.get(p+h+'/robots.txt',timeout=(5,6)); b=rp.RobotFileParser(); b.parse(q.text.splitlines() if q.status_code==200 else [])
            if q.status_code==200 and not b.can_fetch(UA,p+h+'/'): return None
            x=s.get(p+h,timeout=(5,8))
            if x.status_code!=200: return None
            b=BeautifulSoup(x.content[:600000],'lxml'); seq=W(b.get_text(' ')+' | '+' '.join(str(m.get('content')) for m in b.find_all('meta'))); t=set(seq); ti=(b.title.get_text() if b.title else '')[:60]
            n=set(W(r[3])); own=[w for w in n if w not in GEN]
            if own and not any(near(w,t) for w in own): return None
            pl=set(W(r[4]))|set(W(r[5])); hit=sum(near(w,t) for w in n)/len(n); name=[w for w in own if w not in pl]
            place=any(near(w,t) for w in set(W(r[5]))) or sum(near(w,t) for w in pl)>=3
            tt=set(W(ti)); good=hit>=.8 and place and all(near(w,t) for w in own)
            if not name: good=good and sum(near(w,tt) for w in n)/len(n)>=.6 # only common words in the name: the page title must show it too
            # sure only if the full name stands on the page as one phrase, and the district (or two address words) too
            nm=W(r[3]); u=[w for w in set(W(r[4])) if len(w)>3 and w not in GEN and w not in n]; key=' '+' '.join(nm)+' '; dist=set(W(r[5]))
            phrase=key in ' '+' '.join(seq)+' ' and len(nm)>1; where=bool(dist&t) or sum(w in t for w in u)>=2
            if not name: phrase=phrase and key in ' '+' '.join(W(ti))+' '
            return good,phrase and where,place,ti
        except Exception: continue
    return None
DNS=ThreadPoolExecutor(40)
def one(r):
    ok=[h for h in DNS.map(dns,[a+t for a in cands(r) for t in('.ac.in','.edu.in','.org','.in','.com')]) if h][:6]
    maybe=None
    for h in ok:
        v=check(r,h)
        if not v or not v[0]: continue
        d=dict(no=str(r[0]),name=r[3],dist=r[5],title=re.sub(r'\s+',' ',v[3]).strip())
        if v[1]: return dict(d,web='http://'+h+'/')
        maybe=maybe or dict(d,web='',possible='http://'+h+'/')
    return maybe or dict(no=str(r[0]),web='')
if __name__=='__main__':
    os.chdir('D:/AICTE colleges')
    if os.name=='nt':
        import ctypes; k=ctypes.windll.kernel32; k.GetCurrentProcess.restype=ctypes.c_void_p; k.SetPriorityClass(ctypes.c_void_p(k.GetCurrentProcess()),0x4000)
    F='found_websites.jsonl'; done={json.loads(l)['no'] for l in open(F,encoding='utf8')} if os.path.exists(F) else set()
    it=openpyxl.load_workbook('AICTE colleges.xlsx',read_only=True)['All AICTE Institutes'].iter_rows(min_row=2,values_only=True); R=[r for r in it if r[18]=='To do: website needed' and str(r[0]) not in done]
    R.sort(key=lambda r:('polytech' in r[3].lower(),not str(r[7]).startswith('Engineering'))); n=f=0; last=T; print(time.strftime('%H:%M'),len(R),'to look for,',len(done),'done before',flush=True)
    from concurrent.futures import as_completed
    with ThreadPoolExecutor(20) as ex, open(F,'a',encoding='utf8') as o:
        J=[ex.submit(one,r) for r in R]
        for x in as_completed(J):
            n+=1
            if x.exception(): continue
            d=x.result(); f+=bool(d['web']); o.write(json.dumps(d,ensure_ascii=False)+'\n'); o.flush()
            if time.time()-last>120: last=time.time(); print(time.strftime('%H:%M'),f'{n}/{len(R)} tried, {f} found',flush=True)
    print(f'finished {n}/{len(R)}, {f} found',flush=True)
