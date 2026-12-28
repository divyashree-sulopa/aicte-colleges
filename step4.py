"""Step 4: waits for the main run, then visits the websites given in the AICTE file for institutes that have no contact yet, gives the missed ones a second try in hidden Chrome, and refreshes the Excel.
Usage: python step4.py            python step4.py --list OUT.xlsx  (only make the list)"""
import sys,os,re,time,glob,subprocess,collections as C,openpyxl,xlsxwriter
HERE=os.path.dirname(os.path.abspath(__file__)); MAIN='D:/College contacts'; OD=HERE+'/full'
log=lambda *a: print(time.strftime('%d %b %H:%M'),*a,flush=True)
SKIP=re.compile(r'(^|\.)(facebook|instagram|youtube|linkedin|twitter|x|google|wikipedia|justdial|indiamart|collegedunia|shiksha|careers360|collegedekho|wa|linktr|business\.site)\.(com|org|me|ee|in|co\.in|site)$|business\.site$')
def dom(u): return re.sub(r'^www\.','',re.sub(r'^https?://','',str(u).strip().lower()).split('/')[0])
def make(fn):
    w=openpyxl.load_workbook(HERE+'/AICTE colleges.xlsx',read_only=True); it=w['All AICTE Institutes'].iter_rows(values_only=True); h=list(next(it)); I=h.index
    X=xlsxwriter.Workbook(fn); s=X.add_worksheet('All colleges'); X.add_worksheet('Shortlist').write_row(0,0,['code']); s.write_row(0,0,['code','name','state','district','website']); n=0; why=C.Counter(); skip=C.Counter()
    for r in it:
        site=r[I('Website')] or r[I('Website (found by name)')] or (r[I('Website (from AISHE list)')] if 'AISHE standalone' in str(r[I('Result')]) else '')
        if not site or r[I('Phone numbers (whose)')] or r[I('Emails (whose)')] or r[I('Result')]=='Not visited yet' or str(r[I('Result')]).startswith('From '): continue
        d=dom(site); k='doubtful match' if r[I('Result')].startswith('CHECK') else 'no contact yet' if not r[I('Result')].startswith('To do') else 'to do'
        if SKIP.search(d): skip[d]+=1; continue
        if k=='no contact yet' and dom(r[I('Website (from AISHE list)')])==d: continue
        n+=1; why[k]+=1
        for j,v in enumerate((f"A-{r[0]}",r[3],r[1],r[5],site)): s.write_string(n,j,str(v or ''))
    X.close(); w.close(); log(n,'websites to visit:',dict(why),'| left out, not college websites:',dict(skip)); return n
def finished(k):
    try: t=open(f'{MAIN}/full/log{k}.txt',encoding='utf8',errors='ignore').read().strip().split('\n')[-1]
    except OSError: return False
    m=re.match(r'finished (\d+)/(\d+)',t); return bool(m and m[1]==m[2])
def run(*a): return subprocess.run([sys.executable,'-W','ignore','-u',*a],cwd=MAIN if a[0].startswith('collect') else HERE,capture_output=True,text=True,encoding='utf8',errors='ignore')
def refresh():
    for _ in range(720): # the Excel may be open; try for up to 12 hours
        r=run('build_aicte.py')
        if r.returncode!=3: break
        time.sleep(60)
    log('Excel refreshed' if not r.returncode else 'Excel problem: '+(r.stdout+r.stderr)[-300:]); return not r.returncode
if __name__=='__main__':
    if sys.argv[1:2]==['--list']: make(sys.argv[2]); sys.exit()
    os.makedirs(OD,exist_ok=True); log('waiting for the main run to finish')
    while not(finished(0) and finished(1)): time.sleep(60)
    log('main run finished')
    while os.path.exists(HERE+'/find_log.txt') and not open(HERE+'/find_log.txt',encoding='utf8',errors='ignore').read().strip().split('\n')[-1].startswith('finished') and time.time()-os.path.getmtime(HERE+'/find_log.txt')<1200: time.sleep(60)
    refresh(); make(OD+'/sites.xlsx')
    r=run('collect_full.py',OD+'/sites.xlsx',OD,'--threads','16'); log('websites visited:',(r.stdout.strip().split('\n') or [''])[-1],r.stderr[-300:]); refresh()
    for i in range(20):
        r=run('collect_browser.py',OD,OD,'--tabs','2','--limit','100'); L=[l for l in r.stdout.strip().split('\n') if l]; log('second try in Chrome:',L[-1] if L else '',r.stderr[-200:] if r.returncode else '')
        if r.returncode or L and L[0].startswith('0 sites'): break
    refresh(); log('STEP 4 COMPLETE')
