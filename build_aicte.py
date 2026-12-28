"""Build 'AICTE colleges.xlsx' from the original AICTE file, matches.json and the contacts collected in D:\\College contacts. Run again any time to refresh."""
import sys,os,json,glob,time,shutil,collections as C,openpyxl,xlsxwriter
sys.path.insert(0,'D:/College contacts'); sys.dont_write_bytecode=True
from update_input import merge,cut,item,status,freebies
BOOK='AICTE colleges.xlsx'; SRC='original/AICTE_All_Institutes_WITH_CONTACTS.xlsx'
NEW=[('Courses offered',50),('Phone numbers (whose)',46),('Emails (whose)',46),('Principal (from website)',28),('Postal address',45),('Website (from AISHE list)',34),('Website (found by name)',34),('Matched college (AISHE)',44),('Result',48)]
WID={'S.No':7,'State/UT':18,'AICTE ID':16,'Institution Name':50,'Address':40,'District':18,'Institution Type':22,'Source/Category':26,'Phone':18,'Website':32,'Contact Lookup Status':22}
OWN=os.environ.get('AICTE_DATA','full')
def fill(c,d):
    g=d if d and not d['err'] and not d.get('spam') else {}
    c['Courses offered']=cut(g.get('courses',[])); c['Phone numbers (whose)']=cut([item(x) for x in g.get('phones',[])]); c['Emails (whose)']=cut([item(x) for x in g.get('emails',[])]); c['Principal (from website)']=g.get('principal',''); c['Postal address']=g.get('address','')
def main():
    stamp=lambda: [os.stat(BOOK).st_mtime_ns,os.stat(BOOK).st_size]
    if os.path.exists(BOOK):
        try: os.rename(BOOK,BOOK)
        except PermissionError: print('Close "AICTE colleges.xlsx" first, then run this again'); return 3
        if not os.path.exists('last_written.json') or json.load(open('last_written.json'))!=stamp():
            os.makedirs('backup',exist_ok=True); shutil.copy2(BOOK,'backup/your version '+time.strftime('%d %b %H%M')+'.xlsx'); print('You had changed the file: your version was copied to the backup folder')
    M=json.load(open('matches.json',encoding='utf8')); need={v['code'] for v in M.values()}; R={}
    for f in sorted(glob.glob('D:/College contacts/full/data*.jsonl')):
        for l in open(f,'rb'):
            try: d=json.loads(l)
            except ValueError: continue
            if d['code'] in need: R[d['code']]=merge(R.get(d['code']),d)
    for d in freebies('D:/College contacts/free'):
        if d['code'] in need: R[d['code']]=merge(R.get(d['code']),d)
    for f in sorted(glob.glob(OWN+'/data*.jsonl')): # step 4: websites from the AICTE file, codes A-<S.No>
        for l in open(f,'rb'):
            try: d=json.loads(l); R[d['code']]=merge(R.get(d['code']),d)
            except ValueError: pass
    w=openpyxl.load_workbook(SRC,read_only=True); it=w['All AICTE Institutes'].iter_rows(values_only=True); h=list(next(it)); rows=[r for r in it if any(v is not None for v in r)]; other=[r for r in w['Contact Lookup Progress'].iter_rows(values_only=True)]
    FW={}; PW={}
    if os.path.exists('found_websites.jsonl'):
        for l in open('found_websites.jsonl',encoding='utf8'):
            try: d=json.loads(l); FW[d['no']]=d['web'] or FW.get(d['no'],''); PW[d['no']]=d.get('possible','')
            except ValueError: pass
    SM=json.load(open('matches_standalone.json',encoding='utf8')) if os.path.exists('matches_standalone.json') else {}
    out=[]
    for r in rows:
        m=M.get(str(r[0])); c=dict.fromkeys([n for n,_ in NEW],'')
        if m and m['level']=='sure':
            d=R.get(m['code']); c['Matched college (AISHE)']=f"{m['name']} ({m['code']})"; c['Website (from AISHE list)']=m['web']; fill(c,d)
            c['Result']=status(m['web'],d)
            if c['Result']=='No website in AISHE list': c['Result']='To do: visit website from AICTE file' if r[9] else 'To do: website needed'
        elif m: c['Matched college (AISHE)']=f"Possible: {m['name']}, {m['dist']} ({m['code']})"; c['Result']='CHECK: '+m['why']+'; contacts not copied'
        else: c['Result']='To do: visit website from AICTE file' if r[9] else 'To do: website needed'
        q=SM.get(str(r[0]))
        if q and q['level']=='sure' and not c['Phone numbers (whose)'] and not c['Emails (whose)'] and not (m and m['level']=='sure'): # official AISHE standalone list
            c['Matched college (AISHE)']=f"{q['name']} ({q['code']})"; c['Website (from AISHE list)']=q['web']
            c['Result']='To do: visit website from AICTE file' if r[9] else 'To do: visit website from AISHE standalone list' if q['web'] else 'To do: website needed'
        if c['Result']=='To do: website needed' and FW.get(str(r[0])): c['Website (found by name)']=FW[str(r[0])]; c['Result']='To do: visit website found by name'
        elif c['Result']=='To do: website needed' and PW.get(str(r[0])): c['Result']='CHECK: possible website '+PW[str(r[0])]+' ; not used'
        o=R.get(f'A-{r[0]}')
        if o and not c['Phone numbers (whose)'] and not c['Emails (whose)']: # use the website given in the AICTE file
            old=c['Courses offered']; fill(c,o); c['Courses offered']=c['Courses offered'] or old; c['Result']=('From AICTE file website: ' if r[9] else 'From website found by name: ' if c['Website (found by name)'] else 'From AISHE standalone website: ')+status(o['web'],o)
        got=bool(c['Phone numbers (whose)'] or c['Emails (whose)']); eng=str(r[7]).startswith('Engineering'); out.append((not eng,not got,not c['Courses offered'],r[0],r,c))
    out.sort(key=lambda x:x[:4]); tmp='building.xlsx'; X=xlsxwriter.Workbook(tmp,{'strings_to_formulas':False,'strings_to_urls':False,'constant_memory':True})
    F=lambda **k: X.add_format({'font_name':'Arial','font_size':10,'valign':'top',**k}); P=F(); W=F(text_wrap=1); BT=F(bold=1); H=F(bold=1,bg_color='#1F3864',font_color='white',text_wrap=1); G=F(bold=1,bg_color='#2E7D32',font_color='white',text_wrap=1); N=F(num_format='#,##0')
    s=X.add_worksheet('All AICTE Institutes'); hs=h+[n for n,_ in NEW]
    for k,x in enumerate(hs): s.set_column(k,k,WID.get(x) or dict(NEW)[x])
    s.freeze_panes(1,4); s.set_row(0,32); s.set_landscape()
    for k,x in enumerate(hs): s.write_string(0,k,x,H if k<len(h) else G)
    for i,(_,_,_,_,r,c) in enumerate(out,1):
        s.set_row(i,75 if c['Phone numbers (whose)'] or c['Emails (whose)'] or c['Courses offered'] else 15)
        for k,v in enumerate(list(r)+[c[n] for n,_ in NEW]):
            if v is None or v=='': continue
            if isinstance(v,(int,float)): s.write_number(i,k,v,P)
            else: s.write_string(i,k,str(v)[:32700],W if k>=len(h) or hs[k]=='Institution Name' else P)
    s.autofilter(0,0,len(out),len(hs)-1)
    q=X.add_worksheet('Summary'); q.set_column(0,0,58); q.set_column(1,3,18); q.set_row(0,32); L='ABCDEFGHIJKLMNOPQRSTUVWXYZ'
    for k,x in enumerate(('Status','Engineering','Other programmes','All')): q.write_string(0,k,x,H)
    has=lambda c:bool(c['Phone numbers (whose)'] or c['Emails (whose)']); res=lambda c:c['Result']
    T=[('Institutes in the list',lambda c:True),('Safely matched to an institution in the AISHE lists',lambda c:c['Matched college (AISHE)'] and not c['Matched college (AISHE)'].startswith('Possible')),('With a phone or email collected',has),('With courses collected',lambda c:bool(c['Courses offered'])),('Matched, website not visited yet (fills in later)',lambda c:res(c)=='Not visited yet'),('CHECK: possible match, needs a look',lambda c:c['Matched college (AISHE)'].startswith('Possible')),('To do: visit the website in the AICTE file',lambda c:'from AICTE file' in res(c) and res(c).startswith('To do')),('To do: visit the website in the AISHE standalone list',lambda c:'visit website from AISHE' in res(c)),('Websites found by name',lambda c:bool(c['Website (found by name)'])),('CHECK: possible website found, not used',lambda c:'possible website' in res(c)),('To do: website needed',lambda c:res(c)=='To do: website needed')]
    for i,(n,f) in enumerate(T,1):
        e=sum(bool(f(o[5])) for o in out if not o[0]); a=sum(bool(f(o[5])) for o in out); q.write_string(i,0,n,BT); [q.write_number(i,k,v,N) for k,v in((1,e),(2,a-e),(3,a))]; print(f'{n}: engineering {e}, other {a-e}, all {a}')
    q.write_string(len(T)+2,0,'Counts as of '+time.strftime('%d %b %Y %H:%M')+'. Rows overlap between lines. Green columns were added; the others are from the AICTE file.',P)
    z=X.add_worksheet('Contact Lookup Progress'); z.set_column(0,0,44); z.set_column(1,1,14)
    for i,r in enumerate(other):
        for k,v in enumerate(r):
            if v is not None: z.write(i,k,v,H if i==0 else P)
    X.close(); os.replace(tmp,BOOK); json.dump(stamp(),open('last_written.json','w')); return 0
if __name__=='__main__': os.chdir(os.path.dirname(os.path.abspath(__file__))); sys.exit(main())
