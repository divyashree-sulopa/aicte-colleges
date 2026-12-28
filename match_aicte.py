"""Match AICTE institutes to the AISHE college list by name, field of study and place. Usage: python match_aicte.py
Writes matches.json: {S.No: {code, name, dist, web, level: sure|check, why}}. Doubtful ones are 'check' and their contacts are not copied."""
import re,json,time,heapq,math,difflib,functools,openpyxl,collections as C
AICTE='original/AICTE_All_Institutes_WITH_CONTACTS.xlsx'; AISHE='D:/College contacts/backup/original.xlsx'; ALONE='original/AISHE standalone websites.json'
AB=dict(l.split(':') for l in '''govt:government gov:government goverment:government engg:engineering engineeering:engineering engg:engineering eng:engineering engineer:engineering tech:technology technological:technology technical:technology mgmt:management mgt:management managment:management instt:institute inst:institute institution:institute univ:university colege:college collge:college coll:college ploytechnic:polytechnic polytechic:polytechnic polytecnic:polytechnic shri:sri shree:sri sree:sri shri:sri womens:women woman:women girl:women girls:women ladies:women pharmaceutical:pharmacy pharmacetical:pharmacy pharma:pharmacy arts:art sciences:science sc:science mahavidyalay:mahavidyalaya mahavidhyalaya:mahavidyalaya mahavidyalya:mahavidyalaya studies:study educational:education teachers:education teacher:education training:education architectural:architecture agricultural:agriculture comm:commerce postgraduate:pg applications:application computers:computer saint:st catering:hotel hospitality:hotel business:management mba:management mca:computer computing:computer vidyalaya:mahavidyalaya'''.split())
STOP=set('of and the for a in at to dr prof smt late mr mrs autonomous campus dist district tal taluk taluka po post via near nr no'.split())
GEN=set('government college institute university school academy group society trust foundation center centre mahavidyalaya technology engineering science art commerce study research advanced higher national indian international india department faculty degree first grade pg polytechnic pharmacy management architecture nursing education law medical dental hotel design women agriculture computer application evening diploma information professional physical boys planning fashion private limited self finance aided'.split())
HARD=set('polytechnic pharmacy management architecture nursing education law medical dental hotel design women agriculture computer evening physical boys fashion'.split())
GROUPS='''hyderabad|rangareddi|ranga reddy|rangareddy|medchal|medchal malkajgiri|sangareddy|vikarabad;bangalore urban|bengaluru urban|bangalore|bengaluru|bangalore rural|bengaluru rural|bengaluru south|ramanagara;kancheepuram|kanchipuram|chengalpattu|chennai|thiruvallur|tiruvallur;mysore|mysuru|chamarajanagar|chamarajnagar;belgaum|belagavi;mumbai|mumbai city|mumbai suburban|thane|palghar;anantapur|ananthapuramu|sri sathya sai|anantapuramu;ahmednagar|ahilyanagar;ysr district|ysr kadapa|y s r kadapa|y s r district|ysr|kadapa|cuddapah|annamayya;chittoor|tirupati|annamayya;kanyakumari|kanniyakumari;tumkur|tumakuru;vishakhapatnam|visakhapatnam|visakhapatanam|anakapalli|vizianagaram;bardhaman|barddhaman|purba bardhaman|paschim bardhaman;nellore|spsr nellore|sri potti sriramulu nellore|tirupati;gulbarga|kalaburagi|kalaburgi|yadgir;shimoga|shivamogga;bellary|ballari|vijayanagara|vijayanagar;gurgaon|gurugram|mewat|nuh|faridabad|palwal;bagalkot|bagalkote;bijapur|vijayapura;sonepat|sonipat;thoothukudi|thoothukkudi|tuticorin;allahabad|prayagraj|kaushambi;mehsana|mahesana;balasore|baleshwar|baleswar;sabarkantha|sabar kantha|arvalli;banaskantha|banas kantha;bulandshahar|bulandshahr;chikaballapur|chikkaballapura|chikkaballapur|kolar;cuttack|cuttak|kataka|khordha|khurda|bhubaneswar;yamuna nagar|yamunanagar;delhi|new delhi|south delhi|north delhi|east delhi|west delhi|central delhi|south west delhi|north west delhi|south east delhi|north east delhi|shahdara;kamrup|kamrup metropolitan|kamrup metro;sundergarh|sundargarh;chikmagalur|chikkamagaluru|chickmagalur;osmanabad|dharashiv;aurangabad|chhatrapati sambhajinagar;firozpur|ferozepur|fazilka;mohali|sas nagar|s a s nagar|sahibzada ajit singh nagar|rupnagar;east champaran|purbi champaran|purba champaran;west champaran|pashchim champaran|paschim champaran;kutch|kachchh;khargone|west nimar|khargone west nimar;khandwa|east nimar|khandwa east nimar;angul|anugul;hoshangabad|narmadapuram;mahendergarh|mahendragarh;faizabad|ayodhya|ambedkar nagar;gautham buddha nagar|gautam buddha nagar|gautam budh nagar|ghaziabad;mukatsar|muktsar|sri muktsar sahib;ramabai nagar kanpur dehat|kanpur dehat|kanpur nagar|kanpur;barabanki|bara banki;hazaribag|hazaribagh;seraikela kharsawan|saraikela kharsawan|east singhbhum|east singhabhum|purbi singhbhum;bagpat|baghpat;panchmahal|panch mahals|mahisagar;bargarh|baragarh;j p nagar|amroha|jyotiba phule nagar;kaimur|kaimur bhabua;dakshina kannada|d kannada dk;uttara kannada|uttar kannada;nilgiris|the nilgiris;krishna|ntr|n t r;guntur|palnadu|bapatla;prakasam|bapatla|markapuram;east godavari|kakinada|konaseema|dr b r ambedkar konaseema|alluri sitharama raju;west godavari|eluru;kurnool|nandyal;srikakulam|parvathipuram manyam;vellore|tirupathur|ranipet|tirupattur;villupuram|viluppuram|kallakurichi;tirunelveli|tenkasi;nagapattinam|mayiladuthurai;tiruchirappalli|tiruchirapalli|trichy;warangal|hanumakonda|warangal rural|warangal urban|jangaon|jangoan;karimnagar|peddapalli|jagitial|jagtial|rajanna sircilla;khammam|bhadradri kothagudem;nalgonda|suryapet|yadadri bhuvanagiri;medak|siddipet|sangareddy;mahabubnagar|mahbubnagar|nagarkurnool|wanaparthy|narayanpet|jogulamba gadwal;nizamabad|kamareddy;adilabad|mancherial|nirmal|komaram bheem asifabad;jaipur|jaipur rural|kotputli behror|dudu;alwar|khairthal tijara|kotputli behror;jodhpur|jodhpur rural|phalodi;ajmer|beawar|kekri;nagaur|didwana kuchaman;ahmadabad|ahmedabad|gandhinagar;vadodara|chhota udepur|chhotaudepur;surat|tapi;rajkot|morbi;nawanshahr|shahid bhagat singh nagar|s b s nagar;lakhimpur kheri|kheri;maharajganj|mahrajganj;kendujhar keonjhar|keonjhar|kendujhar;jajapur|jajpur;khurda|khordha|bhubaneswar;raigad|raigarh;davanagere|davangere;bidar|bidar;kabirdham|kawardha;kanker|uttar bastar kanker;karimganj|sribhumi;sibsagar|sivasagar;howrah|haora;hooghly|hugli;north 24 parganas|north twenty four parganas|24 paraganas north;south 24 parganas|south twenty four parganas|24 paraganas south;paschim medinipur|medinipur west|west medinipur|jhargram;purba medinipur|medinipur east|east medinipur;durg|balod|bemetara|bhilai;raipur|baloda bazar|gariyaband;bilaspur|mungeli|gaurella pendra marwahi;belagavi|belagavi'''
GR=C.defaultdict(set)
for n,g in enumerate(GROUPS.split(';')):
    for x in g.split('|'): GR[x.strip()].add(n)
def flat(s): return ' '.join(re.findall('[a-z0-9]+',str(s or '').lower()))
def placed(a,b):
    a,b=flat(a),flat(b); return bool(a and b and (a==b or GR[a]&GR[b] or min(len(a),len(b))>4 and difflib.SequenceMatcher(None,a,b).ratio()>=.88))
def W(s):
    s=str(s or '').lower().split('(id:')[0]; s=re.sub(r'\(\s*(w|women|girls)\s*\)',' women ',s); s=re.sub(r'\([^)]*\)',' ',s); s=re.sub(r"['’`]s?\b",'',s); s=s.replace('post graduate','pg').replace('post-graduate','pg')
    o=[]; run=''
    for t in re.findall('[a-z0-9]+',s)+['']:
        if len(t)==1: run+=t; continue
        if run: o.append(run); run=''
        t=AB.get(t,t)
        if t and t not in STOP and not re.fullmatch(r'\d{5,6}',t): o.append(t)
    return o
@functools.lru_cache(None)
def like(a,b): return a==b or len(a)>4 and len(b)>4 and abs(len(a)-len(b))<=2 and a[0]==b[0] and difflib.SequenceMatcher(None,a,b).ratio()>=.86
def near(t,S): return t in S or any(like(t,u) for u in S)
def st(s):
    s=re.sub('[^a-z]','',str(s).lower().replace('&','and')); return 'dnhdd' if 'haveli' in s or 'daman' in s else 'jk' if 'jammu' in s or 'ladakh' in s else 'odisha' if s=='orissa' else s.replace('the','')[:9]
def dom(u): return re.sub(r'^https?://|^www\d?\.','',str(u or '').strip().lower().replace('http://www.','http://').replace('https://www.','https://')).split('/')[0].split(':')[0].removeprefix('www.')
def main(alone=False):
    # alone: match against the AISHE standalone list (polytechnics, PGDM institutes ...) instead of the college list; writes matches_standalone.json
    T0=time.time()
    if alone:
        A=[(c,re.sub(r'^\s*\d+\s*-\s*','',n),s,d,w if '.' in w else '') for c,n,s,d,w in json.load(open(ALONE,encoding='utf8'))]
        prev=json.load(open('matches.json',encoding='utf8'))
    else: A=[r for r in openpyxl.load_workbook(AISHE,read_only=True)['All colleges'].iter_rows(min_row=2,max_col=9,values_only=True) if r[0]]
    B=[r for r in openpyxl.load_workbook(AICTE,read_only=True)['All AICTE Institutes'].iter_rows(min_row=2,values_only=True) if r[3]]
    if alone: B=[b for b in B if prev.get(str(b[0]),{}).get('level')!='sure']
    NA=[W(a[1]) for a in A]; NB=[W(b[3]) for b in B]; df=C.Counter(t for n in NA+NB for t in set(n)); T=len(A)+len(B)
    wt=lambda t: (.6 if t in GEN else 1)*math.log(T/(1+df[t]))
    ix=C.defaultdict(list); web=C.defaultdict(list)
    for i,a in enumerate(A):
        for k in {t[:4] for t in NA[i] if t not in GEN}: ix[(st(a[2]),k)].append(i)
        if 'government' in NA[i]: ix[(st(a[2]),'GOVT',tuple(GR.get(flat(a[3])) or [flat(a[3])]))].append(i)
        d=dom(a[4])
        if d: web[d].append(i)
    pw={}
    for t in df: pw[t[:4]]=min(pw.get(t[:4],99),wt(t))
    PA=[{t[:4] for t in m} for m in NA]; HA=[set(m)&HARD for m in NA]; GA=['government' in m for m in NA]; near_place=functools.lru_cache(None)(placed); print('loaded',round(time.time()-T0),'s',flush=True)
    out={}
    for b,n in zip(B,NB):
        s=st(b[1]); n=set(n); addr=set(W(b[4]))|set(W(b[5])); c=set()
        keys=sorted((x for x in {(s,t[:4]) for t in n if t not in GEN} if x in ix),key=lambda x:len(ix[x]))[:3]
        for k in keys: c.update(ix[k][:1500])
        if 'government' in n: c.update(ix.get((s,'GOVT',tuple(GR.get(flat(b[5])) or [flat(b[5])])),[]))
        # quick pre-selection: keep the 30 candidates sharing the most distinctive words, then compare those in detail
        pn={t[:4] for t in n}; hn=n&HARD; gv='government' in n; sc=[]
        for i in c:
            if HA[i]!=hn or GA[i]!=gv: continue
            pl=near_place(A[i][3],b[5]); sc.append((sum(pw[x] for x in pn&PA[i])+(4 if pl else 0)-.15*len(PA[i]),i))
        L=[]
        for _,i in heapq.nlargest(30,sc):
            m=set(NA[i]); a=A[i]; dA=set(W(a[3]))
            if (n&HARD)!=(m&HARD): continue
            eb,ea=n&{'engineering','technology'},m&{'engineering','technology'}
            if bool(eb)!=bool(ea) and not (n&HARD): continue
            if ('government' in n)!=('government' in m): continue
            num=lambda S:{t for t in S if t.isdigit() or t in('ii','iii','iv')}
            if num(n)!=num(m): continue
            shared=[t for t in n if near(t,m)]; ident=[t for t in shared if t not in GEN]
            onlyb=[t for t in n if t not in shared and not near(t,dA)]; onlya=[t for t in m if not near(t,n) and not near(t,addr)]
            sh=sum(map(wt,shared)); cb=sh/(sh+sum(map(wt,onlyb)) or 1); ca=sh/(sh+sum(map(wt,onlya)) or 1)
            pl=near_place(a[3],b[5]); town=[t for t in ident if near(t,addr) or near(t,dA)]; own=[t for t in ident if t not in town]
            L.append((min(ca,cb)+(.1 if pl else 0),ca,cb,pl,own,town,i))
        L.sort(key=lambda x:-x[0]); r=None
        if L:
            q,ca,cb,pl,own,town,i=L[0]; tie=len(L)>1 and L[1][0]>=q-.03
            rare=any(df[t]<400 for t in own) or len(own)>=2; e=min(ca,cb)
            if pl and e>=.85 and (rare or (town and e>=.97)) and not tie: r=(i,'sure','same name and place')
            elif e>=.85 and (rare or town) and (pl or e>=.95): r=(i,'check','more than one similar college' if tie else 'same name, place differs' if not pl else 'common name')
            elif pl and e>=.68 and own: r=(i,'check','name is only partly the same')
            elif pl and e>=.85: r=(i,'check','more than one similar college' if tie else 'name has no town to compare')
        w=web.get(dom(b[9]),[]) if dom(b[9]) else []
        if len(w)==1 and (not r or r[1]=='check') and st(A[w[0]][2])==s and set(NA[w[0]])&HARD==n&HARD and any(near(t,set(NA[w[0]])) for t in n if t not in GEN): r=(w[0],'sure','same website')
        if r and r[1]=='sure' and r[2]!='same website' and ('pg' in n)!=('pg' in NA[r[0]]): r=(r[0],'check','one is a PG college')
        if r: a=A[r[0]]; out[str(b[0])]=dict(code=a[0],name=a[1],dist=a[3],web=a[4] or '',level=r[1],why=r[2])
    use=C.defaultdict(list)
    for k,v in out.items():
        if v['level']=='sure': use[v['code']].append(k)
    nm={str(b[0]):tuple(sorted(W(b[3]))) for b in B}
    for k,v in use.items():
        if len({nm[x] for x in v})>1:
            for x in v: out[x].update(level='check',why='several AICTE institutes point to this college')
    json.dump(out,open('matches_standalone.json' if alone else 'matches.json','w',encoding='utf8'),ensure_ascii=False,indent=0)
    print(len(B),C.Counter((v['level'],v['why']) for v in out.values())); print('sure',sum(v['level']=='sure' for v in out.values()),'none',len(B)-len(out))
if __name__=='__main__':
    import sys; main('--standalone' in sys.argv)
