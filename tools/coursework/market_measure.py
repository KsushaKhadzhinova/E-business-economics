# Расчёт SAM: python market_measure.py results.csv developers.csv
# results.csv: github.com/StackExchange/Survey, packages/archive/2025 (ODbL); developers.csv: github.com/github/innovationgraph, data (CC0).
import csv,sys,re,collections,json,math
csv.field_size_limit(10**9)
EU={'AT':'Austria','BE':'Belgium','BG':'Bulgaria','HR':'Croatia','CY':'Cyprus','CZ':'Czech Republic','DK':'Denmark','EE':'Estonia','FI':'Finland','FR':'France','DE':'Germany','GR':'Greece','HU':'Hungary','IE':'Ireland','IT':'Italy','LV':'Latvia','LT':'Lithuania','LU':'Luxembourg','MT':'Malta','NL':'Netherlands','PL':'Poland','PT':'Portugal','RO':'Romania','SK':'Slovakia','SI':'Slovenia','ES':'Spain','SE':'Sweden'}
CIS={'AM':'Armenia','AZ':'Azerbaijan','BY':'Belarus','KZ':'Kazakhstan','KG':'Kyrgyzstan','MD':'Moldova','RU':'Russia','TJ':'Tajikistan','TM':'Turkmenistan','UZ':'Uzbekistan'}
dev={x['iso2_code']:int(x['developers']) for x in csv.DictReader(open(sys.argv[2],encoding='utf-8')) if (x['year'],x['quarter'])==('2026','2')}
for n,g in (('EU',EU),('CIS',CIS)):
    print(n,sum(dev.get(c,0) for c in g),'missing',[c for c in g if c not in dev]); print({c:dev.get(c) for c in g})
countries=collections.Counter(); st={k:collections.Counter() for k in ('EU','CIS')}; entry=collections.Counter()
col='OfficeStackAsyncHaveWorkedWith'
tot=0
for r in csv.DictReader(open(sys.argv[1],encoding='utf-8-sig',newline='')):
    c=r['Country']; countries[c]+=1; tot+=1
    low=c.lower()
    reg=None
    for k,g in (('EU',EU),('CIS',CIS)):
        if any(low==v.lower() or low.startswith(v.lower()) for v in g.values()) or (k=='CIS' and ('moldova' in low or low=='russian federation')) or (k=='EU' and low in('czechia','slovak republic')): reg=k
    if not reg: continue
    a=r[col]
    if a in('','NA'): continue
    tools=set(a.split(';')); s=st[reg]; s['n']+=1
    m='Miro' in tools; l=any(t.startswith('Lucid') for t in tools)
    w=r['OfficeStackHaveEntry']; d=bool(re.search(r'draw\.?io|diagrams\.net|mermaid|plantuml|visio|excalidraw|c4|structurizr|dbdiagram',w or '',re.I))
    s['miro']+=m; s['lucid']+=l; s['ml']+=m or l; s['any']+=m or l or d; s['entry']+=d
    s['pro']+= r['MainBranch'].startswith('I am a developer'); s['pro_any']+= r['MainBranch'].startswith('I am a developer') and (m or l or d)
    for t in tools: entry[t]+=1
print('total',tot); print({k:dict(v) for k,v in st.items()})
print([x for x,_ in entry.most_common(40)])
print('unmatched sample',[c for c in countries if any(w in c.lower() for w in ('czech','mold','russ','kyr','slovak','viet'))])
