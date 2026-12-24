"""Builds the one-page CareDx TAM workbook: patients, covered tests, prices, and the share of the market CareDx needs.
Compact version of the Base case in https://github.com/ElRroRo/caredx-tam-models
Usage: python build_tam.py CareDx-TAM.xlsx   (then open in Excel or LibreOffice to calculate)"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter as L, column_index_from_string as ci
FN="Aptos"; INK="191919"; MUTE="666666"; NAVY="1F3A5F"; WHITE="FFFFFF"
F=lambda **k: Font(**{"name":FN,"size":11,"color":INK,**k}); BLUE=F(color="0000FF"); LINK=F(color="1155CC",underline="single")
BAND=PatternFill("solid",fgColor="E9EEF5"); HEAD=PatternFill("solid",fgColor=NAVY)
line=Border(bottom=Side(style="thin",color="DDE3EA")); top=Border(top=Side(style="thin",color=NAVY))
N,P1,P2,P0='#,##0','0.0%','0.00%','0%'
wb=Workbook(); T=wb.active; T.title="TAM"; M=wb.create_sheet("Management case"); I=wb.create_sheet("Inputs")
def put(ws,a,v,font=None,nf=None,al=None,fill=None,b=None,wrap=False):
    c=ws[a]; c.value=v; c.font=font or F(); c.alignment=Alignment(horizontal=al,vertical="center",wrap_text=wrap)
    if nf: c.number_format=nf
    if fill: c.fill=fill
    if b: c.border=b
    return c
# ---------------------------------------------------------------- Inputs
put(I,"B2","Inputs",F(size=16,bold=True,color=NAVY)); put(I,"B3","Blue = type over it. Black = calculated.",F(size=10,color=MUTE))
put(I,"B5","New patients a year",F(bold=True,color=NAVY))
I.merge_cells("C6:E6"); I.merge_cells("F6:G6")
for c in "BCDEFG": I[f"{c}6"].fill=HEAD
put(I,"C6","Transplants",F(bold=True,color=WHITE),None,"center",HEAD); put(I,"F6","HPV cancer",F(bold=True,color=WHITE),None,"center",HEAD)
for c,h in zip("BCDEFG",("Year","Kidney","Heart","Lung","Throat","Anal")): put(I,f"{c}7",h,F(bold=True,color=WHITE),None,"center" if c=="B" else "right",HEAD)
D={"C":{2016:19840,2017:20670,2018:22010,2019:24230,2020:23640,2021:25510,2022:26300,2023:28142,2024:28492,2025:28387},
"D":{2016:3210,2017:3270,2018:3440,2019:3600,2020:3720,2021:3860,2022:4160,2023:4599,2024:4636},
"E":{2016:2300,2017:2438,2018:2516,2019:2713,2020:2546,2021:2526,2022:2693,2023:3028,2024:3346},"F":{2020:16000},"G":{2020:7600}}
G={"C":"TAM!$C$13","D":"TAM!$C$14","E":"TAM!$C$15","F":"TAM!$C$16","G":"TAM!$C$17"}
row=lambda y: 8+(2036-y)
for y in range(2036,2015,-1):
    r=row(y); put(I,f"B{r}",str(y)+("E" if y>2025 else ""),F(),None,"center",None,line)
    for c in "CDEFG":
        v=D[c].get(y); hard=v is not None
        if not hard: v=f"={c}{r+1}*(1+{G[c]})" if y>2020 else (f"={c}{r-1}/(1+{G[c]})" if y>=2019 else None)
        put(I,f"{c}{r}",v,BLUE if hard else F(),N,"right",None,line)
put(I,"I5","Covered tests per patient, by year since the transplant or the cancer diagnosis",F(bold=True,color=NAVY))
O5=("Kidney","Heart","Lung","Throat","Anal")
put(I,"I6",None,None,None,None,HEAD); put(I,"I7","Year",F(bold=True,color=WHITE),None,"center",HEAD)
for a,t,hs in (("J","Medicare schedule",O5),("O","When rejection is suspected",O5[:3]),("R","Transplant still working, or cancer not back",("Kidney (deceased)","Kidney (living)","Heart","Lung","Throat","Anal")),("X","Tests per new patient",O5)):
    I.merge_cells(f"{a}6:{L(ci(a)+len(hs)-1)}6"); put(I,f"{a}6",t,F(bold=True,color=WHITE),None,"center",HEAD)
    for k,h in enumerate(hs): put(I,f"{L(ci(a)+k)}7",h,F(bold=True,color=WHITE),None,"right",HEAD,None,True)
sched=dict(J=[6,4,4,1,1],K=[12,4,4,2,2],L=[12,4,4,1,1],M=[4,4,2,2,2],N=[4,4,4,2,2])
fc=dict(O=[1.75,.875,.875]+[.25]*7,P=[.491]+[.246]*9,Q=[.289]+[.145]*9)
surv=dict(R=[.9695,.9157,.8688,.8244,.7823,.7380,.6921,.6491,.6088,.5710],S=[.9899,.9658,.9380,.9110,.8848,.8527,.8153,.7796,.7454,.7128],T=[.9566,.9007,.8727,.8446,.8166,.7896,.7634,.7381,.7136,.6900],U=[.9445,.8501,.7722,.6996,.6322,.5713,.5163,.4665,.4216,.3809],V=[.9592,.8947,.8549,.8249,.7999],W=[.9220,.8142,.7597,.7248,.6948])
oth=[("Kidneys from living donors",.2365,P1),("First-year transplant tests done in the year of surgery",.6,P0),("Kidney transplants older than 10 years",90427,N),("Tests a year on each of those",.075,"0.000"),("Throat cancer patients who enter follow-up testing",.95,P0),("Anal cancer patients who enter follow-up testing",.84,P0),("Cancer tests done 0, 1 and 2 calendar years later",(.28125,.6875,.03125),P1)]
LD,F1,OLD,OR,ET,EA=("$N$%d"%r for r in range(21,27)); W0,W1,W2="$N$27","$O$27","$P$27"
for k in range(10):
    r=8+k; put(I,f"I{r}",k+1,F(),None,"center",None,line)
    for c,v in sched.items(): put(I,f"{c}{r}",v[k] if k<5 else 0,BLUE,'0;-0;"-"',"right",None,line)
    for c,v in fc.items(): put(I,f"{c}{r}",v[k],BLUE,"0.00","right",None,line)
    for c,v in surv.items(): put(I,f"{c}{r}",v[k] if k<len(v) else None,BLUE,P0,"right",None,line)
    for c,s,f,sv in (("X","J","O",f"({LD}*S{r}+(1-{LD})*R{r})"),("Y","K","P",f"T{r}"),("Z","L","Q",f"U{r}")):
        cur,prv=f"({s}{r}+{f}{r})",f"({s}{r-1}+{f}{r-1})"
        put(I,f"{c}{r}",f"={F1}*{cur}*{sv}" if k==0 else f"=((1-{F1})*{prv}+0.5*{cur})*{sv}" if k==1 else f"=0.5*({prv}+{cur})*{sv}",F(),"0.00","right",None,line)
    for c,s,sv,e in (("AA","M","V",ET),("AB","N","W",EA)):
        put(I,f"{c}{r}",f"={e}*({W0}*{s}{r}*{sv}{r}"+(f"+{W1}*{s}{r-1}*{sv}{r-1}" if k else "")+(f"+{W2}*{s}{r-2}*{sv}{r-2}" if k>1 else "")+")",F(),"0.00","right",None,line)
put(I,"I20","Other",F(bold=True,color=NAVY))
for r,(t,v,nf) in enumerate(oth,21):
    put(I,f"I{r}",t)
    for j,x in enumerate(v if isinstance(v,tuple) else (v,)): put(I,f"{L(14+j)}{r}",x,BLUE,nf,"right")
put(I,"I29","Sources",F(bold=True,color=NAVY))
src=[("Transplants, 2016-2024","OPTN/SRTR 2024 Annual Data Report. Lung leaves out heart-lung, counted under heart","https://srtr.hrsa.gov/adr/2024/Overview/"),
("Kidney transplants, 2025","UNOS, 28 Jan 2026. Heart and lung 2025 are estimates","https://unos.org/media-resources/releases/u-s-surpasses-49000-organ-transplants-while-deceased-organ-donations-dip/"),
("HPV cancer cases","CDC, 2018-2022 average, placed at 2020. Other years use the growth on the TAM sheet","https://www.cdc.gov/cancer/hpv/cases.html"),
("Transplant survival","USRDS 2025 ch. 7 and Poggio et al. 2021 for kidney; SRTR chapters for heart and lung","https://usrds-adr.niddk.nih.gov/2025/end-stage-renal-disease/7-kidney-transplant"),
("Cancer survival","Our reading of trials RTOG 1016, NRG-HN002, RTOG 98-11 and ACT II","https://pubmed.ncbi.nlm.nih.gov/30449625/"),
("Transplant test schedule","Medicare policy L40060, in effect since 30 Aug 2026. Years 4-5 are our judgment","https://www.cms.gov/medicare-coverage-database/view/lcd.aspx?lcdid=40060"),
("Cancer test schedule","Medicare article A58376 and Naveris FAQ","https://naveris.com/faq/"),
("Suspected rejection","Our judgment, from CareDx 2024 investor day p.22 and the ProActive study","https://pmc.ncbi.nlm.nih.gov/articles/PMC11335081/"),
("Patient growth","Our judgment: transplants at half the 2019-24 pace, cancers near published projections",None),
("CPI, expected","Philadelphia Fed, Survey of Professional Forecasters, Q4 2026, 10-year median 2.49%","https://www.philadelphiafed.org/surveys-and-data/real-time-data-research/survey-of-professional-forecasters"),
("Healthcare on top of CPI","BLS medical care CPI 4.88% a year against 3.45% for all items, Nov 1947 to Nov 2026","https://fred.stlouisfed.org/series/CPIMEDNS"),
("Medicare prices","CareDx 10-K for 2025, pp.12-13; NavDx from the Q3 2026 10-Q, p.45. Heart = AlloMap and AlloSure together",None),
("CareDx, 2025","10-K for 2025: testing revenue, about 200,000 tests. NavDx: audited Naveris accounts (8-K/A, 16 Sep 2026), before CareDx owned it; tests estimated",None),
("CareDx, 2026","Q4 2026 guidance x 4, without older-test revenue (Q3 2026 deck, p.17)",None),
("Growth needed","Reverse DCF at $82.67, the close of 23 Dec 2026: 23.0% a year for ten years",None)]
for r,(a,b,u) in enumerate(src,30):
    put(I,f"I{r}",a); c=put(I,f"N{r}",b)
    if u: c.hyperlink=u; c.font=LINK
W=dict(A=2,B=9,H=4,I=9,R=18,S=14); 
for i in range(1,29): I.column_dimensions[L(i)].width=W.get(L(i),10.5)
I.row_dimensions[7].height=20
# ---------------------------------------------------------------- TAM
Y=list(range(2025,2037)); col={y:L(4+i) for i,y in enumerate(Y)}; a,z=col[2025],col[2036]
put(T,"B2","How big is CareDx's market, and how much of it does the share price need?",F(size=16,bold=True,color=NAVY))
put(T,"B3","Every test Medicare's schedule covers, for every US patient, whoever sells it. Blue = type over it. Black = calculated.",F(size=10,color=MUTE))
put(T,"B5",None,None,None,None,HEAD); put(T,"C5","Growth a year",F(bold=True,color=WHITE),None,"right",HEAD)
for y in Y: put(T,f"{col[y]}5",str(y)+("E" if y>2025 else ""),F(bold=True,color=WHITE),None,"right",HEAD)
def sec(r,t):
    for c in ["B","C"]+list(col.values()): T[f"{c}{r}"].fill=BAND
    put(T,f"B{r}",t,F(bold=True,color=NAVY),None,None,BAND)
def rw(r,t,g,fn,nf,bold=False,gnf=P1,inp=(),b=line):
    put(T,f"B{r}",t,F(bold=bold),None,None,None,b)
    gv=f"=({z}{r}/{a}{r})^(1/11)-1" if g=="cagr" else g
    put(T,f"C{r}",gv,BLUE if isinstance(g,float) else F(bold=bold),gnf,"right",None,b)
    for i,y in enumerate(Y): put(T,f"{col[y]}{r}",fn(y,col[y],L(3+i)),F(bold=bold,color="0000FF" if y in inp else INK),nf,"right",None,b)
sec(7,"Price growth")
for r,t,v,n in ((8,"CPI, expected",.025,"Ten-year forecast, Philadelphia Fed survey, Q4 2026"),(9,"Healthcare on top of CPI",.014,"Average gap since 1947. Over the last ten years it was -1.0%"),(10,"Price growth used","=C8+C9","Applied to every price from 2027")):
    put(T,f"B{r}",t,F(bold=r==10),None,None,None,line); put(T,f"C{r}",v,BLUE if r<10 else F(bold=True),P1,"right",None,line); put(T,f"D{r}",n,F(size=10,color=MUTE)); T[f"D{r}"].alignment=Alignment(indent=1,vertical="center")
sec(12,"New patients a year")
for r,(n,c,g) in enumerate((("Kidney transplants","C",.0165),("Heart transplants","D",.0259),("Lung transplants","E",.0214),("Throat cancer, HPV","F",.0178),("Anal cancer, HPV","G",.0242)),13): rw(r,n,g,lambda y,x,p,c=c:f"=Inputs!{c}{row(y)}",N)
sec(19,"Tests covered a year")
def tests(c,w,extra=""): return lambda y,x,p: f"=SUMPRODUCT(Inputs!${w}$8:${w}$17,Inputs!${c}${row(y)}:${c}${row(y)+9}){extra}"
rw(20,"Kidney","cagr",tests("C","X",f"+Inputs!{OLD}*Inputs!{OR}"),N); rw(21,"Heart","cagr",tests("D","Y"),N); rw(22,"Lung","cagr",tests("E","Z"),N)
rw(23,"Transplant tests","cagr",lambda y,x,p:f"=SUM({x}20:{x}22)",N,True,b=top)
rw(24,"Throat cancer","cagr",tests("F","AA"),N); rw(25,"Anal cancer","cagr",tests("G","AB"),N)
rw(26,"Cancer tests","cagr",lambda y,x,p:f"=SUM({x}24:{x}25)",N,True,b=top)
sec(28,"Medicare price per test ($)")
for r,(n,v5,v6) in enumerate((("Kidney",2841,2753),("Heart",5993,5993),("Lung",2753,2753),("Cancer (NavDx)",1800,1800)),29):
    rw(r,n,"=$C$10",lambda y,x,p,r=r,v5=v5,v6=v6:v5 if y==2025 else v6 if y==2026 else f"={p}{r}*(1+$C{r})",N,inp=(2025,2026))
sec(34,"Market at the full Medicare price ($M)")
rw(35,"Transplant tests","cagr",lambda y,x,p:f"=SUMPRODUCT({x}20:{x}22,{x}29:{x}31)/10^6",N); rw(36,"Cancer tests","cagr",lambda y,x,p:f"={x}26*{x}32/10^6",N)
rw(37,"Total","cagr",lambda y,x,p:f"={x}35+{x}36",N,True,b=top)
sec(39,"What CareDx needs at $82.67")
rv=lambda p_,t_,r,v: (lambda y,x,p: v if y==2025 else f"={x}{p_}*{x}{t_}/10^6" if y==2026 else f"={p}{r}*(1+$C{r})")
rw(40,"Transplant test revenue ($M)",.2301,rv(42,44,40,274.495),N,inp=(2025,)); rw(41,"Cancer test revenue ($M)","=$C$40",rv(43,45,41,34.021),N,inp=(2025,))
pr=lambda r,rr,tt,v: (lambda y,x,p: f"={x}{rr}*10^6/{x}{tt}" if y==2025 else v if y==2026 else f"={p}{r}*(1+$C{r})")
rw(42,"Price it gets per transplant test ($)","=$C$10",pr(42,40,44,1550),N,inp=(2026,)); rw(43,"Price it gets per cancer test ($)","=$C$10",pr(43,41,45,825),N,inp=(2026,))
nt=lambda rr,pp,v5,v6: (lambda y,x,p: v5 if y==2025 else v6 if y==2026 else f"={x}{rr}*10^6/{x}{pp}")
rw(44,"Transplant tests",None,nt(40,42,200000,248000),N,inp=(2025,2026)); rw(45,"Cancer tests",None,nt(41,43,41949,64000),N,inp=(2025,2026))
sec(47,"Share of the market it needs")
rw(48,"Transplant tests",None,lambda y,x,p:f"={x}44/{x}23",P0,True); rw(49,"Cancer tests",None,lambda y,x,p:f"={x}45/{x}26",P0,True); rw(50,"Both, in dollars",None,lambda y,x,p:f"=({x}40+{x}41)/{x}37",P0,True)
T.conditional_formatting.add(f"D48:{z}50",CellIsRule(operator="greaterThan",formula=["1"],font=Font(bold=True,color="9C2F00"),fill=PatternFill("solid",bgColor="FCE4D6")))
put(T,"B52","Shaded = more than the whole market. 2025 is actual (cancer tests estimated), 2026 is Q4 guidance x 4, and growth starts in 2027.",F(size=10,color=MUTE))
T.column_dimensions["A"].width=2; T.column_dimensions["B"].width=36; T.column_dimensions["C"].width=14
for c in col.values(): T.column_dimensions[c].width=10.5
# ---------------------------------------------------------------- Management case
SOLVE=PatternFill("solid",fgColor="FCE4D6")
put(M,"B2","What you have to believe for management's $12.5B",F(size=16,bold=True,color=NAVY))
put(M,"B3","Blue = CareDx's slides. Shaded = what those numbers force you to assume. US, one year.",F(size=10,color=MUTE))
for c,h in zip("BCDE",(None,"Management","Medicare today",None)): put(M,f"{c}5",h,F(bold=True,color=WHITE),None,"right",HEAD)
def msec(r,t):
    for c in "BCDE": M[f"{c}{r}"].fill=BAND
    put(M,f"B{r}",t,F(bold=True,color=NAVY),None,None,BAND)
def mrw(r,t,m,d,nf,note=None,inp=False,solve=False,bold=False,b=line):
    put(M,f"B{r}",t,F(bold=bold),None,None,None,b)
    put(M,f"C{r}",m,F(bold=bold or solve,color="0000FF" if inp else INK),nf,"right",SOLVE if solve else None,b)
    put(M,f"D{r}",d,F(bold=bold),nf,"right",None,b); c=put(M,f"E{r}",note,F(size=10,color=MUTE,bold=False),None,None,None,b); c.alignment=Alignment(horizontal="left",indent=1,vertical="center")
msec(6,"Transplant tests")
mrw(7,"Americans living with a transplant",400000,"=C7",N,"Every organ, livers included",True)
mrw(8,"Tests each, a year","=C10*10^6/C9/C7","=TAM!E23/D7","0.0",'="One every "&TEXT(52/C8,"0")&" weeks, for life"',solve=True)
mrw(9,"Price per test ($)","=D9","=TAM!E35*10^6/TAM!E23",N,'="Full Medicare price. CareDx collects about $"&TEXT(TAM!E42,"#,##0")')
mrw(10,"Market ($M)",6000,"=TAM!E35",N,None,True,bold=True,b=top)
msec(12,"Cancer follow-up tests")
mrw(13,"New HPV throat and anal cancers a year","=D13","=TAM!E16+TAM!E17",N)
mrw(14,"Tests for each patient","=C16*10^6/C15/C13","=TAM!E26/D13","0.0",'=TEXT(C14/D14,"0.0")&" times what Medicare covers"',solve=True)
mrw(15,"Price per test ($)","=D15","=TAM!E32",N)
mrw(16,"Market ($M)",1500,"=TAM!E36",N,None,True,bold=True,b=top)
msec(18,"Cancer diagnosis tests")
mrw(19,"New HPV throat and anal cancers a year","=D19","=D13",N)
mrw(20,"Tests for each cancer found","=C22*10^6/C21/C19",0,'0.0;-0.0;"-"',"Not covered yet",solve=True)
mrw(21,"Price per test ($)","=D21","=TAM!E32",N)
mrw(22,"Market ($M)",3000,"=D19*D20*D21/10^6",'#,##0;-#,##0;"-"',None,True,bold=True,b=top)
msec(24,"Everything else ($M)")
mrw(25,"Cell therapy and blood cancers",1000,None,N,"No math on the slide",True)
mrw(26,"Software and patient services",1000,None,N,"No math on the slide",True)
mrw(28,"Total ($M)","=C10+C16+C22+C25+C26","=D10+D16+D22",N,'="Tests only, management\'s is "&TEXT((C10+C16+C22)/D28,"0.0")&" times bigger"',bold=True,b=top)
put(M,"B30","CareDx shows totals, not its math, so the shaded cells are worked backwards from them. Medicare today = the 2026 column of the TAM sheet.",F(size=10,color=MUTE))
put(M,"B31",'="Cancer follow-up: "&TEXT(C16*10^6/C15/(C13+14800),"0")&" tests, not "&TEXT(C14,"0")&", if CareDx also counts the 14,800 gynecologic cancers a year (CDC). It only plans those tests (p.13)."',F(size=10,color=MUTE))
put(M,"B32","Sources: CareDx Q1 2026 deck, pp.13, 18 and 20 (\"more than $12 billion\" is also in its July 2026 release). The 400,000 is from its 2024 investor day, p.15.",F(size=10,color=MUTE))
for c,w in zip("ABCDE",(2,40,15,16,46)): M.column_dimensions[c].width=w
for ws in (T,M,I):
    ws.sheet_view.showGridLines=False; ws.page_setup.orientation="landscape"; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1; ws.sheet_properties.pageSetUpPr.fitToPage=True
    for r in range(5,53):
        if ws.row_dimensions[r].height is None: ws.row_dimensions[r].height=17
wb.save(sys.argv[1])
