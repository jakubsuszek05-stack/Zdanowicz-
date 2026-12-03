from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter
wb=Workbook()
HDR=PatternFill("solid",fgColor="1F3864"); INP=PatternFill("solid",fgColor="FFF2CC"); OUTF=PatternFill("solid",fgColor="E2EFDA")
thin=Side(style="thin",color="BFBFBF"); BOX=Border(left=thin,right=thin,top=thin,bottom=thin)
def hdr(ws,row,cols):
    for i,t in enumerate(cols,1):
        c=ws.cell(row=row,column=i,value=t); c.font=Font(bold=True,color="FFFFFF"); c.fill=HDR; c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); c.border=BOX
def name(n,ref): wb.defined_names[n]=DefinedName(n,attr_text=ref)
# ---------- Dane
ws=wb.active; ws.title="Dane"
ws["A1"]="Projekt tłumika akustycznego – Temat 13 (samochód)"; ws["A1"].font=Font(bold=True,size=14)
ws["A2"]="Żółte pola = dane wejściowe / przyjęte (można zmieniać), zielone = wyniki obliczeń."; ws["A2"].font=Font(italic=True,color="595959")
hdr(ws,4,["Wielkość","Symbol","Wartość","Jednostka","Uwagi"])
rows=[
("Średnica tłoka","D",0.0718,"m","dane (71,8 mm)","D_"),
("Liczba cylindrów","z",5,"–","dane","z_"),
("Maks. prędkość obrotowa","n_max",5100,"obr/min","dane","nmax"),
("Akustyczna stała materiałowa (żeliwo)","B",70,"dB","Tablica 1","Bk"),
("Temperatura spalin","t",470,"°C","dane","temp"),
("Długość układu wydechowego","L_uk",4.7,"m","dane","Luk"),
("Współczynnik suwu (4-suw)","τ",2,"–","zapłon co 2 obroty","tau"),
("Skok tłoka (założenie)","S","=1.1*D_","m","S ≈ 1,1·D (nie podano)","S_"),
("Sprawność napełniania (założenie)","η_v",0.9,"–","założenie","etav"),
("Średnica wewn. rury wlotowej","d1",0.055,"m","przyjęto","d1_"),
("Średnica wewn. komory","D2",0.275,"m","przyjęto","D2_"),
("Długość komory","l_c",0.70,"m","przyjęto","lc_"),
("Długość kanału łączącego","l_r",0.60,"m","przyjęto","lr_"),
("Prędkość dźwięku w spalinach","c","=345*SQRT((temp+273)/295)","m/s","wzór (6)","c_"),
("Pole przekroju rury","F1","=PI()*d1_^2/4","m²","","F1_"),
("Pole przekroju komory","F2","=PI()*D2_^2/4","m²","","F2_"),
("Współczynnik geometryczny","m","=F2_/F1_","–","wzór (4)","m_"),
("Pojemność skokowa silnika","V_ss","=z_*PI()*D_^2/4*S_","m³","","Vss"),
("Strumień spalin przy n_max","Q","=Vss*nmax/(60*tau)*etav*(temp+273)/293","m³/s","","Q_"),
("Prędkość spalin w rurze","v1","=Q_/F1_","m/s","zalecane ≤ ok. 70–80 m/s","v1_"),
("Prędkość spalin w komorze","v2","=Q_/F2_","m/s","","v2_"),
("Częstotliwość odcięcia","f_odc","=c_/(2*PI())/SQRT(m_*lc_*lr_+lc_/3*(lc_-lr_))","Hz","wzór (13)","fodc"),
("Długość całego tłumika","L_t","=2*lc_+lr_","m","2·l_c + l_r","Lt"),
]
for i,(a,b,v,u,uw,nm) in enumerate(rows,5):
    for j,val in enumerate([a,b,v,u,uw],1):
        c=ws.cell(row=i,column=j,value=val); c.border=BOX
    ws.cell(row=i,column=3).fill=OUTF if isinstance(v,str) else INP
    ws.cell(row=i,column=3).number_format="0.0000" if isinstance(v,float) and v<1 else "0.00"
    name(nm,f"Dane!$C${i}")
for col,w in zip("ABCDE",[38,9,13,10,30]): ws.column_dimensions[col].width=w
# ---------- Hałas silnika
ws=wb.create_sheet("Hałas silnika")
ws["A1"]="Zad. 1–3: częstotliwości i poziom emisji ciśnienia akustycznego (wzory 1 i 2)"; ws["A1"].font=Font(bold=True,size=12)
hdr(ws,3,["n [obr/min]","f₁ [Hz]","f₂ [Hz]","f₃ [Hz]","f₄ [Hz]","λ₁ [m]","D·n·√z","L_pl [dB]"])
ns=[800,1000,1500,2000,2500,3000,3500,4000,4500,5100]
for i,n in enumerate(ns,4):
    ws.cell(row=i,column=1,value=n).fill=INP
    ws.cell(row=i,column=2,value=f"=A{i}*z_/(60*tau)")
    for j,mm in zip((3,4,5),(2,3,4)): ws.cell(row=i,column=j,value=f"={mm}*B{i}")
    ws.cell(row=i,column=6,value=f"=c_/B{i}")
    ws.cell(row=i,column=7,value=f"=D_*A{i}*SQRT(z_)")
    ws.cell(row=i,column=8,value=f"=15.8*LOG10(G{i})+Bk").fill=OUTF
    for j in range(1,9): ws.cell(row=i,column=j).border=BOX; ws.cell(row=i,column=j).number_format="0.0" if j>1 else "0"
for col in "ABCDEFGH": ws.column_dimensions[col].width=13
ch=ScatterChart(); ch.title="Poziom emisji ciśnienia akustycznego silnika"; ch.style=13
ch.x_axis.title="Częstotliwość podstawowa f₁ [Hz]"; ch.y_axis.title="L [dB]"; ch.y_axis.scaling.min=100; ch.y_axis.scaling.max=120
s=Series(Reference(ws,min_col=8,min_row=4,max_row=13),Reference(ws,min_col=2,min_row=4,max_row=13),title="L_pl"); s.smooth=True; s.marker.symbol="circle"; ch.series.append(s)
ch.x_axis.delete=False; ch.y_axis.delete=False; ch.legend=None; ch.width=18; ch.height=9
ws.add_chart(ch,"J3")
# ---------- Tłumik (charakterystyka)
ws=wb.create_sheet("Tłumik L_TL")
ws["A1"]="Zad. 4 i 6: tłumienie przenoszenia tłumika 2-komorowego z kanałem zewnętrznym (wzory 5, 7, 8, 9) oraz 1-komorowego (wzór 3)"; ws["A1"].font=Font(bold=True,size=12)
hdr(ws,3,["f [Hz]","k [1/m]","A","B","L_TL 2-kom. [dB]","L_TL 1-kom. [dB]"])
r=4
for f in range(20,2001,5):
    ws.cell(row=r,column=1,value=f)
    ws.cell(row=r,column=2,value=f"=2*PI()*A{r}/c_")
    ws.cell(row=r,column=3,value=f"=1/(4*m_)*((m_+1)^2*COS(2*B{r}*(lc_+lr_))-(m_-1)^2*COS(2*B{r}*(lc_-lr_)))")
    ws.cell(row=r,column=4,value=f"=1/(8*m_^2)*((m_^2+1)*(m_+1)^2*SIN(2*B{r}*(lc_+lr_))-(m_^2+1)*(m_-1)^2*SIN(2*B{r}*(lc_-lr_))-2*(m_^2-1)^2*SIN(2*B{r}*lr_))")
    ws.cell(row=r,column=5,value=f"=10*LOG10(C{r}^2+D{r}^2)")
    ws.cell(row=r,column=6,value=f"=10*LOG10(1+0.25*(m_-1/m_)^2*SIN(B{r}*lc_)^2)")
    for j in range(2,7): ws.cell(row=r,column=j).number_format="0.00"
    r+=1
last=r-1
for col in "ABCDEF": ws.column_dimensions[col].width=15
ch=ScatterChart(); ch.title="Charakterystyka tłumienia L_TL"; ch.style=13
ch.x_axis.title="Częstotliwość f [Hz]"; ch.y_axis.title="L_TL [dB]"; ch.x_axis.scaling.logBase=10; ch.x_axis.scaling.min=20; ch.x_axis.scaling.max=2000; ch.y_axis.scaling.min=0
for col,t in [(5,"tłumik 2-komorowy"),(6,"tłumik 1-komorowy")]:
    s=Series(Reference(ws,min_col=col,min_row=4,max_row=last),Reference(ws,min_col=1,min_row=4,max_row=last),title=t); s.smooth=True; s.marker.symbol="none"; ch.series.append(s)
ch.x_axis.delete=False; ch.y_axis.delete=False; ch.width=22; ch.height=11; ch.legend.position="b"
ws.add_chart(ch,"H3")
# ---------- Przed i po
ws=wb.create_sheet("Przed i po")
ws["A1"]="Zad. 7: poziom emisji ciśnienia akustycznego przed i po zastosowaniu tłumika"; ws["A1"].font=Font(bold=True,size=12)
hdr(ws,3,["n [obr/min]","f₁ [Hz]","L_pl przed [dB]","k [1/m]","A","B","L_TL [dB]","L po [dB]","Redukcja [dB]"])
r=4
for n in range(800,5101,100):
    ws.cell(row=r,column=1,value=n)
    ws.cell(row=r,column=2,value=f"=A{r}*z_/(60*tau)")
    ws.cell(row=r,column=3,value=f"=15.8*LOG10(D_*A{r}*SQRT(z_))+Bk")
    ws.cell(row=r,column=4,value=f"=2*PI()*B{r}/c_")
    ws.cell(row=r,column=5,value=f"=1/(4*m_)*((m_+1)^2*COS(2*D{r}*(lc_+lr_))-(m_-1)^2*COS(2*D{r}*(lc_-lr_)))")
    ws.cell(row=r,column=6,value=f"=1/(8*m_^2)*((m_^2+1)*(m_+1)^2*SIN(2*D{r}*(lc_+lr_))-(m_^2+1)*(m_-1)^2*SIN(2*D{r}*(lc_-lr_))-2*(m_^2-1)^2*SIN(2*D{r}*lr_))")
    ws.cell(row=r,column=7,value=f"=10*LOG10(E{r}^2+F{r}^2)")
    ws.cell(row=r,column=8,value=f"=C{r}-G{r}")
    ws.cell(row=r,column=9,value=f"=C{r}-H{r}")
    for j in range(2,10): ws.cell(row=r,column=j).number_format="0.0"
    r+=1
last=r-1
ws.cell(row=last+2,column=1,value="Średnia redukcja [dB]:").font=Font(bold=True)
ws.cell(row=last+2,column=9,value=f"=AVERAGE(I4:I{last})").number_format="0.0"
for col in "ABCDEFGHI": ws.column_dimensions[col].width=13
ch=ScatterChart(); ch.title="Poziom ciśnienia akustycznego przed i po tłumiku"; ch.style=13
ch.x_axis.title="Częstotliwość podstawowa f₁ [Hz]"; ch.y_axis.title="L [dB]"; ch.y_axis.scaling.min=50; ch.y_axis.scaling.max=125
for col,t in [(3,"przed tłumikiem"),(8,"po tłumiku")]:
    s=Series(Reference(ws,min_col=col,min_row=4,max_row=last),Reference(ws,min_col=2,min_row=4,max_row=last),title=t); s.smooth=True; s.marker.symbol="none"; ch.series.append(s)
ch.x_axis.delete=False; ch.y_axis.delete=False; ch.width=20; ch.height=10; ch.legend.position="b"
ws.add_chart(ch,"K3")
wb.save("out/Obliczenia_tlumik_Temat13.xlsx")
