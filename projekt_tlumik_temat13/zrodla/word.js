const fs=require('fs');
const d=require('docx');
const {Document,Packer,Paragraph,TextRun,ImageRun,Table,TableRow,TableCell,WidthType,AlignmentType,HeadingLevel,
 BorderStyle,ShadingType,TabStopType,PageBreak,Footer,PageNumber,TableOfContents,LevelFormat,PageOrientation,VerticalAlign,
 Math:OMath,MathRun,MathFraction,MathRadical,MathSubScript,MathSuperScript,MathRoundBrackets,MathSquareBrackets,MathCurlyBrackets}=d;
const R=JSON.parse(fs.readFileSync('out/wyniki.json'));
const FONT="Times New Roman";
const W=9072; // content width DXA
const f=(x,n=1)=>Number(x).toFixed(n).replace('.',',');
// ---------- rich text: l_{c} -> subscript, x^{2} -> superscript, **bold**
function rich(s,o={}){
  const out=[]; const bre=/\*\*([^*]+)\*\*/g; let last=0,m;
  const inner=(str,oo)=>{const re=/(_\{[^}]*\}|\^\{[^}]*\})/g; let l=0,mm;
    while((mm=re.exec(str))){ if(mm.index>l) out.push(new TextRun({text:str.slice(l,mm.index),...oo}));
      const t=mm[0]; out.push(new TextRun({text:t.slice(2,-1),...oo,[t[0]=='_'?'subScript':'superScript']:true})); l=mm.index+t.length;}
    if(l<str.length) out.push(new TextRun({text:str.slice(l),...oo}));};
  while((m=bre.exec(s))){ inner(s.slice(last,m.index),o); inner(m[1],{...o,bold:true}); last=m.index+m[0].length; }
  inner(s.slice(last),o); return out;}
const P=(s,o={})=>new Paragraph({children:rich(s,o.run||{}),alignment:o.align||AlignmentType.JUSTIFIED,spacing:{after:120,line:300},indent:o.noIndent?undefined:{firstLine:425},...(o.p||{})});
const PN=(s,o={})=>P(s,{...o,noIndent:true});
const H1=t=>new Paragraph({heading:HeadingLevel.HEADING_1,children:[new TextRun(t)]});
const H2=t=>new Paragraph({heading:HeadingLevel.HEADING_2,children:rich(t)});
const bullet=(s)=>new Paragraph({numbering:{reference:"bul",level:0},children:rich(s),alignment:AlignmentType.JUSTIFIED,spacing:{after:80,line:288}});
const num=(s,ref="num")=>new Paragraph({numbering:{reference:ref,level:0},children:rich(s),alignment:AlignmentType.JUSTIFIED,spacing:{after:80,line:288}});
// ---------- math helpers
const r=t=>new MathRun(t);
const sub=(b,s)=>new MathSubScript({children:[r(b)],subScript:[r(s)]});
const sup=(b,s)=>new MathSuperScript({children:Array.isArray(b)?b:[r(b)],superScript:[r(s)]});
const fr=(n,dd)=>new MathFraction({numerator:Array.isArray(n)?n:[r(n)],denominator:Array.isArray(dd)?dd:[r(dd)]});
const sq=c=>new MathRadical({children:Array.isArray(c)?c:[r(c)]});
const rb=c=>new MathRoundBrackets({children:c});
const sb=c=>new MathSquareBrackets({children:c});
function EQ(children,no){ return new Paragraph({tabStops:[{type:TabStopType.CENTER,position:W/2},{type:TabStopType.RIGHT,position:W}],
  spacing:{before:120,after:160},keepLines:true,children:[new TextRun("\t"),new OMath({children}),new TextRun(no?`\t(${no})`:"")]});}
// ---------- tables
const bd={style:BorderStyle.SINGLE,size:4,color:"808080"}; const borders={top:bd,bottom:bd,left:bd,right:bd};
function cell(t,w,o={}){return new TableCell({borders,width:{size:w,type:WidthType.DXA},verticalAlign:VerticalAlign.CENTER,
  shading:o.head?{fill:"D9E2F3",type:ShadingType.CLEAR,color:"auto"}:(o.fill?{fill:o.fill,type:ShadingType.CLEAR,color:"auto"}:undefined),
  margins:{top:50,bottom:50,left:90,right:90},
  children:[new Paragraph({alignment:o.left?AlignmentType.LEFT:AlignmentType.CENTER,children:rich(String(t),{size:20,bold:!!o.head})})]});}
function TBL(head,rows,widths,o={}){
  const tw=widths.reduce((a,b)=>a+b,0);
  return new Table({width:{size:tw,type:WidthType.DXA},columnWidths:widths,alignment:AlignmentType.CENTER,
   rows:[new TableRow({tableHeader:true,children:head.map((h,i)=>cell(h,widths[i],{head:true}))}),
    ...rows.map((rw,ri)=>new TableRow({children:rw.map((c,i)=>cell(c,widths[i],{left:o.leftCols&&o.leftCols.includes(i),fill:o.hl&&o.hl.includes(ri)?"E2EFDA":undefined}))}))]});}
let tN=0,fN=0;
const TCAP=t=>new Paragraph({keepNext:true,spacing:{before:200,after:80},children:rich(`Tabela ${++tN}. ${t}`,{size:20,bold:true})});
function FIG(file,cap,wpx=600){const [iw,ih]=R.img[file]; const h=Math.round(wpx*ih/iw);
  return [new Paragraph({alignment:AlignmentType.CENTER,keepNext:true,spacing:{before:160,after:60},children:[new ImageRun({type:"png",data:fs.readFileSync('out/'+file),transformation:{width:wpx,height:h},altText:{title:cap,description:cap,name:file}})]}),
   new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:200},children:rich(`Rys. ${++fN}. ${cap}`,{size:20,italics:true})})];}
const sp=()=>new Paragraph({spacing:{after:0},children:[]});
// ================= CONTENT =================
const T=R.tab_n, ex=R.ex;
const body=[];
// 1
body.push(H1("1. Cel i zakres projektu"));
body.push(P("Celem projektu jest zaprojektowanie wielokomorowego tłumika akustycznego do układu wylotowego silnika spalinowego pojazdu samochodowego o zadanych parametrach (Temat 13) oraz ocena jego skuteczności. Zgodnie z instrukcją zakres pracy obejmuje:"));
["wyznaczenie pasm częstotliwości hałasu emitowanego przez silnik pojazdu o zadanych parametrach,",
 "obliczenie poziomu emisji ciśnienia akustycznego dla wybranych prędkości obrotowych silnika,",
 "wykonanie wykresu poziomu emisji ciśnienia akustycznego w funkcji częstotliwości,",
 "zaprojektowanie wielokomorowego tłumika akustycznego dla pojazdu o zadanych parametrach konstrukcyjnych z wykorzystaniem podanych wzorów,",
 "wykonanie rysunku zaprojektowanego tłumika i jego modelu 3D,",
 "przedstawienie charakterystyki poziomu tłumienia w funkcji częstotliwości,",
 "przedstawienie charakterystyki porównawczej poziomu emisji ciśnienia akustycznego przed i po zastosowaniu tłumika,",
 "sformułowanie wniosków."].forEach(s=>body.push(num(s)));
body.push(P("Obliczenia oraz wykresy wykonano w arkuszu kalkulacyjnym MS Excel (plik „Obliczenia_tlumik_Temat13.xlsx”), w którym wszystkie wielkości są powiązane formułami z danymi wejściowymi – zmiana dowolnego parametru powoduje automatyczne przeliczenie wyników i wykresów. Model 3D tłumika przygotowano w formacie STL („tlumik_temat13.stl”)."));
// 2
body.push(H1("2. Dane projektowe"));
body.push(TCAP("Dane projektowe – Temat 13"));
body.push(TBL(["Parametr","Oznaczenie","Wartość"],[
 ["Typ pojazdu","–","samochodowy"],["Rodzaj silnika","–","spalinowy, czterosuwowy"],["Korpus silnika","–","żeliwo"],
 ["Liczba cylindrów","z_{c} (s)","5"],["Maksymalna prędkość obrotowa","n_{max}","5100 obr/min"],["Średnica tłoka","D","71,8 mm = 0,0718 m"],
 ["Długość układu wydechowego","L_{uk}","4,7 m"],["Rodzaj tłumika","–","refleksyjny 2-komorowy z kanałem zewnętrznym"],
 ["Średnia temperatura spalin wylotowych","t","470 °C"],["Akustyczna stała materiałowa korpusu (żeliwo, Tablica 1 instrukcji)","B","70 dB"]],
 [4300,1500,3272],{leftCols:[0]}));
// 3
body.push(H1("3. Podstawy teoretyczne"));
body.push(P("Hałas silnika spalinowego składa się z hałasu mechanicznego (uderzenia w układzie korbowo-tłokowym, rozrządzie, przekładniach) oraz hałasu aerodynamicznego. Ponieważ większość składowych mechanicznych ma charakter uderzeniowy, widmo hałasu silnika rozciąga się w zakresie 20–20 000 Hz. Hałas aerodynamiczny wylotu powstaje przy okresowym otwieraniu i zamykaniu swobodnego wylotu spalin do atmosfery – jego widmo jest prążkowe, a częstotliwości charakterystyczne zależą od prędkości obrotowej i liczby cylindrów."));
body.push(P("Do wylotu gazów o wysokiej temperaturze i reagujących chemicznie stosuje się tłumiki komorowe (refleksyjne) o gładkich ściankach. Ich działanie polega na odbiciu energii akustycznej w stronę źródła na skokowych zmianach przekroju (rura – komora – rura). Najprostszym filtrem akustycznym jest pojedyncza komora rozprężna o polu przekroju F_{2} i długości l_{c}, umieszczona na rurze o polu przekroju F_{1}. Skuteczność tłumika opisuje tłumienie przenoszenia L_{TL}, zależne od współczynnika geometrycznego m = F_{2}/F_{1} oraz od iloczynu liczby falowej i długości komory k·l_{c}. Funkcja L_{TL} jest okresowa – dla k·l_{c} = jπ (j = 1, 2, …) tłumienie spada do zera (pasma przepustowe), a maksimum występuje, gdy długość komory jest równa nieparzystej liczbie ćwiartek fali. Zwiększenie liczby komór oraz wartości m zwiększa tłumienie i poszerza pasma tłumienia."));
// 4
body.push(H1("4. Wyznaczenie pasm częstotliwości hałasu (zadanie 1)"));
body.push(H2("4.1. Częstotliwości charakterystyczne"));
body.push(P("Częstotliwości prążków widma hałasu wylotu (częstotliwość podstawowa zapłonów i jej harmoniczne) wyznaczono ze wzoru:"));
body.push(EQ([sub("f","m"),r("="),r("m∙"),fr([r("n∙s")],[r("60∙τ")]),r(",  Hz")],"2"));
body.push(PN("gdzie: m = 1, 2, 3, … – numer harmonicznej, n – prędkość obrotowa [obr/min], s = z_{c} = 5 – liczba cylindrów, τ – współczynnik suwowości (τ = 1 – silnik dwusuwowy, τ = 2 – silnik czterosuwowy)."));
body.push(P("**Uwaga:** w instrukcji wzór (2) zapisano w postaci f_{m} = m·t·n·s/60. W silniku czterosuwowym każdy cylinder wykonuje jeden suw wydechu na dwa obroty wału korbowego, więc częstotliwość wylotów jest dwukrotnie mniejsza niż w silniku dwusuwowym – współczynnik t (τ) musi zatem występować w mianowniku. W obliczeniach przyjęto postać fizycznie poprawną (2). Dla zadanego silnika (s = 5, τ = 2) częstotliwość podstawowa wynosi f_{1} = n·5/120."));
body.push(P(`Przykład dla n_{max} = 5100 obr/min: f_{1} = 1·5100·5/(60·2) = **${f(212.5,1)} Hz**.`));
body.push(TCAP("Częstotliwości harmoniczne hałasu wylotu dla wybranych prędkości obrotowych"));
body.push(TBL(["n [obr/min]","f_{1} [Hz]","f_{2} [Hz]","f_{3} [Hz]","f_{4} [Hz]","λ_{1} [m]"],
 T.map(x=>[x.n,f(x.f1),f(x.f2),f(x.f3),f(x.f4),f(x.lam,2)]),[1500,1500,1500,1500,1500,1500]));
body.push(TCAP("Kolejne harmoniczne przy maksymalnej prędkości obrotowej n = 5100 obr/min"));
body.push(TBL(["m","1","2","3","4","5","6","7","8","9","10"],[["f_{m} [Hz]",...R.harm.map(h=>f(h.f,1))]],[1272,780,780,780,780,780,780,780,780,780,780]));
body.push(...FIG("rys_pasma.png","Częstotliwości harmoniczne (m = 1…4) hałasu wylotu w funkcji prędkości obrotowej silnika"));
body.push(H2("4.2. Pasma częstotliwości"));
body.push(P(`W zakresie pracy silnika od biegu jałowego (przyjęto n = 800 obr/min) do n_{max} = 5100 obr/min częstotliwość podstawowa hałasu wylotu zmienia się w przedziale **${f(T[0].f1)} – ${f(212.5)} Hz**. W podziale na pasma oktawowe obejmuje to pasma o częstotliwościach środkowych **31,5; 63; 125 i 250 Hz**. Wyższe harmoniczne (m = 2…10) sięgają ok. 2 kHz (pasma 500, 1000 i 2000 Hz), przy czym ich udział energetyczny maleje wraz z numerem harmonicznej. Hałas wylotu ma więc charakter **niskoczęstotliwościowy**, co przesądza o wyborze tłumika refleksyjnego (komorowego), skutecznego w zakresie małych częstotliwości.`));
body.push(H2("4.3. Prędkość dźwięku i długość fali w spalinach"));
body.push(P("Długość fali zależy od temperatury spalin w tłumiku i wyznaczono ją ze wzoru (6):"));
body.push(EQ([r("λ="),fr("c","f"),r("="),fr("345","f"),sq([fr("t+273","295")])],"6"));
body.push(P(`Dla t = 470 °C prędkość dźwięku w spalinach wynosi c = 345·√(743/295) = **${f(R.c,1)} m/s**, tj. o ok. 59% więcej niż w powietrzu w temperaturze otoczenia. Długości fal λ_{1} dla częstotliwości podstawowych zestawiono w Tabeli 2 – mieszczą się w przedziale od ${f(T[9].lam,2)} m (5100 obr/min) do ${f(T[0].lam,2)} m (800 obr/min). Liczbę falową obliczano ze wzoru (5):`));
body.push(EQ([r("k="),fr("ω","c"),r("="),fr("2πf","c"),r("="),fr("2π","λ"),r(",  1/m")],"5"));
// 5
body.push(H1("5. Poziom emisji ciśnienia akustycznego (zadanie 2)"));
body.push(P("Poziom ciśnienia akustycznego hałasu silnika w odległości 1 m oszacowano na podstawie empirycznej formuły (1):"));
body.push(EQ([sub("L","pl"),r("=15,8∙lg"),rb([r("D∙n∙"),sq([sub("z","c")])]),r("+B,  dB")],"1"));
body.push(PN("gdzie: D – średnica tłoka [m], n – prędkość obrotowa [obr/min], z_{c} – liczba cylindrów, B – akustyczna stała materiałowa korpusu silnika (dla korpusu żeliwnego B = 70 dB)."));
body.push(P(`Przykładowe obliczenie dla n_{max} = 5100 obr/min:`));
body.push(EQ([sub("L","pl"),r("=15,8∙lg"),rb([r("0,0718∙5100∙"),sq("5")]),r("+70=15,8∙lg"),rb([r("818,80")]),r("+70=15,8∙2,9131+70="),r(f(T[9].L,2)),r(" dB")]));
body.push(P("Wyniki obliczeń dla wybranych prędkości obrotowych zestawiono w Tabeli 4. Dla zadanego silnika wzór (1) można sprowadzić do postaci L_{pl} = 15,8·lg n + 57,45 dB."));
body.push(TCAP("Poziom emisji ciśnienia akustycznego silnika dla wybranych prędkości obrotowych"));
body.push(TBL(["n [obr/min]","f_{1} [Hz]","D·n·√z_{c}","lg(D·n·√z_{c})","L_{pl} [dB]"],
 T.map(x=>[x.n,f(x.f1),f(x.inner,2),f(x.lg,4),f(x.L,2)]),[1800,1800,1824,1824,1824]));
body.push(P("Poziom hałasu rośnie logarytmicznie z prędkością obrotową – każde podwojenie prędkości obrotowej zwiększa poziom ciśnienia akustycznego o 15,8·lg 2 ≈ 4,8 dB. W całym zakresie pracy silnika poziom zmienia się od ok. 103 dB (bieg jałowy) do ok. 116 dB (n_{max})."));
// 6
body.push(H1("6. Wykres poziomu emisji ciśnienia akustycznego w funkcji częstotliwości (zadanie 3)"));
body.push(P("Łącząc wyniki z rozdziałów 4 i 5 (każdej prędkości obrotowej odpowiada częstotliwość podstawowa f_{1} oraz poziom L_{pl}), sporządzono wykres poziomu emisji ciśnienia akustycznego w funkcji częstotliwości (Rys. 2). Zastosowano wykres punktowy (XY) z wygładzonymi liniami, dzięki czemu oś częstotliwości ma skalę proporcjonalną."));
body.push(...FIG("rys_L_f.png","Poziom emisji ciśnienia akustycznego silnika w odległości 1 m w funkcji częstotliwości podstawowej"));
// 7
body.push(new Paragraph({children:[new PageBreak()]}));
body.push(H1("7. Projekt tłumika akustycznego (zadanie 4)"));
body.push(H2("7.1. Założenia konstrukcyjne"));
body.push(P("Zgodnie z danymi zaprojektowano tłumik refleksyjny dwukomorowy, w którym dwie komory rozprężne o jednakowej długości l_{c} i jednakowym przekroju F_{2} połączone są kanałem zewnętrznym (rurą) o długości l_{r} i przekroju równym przekrojowi rury wlotowej F_{1}. Rozwiązanie takie odpowiada typowemu układowi wydechowemu samochodu z tłumikiem środkowym i końcowym. Przyjęto następujące założenia:"));
["tłumik wykonany ze stali nierdzewnej ferrytycznej 1.4512 (odpornej na korozję w środowisku spalin i wysoką temperaturę), wszystkie elementy (rury, płaszcze i dna komór) o grubości ścianki 1,5 mm, łączone spawaniem metodą TIG;",
 "temperatura spalin w tłumiku t = 470 °C (c = 547,5 m/s);",
 "skok tłoka nie został podany – przyjęto S ≈ 1,1·D = 79 mm (typowy stosunek S/D dla silników samochodowych) oraz sprawność napełniania η_{v} = 0,9;",
 "tłumik powinien zapewniać tłumienie w całym zakresie częstotliwości podstawowej 33,3–212,5 Hz, a jego częstotliwość odcięcia powinna leżeć poniżej częstotliwości biegu jałowego;",
 "całkowita długość tłumika wraz z kanałem musi zmieścić się w układzie wydechowym o długości 4,7 m."].forEach(s=>body.push(bullet(s)));
body.push(H2("7.2. Dobór średnicy rury wlotowej"));
body.push(P("Średnicę rury wlotowej (i kanału łączącego) dobrano z warunku dopuszczalnej prędkości przepływu spalin. Pojemność skokowa silnika:"));
body.push(EQ([sub("V","ss"),r("="),sub("z","c"),r("∙"),fr([r("π"),sup("D","2")],"4"),r("∙S=5∙"),fr([r("π∙"),sup("0,0718","2")],"4"),r("∙0,079≈1,60∙"),sup("10","−3"),r(" "),sup("m","3")],"14"));
body.push(P("Objętościowy strumień spalin przy n_{max} (z uwzględnieniem rozszerzalności cieplnej spalin, T_{0} = 293 K):"));
body.push(EQ([r("Q="),sub("V","ss"),r("∙"),fr([sub("n","max")],"60∙τ"),r("∙"),sub("η","v"),r("∙"),fr([r("t+273")],[sub("T","0")]),r("=1,60∙"),sup("10","−3"),r("∙"),fr("5100","120"),r("∙0,9∙"),fr("743","293"),r("≈"+f(R.Q,3)+" "),sup("m","3"),r("/s")],"15"));
body.push(P(`Przyjęto rurę o średnicy wewnętrznej **d_{1} = 55 mm** (Ø58×1,5 mm), F_{1} = π·0,055²/4 = ${f(R.F1*1e4,2)}·10^{−3} m² ... `.replace(" ... ","").replace(`${f(R.F1*1e4,2)}·10^{−3}`,`${f(R.F1*1e3,3)}·10^{−3}`)+` Prędkość spalin w rurze przy maksymalnej prędkości obrotowej wynosi v_{1} = Q/F_{1} ≈ **${f(R.v1,1)} m/s**, co mieści się w zakresie zalecanym dla układów wylotowych samochodów (do ok. 70–80 m/s) i nie powoduje nadmiernych oporów przepływu.`));
body.push(H2("7.3. Dobór współczynnika geometrycznego m"));
body.push(P("Z analizy wykresu L_{TL} = f(kl_{c}) (rys. 1d instrukcji) wynika, że maksymalne tłumienie pojedynczej komory rośnie ze wzrostem m (dla m = 25 ok. 22 dB, dla m = 100 ok. 34 dB). Zwiększanie m jest jednak ograniczone wymiarami przestrzeni pod podwoziem. Przyjęto średnicę wewnętrzną komór **D_{2} = 275 mm** (płaszcz Ø278×1,5 mm), stąd:"));
body.push(EQ([r("m="),fr([sub("F","2")],[sub("F","1")]),r("="),sup([rb([fr([sub("D","2")],[sub("d","1")])])],"2"),r("="),sup([rb([fr("275","55")])],"2"),r("=25")],"4"));
body.push(P(`Prędkość spalin w komorze wynosi v_{2} = v_{1}/m ≈ ${f(R.v2,1)} m/s – jest mała, więc szumy przepływowe w komorach są pomijalne.`));
body.push(H2("7.4. Dobór długości komory l_{c} i kanału łączącego l_{r}"));
body.push(P(`Tłumienie komory jest największe, gdy jej długość jest równa ćwiartce fali (k·l_{c} = π/2). Dla górnej granicy zakresu (f_{1} = 212,5 Hz) λ/4 = ${f(R.lam_max/4,2)} m, a dla środka zakresu (125 Hz) λ/4 ≈ 1,10 m. Przyjęto **l_{c} = 0,70 m** – maksimum tłumienia pojedynczej komory wypada przy f = c/(4l_{c}) ≈ 195,6 Hz (n ≈ 4690 obr/min), a pierwsze pasmo przepustowe komory (k·l_{c} = π, f = c/(2l_{c}) ≈ 391 Hz) leży powyżej zakresu częstotliwości podstawowej.`));
body.push(P("Długość kanału łączącego l_{r} dobrano tak, aby częstotliwość odcięcia tłumika (poniżej której tłumienie jest małe) była niższa od częstotliwości biegu jałowego (33,3 Hz). Częstotliwość odcięcia obliczono ze wzoru empirycznego (13):"));
body.push(EQ([sub("f","odc"),r("≈"),fr("c","2π"),r("∙"),fr("1",[sq([r("m"),sub("l","c"),sub("l","r"),r("+"),fr([sub("l","c")],"3"),rb([sub("l","c"),r("−"),sub("l","r")])])]),r(",  Hz")],"13"));
body.push(EQ([sub("f","odc"),r("≈"),fr("547,52","2π"),r("∙"),fr("1",[sq([r("25∙0,7∙0,6+"),fr("0,7","3"),rb([r("0,7−0,6")])])]),r("="),fr("87,14","3,244"),r("≈"+f(R.fc,1)+" Hz")]));
body.push(P(`Dla **l_{r} = 0,60 m** częstotliwość odcięcia wynosi ${f(R.fc,1)} Hz < 33,3 Hz, a więc cały zakres pracy silnika leży powyżej częstotliwości odcięcia.`));
body.push(P(`Wymiary dobierano iteracyjnie, obliczając pełną charakterystykę L_{TL}(f) w arkuszu kalkulacyjnym. W pierwszym wariancie (m = 16, l_{c} = 0,60 m, l_{r} = 1,00 m) otrzymano niższą częstotliwość odcięcia (${f(R.varI.fc,1)} Hz), lecz w środku zakresu roboczego – przy f ≈ ${f(R.varI.fmin,0)} Hz, czyli n ≈ ${Math.round(R.varI.fmin*24)} obr/min – wystąpiło pasmo przepustowe z tłumieniem spadającym do ok. ${f(R.varI.min,0)} dB. Drugi wariant (m = 25, l_{c} = 0,70 m, l_{r} = 0,60 m) nie ma pasm przepustowych w zakresie 33,3–212,5 Hz i zapewnia większe średnie tłumienie (Rys. 3, Tabela 5); został on przyjęty do realizacji.`));
body.push(...FIG("rys_warianty.png","Porównanie charakterystyk tłumienia dwóch wariantów wymiarów tłumika"));
body.push(TCAP("Porównanie wariantów tłumika w zakresie częstotliwości podstawowej 33,3–212,5 Hz"));
body.push(TBL(["Wariant","m","l_{c} [m]","l_{r} [m]","f_{odc} [Hz]","L_{TL} śr. [dB]","L_{TL} min [dB]"],[
 ["I","16","0,60","1,00",f(R.varI.fc,1),f(R.varI.mean,1),f(R.varI.min,1)+` (${f(R.varI.fmin,0)} Hz)`],
 ["II (przyjęty)","25","0,70","0,60",f(R.fc,1),f(R.varII.mean,1),f(T[0].ltl,1)+" (33,3 Hz)"]],[1500,900,1100,1100,1300,1400,1772],{hl:[1]}));
body.push(H2("7.5. Obliczenie tłumienia przenoszenia"));
body.push(P("Tłumienie przenoszenia tłumika dwukomorowego połączonego kanałem zewnętrznym obliczono ze wzorów (7)–(9):"));
body.push(EQ([sub("L","TL"),r("=10 lg"),rb([sup("A","2"),r("+"),sup("B","2")]),r(",  dB")],"7"));
body.push(EQ([r("A="),fr("1","4m"),sb([sup([rb([r("m+1")])],"2"),r("cos 2k"),rb([sub("l","c"),r("+"),sub("l","r")]),r("−"),sup([rb([r("m−1")])],"2"),r("cos 2k"),rb([sub("l","c"),r("−"),sub("l","r")])])],"8"));
body.push(EQ([r("B="),fr("1",[r("8"),sup("m","2")]),sb([sub("B","1"),r("−"),sub("B","2"),r("−"),sub("B","3")])],"9"));
body.push(PN("gdzie:"));
body.push(EQ([sub("B","1"),r("="),rb([sup("m","2"),r("+1")]),sup([rb([r("m+1")])],"2"),r("sin 2k"),rb([sub("l","c"),r("+"),sub("l","r")]),r(",  "),sub("B","2"),r("="),rb([sup("m","2"),r("+1")]),sup([rb([r("m−1")])],"2"),r("sin 2k"),rb([sub("l","c"),r("−"),sub("l","r")])]));
body.push(EQ([sub("B","3"),r("=2"),sup([rb([sup("m","2"),r("−1")])],"2"),r("sin 2k"),sub("l","r")]));
body.push(PN("(wielkość B we wzorach (7) i (9) nie jest stałą materiałową korpusu silnika ze wzoru (1))."));
body.push(P(`Przykładowe obliczenie dla f = 212,5 Hz (n = 5100 obr/min):`));
[`k = 2π·212,5/547,52 = ${f(ex.k,4)} 1/m;`,
 `2k(l_{c} + l_{r}) = ${f(ex.a1,4)} rad, 2k(l_{c} − l_{r}) = ${f(ex.a2,4)} rad, 2k·l_{r} = ${f(ex.a3,4)} rad;`,
 `A = [26²·${f(ex.cos1,4)} − 24²·${f(ex.cos2,4)}]/100 = **${f(ex.A,4)}**;`,
 `B_{1} = 626·26²·${f(ex.sin1,4)} = ${f(626*676*ex.sin1,0)}, B_{2} = 626·24²·${f(ex.sin2,4)} = ${f(626*576*ex.sin2,0)}, B_{3} = 2·624²·${f(ex.sin3,4)} = ${f(2*624*624*ex.sin3,0)};`,
 `B = (${f(626*676*ex.sin1,0)} − ${f(626*576*ex.sin2,0)} − ${f(2*624*624*ex.sin3,0)})/5000 = **${f(ex.B,2)}**;`,
 `L_{TL} = 10·lg(${f(ex.A,4)}² + ${f(ex.B,2)}²) = **${f(ex.L,2)} dB**.`].forEach(s=>body.push(bullet(s)));
body.push(P("Obliczenia wykonano w arkuszu kalkulacyjnym z krokiem 5 Hz w zakresie 20–2000 Hz (arkusz „Tłumik L_TL”). Dla porównania obliczono także tłumienie pojedynczej komory o tych samych wymiarach ze wzoru (3):"));
body.push(EQ([sub("L","TL"),r("=10 lg"),sb([r("1+"),fr("1","4"),sup([rb([r("m−"),fr("1","m")])],"2"),sup("sin","2"),r("k"),sub("l","c")]),r(",  dB")],"3"));
body.push(H2("7.6. Rozmieszczenie tłumika w układzie wydechowym"));
body.push(P("Całkowita długość tłumika wynosi 2·l_{c} + l_{r} = 2·0,70 + 0,60 = 2,00 m. Rozmieszczenie elementów w układzie wydechowym o długości 4,7 m pokazano na Rys. 4: odcinek od silnika do pierwszej komory (z miejscem na reaktor katalityczny) – 1,50 m, komora 1 (tłumik środkowy) – 0,70 m, kanał łączący – 0,60 m, komora 2 (tłumik końcowy) – 0,70 m, rura wylotowa – 1,20 m."));
body.push(...FIG("rys_schemat_ukladu.png","Rozmieszczenie komór tłumika w układzie wydechowym o długości 4,7 m (wymiary w mm)"));
body.push(H2("7.7. Zestawienie parametrów tłumika"));
body.push(TCAP("Parametry zaprojektowanego tłumika"));
body.push(TBL(["Parametr","Wartość"],[
 ["Typ","refleksyjny, 2-komorowy, komory połączone kanałem zewnętrznym"],
 ["Średnica wewnętrzna rury wlotowej / kanału d_{1}","55 mm (rura Ø58×1,5)"],
 ["Średnica wewnętrzna komory D_{2}","275 mm (płaszcz Ø278×1,5)"],
 ["Współczynnik geometryczny m = F_{2}/F_{1}","25"],
 ["Długość komory l_{c} (każdej z dwóch)","700 mm"],
 ["Długość kanału łączącego l_{r}","600 mm"],
 ["Całkowita długość tłumika","2000 mm"],
 ["Częstotliwość odcięcia f_{odc}",f(R.fc,1)+" Hz"],
 ["Prędkość spalin w rurze / w komorze (n_{max})",`${f(R.v1,1)} m/s / ${f(R.v2,1)} m/s`],
 ["Materiał","stal nierdzewna X2CrTi12 (1.4512), ścianki 1,5 mm"],["Masa tłumika","ok. 18,6 kg"]],[4800,4272],{leftCols:[0,1]}));
// 8
body.push(H1("8. Rysunek i model 3D tłumika (zadanie 5)"));
body.push(P("Rysunek wykonawczy tłumika przedstawiono na Rys. 5 (arkusz A3, skala 1:10, rzutowanie metodą europejską). Tłumik pokazano w przekroju osiowym A–A; ze względu na małą grubość ścianek (1,5 mm) przekroje ścianek w skali 1:10 zaczerniono, a szczegół B połączenia rury z dnem komory przedstawiono w powiększeniu 5:1 z kreskowaniem przekroju. Na arkuszu podano wymiary gabarytowe i średnice, wymagania techniczne oraz tabelkę rysunkową. Rysunek w pełnym formacie dołączono również jako osobny plik PDF („Rysunek_tlumik_A3.pdf”)."));
body.push(P("Model bryłowy 3D (Rys. 6 i 7) zbudowano jako bryłę obrotową: zewnętrzny obrys tłumika (rury Ø58, komory Ø278) obrócono wokół osi, a następnie wydrążono operacją skorupy o grubości 1,5 mm z otwartymi końcami rury wlotowej i wylotowej. Model zapisano w pliku „tlumik_temat13.stl”."));
body.push({SECTION:"landscape"});
body.push(...FIG("rys_rysunek_A3.png","Rysunek wykonawczy tłumika (arkusz A3, skala 1:10)",820));
body.push({SECTION:"portrait"});
body.push(...FIG("cad_iso.png","Model 3D tłumika – widok izometryczny",600));
body.push(...FIG("cad_iso_przekroj.png","Model 3D tłumika – widok z wycięciem ćwiartki",600));
// 9
body.push(H1("9. Charakterystyka tłumienia w funkcji częstotliwości (zadanie 6)"));
body.push(P(`Charakterystykę tłumienia przenoszenia zaprojektowanego tłumika w zakresie 20–2000 Hz przedstawiono na Rys. 8 (oś częstotliwości w skali logarytmicznej). Poniżej częstotliwości odcięcia (${f(R.fc,1)} Hz) tłumienie jest bliskie zeru. W zakresie częstotliwości podstawowej 33,3–212,5 Hz (zaznaczonym na wykresie) tłumienie wynosi od ok. 12 dB (bieg jałowy) do ok. 48 dB, średnio **${f(R.ltl_band_mean,1)} dB**. Przy wyższych częstotliwościach charakterystyka ma charakter okresowy – wąskie pasma przepustowe występują m.in. przy ok. 226, 391, 465, 680 i 783 Hz (np. dla k·l_{c} = jπ, tj. f = j·c/(2l_{c}) ≈ j·391 Hz). Średnie tłumienie w całym zakresie 20–2000 Hz wynosi ok. ${f(R.ltl_all_mean,0)} dB.`));
body.push(...FIG("rys_LTL.png","Charakterystyka tłumienia przenoszenia L_{TL} zaprojektowanego tłumika w funkcji częstotliwości"));
body.push(P(`Na Rys. 9 porównano tłumik dwukomorowy z pojedynczą komorą o tych samych wymiarach (wzór (3)). W zakresie częstotliwości podstawowej średnie tłumienie jednej komory wynosi ok. ${f(R.L1_band_mean,1)} dB, a tłumika dwukomorowego ok. ${f(R.ltl_band_mean,1)} dB – zastosowanie drugiej komory zwiększa tłumienie średnio o ok. ${f(R.ltl_band_mean-R.L1_band_mean,0)} dB.`));
body.push(...FIG("rys_porownanie_komor.png","Porównanie tłumienia tłumika jednokomorowego i dwukomorowego"));
body.push(TCAP("Tłumienie przenoszenia dla częstotliwości podstawowej przy wybranych prędkościach obrotowych"));
body.push(TBL(["n [obr/min]","f_{1} [Hz]","L_{TL} 1-kom. [dB]","L_{TL} 2-kom. [dB]"],T.map(x=>[x.n,f(x.f1),f(x.ltl1),f(x.ltl)]),[2268,2268,2268,2268]));
body.push(TCAP("Tłumienie przenoszenia dla harmonicznych przy n = 5100 obr/min"));
body.push(TBL(["m","1","2","3","4","5","6","7","8","9","10"],[["f_{m} [Hz]",...R.harm.map(h=>f(h.f,0))],["L_{TL} [dB]",...R.harm.map(h=>f(h.ltl,1))]],[1272,780,780,780,780,780,780,780,780,780,780]));
// 10
body.push(H1("10. Poziom emisji ciśnienia akustycznego przed i po zastosowaniu tłumika (zadanie 7)"));
body.push(P("Poziom ciśnienia akustycznego po zastosowaniu tłumika wyznaczono jako różnicę poziomu emisji silnika i tłumienia przenoszenia przy częstotliwości podstawowej odpowiadającej danej prędkości obrotowej:"));
body.push(EQ([sub("L","po"),r("="),sub("L","pl"),r("−"),sub("L","TL"),rb([sub("f","1")]),r(",  dB")],"16"));
body.push(TCAP("Poziom emisji ciśnienia akustycznego przed i po zastosowaniu tłumika"));
body.push(TBL(["n [obr/min]","f_{1} [Hz]","L_{pl} przed [dB]","L_{TL} [dB]","L_{po} [dB]"],T.map(x=>[x.n,f(x.f1),f(x.L),f(x.ltl),f(x.after)]),[1800,1800,1824,1824,1824]));
body.push(...FIG("rys_przed_po.png","Charakterystyka porównawcza poziomu emisji ciśnienia akustycznego przed i po zastosowaniu tłumika"));
body.push(P(`Zastosowanie tłumika obniża poziom ciśnienia akustycznego w całym zakresie pracy silnika – średnio o ok. 40 dB. Przy maksymalnej prędkości obrotowej poziom zmniejsza się ze ${f(T[9].L,1)} dB do ${f(T[9].after,1)} dB, a w zakresie średnich prędkości obrotowych (2000–4500 obr/min) do ok. 65–71 dB. Najmniejszą redukcję (ok. 12 dB) uzyskano na biegu jałowym, gdzie częstotliwość podstawowa (33,3 Hz) leży najbliżej częstotliwości odcięcia.`));
// 11
body.push(H1("11. Wnioski (zadanie 8)"));
[`Poziom emisji ciśnienia akustycznego silnika rośnie logarytmicznie z prędkością obrotową: od ${f(T[0].L,1)} dB przy 800 obr/min do ${f(T[9].L,1)} dB przy 5100 obr/min; podwojenie prędkości obrotowej zwiększa poziom o ok. 4,8 dB.`,
 "Hałas wylotu silnika ma widmo prążkowe. Częstotliwość podstawowa wynosi 33,3–212,5 Hz (pasma oktawowe 31,5–250 Hz), a harmoniczne sięgają ok. 2 kHz. Dominuje hałas niskoczęstotliwościowy, dla którego właściwym rozwiązaniem jest tłumik refleksyjny.",
 "Wysoka temperatura spalin (470 °C) zwiększa prędkość dźwięku do 547,5 m/s i wydłuża fale akustyczne o ok. 59% w porównaniu z powietrzem. Pominięcie temperatury prowadziłoby do błędnego doboru długości komór.",
 `Zaprojektowano tłumik refleksyjny dwukomorowy z kanałem zewnętrznym: d_{1} = 55 mm, D_{2} = 275 mm (m = 25), l_{c} = 0,70 m, l_{r} = 0,60 m, całkowita długość 2,0 m – tłumik mieści się w układzie wydechowym o długości 4,7 m. Prędkość spalin w rurze (ok. ${f(R.v1,0)} m/s) jest dopuszczalna.`,
 `Częstotliwość odcięcia tłumika (${f(R.fc,1)} Hz) leży poniżej częstotliwości biegu jałowego (33,3 Hz), dzięki czemu tłumik działa w całym zakresie prędkości obrotowych.`,
 `W zakresie częstotliwości podstawowej tłumienie wynosi 12–48 dB (średnio ok. ${f(R.ltl_band_mean,0)} dB), a poziom emisji obniża się średnio o ok. 40 dB (przy n_{max} ze 116,0 dB do ${f(T[9].after,1)} dB). Tłumik dwukomorowy zapewnia ok. ${f(R.ltl_band_mean-R.L1_band_mean,0)} dB więcej tłumienia niż pojedyncza komora o tych samych wymiarach.`,
 `Charakterystyka tłumienia jest okresowa i zawiera wąskie pasma przepustowe. Pierwszy wariant wymiarów miał pasmo przepustowe w środku zakresu roboczego (ok. 141 Hz ≈ 3400 obr/min), co pokazało konieczność analizy całej charakterystyki, a nie tylko wartości maksymalnej. W przyjętym wariancie najbliższe pasmo przepustowe (ok. 226 Hz) odpowiada prędkości ok. 5400 obr/min, czyli leży tuż powyżej n_{max}.`,
 `Zastosowane wzory są przybliżone – zakładają falę płaską, brak przepływu średniego i brak strat. Model jest słuszny do częstotliwości pojawienia się pierwszego modu poprzecznego w komorze, f ≈ 1,84·c/(π·D_{2}) ≈ ${f(R.fmode,0)} Hz; powyżej rzeczywiste tłumienie będzie się różnić od obliczonego. W praktyce rzeczywiste tłumienie jest zwykle mniejsze od obliczonego.`,
 "W celu dalszej poprawy skuteczności (wypełnienie pasm przepustowych, lepsze tłumienie wyższych częstotliwości) można zastosować rury perforowane wewnątrz komór, wypełnienie komory końcowej materiałem dźwiękochłonnym (tłumik refleksyjno-absorpcyjny) lub dodatkowy rezonator Helmholtza dostrojony do częstotliwości pasma przepustowego."].forEach(s=>body.push(num(s,"num2")));
// lit
body.push(H1("Literatura"));
["Gągorowski A.: Projekt tłumika akustycznego do układu wylotowego silnika pojazdu samochodowego / lokomotywy spalinowej – materiały do przedmiotu „Wspomaganie komputerowe prac inżynierskich”, Wydział Transportu Politechniki Warszawskiej.",
 "Engel Z.: Ochrona środowiska przed drganiami i hałasem. Wydawnictwo Naukowe PWN, Warszawa.",
 "Munjal M.L.: Acoustics of Ducts and Mufflers. John Wiley & Sons."].forEach(s=>body.push(num(s,"lit")));
// ================= TITLE PAGE =================
const C=(t,o={})=>new Paragraph({alignment:AlignmentType.CENTER,spacing:{after:o.after??120,before:o.before??0},children:[new TextRun({text:t,font:FONT,size:o.size||24,bold:!!o.bold,allCaps:!!o.caps})]});
const title=[
 C("POLITECHNIKA WARSZAWSKA",{size:28,bold:true,after:60}),C("WYDZIAŁ TRANSPORTU",{size:26,bold:true,after:900}),
 C("Przedmiot: Wspomaganie komputerowe prac inżynierskich",{size:26,after:900}),
 C("PROJEKT",{size:36,bold:true,after:300}),
 C("Projekt tłumika akustycznego do układu wylotowego",{size:30,bold:true,after:60}),
 C("silnika pojazdu samochodowego",{size:30,bold:true,after:400}),
 C("Temat 13",{size:28,after:1600}),
 new Paragraph({indent:{left:4536},spacing:{after:200},children:[new TextRun({text:"Prowadzący: dr inż. Andrzej Gągorowski",font:FONT,size:24})]}),
 new Paragraph({indent:{left:4536},spacing:{after:200},children:[new TextRun({text:"Wykonał(a): ………………………………………",font:FONT,size:24})]}),
 new Paragraph({indent:{left:4536},spacing:{after:200},children:[new TextRun({text:"Rok akademicki: ……………………………………",font:FONT,size:24})]}),
 new Paragraph({indent:{left:4536},spacing:{after:1400},children:[new TextRun({text:"Specjalność: ………………………………………",font:FONT,size:24})]}),
 C("Warszawa 2026",{size:24}),
 new Paragraph({children:[new PageBreak()]}),
 new Paragraph({spacing:{after:200},children:[new TextRun({text:"Spis treści",font:FONT,size:32,bold:true})]}),
 new TableOfContents("Spis treści",{hyperlink:true,headingStyleRange:"1-2"}),
 new Paragraph({children:[new PageBreak()]})];
const mkNum=ref=>({reference:ref,levels:[{level:0,format:LevelFormat.DECIMAL,text:"%1.",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:567,hanging:340}}}}]});
const doc=new Document({
 features:{updateFields:true},
 creator:"",title:"Projekt tłumika akustycznego – Temat 13",
 styles:{default:{document:{run:{font:FONT,size:24}}},
  paragraphStyles:[
   {id:"Heading1",name:"Heading 1",basedOn:"Normal",next:"Normal",quickFormat:true,run:{font:FONT,size:30,bold:true,color:"1F3864"},paragraph:{spacing:{before:360,after:160},keepNext:true,keepLines:true,outlineLevel:0}},
   {id:"Heading2",name:"Heading 2",basedOn:"Normal",next:"Normal",quickFormat:true,run:{font:FONT,size:26,bold:true,color:"1F3864"},paragraph:{spacing:{before:240,after:120},keepNext:true,keepLines:true,outlineLevel:1}}]},
 numbering:{config:[{reference:"bul",levels:[{level:0,format:LevelFormat.BULLET,text:"–",alignment:AlignmentType.LEFT,style:{paragraph:{indent:{left:567,hanging:283}}}}]},mkNum("num"),mkNum("num2"),mkNum("lit")]},
 sections:(()=>{
   const parts=[[]]; const ori=["portrait"];
   for(const el of [...title,...body]){ if(el&&el.SECTION){parts.push([]);ori.push(el.SECTION);} else parts[parts.length-1].push(el); }
   const foot=new Footer({children:[new Paragraph({alignment:AlignmentType.CENTER,children:[new TextRun({children:[PageNumber.CURRENT],size:20})]})]});
   return parts.map((ch,i)=>({properties:{page:{size:{width:11906,height:16838,orientation:ori[i]=="landscape"?PageOrientation.LANDSCAPE:PageOrientation.PORTRAIT},margin:{top:1134,bottom:1134,left:1417,right:1417}},titlePage:i==0},
     footers:i==0?{default:foot,first:new Footer({children:[]})}:{default:foot},children:ch}));
 })()});
Packer.toBuffer(doc).then(b=>{fs.writeFileSync("out/Projekt_tlumik_Temat13.docx",b);console.log("ok")});
