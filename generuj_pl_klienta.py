from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Border,Side,Alignment
from openpyxl.utils import get_column_letter as L
wb=Workbook();a=wb.active;a.title="Założenia";p=wb.create_sheet("P&L")
F=lambda **k:Font(name="Arial",size=k.pop("size",10),**k)
Y=PatternFill("solid",fgColor="FFFF00");H=PatternFill("solid",fgColor="1F3864");G=PatternFill("solid",fgColor="E7ECF4")
N='#,##0;(#,##0);-';P='0.0%;(0.0%);-'
a["A1"]="P&L klienta: założenia";a["A1"].font=F(bold=True,size=14)
a["A2"]="Wypełnij żółte pola tutaj i w arkuszu P&L. Reszta liczy się sama. Wszystkie obecne wartości są PRZYKŁADOWE."
a["A2"].font=F(color="C00000",bold=True)
for i,(n,v,f,c) in enumerate([
("Nazwa klienta","Klient przykładowy","@","Wpisz nazwę klienta"),
("Rok","2026","@","Rok, którego dotyczy P&L"),
("Koszt godziny pracy zespołu (PLN)",90,N,"Pełny koszt pracodawcy na godzinę, nie stawka dla klienta"),
("Koszty ogólne (% przychodów netto)",.12,P,"Udział klienta w kosztach biura, administracji, księgowości"),
("Docelowa marża operacyjna",.25,P,"Próg do oceny wyniku")],4):
    for j,x in enumerate((n,v,c),1):
        k=a.cell(i,j,x);k.font=F()
    b=a.cell(i,2);b.number_format=f;b.font=F(color="0000FF");b.fill=Y;b.alignment=Alignment(horizontal="right")
a["A10"]="Zasady";a["A10"].font=F(bold=True)
for i,t in enumerate(["Kwoty w PLN netto, bez VAT.","Rabaty i koszty wpisuj jako liczby dodatnie; formuły je odejmują.","Wynik jest przed podatkiem dochodowym."],11):
    a.cell(i,1,t).font=F()
for c,w in zip("ABC",(40,24,62)):a.column_dimensions[c].width=w
p["A1"]='="P&L klienta: "&Założenia!B4&", "&Założenia!B5';p["A1"].font=F(bold=True,size=14)
p["A2"]="PLN netto. Żółte pola = dane do wpisania (obecnie przykładowe).";p["A2"].font=F(italic=True)
for j,t in enumerate(["Pozycja"]+"Sty Lut Mar Kwi Maj Cze Lip Sie Wrz Paź Lis Gru".split()+["Razem","% przychodów"],1):
    c=p.cell(4,j,t);c.font=F(bold=True,color="FFFFFF");c.fill=H;c.alignment=Alignment(horizontal="left" if j==1 else "right")
A="Założenia!"
rows={5:("Abonament / stałe zlecenia",[12000]*6+[13000]*6),6:("Projekty dodatkowe",[0,0,6000,0,0,8000,0,0,5000,0,0,7000]),
7:("Rabaty i korekty",[0,0,500,0,0,0,0,0,0,0,0,1000]),8:("Przychody netto","={c}5+{c}6-{c}7"),
10:("Godziny zespołu (h)",[50,48,75,50,52,80,48,45,72,55,54,78]),11:("Koszt pracy zespołu","={c}10*"+A+"$B$6"),
12:("Podwykonawcy",[0,0,1500,0,0,2000,0,0,1200,0,0,1800]),13:("Narzędzia i licencje",[400]*12),14:("Pozostałe koszty bezpośrednie",[150]*12),
15:("Razem koszty bezpośrednie","=SUM({c}11:{c}14)"),16:("Marża brutto","={c}8-{c}15"),17:("Marża brutto %","=IF({c}8=0,0,{c}16/{c}8)"),
19:("Pozyskanie i obsługa klienta",[3000]+[300]*11),20:("Koszty ogólne (narzut)","={c}8*"+A+"$B$7"),
21:("Wynik operacyjny","={c}16-{c}19-{c}20"),22:("Marża operacyjna %","=IF({c}8=0,0,{c}21/{c}8)"),23:("Wynik narastająco",None)}
for r,(n,v) in rows.items():
    tot=r in(8,15,16,21)
    for j in range(1,16):
        c=p.cell(r,j);l=L(j);c.font=F(bold=tot);c.number_format=P if r in(17,22) or j==15 else N
        if j==1:c.value=n
        elif j<14:
            if isinstance(v,list):c.value=v[j-2];c.font=F(color="0000FF");c.fill=Y
            elif r==23:c.value=f"=SUM($B21:{l}21)"
            else:
                c.value=v.format(c=l)
                if r in(11,20):c.font=F(color="008000")
        elif j==14:c.value=v.format(c="N") if r in(17,22) else "=M23" if r==23 else f"=SUM(B{r}:M{r})"
        elif r not in(10,17,22,23):c.value=f"=IF($N$8=0,0,N{r}/$N$8)"
        if tot:c.fill=G;c.border=Border(top=Side(style="thin"))
p["A25"]="Ocena";p["B25"]='=IF(N8=0,"Brak przychodów",IF(N22>='+A+'B8,"Marża osiąga cel",IF(N21>=0,"Klient zyskowny, ale marża poniżej celu","Klient przynosi stratę")))'
p["A26"]="Średni przychód na godzinę (PLN)";p["B26"]="=IF(N10=0,0,N8/N10)";p["B26"].number_format=N
for x in("A25","B25","A26","B26"):p[x].font=F(bold=True)
p.column_dimensions["A"].width=34
for j in range(2,16):p.column_dimensions[L(j)].width=14 if j>13 else 10
p.freeze_panes="B5"
for s in(a,p):
    s.sheet_view.showGridLines=False;s.page_setup.orientation="landscape";s.page_setup.paperSize=9;s.page_setup.fitToHeight=0;s.sheet_properties.pageSetUpPr.fitToPage=True
wb.save(Path(__file__).with_name("PL_klienta.xlsx"))
