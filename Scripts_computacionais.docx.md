**Scripts computacionais por etapa metodológica**

*Mapa dos seis produtos e códigos completos para reprodução*

Este documento organiza os scripts pelas três etapas metodológicas indicadas no projeto. Cada produto tem seu arquivo final, a linhagem de código e uma prévia da imagem. O código completo está no mesmo bloco da etapa correspondente. Para execução reproduzível, utilize o material disponível no OSF. 

# **4.1 Primeira etapa: Sistematização e caracterização dos indicadores**

Foram sistematizadas as séries de dispêndios estaduais em CT\&I (2000–2023) e IBID Geral (2014–2026). O script de análise produz estatísticas descritivas por UF, incluindo média, mediana e desvio-padrão, e calcula variações ao longo das séries. As quatro figuras selecionadas apresentam o ranking mais recente dos investimentos, a variação proporcional dos investimentos, o ranking mais recente do IBID Geral e a variação proporcional do IBID. As UFs são identificadas individualmente e as cores distinguem regiões. As figuras mostram referências nacionais quando indicado; não incluem médias regionais agregadas. A classificação por cor permite leitura territorial regional, sem representar uma estatística regional calculada.

## **Produto 1: Ranking estadual dos investimentos em CT\&I**

**Figura:** outputs/figuras\_selecionadas/ranking\_investimentos\_a4.png  
**Reprodução:** ranking\_investimentos\_a4.py → render\_ranking\_investimentos\_a4.mjs  
**Procedimento:** INVESTIMENTOS ESTADUAIS, 2023; média do conjunto e cores regionais.

![][image1]

*Figura 1\. Ranking estadual dos investimentos em CT\&I. Arquivo final: outputs/figuras\_selecionadas/ranking\_investimentos\_a4.png.*

## **Produto 2: Crescimento proporcional dos investimentos estaduais**

**Figura:** outputs/figuras\_selecionadas/barras\_crescimento\_investimentos\_a4.png  
**Reprodução:** analise\_historica.py → barras\_crescimento\_investimentos\_a4.py  
**Procedimento:** Crescimento acumulado percentual entre 2000 e 2023; média exclui TO, que permanece no ranking.

![][image2]

*Figura 2\. Crescimento proporcional dos investimentos estaduais. Arquivo final: outputs/figuras\_selecionadas/barras\_crescimento\_investimentos\_a4.png.*

## **Produto 3: Ranking estadual do IBID Geral**

**Figura:** outputs/figuras\_selecionadas/ranking\_ibid\_geral\_a4.png  
**Reprodução:** ranking\_ibid\_geral\_a4.py → render\_ranking\_ibid\_geral\_a4.mjs  
**Procedimento:** IBID Geral, 2026; média do conjunto e cores regionais.

![][image3]

*Figura 3\. Ranking estadual do IBID Geral. Arquivo final: outputs/figuras\_selecionadas/ranking\_ibid\_geral\_a4.png.*

## **Produto 4: Variação proporcional do IBID**

**Figura:** outputs/figuras\_selecionadas/ibid\_variacao\_proporcional\_historica\_a4.png  
**Reprodução:** analise\_historica.py → ibid\_variacao\_proporcional\_historica\_a4.py  
**Procedimento:** IBID Geral, variação acumulada 2014–2026; barras horizontais por UF.

![][image4]

*Figura 4\. Variação proporcional do IBID. Arquivo final: outputs/figuras\_selecionadas/ibid\_variacao\_proporcional\_historica\_a4.png.*

## 

## **Códigos desta etapa**

### **work/ranking\_investimentos\_a4.py**

"""Exporta versão A4 legível do ranking de investimentos em CT\&I.

Preserva dados, ordem, escala logarítmica, cores, tipografia e textos do gráfico  
original. Ajusta somente dimensões, tamanhos tipográficos e espaçamentos.  
"""  
from pathlib import Path  
from html import escape  
from openpyxl import load\_workbook

ROOT \= Path(\_\_file\_\_).resolve().parents\[1\]  
BOOK \= ROOT / 'outputs' / 'Bando de Dados Atualizados 2026 corrigido.xlsx'  
OUT \= ROOT / 'outputs' / 'ranking\_investimentos\_a4.svg'

REGION\_COLORS \= {  
    'Norte': '\#9FC3DA', 'Nordeste': '\#E8CB8F', 'Centro-Oeste': '\#9BCAB6',  
    'Sudeste': '\#C8A8C7', 'Sul': '\#DDAA91'  
}  
REGIONS \= {  
    'Norte': \['Acre','Amapá','Amazonas','Pará','Rondônia','Roraima','Tocantins'\],  
    'Nordeste': \['Alagoas','Bahia','Ceará','Maranhão','Paraíba','Pernambuco','Piauí','Rio Grande do Norte','Sergipe'\],  
    'Centro-Oeste': \['Distrito Federal','Goiás','Mato Grosso','Mato Grosso do Sul'\],  
    'Sudeste': \['Espírito Santo','Minas Gerais','Rio de Janeiro','São Paulo'\],  
    'Sul': \['Paraná','Rio Grande do Sul','Santa Catarina'\]  
}  
STATE\_REGION \= {state: region for region, states in REGIONS.items() for state in states}

INK='\#202020'; MUTED='\#5A5A5A'; GRID='\#D9D9D9';

def txt(x,y,s,size=20,fill=INK,anchor='start',weight='normal'):  
    return (f'\<text x="{x}" y="{y}" font-family="Georgia, Times New Roman, serif" '  
            f'font-size="{size}" font-weight="{weight}" fill="{fill}" '  
            f'text-anchor="{anchor}"\>{escape(str(s))}\</text\>')

def line(x1,y1,x2,y2,stroke=GRID,width=1,dash=None):  
    d=f' stroke-dasharray="{dash}"' if dash else ''  
    return (f'\<line x1="{x1:.2f}" y1="{y1:.2f}" x2="{x2:.2f}" y2="{y2:.2f}" '  
            f'stroke="{stroke}" stroke-width="{width}"{d} fill="none"/\>')

def rect(x,y,w,h,fill,rx=0):  
    return f'\<rect x="{x}" y="{y}" width="{w:.2f}" height="{h}" fill="{fill}" rx="{rx}"/\>'

def circle(x,y,r,fill):  
    return f'\<circle cx="{x:.2f}" cy="{y:.2f}" r="{r}" fill="{fill}"/\>'

def investment\_label(v):  
    fmt=lambda n,d: f'{n:,.{d}f}'.replace(',','X').replace('.',',').replace('X','.')  
    return fmt(v/1e9,2)+' bi' if v\>=1e9 else fmt(v/1e6,1)+' mi'

def read\_latest():  
    wb=load\_workbook(BOOK,read\_only=True,data\_only=True)  
    ws=wb\['INVESTIMENTOS ESTADUAIS'\]  
    rows=ws.iter\_rows(values\_only=True)  
    header=None; observations=\[\]  
    for row in rows:  
        if row and str(row\[0\]).strip()=='Ano':  
            header=row; continue  
        if header is None or not row: continue  
        try: year=int(float(row\[0\]))  
        except (TypeError,ValueError): continue  
        vals=\[\]  
        for state,value in zip(header\[1:\],row\[1:\]):  
            if state and value is not None:  
                vals.append((str(state).strip(),float(value)))  
        observations.append((year,vals))  
    wb.close()  
    return observations\[-1\]

def build\_svg(year,data):  
    \# Canvas and plot panel enlarged for a full-width academic figure.  
    W,H=2340,2160  
    mean=sum(v for \_,v in data)/len(data)  
    b=\[txt(120,82,'Ranking estadual dos investimentos em CT\&I',70,INK,'start','bold'),  
       txt(120,148,f'Ranking das 27 unidades da federação · {year} · linha tracejada \= média do conjunto',36,MUTED)\]

    legend\_y=245  
    b.append(txt(120,legend\_y+11,'Região:',30,MUTED,'start','bold'))  
    lx=240  
    for region in \['Norte','Nordeste','Centro-Oeste','Sudeste','Sul'\]:  
        b \+= \[rect(lx,legend\_y-13,30,30,REGION\_COLORS\[region\],2),  
              txt(lx+42,legend\_y+11,region,30,MUTED)\]  
        lx \+= {'Norte':228,'Nordeste':286,'Centro-Oeste':338,'Sudeste':260,'Sul':208}\[region\]  
    b \+= \[line(1670,legend\_y,1720,legend\_y,'\#666666',4,'12 9'),  
          txt(1735,legend\_y+11,'Média: '+investment\_label(mean),30,MUTED)\]

    x0,x1=617,1989  
    top,row=310,56  
    base=top+27\*row+17  
    ranked=sorted(data,key=lambda q:q\[1\],reverse=True)  
    def scale(v): return x0+(max(7,min(10.4771212547,\_\_import\_\_('math').log10(v)))-7)/(10.4771212547-7)\*(x1-x0)

    b \+= \[txt(135,top+20,'Pos.',28,MUTED,'start','bold'),  
          txt(570,top+20,'Unidade da federação',28,MUTED,'end','bold'),  
          txt(2210,top+20,'Valor',28,MUTED,'end','bold')\]  
    ticks=\[(1e7,'10 mi'),(1e8,'100 mi'),(1e9,'1 bi'),(1e10,'10 bi')\]  
    for value,label in ticks:  
        xx=scale(value)  
        b \+= \[line(xx,top+34,xx,base,GRID,1.6),txt(xx,base+39,label,27,MUTED,'middle')\]

    for i,(state,value) in enumerate(ranked):  
        yy=top+49+i\*row  
        color=REGION\_COLORS\[STATE\_REGION\[state\]\]  
        xx=scale(value)  
        b \+= \[txt(135,yy+10,f'{i+1:02}',28,MUTED,'start','bold'),  
              txt(570,yy+10,state,38,INK,'end'),  
              line(x0,yy,xx,yy,color,3.2),circle(xx,yy,9,color)\]  
        \# Exibição numérica idêntica à figura original.  
        b.append(txt(2210,yy+10,investment\_label(value),28,MUTED,'end'))

    mean\_x=scale(mean)  
    b.append(line(mean\_x,top+34,mean\_x,base,'\#666666',4,'12 9'))  
    b \+= \[txt((x0+x1)/2,base+88,'Investimentos (valores em milhões/bilhões; escala logarítmica)',30,MUTED,'middle'),  
          line(120,2055,2220,2055,'\#AEBBC4',1.6),  
          txt(120,2110,'Nota: valores como registrados na planilha; unidade monetária não informada e sem ajuste pela inflação.',27,MUTED)\]  
    body=''.join(b)  
    return (f'\<svg xmlns="http\://www\.w3.org/2000/svg" width="2340" height="2160" '  
            f'viewBox="0 0 2340 2160" role="img"\>\<title\>Ranking estadual dos investimentos em CT\&amp;I\</title\>'  
            f'\<desc\>Ranking das 27 unidades da federação em 2023, com cores por região, escala logarítmica e linha da média.\</desc\>'  
            f'\<rect width="100%" height="100%" fill="white"/\>{body}\</svg\>')

if \_\_name\_\_=='\_\_main\_\_':  
    year,values=read\_latest()  
    OUT.write\_text(build\_svg(year,values),encoding='utf-8')  
    print(OUT)

### **work/analise\_historica.py**

"""Estatísticas históricas, evolução e rankings estaduais para IBID Geral e investimentos."""  
from pathlib import Path  
from zipfile import ZipFile  
from xml.etree import ElementTree as ET  
import pandas as pd

BOOK=Path('outputs/Bando de Dados Atualizados 2026 corrigido.xlsx')  
OUT=Path('outputs')  
NS={'m':'http\://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http\://schemas.openxmlformats.org/officeDocument/2006/relationships'}

def read\_wide(sheet\_name):  
    with ZipFile(BOOK) as z:  
        wb=ET.fromstring(z.read('xl/workbook.xml'))  
        rel=ET.fromstring(z.read('xl/\_rels/workbook.xml.rels'))  
        rels={x.attrib\['Id'\]:x.attrib\['Target'\] for x in rel}  
        sroot=ET.fromstring(z.read('xl/sharedStrings.xml'))  
        shared=\[''.join(t.text or '' for t in si.findall('.//m:t',NS)) for si in sroot.findall('m:si',NS)\]  
        sh=next(x for x in wb.findall('m:sheets/m:sheet',NS) if x.attrib\['name'\]==sheet\_name)  
        target=rels\[sh.attrib\['{'+NS\['r'\]+'}id'\]\].lstrip('/')  
        if not target.startswith('xl/'): target='xl/'+target  
        root=ET.fromstring(z.read(target)); rows=\[\]  
        for rr in root.findall('.//m:sheetData/m:row',NS):  
            cells={}  
            for c in rr.findall('m:c',NS):  
                col=0  
                for ch in ''.join(x for x in c.attrib\['r'\] if x.isalpha()): col=col\*26+ord(ch.upper())-64  
                v=c.find('m:v',NS); val=v.text if v is not None else None  
                if c.attrib.get('t')=='s' and val is not None: val=shared\[int(val)\]  
                elif c.attrib.get('t')=='inlineStr': val=''.join(t.text or '' for t in c.findall('.//m:t',NS))  
                cells\[col-1\]=val  
            if cells: rows.append(\[cells.get(i) for i in range(max(cells)+1)\])  
    hi=next(i for i,r in enumerate(rows) if r and str(r\[0\]).strip()=='Ano')  
    header=\[str(v).strip() for v in rows\[hi\]\]; observations=\[\]  
    for r in rows\[hi+1:\]:  
        try: year=int(float(r\[0\]))  
        except (TypeError,ValueError): continue  
        observations.append({'ano':year,\*\*{state:float(v) for state,v in zip(header\[1:\],r\[1:\]) if v not in (None,'')}})  
    return pd.DataFrame(observations).sort\_values('ano').reset\_index(drop=True)

def descriptive\_and\_change(df, prefix, start, end, calc\_cagr=True):  
    sample=df\[(df.ano\>=start)&(df.ano\<=end)\].set\_index('ano')  
    states=\[c for c in df.columns if c\!='ano'\]  
    recs=\[\]  
    for state in states:  
        values=sample\[state\].dropna()  
        first=float(sample.loc\[start,state\]); last=float(sample.loc\[end,state\])  
        rec={f'{prefix}\_media\_{start}\_{end}':values.mean(),f'{prefix}\_mediana\_{start}\_{end}':values.median(),  
             f'{prefix}\_desvio\_padrao\_{start}\_{end}':values.std(ddof=1),f'{prefix}\_n\_anos':len(values),  
             f'{prefix}\_{start}':first,f'{prefix}\_{end}':last}  
        if first\>0:  
            rec\[f'{prefix}\_crescimento\_acumulado\_pct'\]=((last/first)-1)\*100  
            if calc\_cagr: rec\[f'{prefix}\_CAGR\_pct'\]=((last/first)\*\*(1/(end-start))-1)\*100  
        else:  
            rec\[f'{prefix}\_crescimento\_acumulado\_pct'\]=float('nan')  
            if calc\_cagr: rec\[f'{prefix}\_CAGR\_pct'\]=float('nan')  
        recs.append((state,rec))  
    return pd.DataFrame(\[{'estado':s,\*\*r} for s,r in recs\])

invest=read\_wide('INVESTIMENTOS ESTADUAIS')  
ibid=read\_wide('IBID')  
\# Full series in the spreadsheet; 2026 is retained but flagged because the sheet metadata only cites through 2025\.  
i\_start,i\_end=int(invest.ano.min()),int(invest.ano.max())  
b\_start,b\_end=int(ibid.ano.min()),int(ibid.ano.max())  
i\_stats=descriptive\_and\_change(invest,'investimento',i\_start,i\_end)  
b\_stats=descriptive\_and\_change(ibid,'ibid',b\_start,b\_end,calc\_cagr=False)  
comparison=i\_stats.merge(b\_stats,on='estado',validate='one\_to\_one')  
comparison\['nota\_ibid'\]='IBID 2026 consta no arquivo; fonte/nota de rodapé indica série até 2025'  
comparison\['nota\_investimento'\]='Valores nominais conforme planilha; sem deflator de inflação'  
comparison.to\_csv(OUT/'historico\_comparativo\_por\_estado.csv',index=False,float\_format='%.10g')

\# Rank investment growth proportionally by CAGR; include cumulative percentage, not absolute change.  
rank\_inv=i\_stats.sort\_values('investimento\_CAGR\_pct',ascending=False).reset\_index(drop=True)  
rank\_inv.insert(0,'posicao',range(1,len(rank\_inv)+1))  
rank\_inv.to\_csv(OUT/'ranking\_historico\_investimentos.csv',index=False,float\_format='%.10g')

\# Rank IBID proportionally by cumulative percentage variation.  
rank\_ibid=b\_stats.sort\_values('ibid\_crescimento\_acumulado\_pct',ascending=False).reset\_index(drop=True)  
rank\_ibid.insert(0,'posicao\_crescimento\_relativo',range(1,len(rank\_ibid)+1))  
rank\_ibid.to\_csv(OUT/'ranking\_historico\_ibid.csv',index=False,float\_format='%.10g')

\# Sensitivity against the metadata-consistent 2014–2025 IBID window.  
b\_stats\_2025=descriptive\_and\_change(ibid,'ibid',2014,2025,calc\_cagr=False)  
b\_stats\_2025.sort\_values('ibid\_crescimento\_acumulado\_pct',ascending=False).to\_csv(OUT/'sensibilidade\_historica\_ibid\_2014\_2025.csv',index=False,float\_format='%.10g')

\# Median across state-level changes and the state closest to the median.  
median\_rows=\[\]  
def add\_median\_row(indicator,period,df,column,metric,unit):  
    values=df.set\_index('estado')\[column\].dropna()  
    median=float(values.median())  
    state=(values-median).abs().idxmin()  
    median\_rows.append({'indicador':indicator,'metrica':metric,'periodo':period,  
                        'mediana\_entre\_estados':median,'unidade':unit,  
                        'estado\_mais\_proximo\_da\_mediana':state,  
                        'valor\_do\_estado':float(values.loc\[state\])})  
add\_median\_row('investimentos',f'{i\_start}–{i\_end}',i\_stats,'investimento\_crescimento\_acumulado\_pct','crescimento\_acumulado','%')  
add\_median\_row('investimentos',f'{i\_start}–{i\_end}',i\_stats,'investimento\_CAGR\_pct','CAGR','% ao ano')  
add\_median\_row('IBID',f'{b\_start}–{b\_end}',b\_stats,'ibid\_crescimento\_acumulado\_pct','variacao\_relativa','%')  
add\_median\_row('IBID',f'{b\_start}–2025',b\_stats\_2025,'ibid\_crescimento\_acumulado\_pct','variacao\_relativa','%')  
pd.DataFrame(median\_rows).to\_csv(OUT/'resumo\_mediano\_crescimento\_historico.csv',index=False,float\_format='%.10g')

for label,df,rate\_col in \[  
 ('INVESTIMENTOS',i\_stats,'investimento\_CAGR\_pct'),  
 ('IBID',b\_stats,'ibid\_crescimento\_acumulado\_pct')\]:  
    print('\\n'+label)  
    print('period',f'{i\_start}-{i\_end}' if label=='INVESTIMENTOS' else f'{b\_start}-{b\_end}')  
    asc=df.sort\_values(rate\_col); desc=df.sort\_values(rate\_col,ascending=False)  
    med=df\[rate\_col\].median(); nearest\_idx=(df\[rate\_col\]-med).abs().idxmin(); nearest=df.loc\[nearest\_idx\]  
    print(rate\_col,'min',asc.iloc\[0\].estado,asc.iloc\[0\]\[rate\_col\],'max',desc.iloc\[0\].estado,desc.iloc\[0\]\[rate\_col\],'median',med,'closest',nearest.estado,nearest\[rate\_col\])  
    print('top5 proporcional')  
    print(df.nlargest(5,rate\_col)\[\['estado',rate\_col\]\].to\_string(index=False))  
    print('bottom5 proporcional')  
    print(df.nsmallest(5,rate\_col)\[\['estado',rate\_col\]\].to\_string(index=False))  
print('\\nCSV outputs written to',OUT)

### **work/barras\_crescimento\_investimentos\_a4.py**

"""Reexporta o ranking de crescimento proporcional de investimentos para A4.

Mantém os dados, a ordem, cores, tipografia, conteúdo e eixo linear originais.  
Ajusta exclusivamente dimensões, fontes, espessuras e espaçamentos para leitura.  
"""  
from pathlib import Path  
import pandas as pd  
from PIL import Image, ImageDraw, ImageFont

ROOT=Path(\_\_file\_\_).resolve().parents\[1\]  
OUT=ROOT/'outputs'  
DATA=OUT/'ranking\_historico\_investimentos.csv'  
DEST=OUT/'barras\_crescimento\_investimentos\_a4.png'  
REGIONS={'Norte':\['Acre','Amapá','Amazonas','Pará','Rondônia','Roraima','Tocantins'\],  
         'Nordeste':\['Alagoas','Bahia','Ceará','Maranhão','Paraíba','Pernambuco','Piauí','Rio Grande do Norte','Sergipe'\],  
         'Centro-Oeste':\['Distrito Federal','Goiás','Mato Grosso','Mato Grosso do Sul'\],  
         'Sudeste':\['Espírito Santo','Minas Gerais','Rio de Janeiro','São Paulo'\],  
         'Sul':\['Paraná','Rio Grande do Sul','Santa Catarina'\]}  
COLORS={'Norte':'\#9FC3DA','Nordeste':'\#E8CB8F','Centro-Oeste':'\#9BCAB6','Sudeste':'\#C8A8C7','Sul':'\#DDAA91'}  
REGION\_OF={state:region for region,states in REGIONS.items() for state in states}  
FONT='/System/Library/Fonts/Times.ttc'

def font(size,bold=False): return ImageFont.truetype(FONT,size,index=1 if bold else 0\)  
def text(draw,xy,value,size,color='\#242424',anchor=None,bold=False):  
    draw.text(xy,str(value),font=font(size,bold),fill=color,anchor=anchor)  
def fmt(value,decimals=1):  
    return f'{value:,.{decimals}f}'.replace(',','X').replace('.',',').replace('X','.')+'%'  
def dashed(draw,x1,y1,x2,y2,color='\#666666',width=5,dash=18,gap=12):  
    length=max(1,x2-x1); x=x1  
    while x\<x2:  
        end=min(x+dash,x2); draw.line((x,y1,end,y2),fill=color,width=width); x=end+gap

def render():  
    df=pd.read\_csv(DATA).sort\_values('investimento\_crescimento\_acumulado\_pct',ascending=False).reset\_index(drop=True)  
    col='investimento\_crescimento\_acumulado\_pct'; excluded='Tocantins'  
    mean=float(df.loc\[df.estado.ne(excluded),col\].mean())  
    W,H=3600,2980  
    im=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(im)

    \# Título e subtítulo originais, com corpo ampliado.  
    text(d,(180,90),'Crescimento proporcional dos investimentos estaduais',88,bold=True)  
    text(d,(184,185),'Ranking das 27 unidades da federação · crescimento acumulado entre 2000 e 2023',43,'\#5A5A5A')

    \# Legenda regional e média sem Tocantins, preservando paleta e textos.  
    legend\_y=315; positions=\[190,540,1015,1625,2185\]  
    for (name,color),x in zip(COLORS.items(),positions):  
        d.rectangle((x,legend\_y-17,x+34,legend\_y+17),fill=color)  
        text(d,(x+48,legend\_y),name,40,'\#42484B',anchor='lm')  
    dashed(d,2700,legend\_y,2748,legend\_y,width=5,dash=16,gap=11)  
    text(d,(2765,legend\_y),'Média sem TO\*: '+fmt(mean,1),35,'\#42484B',anchor='lm',bold=True)

    left,right,value\_x=850,3140,3460  
    row0,rowh=520,79  
    plot\_bottom=row0+27\*rowh  
    cap=70000  
    text(d,(180,430),'Pos.',38,'\#5A5A5A',bold=True)  
    text(d,(275,430),'Unidade da federação',38,'\#5A5A5A',anchor='la',bold=True)  
    text(d,(value\_x,430),'Crescimento',38,'\#5A5A5A',anchor='ra',bold=True)

    for tick in range(0,70001,10000):  
        x=left+(tick/cap)\*(right-left)  
        d.line((x,row0-10,x,plot\_bottom),fill='\#E0E2E3',width=2)  
        text(d,(x,plot\_bottom+38),fmt(tick,0),34,'\#5A5A5A',anchor='mt')  
    mean\_x=left+(mean/cap)\*(right-left)  
    dashed(d,mean\_x,row0-12,mean\_x,plot\_bottom,color='\#666666',width=5,dash=19,gap=12)

    for idx,row in df.iterrows():  
        y=row0+idx\*rowh+rowh/2  
        value=float(row\[col\]); plotted=min(value,cap); end=left+(plotted/cap)\*(right-left)  
        state=row.estado  
        d.rectangle((left,y-22,end,y+22),fill=COLORS\[REGION\_OF\[state\]\])  
        if state==excluded:  
            \# Marca de truncamento original para o valor extremo de Tocantins.  
            d.line((right-44,y+20,right-25,y-20),fill='white',width=7)  
            d.line((right-22,y+20,right-3,y-20),fill='white',width=7)  
        text(d,(180,y),f'{idx+1:02d}',37,'\#42484B',anchor='lm',bold=True)  
        name='Tocantins (TO\*)' if state==excluded else state  
        text(d,(275,y),name,48,'\#292D30',anchor='lm')  
        text(d,(value\_x,y),fmt(value,1)+('\*' if state==excluded else ''),45,'\#303538',anchor='rm',bold=True)

    \# A linha tracejada continua destacada sobre as barras.  
    dashed(d,mean\_x,row0-12,mean\_x,plot\_bottom,color='\#666666',width=5,dash=19,gap=12)  
    text(d,((left+right)//2,plot\_bottom+92),'Crescimento acumulado (%) · escala linear',40,'\#42484B',anchor='mt')  
    d.line((180,2850,3420,2850),fill='\#AEBBC4',width=2)  
    text(d,(180,2910),'\* Tocantins cresceu 981.880,1%. Sua barra foi truncada no limite de 70.000% e não representa proporcionalmente a magnitude observada. Valores nominais, sem deflator.',30,'\#5A5A5A')

    \# Exportação raster em alta resolução; o original permanece intacto.  
    hi=im.resize((4680,3874),Image.Resampling.LANCZOS)  
    hi.save(DEST,dpi=(300,300),optimize=True)  
    return DEST

if \_\_name\_\_=='\_\_main\_\_': print(render())

### **work/ranking\_ibid\_geral\_a4.py**

"""Exporta ranking estadual do IBID Geral em tamanho adequado a A4.

Preserva a série, valores, ranking, cores, tipografia, escala linear e textos  
originais. Ajusta apenas as dimensões, os tamanhos e os espaçamentos.  
"""  
from pathlib import Path  
from html import escape  
from openpyxl import load\_workbook

ROOT=Path(\_\_file\_\_).resolve().parents\[1\]  
BOOK=ROOT/'outputs'/'Bando de Dados Atualizados 2026 corrigido.xlsx'  
OUT=ROOT/'outputs'/'ranking\_ibid\_geral\_a4.svg'  
REGIONS={  
 'Norte':\['Acre','Amapá','Amazonas','Pará','Rondônia','Roraima','Tocantins'\],  
 'Nordeste':\['Alagoas','Bahia','Ceará','Maranhão','Paraíba','Pernambuco','Piauí','Rio Grande do Norte','Sergipe'\],  
 'Centro-Oeste':\['Distrito Federal','Goiás','Mato Grosso','Mato Grosso do Sul'\],  
 'Sudeste':\['Espírito Santo','Minas Gerais','Rio de Janeiro','São Paulo'\],  
 'Sul':\['Paraná','Rio Grande do Sul','Santa Catarina'\]}  
COLORS={'Norte':'\#9FC3DA','Nordeste':'\#E8CB8F','Centro-Oeste':'\#9BCAB6','Sudeste':'\#C8A8C7','Sul':'\#DDAA91'}  
REGION\_OF={state:region for region,states in REGIONS.items() for state in states}  
INK='\#202020'; MUTED='\#5A5A5A'; GRID='\#D9D9D9'

def text(x,y,s,size=20,fill=INK,anchor='start',weight='normal'):  
    return (f'\<text x="{x}" y="{y}" font-family="Georgia, Times New Roman, serif" '  
            f'font-size="{size}" font-weight="{weight}" fill="{fill}" '  
            f'text-anchor="{anchor}"\>{escape(str(s))}\</text\>')  
def line(x1,y1,x2,y2,stroke=GRID,width=1,dash=None):  
    d=f' stroke-dasharray="{dash}"' if dash else ''  
    return (f'\<line x1="{x1:.2f}" y1="{y1:.2f}" x2="{x2:.2f}" y2="{y2:.2f}" '  
            f'stroke="{stroke}" stroke-width="{width}"{d} fill="none"/\>')  
def rect(x,y,w,h,fill,rx=0):  
    return f'\<rect x="{x}" y="{y}" width="{w:.2f}" height="{h}" fill="{fill}" rx="{rx}"/\>'  
def fmt(v,dec=3):  
    return f'{v:,.{dec}f}'.replace(',','X').replace('.',',').replace('X','.')  
def read\_latest():  
    wb=load\_workbook(BOOK,read\_only=True,data\_only=True); ws=wb\['IBID'\]  
    header=None; observations=\[\]  
    for row in ws.iter\_rows(values\_only=True):  
        if row and str(row\[0\]).strip()=='Ano': header=row; continue  
        if header is None or not row: continue  
        try: year=int(float(row\[0\]))  
        except (TypeError,ValueError): continue  
        values=\[(str(state).strip(),float(value)) for state,value in zip(header\[1:\],row\[1:\]) if state and value is not None\]  
        observations.append((year,values))  
    wb.close(); return observations\[-1\]  
def build(year,data):  
    W,H=2340,2160  
    mean=sum(v for \_,v in data)/len(data)  
    b=\[text(120,82,'Ranking estadual do IBID geral',70,INK,'start','bold'),  
       text(120,148,f'Ranking das 27 unidades da federação · {year} · linha tracejada \= média do conjunto',36,MUTED)\]  
    legend\_y=245; b.append(text(120,legend\_y+11,'Região:',30,MUTED,'start','bold')); lx=240  
    for region in \['Norte','Nordeste','Centro-Oeste','Sudeste','Sul'\]:  
        b \+= \[rect(lx,legend\_y-13,30,30,COLORS\[region\],2),text(lx+42,legend\_y+11,region,30,MUTED)\]  
        lx \+= {'Norte':228,'Nordeste':286,'Centro-Oeste':338,'Sudeste':260,'Sul':208}\[region\]  
    b \+= \[line(1670,legend\_y,1720,legend\_y,'\#666666',4,'12 9'),text(1735,legend\_y+11,'Média: '+fmt(mean,4),30,MUTED)\]

    x0,x1=617,1989; top,row=310,56; base=top+27\*row+17  
    ranked=sorted(data,key=lambda q:q\[1\],reverse=True)  
    scale=lambda v:x0+max(0,min(1.0,v))\*(x1-x0)  
    b \+= \[text(135,top+20,'Pos.',28,MUTED,'start','bold'),  
          text(570,top+20,'Unidade da federação',28,MUTED,'end','bold'),  
          text(2210,top+20,'Valor',28,MUTED,'end','bold')\]  
    for tick in \[0,.25,.5,.75,1.0\]:  
        xx=scale(tick)  
        b \+= \[line(xx,top+34,xx,base,GRID,1.6),text(xx,base+39,fmt(tick,2),27,MUTED,'middle')\]  
    for i,(state,value) in enumerate(ranked):  
        yy=top+49+i\*row; xx=scale(value); color=COLORS\[REGION\_OF\[state\]\]  
        b \+= \[text(135,yy+10,f'{i+1:02}',28,MUTED,'start','bold'),  
              text(570,yy+10,state,38,INK,'end'),  
              rect(x0,yy-13,xx-x0,26,color,1),  
              text(2210,yy+10,fmt(value,3),28,MUTED,'end')\]  
    mean\_x=scale(mean)  
    b \+= \[line(mean\_x,top+34,mean\_x,base,'\#666666',4,'12 9'),  
          text((x0+x1)/2,base+88,'Nota IBID (escala linear)',30,MUTED,'middle'),  
          line(120,2055,2220,2055,'\#AEBBC4',1.6),  
          text(120,2110,'Nota: o arquivo contém 2026, embora a nota de fonte indique série até 2025; validar antes da publicação.',27,MUTED)\]  
    return (f'\<svg xmlns="http\://www\.w3.org/2000/svg" width="2340" height="2160" viewBox="0 0 2340 2160" role="img"\>'  
            f'\<title\>Ranking estadual do IBID geral\</title\>\<desc\>Ranking das 27 unidades da federação em {year}, escala linear, barras coloridas por região e linha da média.\</desc\>'  
            f'\<rect width="100%" height="100%" fill="white"/\>{"".join(b)}\</svg\>')  
if \_\_name\_\_=='\_\_main\_\_':  
    year,data=read\_latest(); OUT.write\_text(build(year,data),encoding='utf-8'); print(OUT)

### **work/ibid\_variacao\_proporcional\_historica\_a4.py**

"""Reexporta o ranking de variação proporcional do IBID em barras horizontais.

Mantém dados, ordem, paleta, Times, escala linear, referências, textos e estrutura  
do gráfico de barras original; amplia os elementos para melhorar a leitura em A4.  
"""  
from pathlib import Path  
import pandas as pd  
from PIL import Image, ImageDraw, ImageFont

ROOT \= Path(\_\_file\_\_).resolve().parents\[1\]  
OUT \= ROOT / "outputs"  
DATA \= OUT / "ranking\_historico\_ibid.csv"  
DEST \= OUT / "ibid\_variacao\_proporcional\_historica\_a4.png"  
REGIONS \= {  
    "Norte": \["Acre", "Amapá", "Amazonas", "Pará", "Rondônia", "Roraima", "Tocantins"\],  
    "Nordeste": \["Alagoas", "Bahia", "Ceará", "Maranhão", "Paraíba", "Pernambuco", "Piauí", "Rio Grande do Norte", "Sergipe"\],  
    "Centro-Oeste": \["Distrito Federal", "Goiás", "Mato Grosso", "Mato Grosso do Sul"\],  
    "Sudeste": \["Espírito Santo", "Minas Gerais", "Rio de Janeiro", "São Paulo"\],  
    "Sul": \["Paraná", "Rio Grande do Sul", "Santa Catarina"\]  
}  
COLORS \= {"Norte": "\#9FC3DA", "Nordeste": "\#E8CB8F", "Centro-Oeste": "\#9BCAB6", "Sudeste": "\#C8A8C7", "Sul": "\#DDAA91"}  
REGION\_OF \= {state: region for region, states in REGIONS.items() for state in states}  
FONT\_FILE \= "/System/Library/Fonts/Times.ttc"  
SCALE, FONT\_BOOST \= 1.30, 1.20

def font(size, bold=False):  
    return ImageFont.truetype(FONT\_FILE, max(1, round(size \* SCALE \* FONT\_BOOST)), index=1 if bold else 0\)

def text(draw, xy, value, size, color="\#242424", anchor=None, bold=False):  
    draw.text((round(xy\[0\] \* SCALE), round(xy\[1\] \* SCALE)), str(value), font=font(size, bold), fill=color, anchor=anchor)

def fmt(value, decimals=1):  
    return f"{value:,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".") \+ "%"

def dashed(draw, x1, y1, x2, y2, color="\#666666", width=4, dash=15, gap=10):  
    x1, y1, x2, y2 \= (round(v \* SCALE) for v in (x1, y1, x2, y2))  
    width, dash, gap \= round(width \* SCALE), round(dash \* SCALE), round(gap \* SCALE)  
    x \= x1  
    while x \< x2:  
        end \= min(x \+ dash, x2)  
        draw.line((x, y1, end, y2), fill=color, width=width)  
        x \= end \+ gap

def render():  
    df \= pd.read\_csv(DATA).sort\_values("ibid\_crescimento\_acumulado\_pct", ascending=False).reset\_index(drop=True)  
    col \= "ibid\_crescimento\_acumulado\_pct"  
    mean \= float(df\[col\].mean())  
    W, H \= round(3600 \* SCALE), round(2240 \* SCALE)  
    im \= Image.new("RGB", (W, H), "white")  
    d \= ImageDraw.Draw(im)

    text(d, (180, 66), "Variação proporcional da pontuação do IBID por estado", 64, bold=True)  
    text(d, (184, 145), "Ranking das 27 unidades da federação · variação acumulada entre 2014 e 2026", 35, "\#5A5A5A")

    \# Legenda regional e média, com a paleta pastel do gráfico original.  
    positions \= \[190, 540, 1015, 1625, 2185\]  
    for (region, color), x in zip(COLORS.items(), positions):  
        x0, y0 \= round(x \* SCALE), round(224 \* SCALE)  
        d.rectangle((x0, y0 \- round(13\*SCALE), x0 \+ round(26\*SCALE), y0 \+ round(13\*SCALE)), fill=color)  
        text(d, (x \+ 40, 224), region, 29, "\#42484B", anchor="lm")  
    dashed(d, 2700, 224, 2745, 224, width=4, dash=12, gap=8)  
    text(d, (2760, 224), "Média: " \+ fmt(mean, 2), 27, "\#42484B", anchor="lm", bold=True)

    left, right, value\_x \= 850, 3140, 3460  
    row0, rowh \= 400, 61  
    plot\_bottom \= row0 \+ 27 \* rowh  
    lo, hi \= \-25, 30  
    xpos \= lambda value: left \+ (float(value) \- lo) / (hi \- lo) \* (right \- left)  
    text(d, (180, 326), "Pos.", 28, "\#5A5A5A", bold=True)  
    text(d, (275, 326), "Unidade da federação", 28, "\#5A5A5A", anchor="la", bold=True)  
    text(d, (value\_x, 326), "Crescimento", 28, "\#5A5A5A", anchor="ra", bold=True)

    for tick in range(-25, 31, 5):  
        x \= xpos(tick)  
        d.line((round(x\*SCALE), round((row0-8)\*SCALE), round(x\*SCALE), round(plot\_bottom\*SCALE)), fill="\#E0E2E3", width=round(2\*SCALE))  
        text(d, (x, plot\_bottom \+ 24), fmt(tick, 0), 25, "\#5A5A5A", anchor="mt")  
    zero, mean\_x \= xpos(0), xpos(mean)  
    d.line((round(zero\*SCALE), round((row0-8)\*SCALE), round(zero\*SCALE), round(plot\_bottom\*SCALE)), fill="\#AEB5B9", width=round(2\*SCALE))  
    dashed(d, mean\_x, row0-10, mean\_x, plot\_bottom, color="\#666666", width=4, dash=15, gap=10)

    for idx, row in df.iterrows():  
        y \= row0 \+ idx \* rowh \+ rowh / 2  
        value \= float(row\[col\]); x \= xpos(value); state \= row.estado  
        x0, x1 \= sorted((round(zero\*SCALE), round(x\*SCALE)))  
        cy, bh \= round(y\*SCALE), round(17\*SCALE)  
        d.rectangle((x0, cy-bh, x1, cy+bh), fill=COLORS\[REGION\_OF\[state\]\])  
        text(d, (180, y), f"{idx+1:02d}", 27, "\#42484B", anchor="lm", bold=True)  
        text(d, (275, y), state, 29, "\#292D30", anchor="lm")  
        text(d, (value\_x, y), fmt(value, 1), 29, "\#303538", anchor="rm", bold=True)

    \# Redraw reference lines over the bars, as in the original graph.  
    d.line((round(zero\*SCALE), round((row0-8)\*SCALE), round(zero\*SCALE), round(plot\_bottom\*SCALE)), fill="\#AEB5B9", width=round(2\*SCALE))  
    dashed(d, mean\_x, row0-10, mean\_x, plot\_bottom, color="\#666666", width=4, dash=15, gap=10)  
    text(d, ((left+right)//2, plot\_bottom+75), "Variação acumulada do IBID (%) · escala linear", 29, "\#42484B", anchor="mt")  
    d.line((round(180\*SCALE), round(2160\*SCALE), round(3420\*SCALE), round(2160\*SCALE)), fill="\#AEBBC4", width=round(2\*SCALE))  
    text(d, (180, 2190), "A linha vertical fina marca variação zero; a tracejada indica a média estadual. Série oficial completa de 2014–2026.", 24, "\#5A5A5A")  
    im.save(DEST, dpi=(300, 300), optimize=True)  
    return DEST

if \_\_name\_\_ \== "\_\_main\_\_":  
    print(render())

# **4.2 Segunda etapa: Análise da associação entre investimento e desempenho**

A associação foi estimada com os coeficientes de Pearson e Spearman. Investimentos realizados em t, no período 2011–2023, foram pareados com IBID Resultados em t+3, no período 2014–2026. A amostra completa contém 351 pares estado-ano (27 UFs × 13 anos). O gráfico mostra a dispersão, os coeficientes, tamanho da amostra e inferência com correção de Holm e erros agrupados por UF e ano. A escala logarítmica do eixo de investimento serve apenas à visualização; os coeficientes são calculados nos valores originais. A associação observada não identifica efeito causal.

## **Produto 5 — Associação entre investimento em CT\&I e IBID Resultados, t+3**

**Figura:** outputs/figuras\_selecionadas/correlacao\_lag3/dispersao\_investimento\_ibid\_resultado\_lag3\_a4.png  
**Reprodução:** analise\_correlacao\_lag3.py → analise\_correlacao\_lag3\_a4.py  
**Procedimento:** Investimento(t), 2011–2023, pareado com IBID Resultados(t+3), 2014–2026; n=351.  
![][image5]

*Figura 5\. Associação entre investimento em CT\&I e IBID Resultados, t+3. Arquivo final: outputs/figuras\_selecionadas/correlacao\_lag3/dispersao\_investimento\_ibid\_resultado\_lag3\_a4.png.*

## 

## **Códigos desta etapa**

### **work/analise\_correlacao\_lag3.py**

"""Lagged state-year correlation: CT\&I investment(t) vs IBID Resultado(t+3)."""  
from pathlib import Path  
from zipfile import ZipFile  
from xml.etree import ElementTree as ET  
import math  
import numpy as np  
import pandas as pd  
from PIL import Image, ImageDraw, ImageFont

ROOT=Path(\_\_file\_\_).resolve().parents\[1\]  
BOOK=ROOT/'outputs'/'Bando de Dados Atualizados 2026 corrigido.xlsx'  
OUT=ROOT/'outputs'/'correlacao\_lag3'  
OUT.mkdir(parents=True,exist\_ok=True)  
NS={'m':'http\://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http\://schemas.openxmlformats.org/officeDocument/2006/relationships'}

def read\_wide(sheet\_name):  
    with ZipFile(BOOK) as z:  
        wb=ET.fromstring(z.read('xl/workbook.xml'))  
        rel=ET.fromstring(z.read('xl/\_rels/workbook.xml.rels'))  
        rels={x.attrib\['Id'\]:x.attrib\['Target'\] for x in rel}  
        shared=\[\]  
        if 'xl/sharedStrings.xml' in z.namelist():  
            root=ET.fromstring(z.read('xl/sharedStrings.xml'))  
            shared=\[''.join(t.text or '' for t in si.findall('.//m:t',NS)) for si in root.findall('m:si',NS)\]  
        sheet=next(x for x in wb.findall('m:sheets/m:sheet',NS) if x.attrib\['name'\]==sheet\_name)  
        target=rels\[sheet.attrib\['{'+NS\['r'\]+'}id'\]\].lstrip('/')  
        if not target.startswith('xl/'): target='xl/'+target  
        root=ET.fromstring(z.read(target)); rows=\[\]  
        for rr in root.findall('.//m:sheetData/m:row',NS):  
            cells={}  
            for c in rr.findall('m:c',NS):  
                col=0  
                for ch in ''.join(a for a in c.attrib\['r'\] if a.isalpha()): col=col\*26+ord(ch.upper())-64  
                v=c.find('m:v',NS); value=v.text if v is not None else None  
                if c.attrib.get('t')=='s' and value is not None: value=shared\[int(value)\]  
                elif c.attrib.get('t')=='inlineStr': value=''.join(t.text or '' for t in c.findall('.//m:t',NS))  
                cells\[col-1\]=value  
            if cells: rows.append(\[cells.get(i) for i in range(max(cells)+1)\])  
    header\_i=next(i for i,row in enumerate(rows) if row and str(row\[0\]).strip()=='Ano')  
    header=\[str(v).strip() for v in rows\[header\_i\]\]; obs=\[\]  
    for row in rows\[header\_i+1:\]:  
        try: year=int(float(row\[0\]))  
        except (TypeError,ValueError): continue  
        obs.append({'ano':year,\*\*{state:(float(v) if v not in (None,'') else np.nan) for state,v in zip(header\[1:\],row\[1:\])}})  
    return pd.DataFrame(obs).sort\_values('ano').reset\_index(drop=True)

def corr(x,y):  
    x=np.asarray(x,float); y=np.asarray(y,float)  
    return float(np.corrcoef(x,y)\[0,1\])  
def rank\_average(x):  
    x=np.asarray(x,float); order=np.argsort(x,kind='mergesort'); out=np.empty(len(x),float); i=0  
    while i\<len(x):  
        j=i+1  
        while j\<len(x) and x\[order\[j\]\]==x\[order\[i\]\]: j+=1  
        out\[order\[i:j\]\]=(i+j-1)/2+1; i=j  
    return out  
def spearman(x,y): return corr(rank\_average(x),rank\_average(y))

\# Regularized incomplete beta, used to calculate the two-sided Student-t p-value.  
def beta\_cf(a,b,x):  
    qab=a+b; qap=a+1.; qam=a-1.; c=1.; d=1.-qab\*x/qap  
    if abs(d)\<1e-300: d=1e-300  
    d=1./d; h=d  
    for m in range(1,301):  
        m2=2\*m; aa=m\*(b-m)\*x/((qam+m2)\*(a+m2)); d=1.+aa\*d  
        if abs(d)\<1e-300: d=1e-300  
        c=1.+aa/c  
        if abs(c)\<1e-300: c=1e-300  
        d=1./d; h\*=d\*c  
        aa=-(a+m)\*(qab+m)\*x/((a+m2)\*(qap+m2)); d=1.+aa\*d  
        if abs(d)\<1e-300: d=1e-300  
        c=1.+aa/c  
        if abs(c)\<1e-300: c=1e-300  
        d=1./d; delta=d\*c; h\*=delta  
        if abs(delta-1.)\<3e-14: break  
    return h  
def reg\_beta(x,a,b):  
    if x\<=0: return 0\.  
    if x\>=1: return 1\.  
    bt=math.exp(math.lgamma(a+b)-math.lgamma(a)-math.lgamma(b)+a\*math.log(x)+b\*math.log1p(-x))  
    if x\<(a+1.)/(a+b+2.): return bt\*beta\_cf(a,b,x)/a  
    return 1.-bt\*beta\_cf(b,a,1.-x)/b  
def t\_pvalue(t,df):  
    if not np.isfinite(t): return 0\.  
    return reg\_beta(df/(df+t\*t),df/2.,.5)  
def corr\_pvalue(r,n):  
    if abs(r)\>=1: return 0\.  
    t=r\*math.sqrt((n-2)/(1-r\*r))  
    return t\_pvalue(t,n-2)  
def fisher\_ci(r,n):  
    z=math.atanh(max(-.999999999,min(.999999999,r))); se=1/math.sqrt(n-3)  
    return math.tanh(z-1.95996398454\*se),math.tanh(z+1.95996398454\*se)  
def holm(pvalues):  
    p=np.asarray(pvalues,float); order=np.argsort(p); out=np.empty(len(p)); running=0.  
    for rank,idx in enumerate(order):  
        running=max(running,(len(p)-rank)\*p\[idx\]); out\[idx\]=min(1.,running)  
    return out

def two\_way\_cluster\_p(x,y,state,year):  
    """CR1 two-way cluster-robust test of the slope; df=min(G\_state,G\_year)-1."""  
    x=np.asarray(x,float); y=np.asarray(y,float); n=len(x); k=2  
    design=np.column\_stack(\[np.ones(n),x\]); inv=np.linalg.inv(design.T@design)  
    resid=y-design@ (inv@(design.T@y)); score=design\*resid\[:,None\]  
    def meat(groups):  
        \_,inv\_g=np.unique(groups,return\_inverse=True); sums=np.zeros((inv\_g.max()+1,k))  
        np.add.at(sums,inv\_g,score)  
        return sums.T@sums,len(sums)  
    state=np.asarray(state); year=np.asarray(year); cell=np.array(\[f'{s}\|{t}' for s,t in zip(state,year)\])  
    m1,g1=meat(state); m2,g2=meat(year); m12,g12=meat(cell)  
    base=(n-1)/(n-k)  
    c1=g1/(g1-1)\*base; c2=g2/(g2-1)\*base; c12=g12/(g12-1)\*base  
    cov=inv@(c1\*m1+c2\*m2-c12\*m12)@inv  
    se=math.sqrt(max(0.,float(cov\[1,1\]))); df=min(g1,g2)-1  
    beta=inv@(design.T@y)  
    t=float(beta\[1\]/se) if se\>0 else float('inf')  
    return t\_pvalue(t,df),se,df

\# Read only the requested sheets and align t to t+3.  
invest=read\_wide('INVESTIMENTOS ESTADUAIS')  
result=read\_wide('IBID RESULTADO')  
states=sorted((set(invest.columns)-{'ano'}) & (set(result.columns)-{'ano'}))  
\# The series overlap is complete: t=2011..2023 and result year=2014..2026.  
inv\_long=invest\[invest.ano.between(2011,2023)\].melt(id\_vars='ano',var\_name='estado',value\_name='investimento\_t').rename(columns={'ano':'ano\_t'})  
res\_long=result\[result.ano.between(2014,2026)\].melt(id\_vars='ano',var\_name='estado',value\_name='ibid\_resultado\_t3').rename(columns={'ano':'ano\_t3'})  
res\_long\['ano\_t'\]=res\_long\['ano\_t3'\]-3  
pairs=inv\_long.merge(res\_long,on=\['estado','ano\_t'\],how='outer',validate='one\_to\_one').sort\_values(\['estado','ano\_t'\]).reset\_index(drop=True)  
pairs\['ano\_t3\_esperado'\]=pairs.ano\_t+3  
pairs\['par\_completo'\]=pairs\[\['investimento\_t','ibid\_resultado\_t3'\]\].notna().all(axis=1)  
if len(pairs)\!=351 or not pairs.par\_completo.all():  
    raise ValueError(f'Esperava 351 pares completos; obtive {int(pairs.par\_completo.sum())} em {len(pairs)} linhas.')

x=pairs.investimento\_t.to\_numpy(float); y=pairs.ibid\_resultado\_t3.to\_numpy(float)  
n=len(pairs); r=corr(x,y); rho=spearman(x,y)  
p\_r=corr\_pvalue(r,n); p\_s=corr\_pvalue(rho,n)  
p\_robust\_r,se\_r,df\_r=two\_way\_cluster\_p(x,y,pairs.estado,pairs.ano\_t)  
rx=rank\_average(x); ry=rank\_average(y)  
p\_robust\_s,se\_s,df\_s=two\_way\_cluster\_p(rx,ry,pairs.estado,pairs.ano\_t)  
ci\_r=fisher\_ci(r,n)

\# Two-way (state and year) block bootstrap percentile intervals, maintaining the panel structure.  
wide\_x=pairs.pivot(index='estado',columns='ano\_t',values='investimento\_t').loc\[states\].to\_numpy(float)  
wide\_y=pairs.pivot(index='estado',columns='ano\_t',values='ibid\_resultado\_t3').loc\[states\].to\_numpy(float)  
rng=np.random.default\_rng(20261205); B=3000; boot\_r=np.empty(B); boot\_s=np.empty(B)  
for b in range(B):  
    si=rng.integers(0,len(states),len(states)); ti=rng.integers(0,wide\_x.shape\[1\],wide\_x.shape\[1\])  
    bx=wide\_x\[np.ix\_(si,ti)\].ravel(); by=wide\_y\[np.ix\_(si,ti)\].ravel()  
    boot\_r\[b\]=corr(bx,by); boot\_s\[b\]=spearman(bx,by)  
ci\_boot\_r=np.nanquantile(boot\_r,\[.025,.975\]); ci\_boot\_s=np.nanquantile(boot\_s,\[.025,.975\])

\# Robustness: scale, extremes, state/year structure.  
log\_x=np.log10(x)  
r\_logx=corr(log\_x,y)  
q1,q3=np.quantile(x,\[.25,.75\]); fence\_hi=q3+1.5\*(q3-q1); fence\_lo=q1-1.5\*(q3-q1)  
q1y,q3y=np.quantile(y,\[.25,.75\]); fence\_hiy=q3y+1.5\*(q3y-q1y); fence\_loy=q1y-1.5\*(q3y-q1y)  
out\_x=pairs\[(pairs.investimento\_t\<fence\_lo)\|(pairs.investimento\_t\>fence\_hi)\].copy()  
out\_y=pairs\[(pairs.ibid\_resultado\_t3\<fence\_loy)\|(pairs.ibid\_resultado\_t3\>fence\_hiy)\].copy()  
max\_idx=int(np.argmax(x)); r\_wo\_max=corr(np.delete(x,max\_idx),np.delete(y,max\_idx)); rho\_wo\_max=spearman(np.delete(x,max\_idx),np.delete(y,max\_idx))  
loo=\[\]  
for st in states:  
    keep=pairs.estado.ne(st).to\_numpy()  
    loo.append((st,corr(x\[keep\],y\[keep\]),spearman(x\[keep\],y\[keep\])))  
loo\_min=min(loo,key=lambda z:z\[1\]); loo\_max=max(loo,key=lambda z:z\[1\])  
\# Demean within year, then two-way state/year demean to separate pooled from within-panel association.  
x\_year=pairs.investimento\_t-pairs.groupby('ano\_t').investimento\_t.transform('mean')  
y\_year=pairs.ibid\_resultado\_t3-pairs.groupby('ano\_t').ibid\_resultado\_t3.transform('mean')  
r\_within\_year=corr(x\_year,y\_year)  
x\_state=pairs.investimento\_t-pairs.groupby('estado').investimento\_t.transform('mean')  
y\_state=pairs.ibid\_resultado\_t3-pairs.groupby('estado').ibid\_resultado\_t3.transform('mean')  
r\_within\_state=corr(x\_state,y\_state)  
\# Balanced two-way demeaning: raw value \- state mean \- year mean \+ grand mean.  
x\_tw=x-pairs.groupby('estado').investimento\_t.transform('mean').to\_numpy()-pairs.groupby('ano\_t').investimento\_t.transform('mean').to\_numpy()+x.mean()  
y\_tw=y-pairs.groupby('estado').ibid\_resultado\_t3.transform('mean').to\_numpy()-pairs.groupby('ano\_t').ibid\_resultado\_t3.transform('mean').to\_numpy()+y.mean()  
r\_tw=corr(x\_tw,y\_tw)

\# Full-panel sensitivity: exclude every São Paulo state-year observation and recompute.  
pairs\_no\_sp=pairs\[pairs.estado.ne('São Paulo')\].copy().reset\_index(drop=True)  
x\_no\_sp=pairs\_no\_sp.investimento\_t.to\_numpy(float); y\_no\_sp=pairs\_no\_sp.ibid\_resultado\_t3.to\_numpy(float)  
n\_no\_sp=len(pairs\_no\_sp); r\_no\_sp=corr(x\_no\_sp,y\_no\_sp); rho\_no\_sp=spearman(x\_no\_sp,y\_no\_sp)  
p\_no\_sp=corr\_pvalue(r\_no\_sp,n\_no\_sp); ps\_no\_sp=corr\_pvalue(rho\_no\_sp,n\_no\_sp)  
prc\_no\_sp,ser\_no\_sp,dfc\_no\_sp=two\_way\_cluster\_p(x\_no\_sp,y\_no\_sp,pairs\_no\_sp.estado,pairs\_no\_sp.ano\_t)  
rx\_no\_sp=rank\_average(x\_no\_sp); ry\_no\_sp=rank\_average(y\_no\_sp)  
psc\_no\_sp,ses\_no\_sp,dfs\_no\_sp=two\_way\_cluster\_p(rx\_no\_sp,ry\_no\_sp,pairs\_no\_sp.estado,pairs\_no\_sp.ano\_t)  
holm\_no\_sp=holm(\[prc\_no\_sp,psc\_no\_sp\])  
states\_no\_sp=sorted(pairs\_no\_sp.estado.unique())  
wide\_x\_no\_sp=pairs\_no\_sp.pivot(index='estado',columns='ano\_t',values='investimento\_t').loc\[states\_no\_sp\].to\_numpy(float)  
wide\_y\_no\_sp=pairs\_no\_sp.pivot(index='estado',columns='ano\_t',values='ibid\_resultado\_t3').loc\[states\_no\_sp\].to\_numpy(float)  
boot\_r\_no\_sp=np.empty(B); boot\_s\_no\_sp=np.empty(B)  
for b in range(B):  
    si=rng.integers(0,len(states\_no\_sp),len(states\_no\_sp)); ti=rng.integers(0,wide\_x\_no\_sp.shape\[1\],wide\_x\_no\_sp.shape\[1\])  
    bx=wide\_x\_no\_sp\[np.ix\_(si,ti)\].ravel(); by=wide\_y\_no\_sp\[np.ix\_(si,ti)\].ravel()  
    boot\_r\_no\_sp\[b\]=corr(bx,by); boot\_s\_no\_sp\[b\]=spearman(bx,by)  
ci\_boot\_r\_no\_sp=np.nanquantile(boot\_r\_no\_sp,\[.025,.975\]); ci\_boot\_s\_no\_sp=np.nanquantile(boot\_s\_no\_sp,\[.025,.975\])

\# Main results table; p-values include usual iid reference and two-way cluster-robust inference.  
robust\_ps=holm(\[p\_robust\_r,p\_robust\_s\]); conventional\_ps=holm(\[p\_r,p\_s\])  
results=pd.DataFrame(\[  
 {'metodo':'Pearson','coeficiente':r,'p\_iid':p\_r,'p\_holm\_iid':conventional\_ps\[0\],'IC95\_iid\_inf':ci\_r\[0\],'IC95\_iid\_sup':ci\_r\[1\], 'p\_cluster\_2vias':p\_robust\_r,'p\_holm\_cluster\_2vias':robust\_ps\[0\],'erro\_padrao\_cluster':se\_r,'gl\_cluster':df\_r,'IC95\_boot\_inf':ci\_boot\_r\[0\],'IC95\_boot\_sup':ci\_boot\_r\[1\],'n':n},  
 {'metodo':'Spearman','coeficiente':rho,'p\_iid':p\_s,'p\_holm\_iid':conventional\_ps\[1\],'IC95\_iid\_inf':np.nan,'IC95\_iid\_sup':np.nan,'p\_cluster\_2vias':p\_robust\_s,'p\_holm\_cluster\_2vias':robust\_ps\[1\],'erro\_padrao\_cluster':se\_s,'gl\_cluster':df\_s,'IC95\_boot\_inf':ci\_boot\_s\[0\],'IC95\_boot\_sup':ci\_boot\_s\[1\],'n':n},  
\])  
results.to\_csv(OUT/'correlacoes\_principais.csv',index=False,float\_format='%.10g')  
pairs.to\_csv(OUT/'pares\_estado\_ano\_lag3.csv',index=False,float\_format='%.10g')  
pairs\_no\_sp.to\_csv(OUT/'pares\_estado\_ano\_lag3\_sem\_sao\_paulo.csv',index=False,float\_format='%.10g')  
out\_x.assign(variavel='investimento\_t',limite\_superior\_tukey=fence\_hi).to\_csv(OUT/'observacoes\_atipicas\_investimento.csv',index=False,float\_format='%.10g')  
out\_y.assign(variavel='ibid\_resultado\_t3',limite\_superior\_tukey=fence\_hiy).to\_csv(OUT/'observacoes\_atipicas\_ibid\_resultado.csv',index=False,float\_format='%.10g')  
robust=pd.DataFrame(\[  
 {'analise':'Pearson pooled bruto','coeficiente':r,'n':n},  
 {'analise':'Spearman pooled bruto','coeficiente':rho,'n':n},  
 {'analise':'Pearson sem todas as observações de São Paulo','coeficiente':r\_no\_sp,'n':n\_no\_sp},  
 {'analise':'Spearman sem todas as observações de São Paulo','coeficiente':rho\_no\_sp,'n':n\_no\_sp},  
 {'analise':'Pearson com log10(investimento)','coeficiente':r\_logx,'n':n},  
 {'analise':'Pearson sem maior observação de investimento','coeficiente':r\_wo\_max,'n':n-1},  
 {'analise':'Spearman sem maior observação de investimento','coeficiente':rho\_wo\_max,'n':n-1},  
 {'analise':'Pearson após centralização por ano','coeficiente':r\_within\_year,'n':n},  
 {'analise':'Pearson após centralização por UF','coeficiente':r\_within\_state,'n':n},  
 {'analise':'Pearson após efeitos aditivos de UF e ano','coeficiente':r\_tw,'n':n},  
 {'analise':'Menor Pearson ao excluir uma UF', 'coeficiente':loo\_min\[1\],'n':n-13,'UF\_excluida':loo\_min\[0\]},  
 {'analise':'Maior Pearson ao excluir uma UF', 'coeficiente':loo\_max\[1\],'n':n-13,'UF\_excluida':loo\_max\[0\]},  
\])  
robust.to\_csv(OUT/'sensibilidade\_robustez.csv',index=False,float\_format='%.10g')  
pd.DataFrame(\[  
 {'metodo':'Pearson','coeficiente':r\_no\_sp,'p\_iid':p\_no\_sp,'p\_holm\_iid':holm(\[p\_no\_sp,ps\_no\_sp\])\[0\],'p\_cluster\_2vias':prc\_no\_sp,'p\_holm\_cluster\_2vias':holm\_no\_sp\[0\],'erro\_padrao\_cluster':ser\_no\_sp,'gl\_cluster':dfc\_no\_sp,'IC95\_boot\_inf':ci\_boot\_r\_no\_sp\[0\],'IC95\_boot\_sup':ci\_boot\_r\_no\_sp\[1\],'n':n\_no\_sp},  
 {'metodo':'Spearman','coeficiente':rho\_no\_sp,'p\_iid':ps\_no\_sp,'p\_holm\_iid':holm(\[p\_no\_sp,ps\_no\_sp\])\[1\],'p\_cluster\_2vias':psc\_no\_sp,'p\_holm\_cluster\_2vias':holm\_no\_sp\[1\],'erro\_padrao\_cluster':ses\_no\_sp,'gl\_cluster':dfs\_no\_sp,'IC95\_boot\_inf':ci\_boot\_s\_no\_sp\[0\],'IC95\_boot\_sup':ci\_boot\_s\_no\_sp\[1\],'n':n\_no\_sp},  
\]).to\_csv(OUT/'correlacoes\_sem\_sao\_paulo.csv',index=False,float\_format='%.10g')

\# Descriptives and validity checks.  
desc=\[\]  
for label,v in \[('Investimento em t',x),('IBID Resultado em t+3',y)\]:  
    desc.append({'variavel':label,'n':len(v),'ausentes':int(np.isnan(v).sum()),'media':float(np.mean(v)),'mediana':float(np.median(v)),'desvio\_padrao':float(np.std(v,ddof=1)),'minimo':float(np.min(v)),'q1':float(np.quantile(v,.25)),'q3':float(np.quantile(v,.75)),'maximo':float(np.max(v))})  
pd.DataFrame(desc).to\_csv(OUT/'descritivas\_pares.csv',index=False,float\_format='%.10g')

\# Professional scatter: log x-axis makes the wide investment range legible;  
\# trend is descriptive OLS in log10(investment), separately identified from raw Pearson.  
FONT='/System/Library/Fonts/Times.ttc'  
def ft(sz,bold=False): return ImageFont.truetype(FONT,sz,index=1 if bold else 0\)  
def text(draw,xy,s,size,color='\#242424',anchor=None,bold=False,\*\*kwargs): draw.text(xy,str(s),font=ft(size,bold),fill=color,anchor=anchor,\*\*kwargs)  
def dashed(draw,x1,y1,x2,y2,color='\#555D62',width=4,dash=12,gap=7):  
    length=max(1,x2-x1); pos=0  
    while pos\<length:  
        end=min(pos+dash,length); draw.line((x1+pos,y1,x1+end,y2),fill=color,width=width); pos=end+gap  
regions={'Norte':\['Acre','Amapá','Amazonas','Pará','Rondônia','Roraima','Tocantins'\],'Nordeste':\['Alagoas','Bahia','Ceará','Maranhão','Paraíba','Pernambuco','Piauí','Rio Grande do Norte','Sergipe'\],'Centro-Oeste':\['Distrito Federal','Goiás','Mato Grosso','Mato Grosso do Sul'\],'Sudeste':\['Espírito Santo','Minas Gerais','Rio de Janeiro','São Paulo'\],'Sul':\['Paraná','Rio Grande do Sul','Santa Catarina'\]}  
cols={'Norte':'\#9FC3DA','Nordeste':'\#E8CB8F','Centro-Oeste':'\#9BCAB6','Sudeste':'\#C8A8C7','Sul':'\#DDAA91'}  
region\_of={s:r for r,ss in regions.items() for s in ss}  
W,H=3000,1900; im=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(im)  
text(d,(150,62),'Investimento em CT\&I e IBID Resultados com defasagem de três anos',52,bold=True)  
text(d,(153,126),'Associação entre investimento estadual no ano t e resultado do IBID no ano t+3 · 2011–2023 / 2014–2026 · n=351',28,'\#5A5A5A')  
L,R,T,B=260,2790,250,1440  
lx=np.log10(x); lo=float(lx.min()); hi=float(lx.max()); ymin=max(0,float(y.min())-.04); ymax=min(1,float(y.max())+.04)  
def px(v): return L+(math.log10(float(v))-lo)/(hi-lo)\*(R-L)  
def py(v): return B-(float(v)-ymin)/(ymax-ymin)\*(B-T)  
\# Grid and axes.  
for val in np.linspace(0,1,6):  
    if val\<ymin-1e-9 or val\>ymax+1e-9: continue  
    yy=py(val); d.line((L,yy,R,yy),fill='\#E1E4E5',width=2); text(d,(L-22,yy),f'{val:.1f}'.replace('.',','),23,'\#555D62',anchor='rm')  
for power in range(math.floor(lo),math.ceil(hi)+1):  
    v=10.\*\*power  
    if lo\<=power\<=hi:  
        xx=px(v); d.line((xx,T,xx,B),fill='\#ECEEEF',width=2)  
        if power\<6: label=f'{10\*\*power:,}'.replace(',','.')  
        elif power\<9: label=f'{10\*\*(power-6)} mi'  
        else: label=f'{10\*\*(power-9)} bi'  
        text(d,(xx,B+18),label,22,'\#555D62',anchor='mt')  
d.line((L,T,L,B),fill='\#879197',width=2); d.line((L,B,R,B),fill='\#879197',width=2)  
\# Semilog OLS trend line (reported separately from raw-scale Pearson).  
slope,intercept=np.polyfit(lx,y,1)  
line\_color='\#555D62'; prev=None  
\# Muted translucent points by region (alpha compositing preserves density).  
overlay=Image.new('RGBA',(W,H),(255,255,255,0)); od=ImageDraw.Draw(overlay)  
for xv,yv,st in zip(x,y,pairs.estado):  
    xx,yy=px(xv),py(yv); col=cols\[region\_of\[st\]\]  
    rgb=tuple(int(col\[i:i+2\],16) for i in (1,3,5))  
    od.ellipse((xx-8,yy-8,xx+8,yy+8),fill=(\*rgb,175),outline=(65,77,84,180),width=1)  
im=Image.alpha\_composite(im.convert('RGBA'),overlay).convert('RGB'); d=ImageDraw.Draw(im)  
\# Trend and labels are on top of markers.  
prev=None  
for val in np.linspace(lo,hi,200):  
    pred=intercept+slope\*val  
    xx=L+(val-lo)/(hi-lo)\*(R-L)  
    if ymin\<=pred\<=ymax:  
        yy=py(pred)  
        if prev: d.line((\*prev,xx,yy),fill=line\_color,width=4)  
        prev=(xx,yy)  
    else:  
        prev=None  
text(d,((L+R)//2,B+73),'Investimento em CT\&I no ano t (unidades da planilha; eixo logarítmico)',27,'\#242424',anchor='mt')  
\# Rotated y-axis title.  
label='Pontuação do IBID Resultados no ano t+3'; font=ft(27); box=font.getbbox(label); layer=Image.new('RGBA',(box\[2\]-box\[0\]+12,box\[3\]-box\[1\]+12),(255,255,255,0)); ld=ImageDraw.Draw(layer); ld.text((6-box\[0\],6-box\[1\]),label,font=font,fill='\#242424'); layer=layer.rotate(90,expand=True); im\_rgba=im.convert('RGBA'); im\_rgba.paste(layer,(int(70-layer.width/2),int((T+B)/2-layer.height/2)),layer); im=im\_rgba.convert('RGB'); d=ImageDraw.Draw(im)  
\# Region legend and trend key.  
xx=340; yy=1640  
for reg,col in cols.items():  
    d.ellipse((xx,yy-11,xx+22,yy+11),fill=col,outline='\#53616A',width=1); text(d,(xx+34,yy),reg,23,'\#454C50',anchor='lm'); xx \+= {'Norte':260,'Nordeste':330,'Centro-Oeste':400,'Sudeste':300,'Sul':180}\[reg\]  
d.line((2000,yy,2050,yy),fill='\#555D62',width=4); text(d,(2064,yy),'Tendência OLS semilog (log10 do investimento)',23,'\#454C50',anchor='lm')  
text(d,(150,1740),f'Pearson r \= {r:.3f} · Spearman ρ \= {rho:.3f} · média das UFs e anos em pares estado-ano',24,'\#42484B')  
text(d,(150,1792),'Cada ponto representa uma UF-ano. A correlação é calculada nos valores originais; a linha descritiva usa log10 do investimento para exibir a tendência em eixo logarítmico.',21,'\#5A5A5A')  
im.save(OUT/'dispersao\_investimento\_ibid\_resultado\_lag3.png',dpi=(300,300),optimize=True)

\# Put the two requested coefficients in a compact, prominent table at the plot's upper left.  
def draw\_coefficient\_table(draw,n\_value,pearson\_value,spearman\_value,p\_pearson,p\_spearman):  
    x0,y0,x1,y1=330,285,1115,555  
    draw.rounded\_rectangle((x0,y0,x1,y1),radius=12,fill='\#FFFFFF',outline='\#AEBBC4',width=2)  
    text(draw,(x0+24,y0+20),'Coeficientes de correlação',27,'\#242424',bold=True)  
    text(draw,(x1-24,y0+23),f'n \= {n\_value}',24,'\#42484B',anchor='ra',bold=True)  
    draw.line((x0+20,y0+61,x1-20,y0+61),fill='\#D9DEE1',width=2)  
    text(draw,(x0+24,y0+83),'Método',21,'\#5A5A5A',bold=True)  
    text(draw,(x0+375,y0+83),'Coeficiente',21,'\#5A5A5A',anchor='mm',bold=True)  
    text(draw,(x1-24,y0+83),'p Holm\*',21,'\#5A5A5A',anchor='ra',bold=True)  
    draw.line((x0+20,y0+106,x1-20,y0+106),fill='\#E5E8E9',width=1)  
    text(draw,(x0+24,y0+145),'Pearson (r)',24,'\#303538')  
    text(draw,(x0+375,y0+145),f'{pearson\_value:.3f}'.replace('.',','),31,'\#242424',anchor='mm',bold=True)  
    text(draw,(x1-24,y0+145),('\<0,0001' if p\_pearson\<.0001 else f'{p\_pearson:.4f}'.replace('.',',')),23,'\#303538',anchor='ra')  
    draw.line((x0+20,y0+171,x1-20,y0+171),fill='\#E5E8E9',width=1)  
    text(draw,(x0+24,y0+212),'Spearman (ρ)',24,'\#303538')  
    text(draw,(x0+375,y0+212),f'{spearman\_value:.3f}'.replace('.',','),31,'\#242424',anchor='mm',bold=True)  
    text(draw,(x1-24,y0+212),('\<0,0001' if p\_spearman\<.0001 else f'{p\_spearman:.4f}'.replace('.',',')),23,'\#303538',anchor='ra')  
    text(draw,(x0+24,y1-14),'\* p ajustado de Holm; inferência agrupada por UF e ano.',17,'\#5A5A5A',anchor='ls')

main\_path=OUT/'dispersao\_investimento\_ibid\_resultado\_lag3.png'  
main\_image=Image.open(main\_path).convert('RGB'); draw\_coefficient\_table(ImageDraw.Draw(main\_image),n,r,rho,robust\_ps\[0\],robust\_ps\[1\]); main\_image.save(main\_path,dpi=(300,300),optimize=True)

\# Same-scale panel after excluding the complete São Paulo trajectory (13 paired observations).  
W,H=3000,1900; im2=Image.new('RGB',(W,H),'white'); d2=ImageDraw.Draw(im2)  
text(d2,(150,62),'Investimento em CT\&I e IBID Resultados · sem São Paulo',52,bold=True)  
text(d2,(153,126),'Sensibilidade de influência · 26 UFs · n=338 · mesmas escalas da amostra completa',28,'\#5A5A5A')  
for val in np.linspace(0,1,6):  
    if val\<ymin-1e-9 or val\>ymax+1e-9: continue  
    yy=py(val); d2.line((L,yy,R,yy),fill='\#E1E4E5',width=2); text(d2,(L-22,yy),f'{val:.1f}'.replace('.',','),23,'\#555D62',anchor='rm')  
for power in range(math.floor(lo),math.ceil(hi)+1):  
    v=10.\*\*power  
    if lo\<=power\<=hi:  
        xx=px(v); d2.line((xx,T,xx,B),fill='\#ECEEEF',width=2)  
        if power\<6: label=f'{10\*\*power:,}'.replace(',','.')  
        elif power\<9: label=f'{10\*\*(power-6)} mi'  
        else: label=f'{10\*\*(power-9)} bi'  
        text(d2,(xx,B+18),label,22,'\#555D62',anchor='mt')  
d2.line((L,T,L,B),fill='\#879197',width=2); d2.line((L,B,R,B),fill='\#879197',width=2)  
overlay=Image.new('RGBA',(W,H),(255,255,255,0)); od=ImageDraw.Draw(overlay)  
for xv,yv,st in zip(x\_no\_sp,y\_no\_sp,pairs\_no\_sp.estado):  
    xx,yy=px(xv),py(yv); col=cols\[region\_of\[st\]\]; rgb=tuple(int(col\[i:i+2\],16) for i in (1,3,5))  
    od.ellipse((xx-8,yy-8,xx+8,yy+8),fill=(\*rgb,175),outline=(65,77,84,180),width=1)  
im2=Image.alpha\_composite(im2.convert('RGBA'),overlay).convert('RGB'); d2=ImageDraw.Draw(im2)  
slope2,intercept2=np.polyfit(np.log10(x\_no\_sp),y\_no\_sp,1); prev=None  
for val in np.linspace(lo,hi,200):  
    pred=intercept2+slope2\*val; xx=L+(val-lo)/(hi-lo)\*(R-L)  
    if ymin\<=pred\<=ymax:  
        yy=py(pred)  
        if prev: d2.line((\*prev,xx,yy),fill='\#555D62',width=4)  
        prev=(xx,yy)  
    else: prev=None  
text(d2,((L+R)//2,B+73),'Investimento em CT\&I no ano t (unidades da planilha; eixo logarítmico)',27,'\#242424',anchor='mt')  
label='Pontuação do IBID Resultados no ano t+3'; font=ft(27); box=font.getbbox(label); layer=Image.new('RGBA',(box\[2\]-box\[0\]+12,box\[3\]-box\[1\]+12),(255,255,255,0)); ld=ImageDraw.Draw(layer); ld.text((6-box\[0\],6-box\[1\]),label,font=font,fill='\#242424'); layer=layer.rotate(90,expand=True); im2\_rgba=im2.convert('RGBA'); im2\_rgba.paste(layer,(int(70-layer.width/2),int((T+B)/2-layer.height/2)),layer); im2=im2\_rgba.convert('RGB'); d2=ImageDraw.Draw(im2)  
xx=340; yy=1640  
for reg,col in cols.items():  
    d2.ellipse((xx,yy-11,xx+22,yy+11),fill=col,outline='\#53616A',width=1); text(d2,(xx+34,yy),reg,23,'\#454C50',anchor='lm'); xx \+= {'Norte':260,'Nordeste':330,'Centro-Oeste':400,'Sudeste':300,'Sul':180}\[reg\]  
d2.line((2000,yy,2050,yy),fill='\#555D62',width=4); text(d2,(2064,yy),'Tendência OLS semilog (log10 do investimento)',23,'\#454C50',anchor='lm')  
draw\_coefficient\_table(d2,n\_no\_sp,r\_no\_sp,rho\_no\_sp,holm\_no\_sp\[0\],holm\_no\_sp\[1\])  
text(d2,(150,1740),f'Pearson r \= {r\_no\_sp:.3f} · Spearman ρ \= {rho\_no\_sp:.3f} · excluídas as 13 observações de São Paulo',24,'\#42484B')  
text(d2,(150,1792),'A figura conserva os limites dos eixos da amostra completa para facilitar a comparação. A correlação usa valores originais; a tendência visual é semilog.',21,'\#5A5A5A')  
im2.save(OUT/'dispersao\_investimento\_ibid\_resultado\_lag3\_sem\_sao\_paulo.png',dpi=(300,300),optimize=True)

\# Report with the method and interpretation assembled from the computed outputs.  
def ptxt(v): return '\<0,0001' if v\<.0001 else f'{v:.4f}'.replace('.',',')  
def nf(v,d=3): return f'{v:,.{d}f}'.replace(',','X').replace('.',',').replace('X','.')  
maxrow=pairs.iloc\[max\_idx\]  
report=\[  
'\# Correlação defasada: investimento em CT\&I e IBID Resultados','',  
'\#\# Síntese dos resultados','',  
f"No conjunto pooled de 351 pares estado-ano, observou-se associação positiva forte: Pearson r={nf(r)} e Spearman ρ={nf(rho)}. Excluindo toda a trajetória de São Paulo (13 pares), os coeficientes caem para r={nf(r\_no\_sp)} e ρ={nf(rho\_no\_sp)}, mas permanecem positivos. Com erros-padrão clusterizados por UF e ano, ambos são estatisticamente diferentes de zero no conjunto completo (p Holm {ptxt(robust\_ps\[0\])} e {ptxt(robust\_ps\[1\])}). Porém, após remover efeitos aditivos persistentes de UF e choques comuns de ano, a correlação residual é r={nf(r\_tw)}. Portanto, a associação pooled descreve sobretudo diferenças entre UFs e não sustenta, por si só, que aumentos de investimento dentro da mesma UF antecedam aumentos do IBID Resultados.",'',  
'\#\# 1\. Seleção e preparação dos dados','',  
'- Fonte: abas \*\*INVESTIMENTOS ESTADUAIS\*\* e \*\*IBID RESULTADO\*\* do banco de dados; a aba IBID Geral não foi usada.',  
'- Pareamento por UF: investimento realizado em \*\*t\*\* com pontuação do IBID Resultados em \*\*t+3\*\*. Assim, 2011–2023 em investimento se alinha a 2014–2026 no IBID Resultados.',  
'- A planilha contém 27 UFs em cada um dos 13 anos; amostra balanceada de \*\*351 pares\*\*, sem valores ausentes ou duplicados. Cada UF aparece 13 vezes.',  
'- Investimento permanece na unidade numérica fornecida pela planilha, sem deflator. A escala monetária/unidade não foi inferida.',  
'', '\#\#\# Estatísticas descritivas dos pares','',  
'\| Variável \| n \| Média \| Mediana \| Desvio-padrão \| Mínimo \| Q1 \| Q3 \| Máximo \|','\|---\|---:\|---:\|---:\|---:\|---:\|---:\|---:\|---:\|'\]  
for row in desc:  
    report.append(f"\| {row\['variavel'\]} \| {row\['n'\]} \| {nf(row\['media'\])} \| {nf(row\['mediana'\])} \| {nf(row\['desvio\_padrao'\])} \| {nf(row\['minimo'\])} \| {nf(row\['q1'\])} \| {nf(row\['q3'\])} \| {nf(row\['maximo'\])} \|")  
report \+= \['', '\#\# 2\. Diagnóstico da associação','',  
'O investimento apresenta assimetria à direita e ampla variação de escala. O gráfico usa eixo logarítmico no investimento para revelar a dispersão; a linha semilog é descritiva. A comparação entre Pearson e Spearman avalia associação linear e monotônica. Observações extremas foram inspecionadas pela regra de Tukey e por análise de influência, sem exclusão da amostra principal.','',  
'\#\# 3\. Cálculo das correlações','',  
'\| Método \| Coeficiente \| p convencional \| p Holm \| IC 95% two-way bootstrap \| p com cluster em UF e ano \| p cluster Holm \|','\|---\|---:\|---:\|---:\|---:\|---:\|---:\|'\]  
for row in results.to\_dict('records'):  
    ci=f"\[{nf(row\['IC95\_boot\_inf'\])}; {nf(row\['IC95\_boot\_sup'\])}\]"  
    report.append(f"\| {row\['metodo'\]} \| {nf(row\['coeficiente'\])} \| {ptxt(row\['p\_iid'\])} \| {ptxt(row\['p\_holm\_iid'\])} \| {ci} \| {ptxt(row\['p\_cluster\_2vias'\])} \| {ptxt(row\['p\_holm\_cluster\_2vias'\])} \|")  
report \+= \['',f"A correlação de Pearson mede associação linear nos níveis observados; Spearman mede associação monotônica por postos. A correlação de Pearson entre log10(investimento) e IBID Resultados é {nf(r\_logx)} (análise de sensibilidade de escala).",'',  
'\#\# Sensibilidade: exclusão de São Paulo','',  
'A figura complementar exclui os 13 pares estado-ano de São Paulo (não apenas a observação máxima) e mantém os mesmos limites dos eixos da figura principal. A exclusão é uma análise de influência; não altera a amostra principal nem implica que todos os valores paulistas devam ser descartados.','',  
'\| Método \| Coeficiente \| p cluster Holm \| IC 95% two-way bootstrap \| n \|','\|---\|---:\|---:\|---:\|---:\|',  
f"\| Pearson \| {nf(r\_no\_sp)} \| {ptxt(holm\_no\_sp\[0\])} \| \[{nf(ci\_boot\_r\_no\_sp\[0\])}; {nf(ci\_boot\_r\_no\_sp\[1\])}\] \| {n\_no\_sp} \|",  
f"\| Spearman \| {nf(rho\_no\_sp)} \| {ptxt(holm\_no\_sp\[1\])} \| \[{nf(ci\_boot\_s\_no\_sp\[0\])}; {nf(ci\_boot\_s\_no\_sp\[1\])}\] \| {n\_no\_sp} \|",'',  
'\#\# 4\. Comparação e interpretação','',  
'Pearson (r=0,882) é maior que Spearman (ρ=0,787), mas ambos indicam associação pooled positiva. A análise de escala logarítmica para investimento também permanece positiva (r=0,783). A interpretação muda ao separar a variação dentro das UFs: a correlação após efeitos de UF e ano é próxima de zero e levemente negativa, indicando que a forte associação pooled reflete principalmente diferenças persistentes de nível entre estados.', '',  
'\#\#\# Dependência dos dados em painel','',  
'Os 351 pares não são observações independentes: cada UF se repete ao longo de 13 anos e as UFs compartilham choques de cada ano. Por isso, além dos p-valores convencionais sob independência, são apresentados erros-padrão/p-valores com agrupamento em duas dimensões (UF e ano), com graus de liberdade limitados pelo menor número de grupos (12). Os intervalos de confiança por bootstrap reamostram UFs e anos como blocos. A inferência clusterizada é a referência mais prudente para a significância; ela ainda depende das hipóteses do modelo e do número de anos.', '',  
'\#\# 5\. Validação e robustez','',  
 f"- A distribuição do investimento é assimétrica à direita; a maior observação é {maxrow.estado}, t={int(maxrow.ano\_t)}, valor {nf(maxrow.investimento\_t,1)}. A regra de Tukey sinalizou {len(out\_x)} pares extremos para investimento e {len(out\_y)} para IBID Resultados; esses casos estão listados em CSV próprio e foram mantidos na análise principal.",  
 f"- Sem o maior par de investimento, Pearson passa de {nf(r)} para {nf(r\_wo\_max)} e Spearman de {nf(rho)} para {nf(rho\_wo\_max)}. O resultado não é obtido pela retirada do outlier: a análise principal preserva as 351 observações.",  
 f"- A associação pooled após centralizar por ano é r={nf(r\_within\_year)}; após centralizar por UF, r={nf(r\_within\_state)}; após retirar efeitos aditivos de UF e ano (two-way demeaning), r={nf(r\_tw)}. Essas análises descrevem relações diferentes da correlação pooled e ajudam a avaliar tendências temporais comuns e características persistentes das UFs.",  
 f"- Na análise leave-one-UF-out, Pearson varia de {nf(loo\_min\[1\])} (sem {loo\_min\[0\]}) a {nf(loo\_max\[1\])} (sem {loo\_max\[0\]}).",'',  
'\#\#\# Gráfico e escala','',  
'A dispersão usa cores por região. O eixo do investimento é logarítmico para tornar visível a ampla faixa dos valores. A linha mostrada é uma tendência OLS de IBID Resultados sobre log10(investimento), apropriada à escala visual semilog; os coeficientes de Pearson e Spearman, entretanto, foram calculados com os valores originais de investimento e IBID Resultados.', '',  
'\#\# Limitações','',  
'A correlação identifica associação, não causalidade. O intervalo de três anos é um alinhamento temporal escolhido pelo desenho da pesquisa; a correlação por si só não demonstra que o investimento produziu a pontuação posterior. Os investimentos são nominais e a planilha não informa deflator; por isso, mudanças de preços ao longo do tempo não foram removidas. A amostra é um painel balanceado de 27 UFs por 13 anos e não deve ser descrita como 351 UFs independentes.',''\]  
(OUT/'relatorio\_correlacao\_lag3.md').write\_text('\\n'.join(report),encoding='utf-8')

print('n=',n,'Pearson=',r,'p=',p\_r,'p cluster=',p\_robust\_r,'Spearman=',rho,'p=',p\_s,'p cluster=',p\_robust\_s)  
print('bootstrap CI Pearson',ci\_boot\_r,'Spearman',ci\_boot\_s)  
print('raw descriptives',desc)  
print('Tukey outliers X',len(out\_x),'Y',len(out\_y),'largest',maxrow.estado,int(maxrow.ano\_t),float(maxrow.investimento\_t))  
print('sensitivity',robust.to\_dict('records'))  
print('Wrote',OUT)

### **work/analise\_correlacao\_lag3\_a4.py**

"""Exporta o gráfico de correlação t+3 em formato ampliado para A4.

Usa os pares e coeficientes já calculados na análise original. Mantém amostra,  
valores, escalas, tendência, cores, conteúdo e tipografia; ajusta dimensões,  
fontes, marcadores, linhas e espaçamentos para leitura em tamanho de artigo.  
"""  
from pathlib import Path  
import math  
import numpy as np  
import pandas as pd  
from PIL import Image, ImageDraw, ImageFont

ROOT=Path(\_\_file\_\_).resolve().parents\[1\]  
DATA=ROOT/'outputs'/'correlacao\_lag3'  
PAIRS=DATA/'pares\_estado\_ano\_lag3.csv'  
CORRS=DATA/'correlacoes\_principais.csv'  
DEST=DATA/'dispersao\_investimento\_ibid\_resultado\_lag3\_a4.png'  
FONT='/System/Library/Fonts/Times.ttc'  
REGIONS={'Norte':\['Acre','Amapá','Amazonas','Pará','Rondônia','Roraima','Tocantins'\],  
         'Nordeste':\['Alagoas','Bahia','Ceará','Maranhão','Paraíba','Pernambuco','Piauí','Rio Grande do Norte','Sergipe'\],  
         'Centro-Oeste':\['Distrito Federal','Goiás','Mato Grosso','Mato Grosso do Sul'\],  
         'Sudeste':\['Espírito Santo','Minas Gerais','Rio de Janeiro','São Paulo'\],  
         'Sul':\['Paraná','Rio Grande do Sul','Santa Catarina'\]}  
COLORS={'Norte':'\#9FC3DA','Nordeste':'\#E8CB8F','Centro-Oeste':'\#9BCAB6','Sudeste':'\#C8A8C7','Sul':'\#DDAA91'}  
REGION\_OF={state:region for region,states in REGIONS.items() for state in states}

def font(size,bold=False): return ImageFont.truetype(FONT,size,index=1 if bold else 0\)  
def text(draw,xy,s,size,color='\#242424',anchor=None,bold=False):  
    draw.text(xy,str(s),font=font(size,bold),fill=color,anchor=anchor)  
def dashed(draw,x1,y1,x2,y2,color='\#555D62',width=6,dash=18,gap=11):  
    length=max(1,x2-x1); pos=0  
    while pos\<length:  
        end=min(pos+dash,length); draw.line((x1+pos,y1,x1+end,y2),fill=color,width=width); pos=end+gap  
def fmt\_num(v,d=3): return f'{v:.{d}f}'.replace('.',',')  
def fmt\_p(v): return '\<0,0001' if v\<.0001 else f'{v:.4f}'.replace('.',',')

def draw\_coefficient\_table(d,n,r,rho,p\_r,p\_rho):  
    x0,y0,x1,y1=420,400,1520,850  
    d.rounded\_rectangle((x0,y0,x1,y1),radius=18,fill='\#FFFFFF',outline='\#AEBBC4',width=3)  
    text(d,(x0+34,y0+30),'Coeficientes de correlação',46,'\#242424',bold=True)  
    text(d,(x1-34,y0+34),f'n \= {n}',40,'\#42484B',anchor='ra',bold=True)  
    d.line((x0+28,y0+85,x1-28,y0+85),fill='\#D9DEE1',width=3)  
    text(d,(x0+34,y0+120),'Método',36,'\#5A5A5A',bold=True)  
    text(d,(x0+540,y0+120),'Coeficiente',36,'\#5A5A5A',anchor='mm',bold=True)  
    text(d,(x1-34,y0+120),'p Holm\*',36,'\#5A5A5A',anchor='ra',bold=True)  
    d.line((x0+28,y0+150,x1-28,y0+150),fill='\#E5E8E9',width=2)  
    text(d,(x0+34,y0+215),'Pearson (r)',40,'\#303538')  
    text(d,(x0+540,y0+215),fmt\_num(r),64,'\#242424',anchor='mm',bold=True)  
    text(d,(x1-34,y0+215),fmt\_p(p\_r),38,'\#303538',anchor='ra')  
    d.line((x0+28,y0+250,x1-28,y0+250),fill='\#E5E8E9',width=2)  
    text(d,(x0+34,y0+315),'Spearman (ρ)',40,'\#303538')  
    text(d,(x0+540,y0+315),fmt\_num(rho),64,'\#242424',anchor='mm',bold=True)  
    text(d,(x1-34,y0+315),fmt\_p(p\_rho),38,'\#303538',anchor='ra')  
    text(d,(x0+34,y1-22),'\* p ajustado de Holm; inferência agrupada por UF e ano.',25,'\#5A5A5A',anchor='ls')

def render():  
    pairs=pd.read\_csv(PAIRS)  
    corr=pd.read\_csv(CORRS).set\_index('metodo')  
    x=pairs\['investimento\_t'\].to\_numpy(float)  
    y=pairs\['ibid\_resultado\_t3'\].to\_numpy(float)  
    states=pairs\['estado'\].astype(str).to\_numpy()  
    n=len(pairs)  
    r=float(corr.loc\['Pearson','coeficiente'\]); rho=float(corr.loc\['Spearman','coeficiente'\])  
    p\_r=float(corr.loc\['Pearson','p\_holm\_cluster\_2vias'\]); p\_rho=float(corr.loc\['Spearman','p\_holm\_cluster\_2vias'\])

    W,H=4200,2900  
    im=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(im)  
    text(d,(150,88),'Investimento em CT\&I e IBID Resultados com defasagem de três anos',82,bold=True)  
    text(d,(153,170),'Associação entre investimento estadual no ano t e resultado do IBID no ano t+3 · 2011–2023 / 2014–2026 · n=351',42,'\#5A5A5A')

    \# Mesmos limites observados no gráfico original; x continua logarítmico.  
    L,R,T,B=365,4035,360,2170  
    lx=np.log10(x); lo=float(lx.min()); hi=float(lx.max())  
    ymin=max(0,float(y.min())-.04); ymax=min(1,float(y.max())+.04)  
    def px(v): return L+(math.log10(float(v))-lo)/(hi-lo)\*(R-L)  
    def py(v): return B-(float(v)-ymin)/(ymax-ymin)\*(B-T)

    for val in np.linspace(0,1,6):  
        if val\<ymin-1e-9 or val\>ymax+1e-9: continue  
        yy=py(val); d.line((L,yy,R,yy),fill='\#E1E4E5',width=3)  
        text(d,(L-32,yy),f'{val:.1f}'.replace('.',','),40,'\#555D62',anchor='rm')  
    for power in range(math.floor(lo),math.ceil(hi)+1):  
        if lo\<=power\<=hi:  
            value=10.\*\*power; xx=px(value); d.line((xx,T,xx,B),fill='\#ECEEEF',width=3)  
            if power\<6: label=f'{10\*\*power:,}'.replace(',','.')  
            elif power\<9: label=f'{10\*\*(power-6)} mi'  
            else: label=f'{10\*\*(power-9)} bi'  
            text(d,(xx,B+30),label,38,'\#555D62',anchor='mt')  
    d.line((L,T,L,B),fill='\#879197',width=3); d.line((L,B,R,B),fill='\#879197',width=3)

    \# Tendência descritiva OLS em log10(investimento), igual ao gráfico original.  
    slope,intercept=np.polyfit(lx,y,1)  
    overlay=Image.new('RGBA',(W,H),(255,255,255,0)); od=ImageDraw.Draw(overlay)  
    for xv,yv,state in zip(x,y,states):  
        xx,yy=px(xv),py(yv); col=COLORS\[REGION\_OF\[state\]\]  
        rgb=tuple(int(col\[i:i+2\],16) for i in (1,3,5))  
        od.ellipse((xx-12,yy-12,xx+12,yy+12),fill=(\*rgb,175),outline=(65,77,84,180),width=2)  
    im=Image.alpha\_composite(im.convert('RGBA'),overlay).convert('RGB'); d=ImageDraw.Draw(im)  
    prev=None  
    for val in np.linspace(lo,hi,300):  
        pred=intercept+slope\*val; xx=L+(val-lo)/(hi-lo)\*(R-L)  
        if ymin\<=pred\<=ymax:  
            yy=py(pred)  
            if prev: d.line((\*prev,xx,yy),fill='\#555D62',width=6)  
            prev=(xx,yy)  
        else: prev=None

    text(d,((L+R)//2,B+106),'Investimento em CT\&I no ano t (unidades da planilha; eixo logarítmico)',40,'\#242424',anchor='mt')  
    label='Pontuação do IBID Resultados no ano t+3'; f=font(46); box=f.getbbox(label)  
    layer=Image.new('RGBA',(box\[2\]-box\[0\]+18,box\[3\]-box\[1\]+18),(255,255,255,0)); ld=ImageDraw.Draw(layer)  
    ld.text((9-box\[0\],9-box\[1\]),label,font=f,fill='\#242424'); layer=layer.rotate(90,expand=True)  
    im\_rgba=im.convert('RGBA'); im\_rgba.paste(layer,(int(88-layer.width/2),int((T+B)/2-layer.height/2)),layer)  
    im=im\_rgba.convert('RGB'); d=ImageDraw.Draw(im)

    \# Tabela mantém os coeficientes da análise e seu p ajustado de Holm.  
    draw\_coefficient\_table(d,n,r,rho,p\_r,p\_rho)

    \# Legenda por região e chave da tendência, com as mesmas cores e textos.  
    xx=450; yy=2380  
    for region,color in COLORS.items():  
        d.ellipse((xx,yy-22,xx+44,yy+22),fill=color,outline='\#53616A',width=2)  
        text(d,(xx+62,yy),region,60,'\#454C50',anchor='lm')  
        xx \+= {'Norte':400,'Nordeste':520,'Centro-Oeste':480,'Sudeste':400,'Sul':280}\[region\]  
    d.line((2800,yy,2875,yy),fill='\#555D62',width=7)  
    text(d,(2900,yy),'Tendência OLS semilog (log10 do investimento)',60,'\#454C50',anchor='lm')  
    text(d,(150,2555),f'Pearson r \= {r:.3f} · Spearman ρ \= {rho:.3f} · média das UFs e anos em pares estado-ano',40,'\#42484B')  
    text(d,(150,2630),'Cada ponto representa uma UF-ano. A correlação é calculada nos valores originais; a linha descritiva usa log10 do investimento para exibir a tendência em eixo logarítmico.',36,'\#5A5A5A')

    \# Upscale final em alta resolução sem substituir o arquivo original.  
    hi=im.resize((5460,3770),Image.Resampling.LANCZOS)  
    hi.save(DEST,dpi=(300,300),optimize=True)  
    return DEST

if \_\_name\_\_=='\_\_main\_\_': print(render())

# **4.3 Terceira etapa: Seleção de estados com perfis distintos de associação**

Para cada UF, foram estimados Pearson e Spearman com os 13 pares anuais. Esses dois coeficientes foram padronizados por Z-score, e os estados foram agrupados por distância euclidiana e método de Ward, com k=4. A figura final apresenta as UFs, os coeficientes brutos e perfis médios dos quatro clusters; a formação dos grupos ocorreu no espaço padronizado. Os grupos oferecem uma tipologia exploratória: os clusters 1 e 2 apresentam médias negativas, enquanto os clusters 3 e 4 apresentam médias positivas. Como exemplos de perfis opostos, Bahia e Rio de Janeiro estão no cluster 1; Paraíba, Paraná e Santa Catarina estão no cluster 4\. Esta etapa computacional identifica perfis de associação; a escolha final de dois casos e a análise documental qualitativa comparativa devem ser registradas em uma etapa posterior, se realizadas.

## **Produto 6: Agrupamentos estaduais por coeficientes de correlação, t+3, k=4**

**Figura:** outputs/figuras\_selecionadas/clusters\_correlacao\_uf\_lag3/clusters\_correlacao\_scatter\_a4.png  
**Reprodução:** cluster\_correlacoes\_por\_estado\_lag3.py → cluster\_correlacoes\_por\_estado\_lag3\_a4.py  
**Procedimento:** 27 UFs; Pearson e Spearman por UF; Z-score, distância euclidiana, Ward, k=4.

![][image6]

*Figura 6\. Agrupamentos estaduais por coeficientes de correlação, t+3, k=4. Arquivo final: outputs/figuras\_selecionadas/clusters\_correlacao\_uf\_lag3/clusters\_correlacao\_scatter\_a4.png.*

## 

## **Códigos desta etapa**

### **work/cluster\_correlacoes\_por\_estado\_lag3.py**

"""Ward k=4 clustering of state-wise lagged correlation coefficients."""  
from pathlib import Path  
import math  
import numpy as np  
import pandas as pd  
from PIL import Image, ImageDraw, ImageFont

ROOT=Path(\_\_file\_\_).resolve().parents\[1\]  
IN=ROOT/'outputs'/'correlacao\_lag3'/'pares\_estado\_ano\_lag3.csv'  
OUT=ROOT/'outputs'/'clusters\_correlacao\_uf\_lag3'  
OUT.mkdir(parents=True,exist\_ok=True)  
FONT='/System/Library/Fonts/Times.ttc'

def font(sz,bold=False): return ImageFont.truetype(FONT,sz,index=1 if bold else 0\)  
def txt(d,xy,s,sz,color='\#242424',anchor=None,bold=False): d.text(xy,str(s),font=font(sz,bold),fill=color,anchor=anchor)  
def fmt(v,n=3): return f'{v:,.{n}f}'.replace(',','X').replace('.',',').replace('X','.')  
REGIONS={'Norte':\['Acre','Amapá','Amazonas','Pará','Rondônia','Roraima','Tocantins'\],'Nordeste':\['Alagoas','Bahia','Ceará','Maranhão','Paraíba','Pernambuco','Piauí','Rio Grande do Norte','Sergipe'\],'Centro-Oeste':\['Distrito Federal','Goiás','Mato Grosso','Mato Grosso do Sul'\],'Sudeste':\['Espírito Santo','Minas Gerais','Rio de Janeiro','São Paulo'\],'Sul':\['Paraná','Rio Grande do Sul','Santa Catarina'\]}  
REGION={s:r for r,ss in REGIONS.items() for s in ss}  
REGION\_COL={'Norte':'\#9FC3DA','Nordeste':'\#E8CB8F','Centro-Oeste':'\#9BCAB6','Sudeste':'\#C8A8C7','Sul':'\#DDAA91'}  
CLUSTER\_COL=\['\#9FC3DA','\#9BCAB6','\#E8CB8F','\#C8A8C7'\]  
UF={'Acre':'AC','Alagoas':'AL','Amapá':'AP','Amazonas':'AM','Bahia':'BA','Ceará':'CE','Distrito Federal':'DF','Espírito Santo':'ES','Goiás':'GO','Maranhão':'MA','Mato Grosso':'MT','Mato Grosso do Sul':'MS','Minas Gerais':'MG','Pará':'PA','Paraíba':'PB','Paraná':'PR','Pernambuco':'PE','Piauí':'PI','Rio de Janeiro':'RJ','Rio Grande do Norte':'RN','Rio Grande do Sul':'RS','Rondônia':'RO','Roraima':'RR','Santa Catarina':'SC','São Paulo':'SP','Sergipe':'SE','Tocantins':'TO'}

def ranks(x): return pd.Series(x).rank(method='average').to\_numpy(float)  
def corr(x,y):  
    x=np.asarray(x,float); y=np.asarray(y,float)  
    if np.std(x)==0 or np.std(y)==0:return np.nan  
    return float(np.corrcoef(x,y)\[0,1\])  
def state\_coefficients(data):  
    rows=\[\]  
    for state,g in data.groupby('estado'):  
        g=g.sort\_values('ano\_t'); x=g.investimento\_t.to\_numpy(float); y=g.ibid\_resultado\_t3.to\_numpy(float)  
        rows.append({'estado':state,'n':len(g),'pearson\_r':corr(x,y),'spearman\_rho':corr(ranks(x),ranks(y)),  
                     'investimento\_medio\_2011\_2023':float(x.mean()),'ibid\_resultado\_medio\_2014\_2026':float(y.mean())})  
    return pd.DataFrame(rows).set\_index('estado').sort\_index()

def ward(X):  
    X=np.asarray(X,float); n=len(X); members={i:\[i\] for i in range(n)}; means={i:X\[i\].copy() for i in range(n)}; sizes={i:1 for i in range(n)}; merges=\[\]  
    for step in range(n-1):  
        active=list(members); best=None; bestcost=float('inf')  
        for ai,a in enumerate(active):  
            for b in active\[ai+1:\]:  
                cost=sizes\[a\]\*sizes\[b\]/(sizes\[a\]+sizes\[b\])\*float(((means\[a\]-means\[b\])\*\*2).sum())  
                if cost\<bestcost:best=(a,b);bestcost=cost  
        a,b=best; node=n+step; size=sizes\[a\]+sizes\[b\]; mean=(sizes\[a\]\*means\[a\]+sizes\[b\]\*means\[b\])/size  
        merges.append((a,b,math.sqrt(2\*bestcost),size)); members\[node\]=members.pop(a)+members.pop(b); means\[node\]=mean;sizes\[node\]=size  
        del means\[a\],means\[b\],sizes\[a\],sizes\[b\]  
    return merges

def cut(merges,n,k):  
    gs={i:\[i\] for i in range(n)}  
    for step,(a,b,h,size) in enumerate(merges\[:n-k\]):gs\[n+step\]=gs.pop(a)+gs.pop(b)  
    return gs

def label\_groups(groups,n,order\_values):  
    ordered=sorted(groups.values(),key=lambda ids:float(np.mean(\[order\_values\[i\] for i in ids\])))  
    labels=np.zeros(n,dtype=int)  
    for j,ids in enumerate(ordered):labels\[ids\]=j+1  
    return labels

def silhouette(X,lab):  
    D=np.sqrt(((X\[:,None,:\]-X\[None,:,:\])\*\*2).sum(axis=2)); vals=\[\]  
    for i in range(len(X)):  
        own=np.where(lab==lab\[i\])\[0\];own=own\[own\!=i\];a=float(D\[i,own\].mean()) if len(own) else 0  
        b=min(float(D\[i,lab==g\].mean()) for g in set(lab) if g\!=lab\[i\]);vals.append((b-a)/max(a,b) if max(a,b)\>0 else 0\)  
    return float(np.mean(vals))  
def ari(a,b):  
    a=np.asarray(a);b=np.asarray(b);choose=lambda x:x\*(x-1)/2  
    tab=np.array(\[\[np.sum((a==x)&(b==y)) for y in sorted(set(b))\] for x in sorted(set(a))\])  
    ij=sum(choose(x) for x in tab.ravel()); aa=sum(choose(x) for x in tab.sum(1));bb=sum(choose(x) for x in tab.sum(0));N=choose(len(a));exp=aa\*bb/N if N else 0;mx=(aa+bb)/2  
    return float((ij-exp)/(mx-exp)) if mx\!=exp else 1.0  
def pseudo\_f(y,lab):  
    y=np.asarray(y,float); overall=y.mean(); groups=sorted(set(lab)); ssb=sum(np.sum(lab==g)\*(y\[lab==g\].mean()-overall)\*\*2 for g in groups);ssw=sum(((y\[lab==g\]-y\[lab==g\].mean())\*\*2).sum() for g in groups)  
    return (ssb/(len(groups)-1))/(ssw/(len(y)-len(groups))) if ssw\>0 else float('inf')  
def perm\_test(y,lab,seed):  
    observed=pseudo\_f(y,lab);rng=np.random.default\_rng(seed);exceed=0;B=9999  
    for \_ in range(B):exceed+=pseudo\_f(y,rng.permutation(lab))\>=observed  
    return observed,(exceed+1)/(B+1)  
def holm(ps):  
    order=np.argsort(ps);out=np.empty(len(ps));running=0  
    for rank,i in enumerate(order):running=max(running,(len(ps)-rank)\*ps\[i\]);out\[i\]=min(1,running)  
    return out

def state\_data():  
    d=pd.read\_csv(IN)  
    if len(d)\!=351 or d\['par\_completo'\].astype(str).str.lower().eq('false').any():raise ValueError('Expected 351 complete lagged pairs.')  
    return d

data=state\_data(); df=state\_coefficients(data)  
if len(df)\!=27 or df.n.nunique()\!=1 or int(df.n.iloc\[0\])\!=13: raise ValueError('Expect 27 states with 13 observations each.')  
\# Outliers inspected by Tukey fences on the two coefficient features. No observations are deleted.  
features=\['pearson\_r','spearman\_rho'\]; fences={};outliers=\[\]  
for col in features:  
    q1,q3=df\[col\].quantile(\[.25,.75\]);iqr=q3-q1;lo=float(q1-1.5\*iqr);hi=float(q3+1.5\*iqr);fences\[col\]=(lo,hi)  
    for st,v in df\[col\].items():  
        if v\<lo or v\>hi:outliers.append({'estado':st,'variavel':col,'valor':v,'limite\_inferior':lo,'limite\_superior':hi})  
\# No Tukey outliers in these 27 state-level coefficient estimates; standardize raw values.  
z=(df\[features\]-df\[features\].mean())/df\[features\].std(ddof=0)  
X=z.to\_numpy();merges=ward(X);k=4  
lab=label\_groups(cut(merges,len(df),k),len(df),z.pearson\_r.to\_numpy())  
df\['cluster'\]=lab;df\['regiao'\]=\[REGION\[s\] for s in df.index\];df\['rank\_pearson'\]=df.pearson\_r.rank(ascending=False,method='min').astype(int);df\['rank\_spearman'\]=df.spearman\_rho.rank(ascending=False,method='min').astype(int)  
z.to\_csv(OUT/'zscore\_coeficientes\_correlacao.csv',float\_format='%.10g')  
df.to\_csv(OUT/'membros\_cluster\_correlacao.csv',float\_format='%.10g')  
pd.DataFrame(outliers,columns=\['estado','variavel','valor','limite\_inferior','limite\_superior'\]).to\_csv(OUT/'outliers\_coeficientes.csv',index=False,float\_format='%.10g')  
pd.DataFrame(merges,columns=\['cluster\_a','cluster\_b','altura\_ward','n\_elementos'\]).to\_csv(OUT/'dendrograma\_ward\_correlacoes.csv',index=False,float\_format='%.10g')  
dist=np.sqrt(((X\[:,None,:\]-X\[None,:,:\])\*\*2).sum(axis=2));pd.DataFrame(dist,index=df.index,columns=df.index).to\_csv(OUT/'distancias\_euclidianas\_z.csv',float\_format='%.10g')  
\# Diagnostic candidate cuts, while retaining user-specified k=4.  
crit=\[\]  
for kk in range(2,7):  
    labels=label\_groups(cut(merges,len(df),kk),len(df),z.pearson\_r.to\_numpy())  
    crit.append({'k':kk,'silhueta\_media':silhouette(X,labels),'menor\_cluster\_n':min(np.bincount(labels)\[1:\]),'salto\_dendrograma\_no\_corte':merges\[len(df)-kk\]\[2\]-merges\[len(df)-kk-1\]\[2\] if kk\>=2 else np.nan,'solucao\_solicitada':kk==4})  
pd.DataFrame(crit).to\_csv(OUT/'diagnostico\_k.csv',index=False,float\_format='%.10g')  
\# Cluster profiles: coefficient levels and descriptive external variables.  
profiles=\[\]  
for c in range(1,5):  
    g=df\[df.cluster==c\]  
    profiles.append({'cluster':c,'n\_ufs':len(g),'estados':', '.join(g.index),'pearson\_medio':g.pearson\_r.mean(),'pearson\_mediano':g.pearson\_r.median(),'spearman\_medio':g.spearman\_rho.mean(),'spearman\_mediano':g.spearman\_rho.median(),'ibid\_medio\_2014\_26':g.ibid\_resultado\_medio\_2014\_2026.mean(),'investimento\_medio\_2011\_23':g.investimento\_medio\_2011\_2023.mean()})  
profiles=pd.DataFrame(profiles);profiles.to\_csv(OUT/'perfis\_clusters.csv',index=False,float\_format='%.10g')  
\# Validation via label permutation: group membership vs two unclustered descriptive benchmarks.  
valid=\[\]  
for j,(col,label) in enumerate(\[('ibid\_resultado\_medio\_2014\_2026','Média IBID Resultados 2014–2026'),('investimento\_medio\_2011\_2023','Investimento médio 2011–2023')\]):  
    f,p=perm\_test(df\[col\].to\_numpy(),lab,812+j);valid.append({'indicador\_externo':label,'pseudo\_F':f,'p\_permutacao':p})  
ps=holm(\[v\['p\_permutacao'\] for v in valid\])  
for v,p in zip(valid,ps):v\['p\_holm'\]=p  
pd.DataFrame(valid).to\_csv(OUT/'validacao\_externa.csv',index=False,float\_format='%.10g')  
\# Sensitivity: drop each calendar year across all UFs, re-estimate coefficients, and refit Ward k=4.  
loo=\[\]  
for year in sorted(data.ano\_t.unique()):  
    dd=data\[data.ano\_t\!=year\]; fdf=state\_coefficients(dd).loc\[df.index\]; fz=(fdf\[features\]-fdf\[features\].mean())/fdf\[features\].std(ddof=0); fm=ward(fz.to\_numpy()); fl=label\_groups(cut(fm,27,4),27,fz.pearson\_r.to\_numpy())  
    loo.append({'ano\_removido':int(year),'ARI\_vs\_principal':ari(lab,fl),'pearson\_min':fdf.pearson\_r.min(),'pearson\_max':fdf.pearson\_r.max(),'spearman\_min':fdf.spearman\_rho.min(),'spearman\_max':fdf.spearman\_rho.max(),'clusters\_n':\[int(np.sum(fl==c)) for c in range(1,5)\]})  
loo=pd.DataFrame(loo);loo.to\_csv(OUT/'robustez\_exclusao\_ano.csv',index=False,float\_format='%.10g')

\# Table image, all states sorted by Pearson correlation.  
rows=df.sort\_values(\['pearson\_r','estado'\]).reset\_index()  
W,H=2700,1800;im=Image.new('RGB',(W,H),'white');d=ImageDraw.Draw(im)  
txt(d,(100,65),'Clusters de correlação por unidade da federação',52,bold=True)  
txt(d,(104,126),'CT\&I e IBID Resultados com defasagem t+3 · 2011–2023 / 2014–2026 · 13 pares por UF · Ward · k=4',27,'\#5A5A5A')  
\# Legend for clusters.  
x=120;y=190  
for c in range(1,5):  
    d.rectangle((x,y-10,x+24,y+10),fill=CLUSTER\_COL\[c-1\]);txt(d,(x+34,y),f'Cluster {c}',23,'\#454C50',anchor='lm');x+=290  
hdr=260;row0=330;rh=48  
cols=\[(125,'Rank','lm'),(410,'UF','lm'),(870,'Pearson r','mm'),(1260,'Spearman ρ','mm'),(1580,'Cluster','mm'),(1920,'Região','mm'),(2410,'n','mm')\]  
d.rectangle((85,hdr,2615,hdr+65),fill='\#EEF1F2')  
for x,l,a in cols:txt(d,(x,hdr+33),l,23,'\#363D41',anchor=a,bold=True)  
for i,r in rows.iterrows():  
    yy=hdr+65+i\*rh;yc=yy+rh/2  
    if i%2:d.rectangle((85,yy,2615,yy+rh),fill='\#FAFBFB')  
    d.line((85,yy+rh,2615,yy+rh),fill='\#E4E7E8',width=1)  
    txt(d,(125,yc),f'{i+1:02d}',23,'\#555D62',anchor='lm',bold=True)  
    txt(d,(410,yc),UF\[r.estado\]+' · '+r.estado,23,'\#242424',anchor='lm')  
    txt(d,(870,yc),fmt(r.pearson\_r),25,'\#242424',anchor='mm',bold=True)  
    txt(d,(1260,yc),fmt(r.spearman\_rho),25,'\#242424',anchor='mm',bold=True)  
    txt(d,(1580,yc),f'Cluster {int(r.cluster)}',22,'\#242424',anchor='mm')  
    d.rectangle((1695,yc-9,1713,yc+9),fill=REGION\_COL\[r.regiao\])  
    txt(d,(1920,yc),r.regiao,22,'\#555D62',anchor='mm')  
    txt(d,(2410,yc),int(r.n),22,'\#555D62',anchor='mm')  
end=hdr+65+len(rows)\*rh;d.line((85,end,2615,end),fill='\#AEBBC4',width=2)  
txt(d,(100,end+35),'Coeficientes calculados separadamente para cada UF a partir dos valores anuais originais; sem remoção de estados.',21,'\#555D62')  
txt(d,(100,end+70),'Cada correlação tem n=13 anos. Coeficientes são estimativas descritivas e podem ser instáveis em séries curtas.',21,'\#555D62')  
im.save(OUT/'tabela\_clusters\_correlacao.png',dpi=(300,300),optimize=True)

\# Scatter plot with all 27 state acronyms; axis \= two clustering features.  
W,H=3000,1900;im=Image.new('RGB',(W,H),'white');d=ImageDraw.Draw(im)  
txt(d,(145,65),'Agrupamentos estaduais por correlação',55,bold=True)  
txt(d,(150,128),'Pearson e Spearman por UF · defasagem t+3 · 2011–2023 / 2014–2026 · Z-score · Ward · distância euclidiana · k=4',27,'\#5A5A5A')  
L,R,T,B=260,1840,300,1435  
xmin,xmax=-.78,.95;ymin,ymax=-.70,.95  
def xp(v):return L+(v-xmin)/(xmax-xmin)\*(R-L)  
def yp(v):return B-(v-ymin)/(ymax-ymin)\*(B-T)  
for t in np.arange(-.6,1.0,.2):  
    if xmin\<=t\<=xmax:  
        xx=xp(t);yy=yp(t);d.line((xx,T,xx,B),fill='\#E3E7E8',width=1);d.line((L,yy,R,yy),fill='\#E3E7E8',width=1)  
        txt(d,(xx,B+18),fmt(t,1),20,'\#596167',anchor='mt');txt(d,(L-18,yy),fmt(t,1),20,'\#596167',anchor='rm')  
d.line((L,T,L,B),fill='\#879197',width=2);d.line((L,B,R,B),fill='\#879197',width=2)  
\# place each acronym using simple iterative candidate score to avoid overlaps  
points=\[\]  
for st,r in df.iterrows():  
    xx,yy=xp(r.pearson\_r),yp(r.spearman\_rho);cc=CLUSTER\_COL\[int(r.cluster)-1\]  
    d.ellipse((xx-12,yy-12,xx+12,yy+12),fill=cc,outline='\#4F5B61',width=2);points.append((xx,yy,st))  
placed=\[\]  
for xx,yy,st in points:  
    labtxt=UF\[st\];f=font(25,True);bb=d.textbbox((0,0),labtxt,font=f,stroke\_width=3);tw=bb\[2\]-bb\[0\];th=bb\[3\]-bb\[1\]  
    cands=\[(xx+14,yy-th-7),(xx-tw-14,yy-th-7),(xx+14,yy+7),(xx-tw-14,yy+7),(xx-tw/2,yy-th-17),(xx-tw/2,yy+14)\]  
    best=None;scorebest=float('inf')  
    for tx,ty in cands:  
        box=(tx-3,ty-2,tx+tw+3,ty+th+2)  
        overlap=sum(max(0,min(box\[2\],b\[2\])-max(box\[0\],b\[0\]))\*max(0,min(box\[3\],b\[3\])-max(box\[1\],b\[1\])) for b in placed)  
        score=overlap+math.hypot(tx+tw/2-xx,ty+th/2-yy)  
        if score\<scorebest:best=(tx,ty,box);scorebest=score  
    tx,ty,box=best;d.text((tx,ty),labtxt,font=f,fill='\#242424',stroke\_width=3,stroke\_fill='white');placed.append(box)  
txt(d,((L+R)//2,B+70),'Correlação de Pearson (r)',28,'\#242424',anchor='mt')  
\# rotate y title  
labtitle='Correlação de Spearman (ρ)';f=font(27);bb=f.getbbox(labtitle);lay=Image.new('RGBA',(bb\[2\]-bb\[0\]+10,bb\[3\]-bb\[1\]+10),(255,255,255,0));ld=ImageDraw.Draw(lay);ld.text((5-bb\[0\],5-bb\[1\]),labtitle,font=f,fill='\#242424');lay=lay.rotate(90,expand=True);imr=im.convert('RGBA');imr.paste(lay,(int(65-lay.width/2),int((T+B)/2-lay.height/2)),lay);im=imr.convert('RGB');d=ImageDraw.Draw(im)  
\# legend and profile summary panel  
sx,sy=1990,315;txt(d,(sx,sy),'Perfis dos quatro grupos',32,bold=True);yy=sy+58  
for \_,p in profiles.iterrows():  
    c=int(p.cluster);d.rectangle((sx,yy-18,sx+22,yy+5),fill=CLUSTER\_COL\[c-1\]);txt(d,(sx+36,yy-7),f"Cluster {c} · {int(p.n\_ufs)} UFs",25,bold=True)  
    yy+=31;txt(d,(sx+36,yy),f"r médio {fmt(p.pearson\_medio)} · ρ médio {fmt(p.spearman\_medio)}",21,'\#555D62');yy+=30  
    names=\[UF\[s\] for s in df\[df.cluster==c\].index\];txt(d,(sx+36,yy),', '.join(names),21,'\#555D62');yy+=57  
\# small dendrogram under profiles  
base=1100;txt(d,(sx,base),'Dendrograma Ward (corte k=4)',27,bold=True)  
\# recursive leaf order  
n=len(df);children={n+i:(a,b) for i,(a,b,h,size) in enumerate(merges)};heights={n+i:h for i,(a,b,h,size) in enumerate(merges)}  
def leaves(node):return \[node\] if node\<n else leaves(children\[node\]\[0\])+leaves(children\[node\]\[1\])  
root=2\*n-2;ordleaf=leaves(root);xpos={v:sx+12+(i+.5)\*790/n for i,v in enumerate(ordleaf)};ypos={v:base+380 for v in ordleaf};maxh=max(heights.values())  
for i,(a,b,h,size) in enumerate(merges):  
    node=n+i;yy0=base+370-(h/maxh)\*320;xa,xb=xpos\[a\],xpos\[b\]  
    d.line((xa,ypos\[a\],xa,yy0),fill='\#879197',width=1);d.line((xb,ypos\[b\],xb,yy0),fill='\#879197',width=1);d.line((xa,yy0,xb,yy0),fill='\#879197',width=1)  
    xpos\[node\]=(xa+xb)/2;ypos\[node\]=yy0  
    if i==n-k-1:d.line((sx+10,yy0,sx+805,yy0),fill='\#3D4549',width=2)  
for i,ix in enumerate(ordleaf):  
    xx=sx+12+(i+.5)\*790/n; d.rectangle((xx-5,base+385,xx+5,base+394),fill=CLUSTER\_COL\[int(lab\[ix\])-1\])  
txt(d,(145,1718),f"Silhueta média para k=4: {fmt(silhouette(X,lab))}. Tukey: {len(outliers)} valores atípicos; nenhum estado excluído.",22,'\#555D62')  
txt(d,(145,1760),'Os grupos resumem associação anual observada, não eficiência nem efeito causal do investimento.',21,'\#555D62')  
im.save(OUT/'clusters\_correlacao\_scatter\_dendrograma.png',dpi=(300,300),optimize=True)

\# Narrative report.  
lines=\['\# Clusters estaduais dos coeficientes de correlação','',  
'\#\# Síntese','',  
'A análise agrupou as 27 UFs em quatro clusters usando, como variáveis de entrada, os coeficientes Pearson e Spearman calculados separadamente em cada estado para investimento em CT\&I e IBID Resultados com defasagem t+3 (2011–2023 / 2014–2026). Cada coeficiente estadual usa 13 pares anuais; os clusters devem ser lidos como tipologias exploratórias/descritivas, não como classes definitivas.','',  
'\#\# 1\. Seleção e tratamento','',  
'- Unidade de análise: UF (27 casos). Para cada UF, Pearson mede relação linear e Spearman relação monotônica entre investimento e IBID Resultados com defasagem t+3, no investimento de 2011–2023 pareado ao IBID Resultados de 2014–2026.',  
'- Os coeficientes são limitados ao intervalo \[-1, 1\]. As distribuições foram inspecionadas por estatísticas descritivas e regra de Tukey (1,5×AIQ). Não houve observações fora dos limites; nada foi removido ou winsorizado.',  
'- Os dois coeficientes foram padronizados por Z-score antes do cálculo das distâncias. Com somente 13 observações anuais por UF, os coeficientes individuais são sujeitos a incerteza elevada. Não se interpretam seus p-valores como critérios para agrupar estados.','',  
'\#\# 2\. Seleção substantiva','',  
'As únicas variáveis do cluster são Pearson e Spearman por UF. A escolha mantém a pergunta substantiva no grau e no tipo de associação entre gasto e resultado, sem incluir níveis de investimento, níveis de pontuação, região ou variáveis de desempenho na formação dos grupos. Pearson captura associação linear; Spearman captura ordenação monotônica e é menos sensível à magnitude extrema. Como as duas medidas derivam do mesmo painel anual, são relacionadas e não representam evidência independente.','',  
'\#\# 3–5. Proximidade, método e número de grupos','',  
'A distância entre UFs foi a Euclidiana calculada no espaço dos dois Z-scores. O agrupamento foi hierárquico aglomerativo pelo método de Ward. O corte foi fixado em k=4 conforme solicitado; a silhueta e os saltos de altura para k alternativos são diagnósticos, sem substituir essa decisão substantiva.','',  
'\| Cluster \| n \| UFs \| Pearson médio \| Spearman médio \|','\|---:\|---:\|---\|---:\|---:\|'\]  
for \_,p in profiles.iterrows():lines.append(f"\| {int(p.cluster)} \| {int(p.n\_ufs)} \| {p.estados} \| {fmt(p.pearson\_medio)} \| {fmt(p.spearman\_medio)} \|")  
lines+=\['','\#\# 6\. Validação e robustez','',  
'Como indicadores externos não incluídos nas variáveis de cluster, examinei a média estadual do IBID Resultados e a média de investimento no período pareado. A validação compara médias entre grupos por pseudo-F com teste de permutação de rótulos e ajuste de Holm para os dois indicadores. Esses indicadores são descritores concomitantes do próprio painel, não medidas causais nem validação preditiva externa no tempo.','',  
'\| Indicador externo \| Pseudo-F \| p permutação \| p Holm \|','\|---\|---:\|---:\|---:\|'\]  
for \_,v in pd.DataFrame(valid).iterrows():lines.append(f"\| {v.indicador\_externo} \| {fmt(v.pseudo\_F,3)} \| {fmt(v.p\_permutacao,4)} \| {fmt(v.p\_holm,4)} \|")  
lines+=\['',f"Na sensibilidade leave-one-year-out (retirada de um ano por vez, recalculando os coeficientes e Ward k=4), o ARI médio foi {fmt(loo.ARI\_vs\_principal.mean(),3)}, com intervalo observado de {fmt(loo.ARI\_vs\_principal.min(),3)} a {fmt(loo.ARI\_vs\_principal.max(),3)}. Essa estabilidade é limitada pelo curto período de 13 anos e deve ser considerada ao interpretar os rótulos dos clusters.",'',  
'\#\# Interpretação e limites','',  
'Clusters com médias positivas indicam que, dentro do painel observado, UFs do grupo tendem a ter associações positivas entre investimento e resultado; coeficientes negativos indicam associação inversa. Discrepâncias entre Pearson e Spearman sugerem que a associação linear e a ordenação monotônica não coincidem para aquelas UFs. Esses padrões não demonstram que o gasto produziu a nota: fatores persistentes entre estados, tendências comuns, defasagens, inflação e diferenças de escala podem afetar a correlação. O coeficiente estadual baseado em 13 pares é especialmente sensível a anos específicos.',''\]  
(OUT/'relatorio\_clusters\_correlacao.md').write\_text('\\n'.join(lines),encoding='utf-8')  
\# One package with the report, figures and calculation tables.  
from zipfile import ZipFile,ZIP\_DEFLATED  
with ZipFile(OUT/'resultados\_clusters\_correlacao.zip','w',ZIP\_DEFLATED) as zf:  
    for p in sorted(OUT.iterdir()):  
        if p.is\_file() and p.name\!='resultados\_clusters\_correlacao.zip':zf.write(p,p.name)  
print('k=4 silhouette',silhouette(X,lab),'clusters',profiles\[\['cluster','n\_ufs','pearson\_medio','spearman\_medio'\]\].to\_dict('records'))  
print('Outliers',outliers,'validation',valid)  
print('LOYO ARI',loo.ARI\_vs\_principal.describe().to\_dict())  
print('Outputs',OUT)

### **work/cluster\_correlacoes\_por\_estado\_lag3\_a4.py**

"""Versão A4 legível do gráfico de clusters estaduais de correlação t+3.

Preserva coeficientes, rótulos, cores, escalas, textos e demais conteúdo da  
figura original; omite o dendrograma conforme solicitado e amplia a legenda.  
"""  
from pathlib import Path  
import math  
import numpy as np  
import pandas as pd  
from PIL import Image, ImageDraw, ImageFont

ROOT=Path(\_\_file\_\_).resolve().parents\[1\]  
BASE=ROOT/'outputs'/'clusters\_correlacao\_uf\_lag3'  
MEMBERS=BASE/'membros\_cluster\_correlacao.csv'  
PROFILES=BASE/'perfis\_clusters.csv'  
DIAGNOSTICS=BASE/'diagnostico\_k.csv'  
DEST=BASE/'clusters\_correlacao\_scatter\_a4.png'  
FONT='/System/Library/Fonts/Times.ttc'  
CLUSTER\_COL=\['\#9FC3DA','\#9BCAB6','\#E8CB8F','\#C8A8C7'\]  
UF={'Acre':'AC','Alagoas':'AL','Amapá':'AP','Amazonas':'AM','Bahia':'BA','Ceará':'CE','Distrito Federal':'DF','Espírito Santo':'ES','Goiás':'GO','Maranhão':'MA','Mato Grosso':'MT','Mato Grosso do Sul':'MS','Minas Gerais':'MG','Pará':'PA','Paraíba':'PB','Paraná':'PR','Pernambuco':'PE','Piauí':'PI','Rio de Janeiro':'RJ','Rio Grande do Norte':'RN','Rio Grande do Sul':'RS','Rondônia':'RO','Roraima':'RR','Santa Catarina':'SC','São Paulo':'SP','Sergipe':'SE','Tocantins':'TO'}

def font(size,bold=False): return ImageFont.truetype(FONT,size,index=1 if bold else 0\)  
def text(draw,xy,s,size,color='\#242424',anchor=None,bold=False,\*\*kwargs):  
    draw.text(xy,str(s),font=font(size,bold),fill=color,anchor=anchor,\*\*kwargs)  
def fmt(v,n=3): return f'{v:,.{n}f}'.replace(',','X').replace('.',',').replace('X','.')

def render():  
    df=pd.read\_csv(MEMBERS,index\_col=0).sort\_index()  
    profiles=pd.read\_csv(PROFILES).sort\_values('cluster')  
    diag=pd.read\_csv(DIAGNOSTICS).set\_index('k')  
    silhouette=float(diag.loc\[4,'silhueta\_media'\])  
    W,H=4200,2850  
    im=Image.new('RGB',(W,H),'white'); d=ImageDraw.Draw(im)  
    text(d,(145,90),'Agrupamentos estaduais por correlação',82,bold=True)  
    text(d,(150,170),'Pearson e Spearman por UF · defasagem t+3 · 2011–2023 / 2014–2026 · Z-score · Ward · distância euclidiana · k=4',38,'\#5A5A5A')

    \# Mesmos limites e ticks do scatter original.  
    L,R,T,B=390,2580,380,2360  
    xmin,xmax=-.78,.95; ymin,ymax=-.70,.95  
    def xp(v): return L+(float(v)-xmin)/(xmax-xmin)\*(R-L)  
    def yp(v): return B-(float(v)-ymin)/(ymax-ymin)\*(B-T)  
    for tick in np.arange(-.6,1.0,.2):  
        if xmin\<=tick\<=xmax:  
            xx,yy=xp(tick),yp(tick)  
            d.line((xx,T,xx,B),fill='\#E3E7E8',width=2)  
            d.line((L,yy,R,yy),fill='\#E3E7E8',width=2)  
            text(d,(xx,B+28),fmt(tick,1),30,'\#596167',anchor='mt')  
            text(d,(L-27,yy),fmt(tick,1),30,'\#596167',anchor='rm')  
    d.line((L,T,L,B),fill='\#879197',width=3)  
    d.line((L,B,R,B),fill='\#879197',width=3)

    \# Estado acronym labels use the same collision-avoidance placements as before,  
    \# with larger points and type to remain readable at the figure's print size.  
    points=\[\]  
    for state,row in df.iterrows():  
        xx,yy=xp(row.pearson\_r),yp(row.spearman\_rho)  
        color=CLUSTER\_COL\[int(row.cluster)-1\]  
        d.ellipse((xx-18,yy-18,xx+18,yy+18),fill=color,outline='\#4F5B61',width=3)  
        points.append((xx,yy,state))  
    placed=\[\]  
    for xx,yy,state in points:  
        label=UF\[state\]; f=font(38,True); bb=d.textbbox((0,0),label,font=f,stroke\_width=5)  
        tw=bb\[2\]-bb\[0\]; th=bb\[3\]-bb\[1\]  
        candidates=\[(xx+23,yy-th-12),(xx-tw-23,yy-th-12),(xx+23,yy+12),  
                    (xx-tw-23,yy+12),(xx-tw/2,yy-th-26),(xx-tw/2,yy+24)\]  
        best=None; bestscore=float('inf')  
        for tx,ty in candidates:  
            box=(tx-5,ty-4,tx+tw+5,ty+th+4)  
            overlap=sum(max(0,min(box\[2\],b\[2\])-max(box\[0\],b\[0\]))\*  
                        max(0,min(box\[3\],b\[3\])-max(box\[1\],b\[1\])) for b in placed)  
            score=overlap+math.hypot(tx+tw/2-xx,ty+th/2-yy)  
            if score\<bestscore: best=(tx,ty,box); bestscore=score  
        tx,ty,box=best  
        d.text((tx,ty),label,font=f,fill='\#242424',stroke\_width=5,stroke\_fill='white')  
        placed.append(box)

    text(d,((L+R)//2,B+112),'Correlação de Pearson (r)',42,'\#242424',anchor='mt')  
    ylabel='Correlação de Spearman (ρ)'; yf=font(42); bb=yf.getbbox(ylabel)  
    layer=Image.new('RGBA',(bb\[2\]-bb\[0\]+16,bb\[3\]-bb\[1\]+16),(255,255,255,0))  
    ld=ImageDraw.Draw(layer); ld.text((8-bb\[0\],8-bb\[1\]),ylabel,font=yf,fill='\#242424')  
    layer=layer.rotate(90,expand=True); im\_rgba=im.convert('RGBA')  
    im\_rgba.paste(layer,(int(85-layer.width/2),int((T+B)/2-layer.height/2)),layer)  
    im=im\_rgba.convert('RGB'); d=ImageDraw.Draw(im)

    \# Lateral profile legend replaces the dendrogram area. Cluster summaries are  
    \# spread vertically and enlarged; means and state acronyms remain unchanged.  
    sx,sy=2750,390  
    text(d,(sx,sy),'Perfis dos quatro grupos',50,bold=True)  
    for i,profile in profiles.reset\_index(drop=True).iterrows():  
        cluster=int(profile.cluster); base\_y=520+i\*170; color=CLUSTER\_COL\[cluster-1\]  
        d.rectangle((sx,base\_y-26,sx+36,base\_y+10),fill=color)  
        text(d,(sx+58,base\_y),f"Cluster {cluster} · {int(profile.n\_ufs)} UFs",42,bold=True)  
        text(d,(sx+58,base\_y+53),f"r médio {fmt(profile.pearson\_medio)} · ρ médio {fmt(profile.spearman\_medio)}",39,'\#555D62')  
        state\_names=str(profile.estados).split(', ')  
        abbreviations=', '.join(UF\[name\] for name in state\_names)  
        text(d,(sx+58,base\_y+95),abbreviations,37,'\#555D62')

    text(d,(145,2605),f'Silhueta média para k=4: {fmt(silhouette)}. Tukey: 0 valores atípicos; nenhum estado excluído.',32,'\#555D62')  
    text(d,(145,2690),'Os grupos resumem associação anual observada, não eficiência nem efeito causal do investimento.',30,'\#555D62')

    hi=im.resize((5460,3705),Image.Resampling.LANCZOS)  
    hi.save(DEST,dpi=(300,300),optimize=True)  
    return DEST

if \_\_name\_\_=='\_\_main\_\_': print(render())

[image1]: <data:image/png;base64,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>

[image2]: <data:image/png;base64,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>

[image3]: <data:image/png;base64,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q4Bl6IP69ttvx8ZoGnbA2rw5fm89V8BqDB1WqrEBALLVtWvXqK+zgIt8siLatWsXbkt5THPxKmCZM1f2GSx7DtnSIUnGZ555pnNO6suWLYvGLVq0iPp6bSl0WKnG5iM+IgSQF/oslYuZ69GjR7jt1KmTNVtZXgUszT7dV+gAo2mcfPLJuhRz5513Bj179tTlkuiwUo3NRwQsANVu/fr1wdChQ3U55t133w23dja45ZZbor4PvA5Y4vnnnw8P4K5du/QUAIWABSBvjh49qkthLujfv79X37nSvA9YAAAA1YaABQAAkDECFgAAQMYIWECO8B0sAPADAQvIEQIWAPiBgIVGad26tS6hgghYAOAHAlYNkyvmykVCJ06cGG53796tlxQkj/nmm290GQCAmkfAqnH2VdgbckX2htIX7ay29vX33BsTAJDO+4D17LPPenXp+7wxoUpu7mzfi9Demv6UKVMScw0NZTqwVFvzNWDxESGAWlTKbXWam1cByz5A7733XtSfO3duMHLkSHspMiIBSdpHH30U1bZu3RrNGTpIbdy4Mdy2bNkyVi+VDizV1ghYANC09K3YJk2aFPV1oNJbH3gVsGbNmhVuTcA6cuSIlwctT3RwEnI/p+uuu65gwHryySfD72ydeOKJsXqpdGCptkbAAoDs3X333VG/lPd9OyMsX768pMc0F68ClujYsWNsTMBqWjo42bVCAcu1phw6sFRb8zVgAUA1k/sPG8Xe92Ve34tw6tSpsXEleRWw5GDZzdReeeWVogca5TMfD+qQZGo//vhjLEjpwNWYkKUDS7U1AhYANA15v1+8eHFsbLY6C9hzixYtCh544IHYfCV5FbBQO3RgqbYGAGgeOlSJXbt2hVvXnC8IWECO8B0sAPADAQvIEQIWAPiBgAXkCAELAPxAwAIAAMgYAQsAACBjBCwgR/iIEAD8QMDylL7uVLF6FtL225TPiWwRsADADwQsj7mCTe/evWPjLOnnakpb64ZVTasmBCwA8AMBy2M6YElfByzXGtOOHj2auqac+m9+85twLPcnNN56663EunLoEONzAwCgXF4FLLl5sH0p/GnTpiVunVNLTIDp1q1bOJabX9sByxWOTF9uL3To0KHgvPPOi+qvvvpq1P/yyy/DrazduHFj1DdcfbPds2dP8Ktf/SqaX7VqVdQvlQ4xPjcAQPO54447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>

[image4]: <data:image/png;base64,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>

[image5]: <data:image/png;base64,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>

[image6]: <data:image/png;base64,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>