"""Gera docs/comex_receita.html (aba "Comex Stat x Receita Federal").

Uso:  python gera_comparacao.py [caminho_do_excel_comex]
Compara as exportações do Comex Stat (capítulo 93 inteiro, US$ FOB, convertido
em R$ pela PTAX média anual) com as exportações da Receita Federal (classe CNAE
2550 e subclasse 2550-1/02, R$ nominais).

Arquivos esperados na pasta data/:
  V_EXPORTACAO_GERAL_1997-01_2026-12_TODOS_NCM.xlsx   Comex Stat, todos os NCMs do cap. 93
  rfb_comercio_exterior_para_comex.xlsx               Receita Federal (Estudos Setoriais)
  ptax_anual.csv                                      PTAX média anual (venda), calculada do CSV do BCB
"""

import json
import sys
from pathlib import Path
from typing import Any, cast

import pandas as pd

AQUI: Path = Path(__file__).resolve().parent
DADOS: Path = AQUI / "data"
COMEX_PADRAO: Path = DADOS / "V_EXPORTACAO_GERAL_1997-01_2026-12_TODOS_NCM.xlsx"
RFB: Path = DADOS / "rfb_comercio_exterior_para_comex.xlsx"
PTAX: Path = DADOS / "ptax_anual.csv"
SAIDA: Path = AQUI / "docs" / "comex_receita.html"

ANO_INI: int = 2016
MESES_NO_ANO: int = 12
COLUNA_PTAX: str = "ptax_venda_media_anual"
SUBCLASSE_ARMAS: str = "2550-1/02"
UF_RS: str = "Rio Grande do Sul"
NCM_RESIDUAL: str = "93033000"
CASAS_PESO_RS: int = 3

BG: str = "#0D1117"
BG2: str = "#161B22"
BG3: str = "#1C2128"
BORDA: str = "#30363D"
TEXTO: str = "#E6EDF3"
TEXTO2: str = "#8B949E"

HTML_MODELO: str = r"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Comex Stat x Receita Federal</title>
<script src="https://cdn.plot.ly/plotly-2.32.0.min.js"></script>
<style>
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
body{background:__BG__;color:__TEXTO__;font-family:'Inter','Segoe UI',Arial,sans-serif;line-height:1.5}
header{background:__BG2__;border-bottom:1px solid __BORDA__;padding:18px 24px}
header h1{font-size:1.35rem;font-weight:700}
header p{color:__TEXTO2__;font-size:.82rem;margin-top:4px}
main{max-width:1240px;margin:0 auto;padding:16px;display:flex;flex-direction:column;gap:14px}
.card{background:__BG2__;border:1px solid __BORDA__;border-radius:12px;padding:16px}
.card h2{font-size:.85rem;font-weight:600;text-transform:uppercase;letter-spacing:.5px}
.sub{color:__TEXTO2__;font-size:.74rem;margin:2px 0 10px}
.aviso{background:rgba(245,158,11,.08);border:1px solid #F59E0B;border-radius:12px;padding:12px 16px;font-size:.8rem}
.aviso b{color:#F59E0B}.aviso ul{margin:6px 0 0 18px}.aviso li{margin-bottom:3px}
.atencao{background:rgba(239,68,68,.10);border:2px solid #EF4444;border-left-width:8px;border-radius:12px;padding:14px 18px;font-size:.84rem}
.atencao .badge{display:inline-block;background:#EF4444;color:#fff;font-weight:800;font-size:.72rem;letter-spacing:.8px;border-radius:6px;padding:3px 10px;margin-bottom:8px;animation:pulsa 1.8s ease-in-out infinite}
@keyframes pulsa{0%,100%{box-shadow:0 0 0 0 rgba(239,68,68,.55)}50%{box-shadow:0 0 0 7px rgba(239,68,68,0)}}
.atencao h3{font-size:.98rem;margin-bottom:6px}
.atencao ol,.atencao ul{margin:6px 0 8px 20px}.atencao li{margin-bottom:4px}
.atencao .conc{margin-top:8px;padding-top:8px;border-top:1px dashed #EF4444;font-weight:600}
.ctl{display:flex;gap:18px;flex-wrap:wrap;align-items:end;margin-bottom:10px}
.ctl label{display:block;color:__TEXTO2__;font-size:.72rem;text-transform:uppercase;letter-spacing:.5px;margin-bottom:5px}
select{background:__BG3__;color:__TEXTO__;border:1px solid __BORDA__;border-radius:8px;padding:6px 10px;font-size:.82rem;font-family:inherit}
table{width:100%;border-collapse:collapse;font-size:.78rem}
th,td{text-align:left;padding:5px 8px;border-bottom:1px solid __BORDA__}
th{color:__TEXTO2__;font-weight:600;font-size:.7rem;text-transform:uppercase}
td.n,th.n{text-align:right;font-variant-numeric:tabular-nums}
td.obs{color:__TEXTO2__;font-size:.72rem}
tr.ruim td{color:__TEXTO2__}
.leg{display:flex;gap:16px;flex-wrap:wrap;font-size:.74rem;color:__TEXTO2__;margin-top:6px}
.leg i{display:inline-block;width:10px;height:10px;border-radius:2px;margin-right:5px;vertical-align:-1px}
footer{text-align:center;padding:16px;color:__TEXTO2__;font-size:.78rem;border-top:1px solid __BORDA__}
</style></head><body>
<header>
  <h1>Comex Stat × Receita Federal — exportações do setor de armas</h1>
  <p>Comex Stat (MDIC): capítulo 93 inteiro, US$ FOB, convertido em R$ pela PTAX média anual · Receita Federal (Estudos Setoriais): exportações por CNAE da empresa, R$ nominais · __PERIODO__</p>
</header>
<main>
  <div class="aviso"><b>Como ler esta comparação.</b> As duas fontes não medem exatamente a mesma coisa:
    <ul id="avisos"></ul></div>
  <div class="atencao" id="atencao" style="display:none"></div>

  <div class="card">
    <div class="ctl">
      <div><label>Série da Receita Federal</label>
        <select id="serie">
          <option value="classe">Classe 2550 (2550-1/01 + 2550-1/02)</option>
          <option value="sub">Só subclasse 2550-1/02 (armas e munições)</option>
        </select></div>
    </div>
    <h2>Exportações por ano, em R$ bilhões</h2>
    <div class="sub" id="sub-graf"></div>
    <div id="g-bar" style="height:400px"></div>
    <div class="leg"><span><i style="background:#3B82F6"></i>Comex Stat (R$)</span>
      <span><i style="background:#22C55E"></i>Receita, ano confiável</span>
      <span><i style="background:#6B7280"></i>Receita, subnotificada (antes de 2021)</span></div>
  </div>

  <div class="card">
    <h2>Diferença entre as fontes</h2>
    <div class="sub">(Receita ÷ Comex Stat em R$) − 1. Positivo = a Receita registra mais que o Comex Stat. Barras cinza = anos em que a Receita subnotifica.</div>
    <div id="g-dif" style="height:300px"></div>
  </div>

  <div class="card">
    <h2>Tabela</h2>
    <div class="sub">Valores em milhões. 2016–2018: a Receita não publica a subclasse nesse período (células ocultas), então só o Comex Stat aparece.</div>
    <div id="tabela"></div>
  </div>

  <div class="card">
    <h2>Evolução em linha</h2>
    <div class="sub" id="sub-linha"></div>
    <div id="g-linha" style="height:380px"></div>
    <div class="leg" id="leg-linha"></div>
  </div>
</main>
<footer>Grupo de Pesquisa · Comex Stat (MDIC) · Receita Federal (Estudos Setoriais) · PTAX (Banco Central)</footer>
<script>
const D = __DADOS__;
const BG="__BG__",BG2="__BG2__",BG3="__BG3__",BORDA="__BORDA__",TEXTO="__TEXTO__",TEXTO2="__TEXTO2__";
const $ = id => document.getElementById(id);
const CFG = {displayModeBar:false, responsive:true};
const f1 = v => v.toLocaleString("pt-BR",{minimumFractionDigits:1,maximumFractionDigits:1});
const f2 = v => v.toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2});

function layoutBase(){ return { paper_bgcolor:BG2, plot_bgcolor:BG2, font:{family:"Inter, Segoe UI, Arial",color:TEXTO,size:12},
  margin:{t:10,b:40,l:60,r:15}, xaxis:{type:"category",gridcolor:BORDA,tickfont:{color:TEXTO2}},
  yaxis:{gridcolor:BORDA,zerolinecolor:TEXTO2,tickfont:{color:TEXTO2}},
  legend:{orientation:"h",y:1.12,x:0.5,xanchor:"center",font:{color:TEXTO,size:11}},
  hoverlabel:{bgcolor:BG3,bordercolor:BORDA,font:{color:TEXTO}} }; }

function serieRfb(L){ return $("serie").value==="classe" ? L.rfbClasse : L.rfbSub; }

function avisos(){
  const a=[];
  a.push("<b>Universo diferente.</b> O Comex Stat classifica por produto (NCM) e inclui qualquer exportador, até pessoa física. A Receita classifica pela empresa (CNAE principal) e soma tudo o que essas empresas exportam, de qualquer produto.");
  a.push("<b>Exportações da Receita antes de 2021 são subnotificadas</b> (a conversa do grupo com a Receita aponta uma mudança na forma de reportar). Só de 2021 em diante a comparação é confiável.");
  a.push("<b>2020–2021:</b> a subclasse 2550-1/01 não foi publicada pela Receita (menos de 5 empresas), então a classe 2550 fica um pouco incompleta nesses anos.");
  if(D.semExport.length){
    const s=D.semExport.map(c=>c.slice(0,4)+"."+c.slice(4,6)).join(", ");
    const ref=(D.semExport.includes("93020000")||D.semExport.includes("93010000"))?" Veja o quadro vermelho abaixo sobre revólveres, pistolas e armas de guerra.":"";
    a.push("<b>NCMs consultados sem nenhuma exportação registrada no Comex Stat:</b> "+s+"."+ref);
  }
  a.push("<b>Câmbio:</b> a PTAX é a média anual das cotações de venda, aplicada ao total do ano. Com valores mensais o resultado seria um pouco mais preciso.");
  if(D.tem9304) a.push("Esta aba inclui a posição 9304 (armas de ar comprimido e mola), que as demais abas excluem. O efeito é de 0,1% a 1% ao ano.");
  if(D.parcial.length) a.push("O ano de "+D.parcial.join(", ")+" não entra: os dados do Comex Stat são parciais.");
  $("avisos").innerHTML=a.map(x=>"<li>"+x+"</li>").join("");
}

function atencao(){
  const faltam=["93010000","93020000"].filter(c=>D.semExport.includes(c));
  if(!faltam.length) return;
  const nomes=faltam.map(c=>c==="93010000"?"9301 (armas de guerra)":"9302 (revólveres e pistolas)").join(" e ");
  const rs=D.rsShare!==null?` No Rio Grande do Sul, <b>${(D.rsShare*100).toFixed(0)}%</b> do valor exportado está no NCM 9303.30.00 ("outras espingardas e carabinas"), uma posição residual que pode abrigar produtos que não são exatamente isso.`:"";
  $("atencao").style.display="";
  $("atencao").innerHTML=
   `<span class="badge">⚠ ATENÇÃO — A ESCLARECER</span>`+
   `<h3>Os NCMs ${nomes} não aparecem no Comex Stat</h3>`+
   `<p>Eles foram incluídos na consulta, mas <b>não retornaram nenhuma exportação</b> entre ${D.anoIniCx} e ${D.anoFimCx}. É estranho para um setor com fabricantes que exportam esse tipo de arma, e <b>ainda não sabemos o motivo</b>. Hipóteses em aberto:</p>`+
   `<ol>`+
   `<li><b>Classificação em outros NCMs:</b> as exportações de pistolas, revólveres ou armas de guerra podem estar registradas em outras posições, como as residuais 9303.30.00 e 9305.90.90 (partes e acessórios).${rs}</li>`+
   `<li><b>Sigilo comercial:</b> o MDIC pode omitir NCMs com poucos exportadores.</li>`+
   `<li><b>Falha na extração:</b> a consulta no Comex Stat pode não ter sido aplicada como esperado para esses NCMs.</li>`+
   `<li><b>Produção fora do Brasil:</b> parte do que fabricantes vendem aos EUA pode ser produzida em fábrica americana, sem passar pela exportação brasileira (a confirmar).</li>`+
   `</ol>`+
   `<p><b>Para esclarecer:</b></p><ul>`+
   `<li>Comparar a receita de exportação por produto e região nas demonstrações financeiras da Taurus com o valor do 9303.30.00 no RS;</li>`+
   `<li>Perguntar ao MDIC se o 9302 tem sigilo ou aparece em outra consulta;</li>`+
   `<li>Conferir a nota técnica do NCM 9303.30.00 e refazer a consulta para 9301 e 9302.</li></ul>`+
   `<p class="conc">Até isso ser esclarecido, os valores do Comex Stat não devem ser lidos como cobertura completa do setor.</p>`;
}

function grafBarras(){
  const L=D.linhas, anos=L.map(x=>String(x.ano));
  const rfb=L.map(x=>{const v=serieRfb(x); return v===null?null:v/1e9;});
  const cores=L.map(x=>x.confiavel===1?"#22C55E":"#6B7280");
  const t=[
    {type:"bar",name:"Comex Stat (R$)",x:anos,y:L.map(x=>x.brl/1e9),marker:{color:"#3B82F6"},
     customdata:L.map(x=>"US$ "+f1(x.usd/1e6)+" mi × PTAX "+f2(x.ptax).replace(",",",")),
     hovertemplate:"<b>%{x}</b><br>Comex Stat: R$ %{y:.2f} bi<br>%{customdata}<extra></extra>"},
    {type:"bar",name:"Receita Federal",x:anos,y:rfb,marker:{color:cores},
     hovertemplate:"<b>%{x}</b><br>Receita: R$ %{y:.2f} bi<extra></extra>"}
  ];
  const l=layoutBase(); l.barmode="group"; l.yaxis.tickprefix="R$ "; l.yaxis.ticksuffix=" bi"; l.yaxis.tickformat=".1f"; l.margin.l=75;
  Plotly.react("g-bar",t,l,CFG);
  $("sub-graf").textContent = ($("serie").value==="classe"?"Receita: classe 2550":"Receita: subclasse 2550-1/02")+" · Comex Stat: capítulo 93 · "+D.linhas[0].ano+"–"+D.anoFim;
}

function grafDif(){
  const L=D.linhas.filter(x=>serieRfb(x)!==null);
  const dif=L.map(x=>(serieRfb(x)/x.brl-1)*100);
  const l=layoutBase(); l.yaxis.ticksuffix="%"; l.yaxis.tickformat=".0f";
  Plotly.react("g-dif",[{type:"bar",x:L.map(x=>String(x.ano)),y:dif,
    marker:{color:L.map(x=>x.confiavel===1?"#22C55E":"#6B7280")},
    text:dif.map(v=>(v>0?"+":"")+f1(v)+"%"),textposition:"outside",cliponaxis:false,
    hovertemplate:"<b>%{x}</b><br>%{y:.1f}%<extra></extra>"}],l,CFG);
}

function tabela(){
  const lin=D.linhas.map(x=>{
    const r=serieRfb(x), obs=[];
    if(r===null) obs.push(x.ano<=2018?"Receita: subclasse não publicada":"sem dado da Receita neste arquivo");
    else { if(x.confiavel===0) obs.push("exportação da Receita subnotificada");
           if(x.incompleta===1 && $("serie").value==="classe") obs.push("classe incompleta (2550-1/01 oculta)"); }
    const dif=r===null?"—":((r/x.brl-1)*100).toLocaleString("pt-BR",{signDisplay:"always",minimumFractionDigits:1,maximumFractionDigits:1})+"%";
    return `<tr class="${x.confiavel===0?"ruim":""}"><td>${x.ano}</td><td class="n">${f1(x.usd/1e6)}</td><td class="n">${x.ptax.toFixed(4).replace(".",",")}</td>`+
      `<td class="n">${f1(x.brl/1e6)}</td><td class="n">${r===null?"—":f1(r/1e6)}</td><td class="n">${dif}</td><td class="obs">${obs.join("; ")}</td></tr>`;
  }).join("");
  $("tabela").innerHTML="<table><tr><th>Ano</th><th class='n'>Comex Stat (US$ mi)</th><th class='n'>PTAX média</th><th class='n'>Comex Stat (R$ mi)</th><th class='n'>Receita (R$ mi)</th><th class='n'>Diferença</th><th>Observação</th></tr>"+lin+"</table>";
}

function grafLinha(){
  const L=D.linhas, l=layoutBase();
  l.yaxis.tickprefix="R$ "; l.margin.l=75; l.hovermode="x unified";
  const anos=L.map(x=>String(x.ano)), rfb=L.map(serieRfb);
  const ruimOuPonte=L.map((x,i)=>x.confiavel===0||(i>0&&L[i-1].confiavel===0&&x.confiavel===1));
  const t=[
    {type:"scatter",mode:"lines+markers",name:"Comex Stat (R$)",x:anos,y:L.map(x=>x.brl/1e9),
     line:{color:"#3B82F6",width:3},marker:{size:7},hovertemplate:"R$ %{y:.2f} bi<extra>Comex Stat</extra>"},
    {type:"scatter",mode:"lines+markers",name:"Receita (subnotificada)",x:anos,
     y:rfb.map((v,i)=>v!==null&&ruimOuPonte[i]?v/1e9:null),line:{color:"#9CA3AF",width:2,dash:"dot"},marker:{size:7},
     connectgaps:false,hovertemplate:"R$ %{y:.2f} bi<extra>Receita (subnotificada)</extra>"},
    {type:"scatter",mode:"lines+markers",name:"Receita (confiável)",x:anos,
     y:rfb.map((v,i)=>v!==null&&L[i].confiavel===1?v/1e9:null),line:{color:"#22C55E",width:3},marker:{size:7},
     connectgaps:false,hovertemplate:"R$ %{y:.2f} bi<extra>Receita</extra>"}
  ];
  l.yaxis.ticksuffix=" bi"; l.yaxis.tickformat=".1f";
  Plotly.react("g-linha",t,l,CFG);
  $("sub-linha").textContent="Valor anual em R$ bilhões · "+($("serie").value==="classe"?"Receita: classe 2550":"Receita: subclasse 2550-1/02")+" · a linha tracejada cinza marca os anos de subnotificação da Receita";
  $("leg-linha").innerHTML="<span>Sem pontos da Receita em 2016–2018 (subclasse não publicada) e em 2025 (sem dado neste arquivo).</span>";
}

function render(){ grafBarras(); grafDif(); tabela(); grafLinha(); }
avisos(); atencao(); $("serie").onchange=render; render();
</script></body></html>"""


def ler_comex(arquivo: Path) -> pd.DataFrame:
    """Lê o Resultado do Comex Stat e confere que é só do capítulo 93."""
    cx = pd.read_excel(arquivo, sheet_name="Resultado")
    cx["Código NCM"] = cx["Código NCM"].astype(str).str.strip()
    assert cx["Código NCM"].str.startswith("93").all(), "NCM fora do capítulo 93"
    assert cx["Valor US$ FOB"].notna().all()
    cx["mes"] = cx["Mês"].astype(str).str[:2].astype(int)
    return cx


def anos_por_cobertura(cx: pd.DataFrame) -> tuple[list[int], list[int]]:
    """Separa os anos com 12 meses de dados dos anos parciais."""
    meses_por_ano = cast("dict[int, int]", cx.groupby("Ano")["mes"].nunique().to_dict())
    completos = [ano for ano, n in meses_por_ano.items() if n == MESES_NO_ANO]
    parciais = [ano for ano, n in meses_por_ano.items() if n < MESES_NO_ANO]
    return completos, parciais


def ncms_sem_exportacao(arquivo: Path, cx: pd.DataFrame) -> list[str]:
    """NCMs pedidos na consulta que não tiveram nenhuma exportação."""
    det = pd.read_excel(arquivo, sheet_name="Detalhamento")
    col_ncm = next(c for c in det.columns if str(c).startswith("NCM"))
    consultadas = sorted(str(int(x)) for x in det[col_ncm].dropna())
    presentes = set(cx["Código NCM"].unique())
    return [c for c in consultadas if c not in presentes]


def peso_ncm_no_rs(cx: pd.DataFrame) -> float | None:
    """Fração do valor exportado pelo RS que está no NCM residual 9303.30.00."""
    rs = cx[cx["UF do Produto"] == UF_RS]
    total = float(rs["Valor US$ FOB"].sum())
    residual = float(rs.loc[rs["Código NCM"] == NCM_RESIDUAL, "Valor US$ FOB"].sum())
    return round(residual / total, CASAS_PESO_RS) if total else None


def ler_ptax(arquivo: Path) -> pd.DataFrame:
    """Lê a PTAX média anual, indexada pelo ano."""
    ptax = pd.read_csv(arquivo).set_index("ano")
    assert COLUNA_PTAX in ptax.columns, f"ptax_anual.csv sem a coluna {COLUNA_PTAX}"
    return ptax


def ler_receita(arquivo: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Lê a classe 2550 e a subclasse 2550-1/02 da Receita Federal."""
    classe = pd.read_excel(arquivo, sheet_name="classe_2550_vs_cap93").set_index("ano")
    nacional = pd.read_excel(arquivo, sheet_name="nacional_por_codigo")
    subclasse = nacional[nacional["cnae"] == SUBCLASSE_ARMAS].set_index("ano")
    assert {"export_2550", "classe_incompleta"} <= set(classe.columns)
    assert {"exportacoes", "export_confiavel"} <= set(subclasse.columns)
    return classe, subclasse


def valor(tabela: pd.DataFrame, ano: int, coluna: str) -> float:
    """Célula numérica de uma tabela indexada por ano."""
    return float(cast("float", tabela.at[ano, coluna]))


def montar_linhas(
    comex_usd: pd.Series,
    ptax: pd.DataFrame,
    classe: pd.DataFrame,
    subclasse: pd.DataFrame,
    ano_fim: int,
) -> list[dict[str, Any]]:
    """Uma linha por ano com Comex Stat em US$ e R$, e a Receita quando existe."""
    linhas: list[dict[str, Any]] = []
    for ano in range(ANO_INI, ano_fim + 1):
        usd = float(comex_usd.get(ano, float("nan")))
        taxa = valor(ptax, ano, COLUNA_PTAX)
        no_classe = ano in classe.index
        na_sub = ano in subclasse.index
        linhas.append(
            {
                "ano": ano,
                "usd": round(usd, 2),
                "ptax": round(taxa, 4),
                "brl": round(usd * taxa, 2),
                "rfbClasse": round(valor(classe, ano, "export_2550"), 2)
                if no_classe
                else None,
                "rfbSub": round(valor(subclasse, ano, "exportacoes"), 2)
                if na_sub
                else None,
                "confiavel": int(valor(subclasse, ano, "export_confiavel"))
                if na_sub
                else None,
                "incompleta": int(valor(classe, ano, "classe_incompleta"))
                if no_classe
                else None,
            }
        )
    return linhas


def imprimir_comparacao(linhas: list[dict[str, Any]]) -> None:
    """Mostra no terminal a tabela Comex Stat x Receita."""
    print(
        f"{'ano':>5} {'US$ mi':>9} {'PTAX':>7} {'Comex R$ mi':>12} "
        f"{'RFB cl.2550':>12} {'dif %':>7}"
    )
    for linha in linhas:
        rfb = linha["rfbClasse"]
        dif = f"{(rfb / linha['brl'] - 1) * 100:7.1f}" if rfb is not None else "      -"
        rfb_mi = f"{rfb / 1e6:12.1f}" if rfb is not None else "           -"
        print(
            f"{linha['ano']:>5} {linha['usd'] / 1e6:9.1f} {linha['ptax']:7.4f} "
            f"{linha['brl'] / 1e6:12.1f} {rfb_mi} {dif}"
        )


def renderizar(dados: dict[str, Any], periodo: str) -> str:
    """Preenche o modelo HTML com os dados e as cores."""
    substituicoes = {
        "__DADOS__": json.dumps(dados, ensure_ascii=False, separators=(",", ":")),
        "__PERIODO__": periodo,
        "__BG3__": BG3,
        "__BG2__": BG2,
        "__BG__": BG,
        "__BORDA__": BORDA,
        "__TEXTO2__": TEXTO2,
        "__TEXTO__": TEXTO,
    }
    html = HTML_MODELO
    for chave, valor in substituicoes.items():
        html = html.replace(chave, valor)
    return html


def main(arquivo_comex: Path) -> None:
    """Gera a aba comparando Comex Stat e Receita Federal."""
    for caminho in (arquivo_comex, RFB, PTAX):
        assert caminho.exists(), f"falta o arquivo: {caminho.name}"

    cx = ler_comex(arquivo_comex)
    completos, parciais = anos_por_cobertura(cx)
    ano_fim = max(completos)
    sem_export = ncms_sem_exportacao(arquivo_comex, cx)
    classe, subclasse = ler_receita(RFB)
    linhas = montar_linhas(
        cx.groupby("Ano")["Valor US$ FOB"].sum(),
        ler_ptax(PTAX),
        classe,
        subclasse,
        ano_fim,
    )

    print(
        f"Comex Stat: {len(cx):,} linhas | anos completos até {ano_fim} | "
        f"parcial: {parciais}"
    )
    print(f"NCMs sem exportação no período: {sem_export}")
    imprimir_comparacao(linhas)

    dados = {
        "linhas": linhas,
        "anoFim": ano_fim,
        "semExport": sem_export,
        "parcial": parciais,
        "tem9304": any(c.startswith("9304") for c in cx["Código NCM"].unique()),
        "rsShare": peso_ncm_no_rs(cx),
        "anoIniCx": int(cx["Ano"].min()),
        "anoFimCx": ano_fim,
    }
    html = renderizar(dados, f"{ANO_INI}–{ano_fim}")

    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    SAIDA.write_text(html, encoding="utf-8")
    print(f"Gerado: {SAIDA} ({SAIDA.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else COMEX_PADRAO)
