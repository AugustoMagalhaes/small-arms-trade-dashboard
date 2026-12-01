"""Gera docs/index.html com as abas (cada aba é uma página independente em iframe).

Rode antes: script_antigo.py --export, gera_detalhado.py, gera_tabela.py e
gera_comparacao.py. Cada página só é carregada quando a aba é aberta, para que
o Plotly meça o tamanho certo do gráfico.
"""

from pathlib import Path

DOCS: Path = Path(__file__).resolve().parent / "docs"
ABAS: list[tuple[str, str, str]] = [
    ("antigo", "Comércio exterior (Exp/Imp por NCM)", "comex_antigo.html"),
    ("detalhado", "Exportações detalhadas", "exportacoes_detalhadas.html"),
    ("tabela", "Tabela de dados", "tabela_dados.html"),
    ("comexreceita", "Comex Stat × Receita Federal", "comex_receita.html"),
]
ABA_PADRAO: str = "antigo"


def conferir_paginas() -> None:
    """Garante que todas as páginas das abas já foram geradas."""
    for _, _, arquivo in ABAS:
        assert (DOCS / arquivo).exists(), f"falta docs/{arquivo}"


def gerar_pagina() -> str:
    """Monta o HTML da página com a barra de abas e um iframe por aba."""
    botoes = "".join(
        f'<button class="tab" data-k="{chave}">{titulo}</button>'
        for chave, titulo, _ in ABAS
    )
    frames = "".join(
        f'<iframe id="f-{chave}" data-src="{arquivo}" title="{titulo}"></iframe>'
        for chave, titulo, arquivo in ABAS
    )
    chaves = ",".join(f'"{chave}"' for chave, _, _ in ABAS)
    return f"""<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Armas de Fogo — Dashboard</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
html,body{{height:100%;background:#0D1117;color:#E6EDF3;font-family:'Inter','Segoe UI',Arial,sans-serif}}
nav{{display:flex;gap:4px;background:#161B22;border-bottom:1px solid #30363D;padding:8px 24px 0;height:46px}}
.tab{{background:none;border:0;border-bottom:3px solid transparent;color:#8B949E;font:600 .9rem inherit;font-family:inherit;padding:8px 16px;cursor:pointer}}
.tab:hover{{color:#E6EDF3}}.tab.on{{color:#E6EDF3;border-bottom-color:#3B82F6}}
iframe{{display:none;width:100%;height:calc(100% - 46px);border:0;background:#0D1117}}iframe.on{{display:block}}
</style></head><body>
<nav>{botoes}</nav>{frames}
<script>
function abrir(k){{
  document.querySelectorAll(".tab").forEach(b=>b.classList.toggle("on",b.dataset.k===k));
  document.querySelectorAll("iframe").forEach(f=>{{
    const on=f.id==="f-"+k; f.classList.toggle("on",on);
    if(on&&!f.src) f.src=f.dataset.src;
  }});
  history.replaceState(null,"","#"+k);
}}
document.querySelectorAll(".tab").forEach(b=>b.onclick=()=>abrir(b.dataset.k));
function abrirTabela(f){{
  abrir("tabela"); const fr=document.getElementById("f-tabela");
  const go=()=>fr.contentWindow.aplicarFiltros(f);
  if(fr.contentWindow.aplicarFiltros) go(); else fr.addEventListener("load",go,{{once:true}});
}}
abrir([{chaves}].includes(location.hash.slice(1))?location.hash.slice(1):"{ABA_PADRAO}");
</script></body></html>"""


def main() -> None:
    """Confere as páginas e grava docs/index.html."""
    conferir_paginas()
    (DOCS / "index.html").write_text(gerar_pagina(), encoding="utf-8")
    print("docs/index.html gerado")


if __name__ == "__main__":
    main()
