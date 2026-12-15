"""QQQ GEX / DEX / Vanna / Net Premium Flow — réplica da planilha "grafico QQQ".

Importação igual à planilha: cole (ou envie CSV/XLSX) os dados da cadeia de
opções no mesmo formato que preenche até a coluna V da Página1:
  linha 1: nome do ativo / Last
  linha 2: data / spot em B2
  linha 3: cabeçalhos (Expiration Date ... Strike ... Open Interest)
  linha 4+: um strike por linha, calls em A:K, Strike em L, puts em M:V

Cálculos replicados das fórmulas da planilha (colunas W:AK):
  GEX call = Gamma_call * OI_call * Volume_call * 100 * spot^2 * 0,01
  GEX put  = Gamma_put  * OI_put  * Volume_put  * 100 * spot^2 * 0,01
  GEX      = GEX call - GEX put
  DEX call = Delta_call * OI_call * Volume_call * 100
  DEX put  = Delta_put  * OI_put  * Volume_put  * 100
  DEX      = DEX call + DEX put
  d1 call  = NORM.S.INV(Delta_call)          d1 put = NORM.S.INV(Delta_put + 1)
  Vanna call = -pdf(d1c) * (d1c - IV_call) / IV_call * OI_call
  Vanna put  = -pdf(d1p) * (d1p - IV_put)  / IV_put  * OI_put
  VEX = Vanna call - Vanna put   (gráfico exclui strikes com IV = 0, como na planilha)

Net Premium Flow (gráfico "NET PREMIUM FLOW" da planilha "+Grafico SEMANAL QQQ"): não há fórmula.
  série calls = coluna D ("Net" das calls), direto do dado importado
  série puts  = coluna O ("Net" das puts),  direto do dado importado
  As duas séries são plotadas por strike (coluna L), sem multiplicar por
  volume, open interest ou 100 — igual às séries D e O do gráfico da "+Grafico SEMANAL QQQ".
"""
from __future__ import annotations

import base64
import csv
import io
import json
import urllib.request
from datetime import datetime
import math
import re
from pathlib import Path
from statistics import NormalDist

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

_NORM = NormalDist()
UP, DOWN = "#00ff88", "#ff2d55"  # verde/vermelho vivos, bem visíveis no fundo escuro

# Posições (0-based) das colunas A:V da planilha
COL = {
    "call_net": 3,  # coluna D: "Net" das calls (série do Net Premium Flow)
    "call_volume": 6, "call_iv": 7, "call_delta": 8, "call_gamma": 9, "call_oi": 10,
    "strike": 11,
    "put_net": 14,  # coluna O: "Net" das puts (série do Net Premium Flow)
    "put_volume": 17, "put_iv": 18, "put_delta": 19, "put_gamma": 20, "put_oi": 21,
}
EXPECTED_HEADERS = {11: "Strike", 10: "Open Interest", 21: "Open Interest"}


def parse_number(value) -> float:
    """Aceita 635.73, 635,73, 1.234,56, 41.919.749, %, espaços e vazio."""
    if value is None:
        return np.nan
    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value)
    s = str(value).strip().replace("%", "").replace(" ", "")
    if s in ("", "-", "--"):
        return np.nan
    if "," in s and "." in s:
        # último separador é o decimal
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return np.nan


def _split_line(line: str) -> list:
    if "\t" in line:
        return line.split("\t")
    delim = ";" if ";" in line else ","
    return next(csv.reader([line], delimiter=delim))


def parse_text(text: str) -> list:
    """Texto colado (TSV/CSV/;) -> lista de linhas (listas de células)."""
    return [_split_line(l) for l in text.replace("\r\n", "\n").split("\n") if l.strip()]


def parse_upload(name: str, data: bytes) -> list:
    if name.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(io.BytesIO(data), header=None, dtype=object)
        return df.where(pd.notna(df), "").values.tolist()
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return parse_text(data.decode(enc))
        except UnicodeDecodeError:
            continue
    raise ValueError("Não consegui ler o arquivo (codificação desconhecida).")


def extract(rows: list) -> tuple:
    """Localiza cabeçalho/spot e devolve (spot, DataFrame de strikes).

    Aceita colar a planilha inteira (linhas 1-3 + dados), só cabeçalho+dados
    ou só os dados. As colunas são lidas pela POSIÇÃO (A:V), igual à planilha.
    """
    if not rows:
        raise ValueError("Nenhum dado importado.")

    header_idx = None
    for i, r in enumerate(rows[:10]):
        cells = [str(c).strip().lower() for c in r]
        if "strike" in cells and cells.count("open interest") >= 1:
            header_idx = i
            break

    spot = np.nan
    # Spot em B2 quando as 2 linhas de info vêm junto (cabeçalho na linha 3)
    if header_idx is not None and header_idx >= 2 and len(rows[1]) > 1:
        spot = parse_number(rows[1][1])
    if not np.isfinite(spot):
        for r in rows[:3]:
            for c in r:
                m = re.search(r"Last:\s*([\d.,]+)", str(c))
                if m:
                    spot = parse_number(m.group(1))
                    break

    data_rows = rows[header_idx + 1:] if header_idx is not None else rows
    records = []
    ultimo_vencimento = ""
    for r in data_rows:
        if len(r) <= COL["strike"]:
            continue
        strike = parse_number(r[COL["strike"]])
        if not np.isfinite(strike) or strike <= 0:
            continue
        # A data nem sempre vem explícita no arquivo: o símbolo da opção
        # (ex.: QQQ261213C00635000) é a fonte mais confiável do vencimento.
        venc = expiration_from_symbol(r[1] if len(r) > 1 else "")
        if not venc:
            venc = expiration_from_symbol(r[12] if len(r) > 12 else "")  # símbolo da put
        if not venc:
            venc = parse_expiration(r[0] if r else "")
        if venc:
            ultimo_vencimento = venc
        else:
            venc = ultimo_vencimento  # preenche para baixo, como na planilha mesclada
        rec = {"strike": strike, "vencimento": venc}
        for key, idx in COL.items():
            if key == "strike":
                continue
            rec[key] = parse_number(r[idx]) if idx < len(r) else np.nan
        records.append(rec)

    if not records:
        raise ValueError(
            "Não encontrei strikes válidos. Confira se os dados estão no mesmo "
            "formato da planilha (calls A:K, Strike na coluna L, puts M:V)."
        )
    df = pd.DataFrame(records)
    numericas = [c for c in df.columns if c != "vencimento"]
    df[numericas] = df[numericas].fillna(0.0)
    return spot, df


def expiration_from_symbol(symbol) -> str:
    """Extrai o vencimento do símbolo da opção, em vários formatos:
    QQQ261213C00635000, QQQ 261213C635, QQQ Dec 13 2026 635 Call, 13/12/2026."""
    texto = str(symbol or "").strip()
    if not texto:
        return ""
    m = re.search(r"(\d{2})(\d{2})(\d{2})\s*[CP]\b", texto)
    if not m:
        m = re.search(r"(\d{2})(\d{2})(\d{2})[CP]\d", texto)
    if m:
        yy, mm, dd = (int(g) for g in m.groups())
        if 1 <= mm <= 12 and 1 <= dd <= 31:
            return f"20{yy:02d}-{mm:02d}-{dd:02d}"
    meses = {"jan": 1, "feb": 2, "fev": 2, "mar": 3, "apr": 4, "abr": 4,
             "may": 5, "mai": 5, "jun": 6, "jul": 7, "aug": 8, "ago": 8,
             "sep": 9, "set": 9, "oct": 10, "out": 10, "nov": 11, "dec": 12, "dez": 12}
    m = re.search(r"([A-Za-z]{3})[a-z]*\s+(\d{1,2})[, ]+(\d{4})", texto)
    if m and m.group(1).lower() in meses:
        return f"{int(m.group(3)):04d}-{meses[m.group(1).lower()]:02d}-{int(m.group(2)):02d}"
    m = re.search(r"(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{4})", texto)
    if m and m.group(2).lower() in meses:
        return f"{int(m.group(3)):04d}-{meses[m.group(2).lower()]:02d}-{int(m.group(1)):02d}"
    return parse_expiration(texto)


def parse_expiration(value) -> str:
    """Coluna A: serial do Excel (46366), data ou texto. Retorna 'AAAA-MM-DD' ou o texto."""
    if value is None:
        return ""
    s = str(value).strip()
    if not s:
        return ""
    try:
        serial = float(s.replace(",", "."))
        if 20000 < serial < 80000:  # serial de data do Excel
            from datetime import date, timedelta
            return (date(1899, 12, 30) + timedelta(days=int(serial))).isoformat()
    except ValueError:
        pass
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            from datetime import datetime
            return datetime.strptime(s[:10], fmt).date().isoformat()
        except ValueError:
            continue
    return s


def _norm_inv(p: float) -> float:
    if not (0.0 < p < 1.0):
        return np.nan
    return _NORM.inv_cdf(p)


def _pdf(x: float) -> float:
    return math.exp(-0.5 * x * x) / math.sqrt(2.0 * math.pi)


def compute(df: pd.DataFrame, spot: float) -> pd.DataFrame:
    """Réplica exata das fórmulas W:AK da planilha."""
    out = df.copy()
    out["gex_call"] = out["call_gamma"] * out["call_oi"] * out["call_volume"] * 100 * spot ** 2 * 0.01
    out["gex_put"] = out["put_gamma"] * out["put_oi"] * out["put_volume"] * 100 * spot ** 2 * 0.01
    out["gex"] = out["gex_call"] - out["gex_put"]
    out["dex_call"] = out["call_delta"] * out["call_oi"] * out["call_volume"] * 100
    out["dex_put"] = out["put_delta"] * out["put_oi"] * out["put_volume"] * 100
    out["dex"] = out["dex_call"] + out["dex_put"]

    d1c = out["call_delta"].map(_norm_inv)
    d1p = (out["put_delta"] + 1).map(_norm_inv)

    def vanna(d1, iv, oi):
        return [
            (-_pdf(a) * (a - b) / b * c) if (np.isfinite(a) and b > 0) else 0.0
            for a, b, c in zip(d1, iv, oi)
        ]

    out["vanna_call"] = vanna(d1c, out["call_iv"], out["call_oi"])
    out["vanna_put"] = vanna(d1p, out["put_iv"], out["put_oi"])
    out["vex"] = out["vanna_call"] - out["vanna_put"]
    # Como na planilha (coluna AM): gráfico de VEX exclui IV = 0 em qualquer lado
    out["gex_acumulado"] = out.sort_values("strike")["gex"].cumsum().reindex(out.index)
    out["vex_chart"] = np.where((out["call_iv"] == 0) | (out["put_iv"] == 0), np.nan, out["vex"])
    return out


def summary(res: pd.DataFrame, spot: float) -> dict:
    """Cartões calculados com todos os strikes do vencimento, sem corte."""
    # NET DEX e NET VEX somam todos os strikes do vencimento selecionado,
    # inclusive os que ficavam fora do corte de 196 linhas.
    net_dex = float(res["dex_call"].sum() + res["dex_put"].sum())
    net_vex = float(res["vex"].sum())
    # CALL WALL = strike da maior barra positiva do GEX líquido;
    # PUT WALL  = strike da maior barra negativa (mais abaixo de zero).
    # Sem deslocamento: a linha cai exatamente sobre a maior "escora" do gráfico.
    idx_call = int(np.argmax(res["gex"].values))
    idx_put = int(np.argmin(res["gex"].values))
    call_wall = float(res["strike"].iloc[idx_call])
    put_wall = float(res["strike"].iloc[idx_put])
    # GAMMA ZERO (gamma flip): strike onde o GEX acumulado cruza o zero
    # (interpolado). Strikes de cauda com GEX = 0 deixam o acumulado em zero
    # no início — isso NÃO é cruzamento, então só valem mudanças de sinal
    # entre valores não nulos. Se houver mais de um cruzamento, vale o mais
    # próximo do spot, que é a virada de regime relevante para o preço.
    ordenado = res.sort_values("strike")
    acum = ordenado["gex"].cumsum().values
    strikes_ord = ordenado["strike"].values
    cruzamentos = []
    anterior = None  # (strike, acumulado) do último ponto não nulo
    for strike_i, acum_i in zip(strikes_ord, acum):
        if acum_i == 0:
            continue
        if anterior is not None and (anterior[1] < 0 < acum_i or anterior[1] > 0 > acum_i):
            frac = abs(anterior[1]) / (abs(anterior[1]) + abs(acum_i))
            cruzamentos.append(float(anterior[0] + frac * (strike_i - anterior[0])))
        anterior = (strike_i, acum_i)
    gamma_flip = min(cruzamentos, key=lambda s: abs(s - spot)) if cruzamentos else None
    # Regime no spot = sinal do GEX acumulado até o spot. Não basta olhar se
    # o spot está acima/abaixo da linha: o cruzamento pode ser de + para −.
    acum_no_spot = float(res.loc[res["strike"] <= spot, "gex"].sum())
    return {"spot": spot, "call_wall": call_wall, "put_wall": put_wall,
            "gamma_flip": gamma_flip, "acum_no_spot": acum_no_spot,
            "net_dex": net_dex, "net_vex": net_vex, "net_gex": float(res["gex"].sum())}


def bar_chart(res: pd.DataFrame, col: str, title: str, spot: float,
              call_wall=None, put_wall=None, gamma_flip=None) -> go.Figure:
    d = res.dropna(subset=[col])
    colors = [UP if v >= 0 else DOWN for v in d[col]]
    fig = go.Figure(go.Bar(
        x=d["strike"], y=d[col],
        marker=dict(color=colors, opacity=1.0,
                    line=dict(color=colors, width=1.2)),
        hovertemplate="Strike %{x:,.0f}<br>%{y:,.0f}<extra></extra>"))
    fig.add_vline(x=spot, line_color="#ffffff", line_width=2.5, line_dash="dash",
                  annotation_text="Spot", annotation_position="top")
    if call_wall:
        fig.add_vline(x=call_wall, line_color=UP, line_width=2.5, line_dash="dashdot",
                      annotation_text="Call Wall", annotation_position="top")
    if put_wall:
        fig.add_vline(x=put_wall, line_color=DOWN, line_width=2.5, line_dash="dashdot",
                      annotation_text="Put Wall", annotation_position="top")
    fig.update_layout(
        title=title, xaxis_title="Strike", height=430,
        template="plotly_dark", paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.06)", margin=dict(l=10, r=10, t=50, b=10),
        font=dict(color="#ffffff", size=13),
        xaxis=dict(gridcolor="rgba(255,255,255,0.18)", zerolinecolor="rgba(255,255,255,0.45)"),
        yaxis=dict(gridcolor="rgba(255,255,255,0.18)", zerolinecolor="rgba(255,255,255,0.55)", zerolinewidth=1.5),
        showlegend=False)
    return fig


def net_premium_chart(res: pd.DataFrame) -> go.Figure:
    """Réplica do gráfico NET PREMIUM FLOW da planilha "+Grafico SEMANAL QQQ":
    duas séries por strike, Net das calls (coluna D, verde) e Net das puts
    (coluna O, vermelho), direto do dado importado, sem nenhum cálculo sobre
    os valores. Visual igual ao da planilha: fundo preto, strikes em ordem
    decrescente (maior à esquerda), legenda CALL/PUT e barras finas."""
    d = res.sort_values("strike", ascending=False)
    strikes = [f"{v:,.0f}" if float(v).is_integer() else f"{v:,.2f}" for v in d["strike"]]
    fig = go.Figure()
    fig.add_bar(x=strikes, y=d["call_net"], name="CALL",
                marker=dict(color="#00ff00", opacity=1.0,
                            line=dict(color="#00ff00", width=1)),
                hovertemplate="Strike %{x}<br>CALL %{y:,.2f}<extra></extra>")
    fig.add_bar(x=strikes, y=d["put_net"], name="PUT",
                marker=dict(color="#ff0000", opacity=1.0,
                            line=dict(color="#ff0000", width=1)),
                hovertemplate="Strike %{x}<br>PUT %{y:,.2f}<extra></extra>")
    fig.update_layout(
        title=dict(text="NET PREMIUM FLOW", x=0.01, xanchor="left"),
        height=430, barmode="group", bargap=0.35, bargroupgap=0.1,
        template="plotly_dark", paper_bgcolor="#000000", plot_bgcolor="#000000",
        margin=dict(l=10, r=10, t=60, b=10),
        font=dict(color="#ffffff", size=13),
        xaxis=dict(type="category", categoryorder="array", categoryarray=strikes,
                   tickangle=-90, tickfont=dict(size=11),
                   showgrid=False, zeroline=False),
        yaxis=dict(gridcolor="rgba(255,255,255,0.35)",
                   zerolinecolor="rgba(255,255,255,0.8)", zerolinewidth=1.5),
        legend=dict(orientation="h", yanchor="bottom", y=1.02,
                    xanchor="center", x=0.55, font=dict(size=14)))
    return fig


# ---------------------------------------------------------------- histórico
# Arquivos enviados ficam salvos e sobrevivem ao fechar o app.
# No Streamlit Cloud o disco é temporário: para persistir de verdade, o
# histórico vai para o próprio repositório do GitHub (pasta "historico/"),
# usando os secrets GITHUB_TOKEN e GITHUB_REPO ("usuario/repositorio").
# Sem secrets, salva em pasta local (funciona rodando no seu computador).
HIST_DIR = Path(__file__).with_name("historico_local")


def _gh_config():
    try:
        token = st.secrets.get("GITHUB_TOKEN", "")
        repo = st.secrets.get("GITHUB_REPO", "")
    except Exception:
        token, repo = "", ""
    return token, repo


def _gh_request(method, path, payload=None):
    token, repo = _gh_config()
    url = f"https://api.github.com/repos/{repo}/contents/{path}"
    data = json.dumps(payload).encode() if payload else None
    req = urllib.request.Request(url, data=data, method=method, headers={
        "Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json",
        "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode() or "{}")


def historico_salvar(nome, dados: bytes) -> str:
    carimbo = datetime.now().strftime("%Y%m%d-%H%M%S")
    nome_final = f"{carimbo}_{re.sub(r'[^A-Za-z0-9._-]', '_', nome)}"
    token, repo = _gh_config()
    if token and repo:
        _gh_request("PUT", f"historico/{nome_final}", {
            "message": f"Histórico: {nome_final}",
            "content": base64.b64encode(dados).decode()})
        return f"Salvo no GitHub: historico/{nome_final}"
    HIST_DIR.mkdir(exist_ok=True)
    (HIST_DIR / nome_final).write_bytes(dados)
    return f"Salvo localmente: {nome_final} (configure GITHUB_TOKEN/GITHUB_REPO nos secrets para persistir na nuvem)"


def historico_listar() -> list:
    token, repo = _gh_config()
    if token and repo:
        try:
            itens = _gh_request("GET", "historico")
            return sorted((i["name"] for i in itens if i["type"] == "file"), reverse=True)
        except Exception:
            return []
    if HIST_DIR.exists():
        return sorted((f.name for f in HIST_DIR.iterdir() if f.is_file()), reverse=True)
    return []


def historico_carregar(nome) -> bytes:
    token, repo = _gh_config()
    if token and repo:
        item = _gh_request("GET", f"historico/{nome}")
        return base64.b64decode(item["content"])
    return (HIST_DIR / nome).read_bytes()


def historico_excluir(nome) -> None:
    token, repo = _gh_config()
    if token and repo:
        item = _gh_request("GET", f"historico/{nome}")
        _gh_request("DELETE", f"historico/{nome}",
                    {"message": f"Excluir do histórico: {nome}", "sha": item["sha"]})
    else:
        (HIST_DIR / nome).unlink(missing_ok=True)


def main() -> None:
    st.set_page_config(page_title="QQQ GEX / DEX / Vanna / Net Premium Flow", layout="wide")
    st.title("QQQ — GEX · DEX · Vanna · Net Premium Flow")
    st.caption(
        "Cole os dados da cadeia de opções no mesmo formato da planilha "
        "(até a coluna V: calls A:K, Strike em L, puts M:V) ou envie o arquivo CSV/XLSX.")

    rows = None
    # Formulário: colar/enviar NÃO dispara rerun a cada tecla (evita o erro
    # "removeChild" do frontend do Streamlit ao trocar o layout da página).
    with st.form("importar_dados"):
        tab_paste, tab_upload = st.tabs(["Colar dados", "Enviar arquivo"])
        with tab_paste:
            text = st.text_area("Cole aqui (Ctrl+V) os dados copiados da fonte/planilha",
                                height=160, key="paste")
        with tab_upload:
            up = st.file_uploader("Arquivo CSV ou XLSX no formato da planilha",
                                  type=["csv", "xlsx", "xls", "txt"], key="upload")
        enviado = st.form_submit_button("Calcular GEX / DEX / Vanna / Net Premium Flow")
    if enviado:
        if up is not None:
            try:
                st.success(historico_salvar(up.name, up.getvalue()))
            except Exception as exc:
                st.warning(f"Não consegui salvar no histórico: {exc}")
            rows = parse_upload(up.name, up.getvalue())
        elif text.strip():
            rows = parse_text(text)

    if st.button("Usar dados de exemplo", key="exemplo"):
        example = Path(__file__).with_name("dados_exemplo.csv")
        rows = parse_text(example.read_text(encoding="utf-8"))
        st.session_state["rows"] = rows
    elif rows is not None:
        st.session_state["rows"] = rows
    rows = st.session_state.get("rows")

    arquivos = historico_listar()
    with st.expander(f"Histórico de arquivos salvos ({len(arquivos)})", expanded=False):
        if not arquivos:
            st.caption("Nenhum arquivo salvo ainda. Todo upload é guardado aqui automaticamente.")
        for nome in arquivos:
            col_nome, col_abrir, col_excluir = st.columns([6, 1, 1])
            col_nome.write(nome)
            if col_abrir.button("Abrir", key=f"abrir_{nome}"):
                rows = parse_upload(nome, historico_carregar(nome))
                st.session_state["rows"] = rows
            if col_excluir.button("Excluir", key=f"excluir_{nome}"):
                historico_excluir(nome)
                st.success(f"Excluído da nuvem: {nome}")
                st.rerun()

    if not rows:
        st.info("Importe os dados ou clique em **Usar dados de exemplo** para ver os gráficos.")
        return

    try:
        spot, df = extract(rows)
    except ValueError as exc:
        st.error(str(exc))
        return

    spot = st.number_input("Spot do QQQ (B2 da planilha)", min_value=0.0,
                           value=float(spot) if np.isfinite(spot) else 0.0, step=0.01, key="spot")
    if spot <= 0:
        st.warning("Informe o spot do QQQ para calcular GEX/DEX/Vanna/Net Premium Flow.")
        return

    vencimentos = sorted(v for v in df["vencimento"].dropna().unique() if str(v).strip())
    if len(vencimentos) > 1:
        from datetime import date as _date
        def _rotulo(v):
            try:
                dte = (_date.fromisoformat(str(v)[:10]) - _date.today()).days
            except ValueError:
                return str(v)
            if dte == 0:
                return f"{v} (0DTE — hoje)"
            if dte == 1:
                return f"{v} (1 dia)"
            return f"{v} ({dte} dias)" if dte > 1 else str(v)
        escolha = st.selectbox(
            "Vencimento para analisar",
            options=vencimentos + ["Todos os vencimentos (somar)"],
            format_func=lambda v: _rotulo(v) if v in vencimentos else v,
            index=0, key="vencimento",
            help="O arquivo tem vários vencimentos; escolha qual entra nos gráficos.")
        if escolha != "Todos os vencimentos (somar)":
            df = df[df["vencimento"] == escolha].reset_index(drop=True)
    elif vencimentos:
        st.caption(f"Vencimento: **{vencimentos[0]}**")

    # Para cada vencimento, busca até a linha 500 da planilha: como os dados
    # começam na linha 4, são os primeiros 497 strikes de cada vencimento,
    # usados no cálculo e nos gráficos.
    if len(vencimentos) > 1 and escolha == "Todos os vencimentos (somar)":
        df = df.groupby("vencimento", group_keys=False).head(497).reset_index(drop=True)
    else:
        df = df.head(497).reset_index(drop=True)

    with st.expander(f"Prévia dos dados importados ({len(df)} strikes)", expanded=False):
        st.dataframe(df.head(20), hide_index=True, use_container_width=True)

    res = compute(df, spot)
    if len(vencimentos) > 1 and escolha == "Todos os vencimentos (somar)":
        res = res.groupby("strike", as_index=False).sum(numeric_only=True)
    s = summary(res, spot)
    c1, c2, c3, c4, c5, c6 = st.columns(6)
    c1.metric("QQQ spot", f"{s['spot']:,.2f}")
    c2.metric("Call Wall", f"{s['call_wall']:,.0f}")
    c3.metric("Put Wall", f"{s['put_wall']:,.0f}")
    c4.metric("Net DEX", f"{s['net_dex']:,.0f}")
    c5.metric("Net VEX", f"{s['net_vex']:,.0f}")
    c6.metric("GEX acumulado (total)", f"{s['net_gex']:,.0f}")

    st.plotly_chart(bar_chart(res, "gex", "GEX — Gamma por strike", spot,
                              s["call_wall"], s["put_wall"]),
                    use_container_width=True, config={"displayModeBar": False}, key="chart_gex")
    st.plotly_chart(bar_chart(res, "dex", "DEX — Delta por strike", spot, s["call_wall"], s["put_wall"]),
                    use_container_width=True, config={"displayModeBar": False}, key="chart_dex")
    st.plotly_chart(bar_chart(res, "vex_chart", "VANNA (VEX) — por strike", spot, s["call_wall"], s["put_wall"]),
                    use_container_width=True, config={"displayModeBar": False}, key="chart_vex")
    st.plotly_chart(net_premium_chart(res),
                    use_container_width=True, config={"displayModeBar": False}, key="chart_net_premium")

    st.download_button(
        "Baixar resultados por strike (CSV)",
        data=res.to_csv(index=False).encode("utf-8"),
        file_name="qqq_gex_dex_vanna_netpremium.csv", mime="text/csv")
    st.caption(
        "Cálculos replicados das fórmulas da planilha grafico QQQ (GEX/DEX usam "
        "Gamma/Delta × Open Interest × Volume; Vanna exclui strikes com IV = 0 no gráfico; "
        "Net Premium Flow plota direto o Net das calls da coluna D e o Net das puts da "
        "coluna O por strike, sem fórmula, igual ao gráfico da planilha +Grafico SEMANAL QQQ).")


if __name__ == "__main__":
    main()
