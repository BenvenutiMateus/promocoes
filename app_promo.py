from datetime import datetime
from io import BytesIO
import difflib
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
import pandas as pd
import streamlit as st

# ================= FUNÇÕES =================


def ler_excel_promocao_com_formulas(file, sheet_name="PROMOÇÃO", header_row=0):
  wb = load_workbook(file, data_only=True)
  ws = wb[sheet_name]
  df = pd.DataFrame(ws.values)

  df.columns = df.iloc[header_row]
  df = df.iloc[header_row + 1 :].reset_index(drop=True)
  df = df.loc[:, df.columns.notna()]
  df.columns = df.columns.astype(str)

  return df


def _normalize_merge_key(values):
  normalized = (
      values.astype(str)
      .str.rstrip(",")
      .str.replace(".0", "", regex=False)
      .str.replace("MLB", "", regex=False)
      .str.replace("+T", "", regex=False)
      .str.replace("-1-", "-", regex=False)
      .str.replace("-2-", "-", regex=False)
      .str.replace("AB", "BC", regex=False)
      .str.replace("MH", "BC", regex=False)
      .str.replace("SAN", "BC", regex=False)
      .str.split()
      .str[0]
      .str.strip()
  )
  parts = normalized.str.split("-")
  kit_mask = normalized.str.lower().str.contains("kit", na=False)
  return parts.str[:2].str.join("-").where(
      ~kit_mask,
      parts.str[:3].str.join("-"),
  )


def _auto_detect_header_from_excel(file, sheet_name, max_rows=10):
  try:
    tmp = pd.read_excel(file, sheet_name=sheet_name, header=None, nrows=max_rows)
  except Exception:
    return 0

  aliases = [
      "skc",
      "sku",
      "número do item",
      "numero do item",
      "numero",
      "número",
      "item",
      "id do anúncio",
      "id do anuncio",
      "id",
      "ean",
      "gtin",
      "preço",
      "preco",
      "valor",
  ]

  for i in range(len(tmp)):
    row = tmp.iloc[i].astype(str).str.lower().tolist()
    matches = sum(any(a in c for a in aliases) for c in row)
    if matches >= 1:
      return i
  return 0


def _suggest_column(columns, aliases):
  cols = list(columns)
  lcols = [c.lower() for c in cols]

  # exact
  for a in aliases:
    if a in lcols:
      return cols[lcols.index(a)]

  # contains
  for idx, c in enumerate(lcols):
    for a in aliases:
      if a in c:
        return cols[idx]

  # fuzzy
  for a in aliases:
    m = difflib.get_close_matches(a, lcols, n=1)
    if m:
      return cols[lcols.index(m[0])]

  return None


def _deduplicate_columns(df):
  counts = {}
  new_columns = []
  renamed = {}

  for col in df.columns:
    base = str(col).strip()
    counts[base] = counts.get(base, 0) + 1
    if counts[base] == 1:
      new_columns.append(base)
      continue

    new_name = f"{base}__{counts[base]}"
    new_columns.append(new_name)
    renamed.setdefault(base, []).append(new_name)

  if renamed:
    df = df.copy()
    df.columns = new_columns

  return df, renamed


# ================= APP =================

st.set_page_config("Gerenciador de Promoções", layout="wide")
st.title("📊 Gerenciador de Promoções por Marketplace")

# ================= SIDEBAR =================

with st.sidebar:
  st.header("⚙️ Configuração")

  arquivo_skus = st.file_uploader(
      "1️⃣ Planilha de SKUs / IDs", type=["xlsx", "xls", "csv"]
  )
  arquivo_precos = st.file_uploader(
      "2️⃣ Base de Preços", type=["xlsx", "xls", "csv"]
  )

  if not arquivo_skus or not arquivo_precos:
    st.info("👆 Envie os dois arquivos")
    st.stop()

  # --- Leitura com seleção de sheet / linha de header ---
  st.sidebar.write("### Selecione sheet e linha de cabeçalho (quando aplicável)")

  # SKUs file
  if arquivo_skus.name.lower().endswith(("xls", "xlsx")):
    xls_skus = pd.ExcelFile(arquivo_skus)
    sheet_names_skus = [
        s for s in xls_skus.sheet_names if s.strip().lower() != "hidden"
    ]
    if any(s.lower() == "promoções" for s in sheet_names_skus):
      sheet_skus_sug = next(
          s for s in sheet_names_skus if s.lower() in ("promoções", "Planiha1")
      )
    else:
      sheet_skus_sug = next(
          (
              s
              for s in sheet_names_skus
              if any(w in s.lower() for w in ["sku", "id", "produto", "itens"])
          ),
          sheet_names_skus[0],
      )
    idx_sug = sheet_names_skus.index(sheet_skus_sug)
    sheet_skus = st.selectbox(
        "Sheet (SKUs)", sheet_names_skus, index=idx_sug, key="sheet_skus"
    )

    def _find_best_header(file, sheet, aliases, max_rows=10):
      tmp = pd.read_excel(file, sheet_name=sheet, header=None, nrows=max_rows)
      best = 0
      best_score = 0
      for i in range(len(tmp)):
        row = tmp.iloc[i].astype(str).str.lower().tolist()
        score = sum(any(a in c for a in aliases) for c in row)
        if score > best_score:
          best = i
          best_score = score
      return best

    aliases_header = ["sku", "produto", "item", "skc", "número", "numero"]
    header_skus_sug = _find_best_header(arquivo_skus, sheet_skus, aliases_header)
    header_row_skus_1b = st.number_input(
        "Linha do cabeçalho (SKUs) - 1-based, 0=auto",
        min_value=0,
        max_value=50,
        value=header_skus_sug + 1,
        key="header_skus",
    )
    header_skus = header_row_skus_1b
    df_skus = pd.read_excel(
        arquivo_skus, sheet_name=sheet_skus, header=header_skus
    )
  else:
    header_row_skus_1b = st.number_input(
        "Linha do cabeçalho (SKUs) - 1-based, 0=auto (CSV)",
        min_value=0,
        max_value=50,
        value=0,
        key="header_skus_csv",
    )
    if header_row_skus_1b == 0:
      df_skus = pd.read_csv(arquivo_skus)
    else:
      df_skus = pd.read_csv(arquivo_skus, header=header_row_skus_1b)

  # Preços file
  if arquivo_precos.name.lower().endswith(("xls", "xlsx")):
    xls_precos = pd.ExcelFile(arquivo_precos)
    sheet_names_precos = [
        s for s in xls_precos.sheet_names if s.strip().lower() != "hidden"
    ]

    default_idx = next(
        (
            i
            for i, s in enumerate(sheet_names_precos)
            if s.strip().lower() in ("promoção", "promocao")
        ),
        0,
    )
    sheet_precos = st.selectbox(
        "Sheet (Preços)", sheet_names_precos, index=default_idx, key="sheet_precos"
    )
    header_row_precos_1b = st.number_input(
        "Linha do cabeçalho (Preços) - 1-based, 0=auto",
        min_value=0,
        max_value=50,
        value=0,
        key="header_precos",
    )
    if header_row_precos_1b == 0:
      detected_p = _auto_detect_header_from_excel(arquivo_precos, sheet_precos)
      header_precos = detected_p
      st.sidebar.write(f"Detectado header em linha {detected_p+1} para Preços")
    else:
      header_precos = header_row_precos_1b - 1
    try:
      df_precos = ler_excel_promocao_com_formulas(
          arquivo_precos, sheet_name=sheet_precos, header_row=header_precos
      )
    except Exception:
      df_precos = pd.read_excel(
          arquivo_precos, sheet_name=sheet_precos, header=header_precos
      )
  else:
    header_row_precos_1b = st.number_input(
        "Linha do cabeçalho (Preços) - 1-based, 0=auto (CSV)",
        min_value=0,
        max_value=50,
        value=0,
        key="header_precos_csv",
    )
    if header_row_precos_1b == 0:
      df_precos = pd.read_csv(arquivo_precos)
    else:
      df_precos = pd.read_csv(arquivo_precos, header=header_row_precos_1b - 1)

  df_skus.columns = df_skus.columns.astype(str).str.strip()
  df_precos.columns = df_precos.columns.astype(str).str.strip()

  df_skus, skus_renamed = _deduplicate_columns(df_skus)
  df_precos, precos_renamed = _deduplicate_columns(df_precos)

  skc_col = None

  colunas_remover = [
      "descrição",
      "descricao",
      "valor a receber",
      "peso",
      "frete",
      "taxa",
      "redução",
      "reducao",
      "bruto",
      "publicação",
  ]
  df_precos = df_precos.loc[
      :,
      [
          c
          for c in df_precos.columns
          if not any(r in c.lower() for r in colunas_remover)
      ],
  ]

  marketplaces = [
      "mercado",
      "shopee",
      "shein",
      "magalu",
      "netshoes",
      "kwai",
      "tiktok",
      "mercado livre",
  ]
  df_skus = df_skus.loc[
      :,
      [
          c
          for c in df_skus.columns
          if not any(m in c.lower() for m in marketplaces)
      ],
  ]

  st.success("✅ Arquivos carregados")
  st.divider()

  marketplace = st.selectbox(
      "Marketplace",
      [
          "Mercado Livre",
          "Shopee",
          "Shein",
          "Magalu",
          "Netshoes",
          "Kwai",
          "TikTok",
          "Outro",
      ],
      key="marketplace_select",
  )

  st.sidebar.write("### Mapeamento de colunas (ajuste se necessário)")

  skc_aliases = ["skc"]
  num_item_aliases = [
      "número do item",
      "numero do item",
      "item number",
      "item no",
      "numero item",
  ]
  sku_aliases = ["sku", "id do anúncio", "id do anuncio", "id", "seller id"]

  def _auto_suggest(df, aliases):
    col = _suggest_column(df.columns, aliases)
    if col:
      return col
    for c in df.columns:
      vals = df[c].astype(str).str.upper().str.strip().dropna().unique()
      if any(len(v) >= 6 and v.isalnum() for v in vals[:10]):
        return c
    return None

  sugestao_skc = _auto_suggest(df_skus, skc_aliases)
  sugestao_sku = _auto_suggest(df_skus, sku_aliases)

  if marketplace.lower() == "shein":
    col_skc_sel = st.selectbox(
        "Coluna SKC (se existir)",
        ["(nenhuma)"] + list(df_skus.columns),
        index=(
            1
            + list(df_skus.columns).index(sugestao_skc)
            if sugestao_skc in df_skus.columns
            else 0
        ),
        key="col_skc_sel",
    )
  else:
    col_skc_sel = None

  col_match_skus = st.selectbox(
      "Coluna de match (SKUs)",
      list(df_skus.columns),
      index=(
          list(df_skus.columns).index(sugestao_sku)
          if sugestao_sku in df_skus.columns
          else 0
      ),
      key="col_match_skus_map",
  )

  price_aliases = ["preço", "preco", "valor", "price"]
  sugestao_price = _suggest_column(df_precos.columns, price_aliases)
  sugestao_precos_match = _suggest_column(
      df_precos.columns, sku_aliases + num_item_aliases
  )

  colunas_match_precos = [
      c
      for c in df_precos.columns
      if not any(m in c.lower() for m in marketplaces)
  ]
  col_match_precos = st.selectbox(
      "Coluna de match (Preços)",
      colunas_match_precos,
      index=(
          colunas_match_precos.index(sugestao_precos_match)
          if sugestao_precos_match in colunas_match_precos
          else 0
      ),
      key="col_match_precos_map",
  )


  def _colunas_preco_marketplace(cols, marketplace):
    mkt = marketplace.lower()
    return [c for c in cols if mkt in c.lower()]


  colunas_preco_filtradas = _colunas_preco_marketplace(
      df_precos.columns, marketplace
  )
  if not colunas_preco_filtradas:
    colunas_preco_filtradas = list(df_precos.columns)

  col_preco = st.selectbox(
      "Coluna de Preço",
      colunas_preco_filtradas,
      index=(
          colunas_preco_filtradas.index(sugestao_price)
          if sugestao_price in colunas_preco_filtradas
          else 0
      ),
      key="col_preco_map",
  )

  if col_skc_sel == "(nenhuma)":
    col_skc_sel = None

# ================= PROCESSAMENTO =================

df_skus["ID_BASE"] = df_skus[col_match_skus]

df_skus["_MERGE_KEY"] = df_skus[col_match_skus].astype(str)
df_skus["_MERGE_KEY"] = _normalize_merge_key(df_skus["_MERGE_KEY"])


def _find_skc_col(df):
  for c in df.columns:
    if c.strip().lower() == "skc" or "skc" in c.lower():
      return c
  return None


skc_col = _find_skc_col(df_skus)

try:
  if (
      "col_skc_sel" in locals()
      and col_skc_sel
      and col_skc_sel in df_skus.columns
  ):
    skc_col = col_skc_sel
except Exception:
  pass

df_precos["_MERGE_KEY"] = (
    df_precos[col_match_precos].astype(str).str.replace(r"\\.0$", "", regex=True)
)
df_precos["_MERGE_KEY"] = df_precos["_MERGE_KEY"].str.split(",")
df_precos = df_precos.explode("_MERGE_KEY")
df_precos["_MERGE_KEY"] = _normalize_merge_key(df_precos["_MERGE_KEY"])
df_precos = df_precos.drop_duplicates(subset=["_MERGE_KEY"], keep="first")

collapse_skc = False
collapse_post_merge = False
if marketplace.lower() == "shein":
  collapse_skc = st.sidebar.checkbox(
      "Colapsar linhas idênticas por SKC", value=True
  )

if collapse_skc and marketplace.lower() == "shein":
  if skc_col and skc_col in df_precos.columns:
    before = len(df_precos)


    def _first_nonnull(s):
      s2 = s.dropna()
      return s2.iloc[0] if not s2.empty else s.iloc[0]


    agg_map = {c: "first" for c in df_precos.columns}
    if col_preco in df_precos.columns:
      agg_map[col_preco] = _first_nonnull
    agg_map["_MERGE_KEY"] = "first"

    df_precos = df_precos.groupby(skc_col, as_index=False).agg(agg_map)
  elif skc_col and skc_col in df_skus.columns:
    collapse_post_merge = True

colisoes = set(df_skus.columns) & set(df_precos.columns)
colisoes.discard("_MERGE_KEY")
colisoes.discard("ID_BASE")

df_skus_limpo = df_skus.drop(columns=list(colisoes))
df_merged = df_skus_limpo.merge(df_precos, on="_MERGE_KEY", how="left")
df_merged.drop(columns="_MERGE_KEY", inplace=True)

if "collapse_post_merge" in globals() and collapse_post_merge:
  if skc_col and skc_col in df_merged.columns:


    def _first_nonnull(s):
      s2 = s.dropna()
      return s2.iloc[0] if not s2.empty else s.iloc[0]


    agg_map = {c: "first" for c in df_merged.columns}
    if col_preco in df_merged.columns:
      agg_map[col_preco] = _first_nonnull

    df_merged = df_merged.groupby(skc_col, as_index=False).agg(agg_map)

# ================= TABS =================

tab1, tab2, tab3 = st.tabs(["📋 Dados", "🔗 Match", "⬇️ Download"])

with tab1:
  st.subheader("SKUs")
  st.dataframe(df_skus, use_container_width=True)
  st.subheader("Preços")
  st.dataframe(df_precos, use_container_width=True)

with tab2:
  st.subheader("🔗 Resultado do Match")
  total = len(df_merged)
  matched = df_merged[col_preco].notna().sum()
  nao_matched = df_merged[col_preco].isna().sum()

  c1, c2, c3 = st.columns(3)
  c1.metric("Total SKUs", total)
  c2.metric("Matched", matched)
  c3.metric("Não encontrados", nao_matched)

  st.divider()
  st.dataframe(df_merged, use_container_width=True)
  show_unfounds =  st.checkbox("Mostrar não encontrados")
  if show_unfounds:
      st.dataframe(df_merged[df_merged[col_preco].isna()], use_container_width=True)

with tab3:
  df_final = df_merged.copy()
  df_final[col_preco] = pd.to_numeric(df_final[col_preco], errors="coerce")
  df_final[col_preco] = df_final[col_preco].fillna(0)
  df_final[col_preco] = df_final[col_preco].round(2)

  buffer = BytesIO()

  if marketplace.lower() == "shein":
    # Criação do layout idêntico ao modelo da Shein via openpyxl
    wb = Workbook()
    ws = wb.active
    ws.title = "PROMOÇÃO"

    # Linhas de instruções em vermelho
    instrucoes = [
        "Instruções de preenchimento:",
        "1.SKC: obrigatório;",
        "2.SKU:",
        (
            "① Se o SKC for um produto com preço por tamanho, o SKU é opcional."
            ' Se "SKC+preço promocional" e "SKC+SKU+preço promocional" forem'
            ' preenchidos ao mesmo tempo, o sistema lê apenas a linha de dados'
            ' “SKU+preço promocional”.'
        ),
        (
            "② Se o SKC for um produto com preço sem distinção de tamanho, o SKU"
            " não pode ser preenchido;"
        ),
        (
            "3.Preço promocional: opcional; se não for preenchido, é possível"
            " manter o preço promocional após o upload das informações do"
            " produto."
        ),
        (
            "4.No máximo é possível fazer upload de 20000 linhas de dados, 500"
            " SKCs e 20000 SKUs; se exceder, é necessário reduzir e fazer upload"
            " novamente"
        ),
    ]

    for idx, texto in enumerate(instrucoes, start=1):
      ws.cell(row=idx, column=1, value=texto)
      ws.cell(row=idx, column=1).font = Font(color="FF0000", size=10)

    # Cabeçalho da tabela exatamente como no modelo (Linha 2 ou logo após instruções)
    row_header = len(instrucoes) + 1
    cabeçalhos_shein = [
        "SKC (obrigatório)",
        (
            "sku(opcional para produtos com preço por tamanho; não preencher para"
            " produtos com preço sem distinção de tamanho)"
        ),
        "Preço promocional(no máximo duas casas decimais, exemplo:20.22)",
    ]

    for col_idx, text in enumerate(cabeçalhos_shein, start=1):
      cell = ws.cell(row=row_header, column=col_idx, value=text)
      cell.font = Font(bold=True)

    # Inserção dos dados logo abaixo do cabeçalho
    for r_idx, row in df_final.iterrows():
      val_skc = row[skc_col] if (skc_col and skc_col in df_final.columns) else ""
      val_sku = row["ID_BASE"] if col_match_skus in df_final.columns else ""
      val_preco = row[col_preco]

      current_row = row_header + 1 + r_idx
      ws.cell(row=current_row, column=1, value=val_skc)
      ws.cell(row=current_row, column=2, value=val_sku)
      ws.cell(row=current_row, column=3, value=val_preco)

    wb.save(buffer)
  else:
    # Para outros marketplaces, exportação padrão
    df_export = df_final[["ID_BASE", col_preco]].copy()
    df_export = df_export.rename(
        columns={"ID_BASE": "ID", col_preco: f"Preço {marketplace}"}
    )
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
      df_export.to_excel(writer, index=False)

  st.info(f"📊 {len(df_final)} registros prontos")

  st.download_button(
      "📥 Baixar Excel",
      buffer.getvalue(),
      file_name=f"promo_{marketplace}_{datetime.now():%d%m%Y_%H%M}.xlsx",
      mime=(
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      ),
      use_container_width=True,
      type="primary",
  )