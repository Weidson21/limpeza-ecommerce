from pathlib import Path
from difflib import get_close_matches
import re
import sqlite3
import unicodedata

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import seaborn as sns


# =====================================================================
# 0. CONFIGURACOES
# =====================================================================

PASTA = Path(__file__).resolve().parent
ARQUIVO_ENTRADA = PASTA / "base_vendas_baguncada (1).xlsx"
ARQUIVO_EXCEL = PASTA / "vendas_tratadas_avancado.xlsx"
ARQUIVO_BANCO = PASTA / "vendas_engenharia.db"
ARQUIVO_GRAFICO = PASTA / "relatorio_qualidade_vendas.png"
ARQUIVO_ANALISE = PASTA / "analise_vendas.png"

ABA_ENTRADA = "Vendas"
DATA_REFERENCIA = "2026-12-11"  # Referencia operacional adotada para resolver hoje/ontem.

COLUNAS_ESPERADAS = [
    "ID_Pedido", "Data_Venda", "Cliente", "Produto", "Categoria",
    "Quantidade", "Valor_Unitario", "Desconto", "Status_Pagamento"
]

# Catalogo controlado: os valores finais permitidos para Produto.
PRODUTOS_OFICIAIS = [
    "Whey Protein 900g",
    "Shorts de Treino",
    "Pré-Treino 300g",
    "Barra de Proteína Cx 12un",
    "Camiseta Dry Fit",
    "Legging Fitness",
    "Creatina Monohidratada 300g",
    "Multivitamínico 60 Cápsulas",
    "Coqueteleira 600ml",
    "Granola 800g",
    "Faixa Elástica Kit",
    "BCAA 120 Cápsulas",
    "Pasta de Amendoim 500g",
    "Luva de Treino",
    "Corda de Pular",
]

CATEGORIAS_OFICIAIS = [
    "Suplementos", "Vestuário Esportivo", "Acessórios Fitness", "Alimentos Saudáveis"
]

MAPA_STATUS = {
    "pg": "Pago", "pago": "Pago", "pag": "Pago",
    "pend": "Pendente", "pendente": "Pendente",
    "canc": "Cancelado", "cancel": "Cancelado", "cancelado": "Cancelado",
}

CATEGORIA_POR_PRODUTO = {
    "Whey Protein 900g": "Suplementos",
    "Pré-Treino 300g": "Suplementos",
    "Creatina Monohidratada 300g": "Suplementos",
    "Multivitamínico 60 Cápsulas": "Suplementos",
    "BCAA 120 Cápsulas": "Suplementos",
    "Shorts de Treino": "Vestuário Esportivo",
    "Camiseta Dry Fit": "Vestuário Esportivo",
    "Legging Fitness": "Vestuário Esportivo",
    "Barra de Proteína Cx 12un": "Alimentos Saudáveis",
    "Granola 800g": "Alimentos Saudáveis",
    "Pasta de Amendoim 500g": "Alimentos Saudáveis",
    "Coqueteleira 600ml": "Acessórios Fitness",
    "Faixa Elástica Kit": "Acessórios Fitness",
    "Luva de Treino": "Acessórios Fitness",
    "Corda de Pular": "Acessórios Fitness",
}


# =====================================================================
# 1. FUNCOES UTILITARIAS
# =====================================================================

def texto_seguro(valor):
    """Converte um valor em texto sem transformar NaN em 'nan'."""
    if pd.isna(valor):
        return pd.NA
    texto = str(valor).strip()
    return texto if texto else pd.NA


def remover_acentos_texto(texto):
    """Normaliza acentos para comparacao, sem alterar o valor exibido."""
    texto = unicodedata.normalize("NFKD", str(texto))
    return "".join(c for c in texto if not unicodedata.combining(c))


def chave_comparacao(valor):
    """Cria uma chave simples para comparar textos com acentos/pontuacao."""
    if pd.isna(valor):
        return ""
    texto = remover_acentos_texto(str(valor)).lower()
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def limpar_texto_serie(serie):
    """Remove espacos duplicados e normaliza valores vazios."""
    texto = serie.astype("string").str.strip()
    texto = texto.str.replace(r"\s+", " ", regex=True)
    return texto.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA})


# =====================================================================
# 2. EXTRACT - EXTRACAO E PROFILING
# =====================================================================

def extrair_dados(caminho):
    """Carrega a aba de origem como texto para preservar a entrada original."""
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo nao encontrado: {caminho}")

    try:
        bruto = pd.read_excel(caminho, sheet_name=ABA_ENTRADA, dtype=str)
    except ValueError as exc:
        raise ValueError(f"Aba '{ABA_ENTRADA}' nao encontrada ou planilha invalida: {exc}") from exc
    if bruto.empty:
        raise ValueError("A planilha de entrada nao possui registros.")

    faltantes = [c for c in COLUNAS_ESPERADAS if c not in bruto.columns]
    if faltantes:
        raise ValueError(f"Colunas esperadas nao encontradas: {faltantes}")

    # Mantem somente as colunas do contrato de dados, na ordem definida.
    bruto = bruto[COLUNAS_ESPERADAS].copy()
    bruto.insert(0, "Linha_Origem", np.arange(2, len(bruto) + 2))
    return bruto


def criar_diagnostico(df, etapa):
    """Mede nulos, vazios, distintos e percentual de preenchimento."""
    linhas = []
    total = len(df)

    for coluna in df.columns:
        serie = df[coluna]
        vazios = serie.isna()
        if serie.dtype == "object" or pd.api.types.is_string_dtype(serie):
            vazios = vazios | serie.astype("string").str.strip().eq("").fillna(False)

        qtd_vazios = int(vazios.sum())
        linhas.append({
            "Etapa": etapa,
            "Coluna": coluna,
            "Total_Linhas": total,
            "Valores_Vazios": qtd_vazios,
            "Valores_Preenchidos": total - qtd_vazios,
            "Percentual_Preenchido": round((total - qtd_vazios) / total * 100, 2) if total else 0,
            "Valores_Distintos": int(serie.nunique(dropna=True)),
            "Tipo": str(serie.dtype),
        })

    return pd.DataFrame(linhas)


# =====================================================================
# 3. TRANSFORM - PADRONIZACAO DE CAMPOS
# =====================================================================

def padronizar_id(valor):
    """Padroniza ped-1, #001 e 1 para PED-001; nao inventa IDs ausentes."""
    if pd.isna(valor):
        return pd.NA
    numeros = re.findall(r"\d+", str(valor))
    if not numeros:
        return pd.NA
    numero = int("".join(numeros))
    return f"PED-{numero:03d}"


def padronizar_cliente(valor):
    """Corrige caixa, espacos e ruido de pontuacao sem adivinhar nomes."""
    if pd.isna(valor):
        return pd.NA
    texto = str(valor).strip()
    # Remove simbolos inseridos no meio das palavras: A@RAUJO -> ARAUJO.
    texto = re.sub(r"[@#$%]", "", texto)
    # Outros simbolos viram espaco, preservando letras acentuadas e hifen.
    texto = re.sub(r"[^A-Za-zÀ-ÿ' -]", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto.title() if texto else pd.NA


def padronizar_produto(valor):
    """Mapeia variacoes e erros de digitacao para o catalogo oficial."""
    if pd.isna(valor):
        return pd.NA, "produto_ausente"

    chave = chave_comparacao(valor)
    if not chave:
        return pd.NA, "produto_ausente"

    catalogo = {chave_comparacao(p): p for p in PRODUTOS_OFICIAIS}

    # Alias conhecidos: abreviacoes e nomes alternativos observados na base.
    aliases = {
        "whey 900g": "Whey Protein 900g",
        "shaker 600ml": "Coqueteleira 600ml",
        "whey 900 g": "Whey Protein 900g",
        "short treino": "Shorts de Treino",
        "shorts treino": "Shorts de Treino",
        "legging": "Legging Fitness",
        "creatina 300g": "Creatina Monohidratada 300g",
        "multivitaminico 60 caps": "Multivitamínico 60 Cápsulas",
        "multivitaminico 60 cps": "Multivitamínico 60 Cápsulas",
        "bcaa 120 caps": "BCAA 120 Cápsulas",
        "pasta amendoim 500g": "Pasta de Amendoim 500g",
        "kit faixa elastica": "Faixa Elástica Kit",
        "luvas treino": "Luva de Treino",
        "corda pular": "Corda de Pular",
        "barra proteina cx 12 un": "Barra de Proteína Cx 12un",
    }
    if chave in aliases:
        return aliases[chave], "produto_alias"
    if chave in catalogo:
        return catalogo[chave], "produto_exato"

    # Correspondencia aproximada apenas se a similaridade for suficientemente alta.
    correspondencias = get_close_matches(chave, list(catalogo), n=1, cutoff=0.76)
    if correspondencias:
        candidato = correspondencias[0]
        return catalogo[candidato], "produto_aproximado"

    return str(valor).strip().title(), "produto_nao_catalogado"


def padronizar_categoria(valor, produto):
    """Padroniza categoria; se ausente/desconhecida, tenta inferir pelo produto."""
    categoria_informada = pd.NA
    motivo_informado = "categoria_pendente"

    if not pd.isna(valor):
        chave = chave_comparacao(valor)
        mapa = {
            "suplemento": "Suplementos", "suplementos": "Suplementos",
            "suplem": "Suplementos",
            "vestuario": "Vestuário Esportivo", "vestuario esportivo": "Vestuário Esportivo",
            "vest esportivo": "Vestuário Esportivo",
            "acessorios": "Acessórios Fitness", "acessorios fitness": "Acessórios Fitness",
            "acess fitness": "Acessórios Fitness",
            "alimentos": "Alimentos Saudáveis", "alimento saudavel": "Alimentos Saudáveis",
            "alimentos saudaveis": "Alimentos Saudáveis", "alim saudavel": "Alimentos Saudáveis",
        }
        if chave in mapa:
            categoria_informada, motivo_informado = mapa[chave], "categoria_mapeada"
        else:
            opcoes = {chave_comparacao(c): c for c in CATEGORIAS_OFICIAIS}
            proximas = get_close_matches(chave, list(opcoes), n=1, cutoff=0.78)
            if proximas:
                categoria_informada, motivo_informado = opcoes[proximas[0]], "categoria_aproximada"

    # O catalogo do produto e uma segunda fonte de validacao da categoria.
    categoria_produto = CATEGORIA_POR_PRODUTO.get(produto) if not pd.isna(produto) else None
    if categoria_produto:
        if pd.isna(categoria_informada):
            return categoria_produto, "categoria_inferida_produto"
        if categoria_informada != categoria_produto:
            return categoria_produto, "categoria_corrigida_pelo_produto"
        return categoria_informada, motivo_informado

    if not pd.isna(categoria_informada):
        return categoria_informada, motivo_informado
    return pd.NA, "categoria_pendente"


def converter_data(valor):
    """Interpreta datas textuais e seriais do Excel; relativos exigem referencia."""
    if pd.isna(valor):
        return pd.NaT, "data_ausente"

    texto = str(valor).strip().lower()
    if texto in {"hoje", "ontem"}:
        if DATA_REFERENCIA is None:
            return pd.NaT, "data_relativa_sem_referencia"
        base = pd.Timestamp(DATA_REFERENCIA)
        return (base if texto == "hoje" else base - pd.Timedelta(days=1)), "data_relativa_resolvida"

    # Serial numerico de data do Excel.
    if re.fullmatch(r"\d+(\.0+)?", texto):
        numero = float(texto)
        if 20000 <= numero <= 60000:
            data = pd.to_datetime(numero, unit="D", origin="1899-12-30", errors="coerce")
            return data, "data_serial_excel" if pd.notna(data) else "data_invalida"

    # ISO (AAAA-MM-DD) e interpretado separadamente para evitar inversao do ano/dia.
    if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", texto):
        data = pd.to_datetime(texto, errors="coerce")
        if pd.notna(data):
            return data.normalize(), "data_convertida_iso"

    # Demais formatos seguem o padrao brasileiro: dia primeiro.
    texto_data = texto.replace(".", "/").replace("-", "/")
    data = pd.to_datetime(texto_data, dayfirst=True, errors="coerce")
    if pd.notna(data):
        return data.normalize(), "data_convertida"
    return pd.NaT, "data_invalida"


def converter_moeda(valor):
    """Converte moeda BR/US em float, respeitando o ultimo separador decimal."""
    if pd.isna(valor):
        return np.nan, "valor_ausente"

    texto = str(valor).strip().lower().replace("r$", "").replace(" ", "")
    texto = re.sub(r"[^0-9,.-]", "", texto)
    if not texto or texto in {"-", ".", ","}:
        return np.nan, "valor_invalido"

    if "," in texto and "." in texto:
        if texto.rfind(",") > texto.rfind("."):
            texto = texto.replace(".", "").replace(",", ".")
        else:
            texto = texto.replace(",", "")
    elif "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif texto.count(".") > 1:
        texto = texto.replace(".", "")

    numero = pd.to_numeric(texto, errors="coerce")
    if pd.isna(numero):
        return np.nan, "valor_invalido"
    return float(numero), "valor_convertido"


def converter_quantidade(valor):
    """Extrai quantidade numerica e sinaliza unidades nao reconhecidas."""
    if pd.isna(valor):
        return np.nan, "quantidade_ausente"

    texto = str(valor).strip().lower().replace(",", ".")
    achado = re.search(r"[-+]?\d+(?:\.\d+)?", texto)
    if not achado:
        return np.nan, "quantidade_invalida"

    numero = pd.to_numeric(achado.group(), errors="coerce")
    resto = (texto[:achado.start()] + texto[achado.end():]).strip()
    resto = re.sub(r"[.\s]", "", resto)
    if resto and resto not in {"un", "unidade", "unidades"}:
        return float(numero), "quantidade_com_unidade_revisar"
    return float(numero), "quantidade_convertida"


def padronizar_status(valor):
    if pd.isna(valor):
        return pd.NA, "status_ausente"
    chave = chave_comparacao(valor).replace(" ", "")
    if chave in MAPA_STATUS:
        return MAPA_STATUS[chave], "status_mapeado"
    return pd.NA, "status_desconhecido"


# =====================================================================
# 4. TRANSFORM - APLICACAO E AUDITORIA
# =====================================================================

def transformar_linhas(bruto):
    """Padroniza cada linha sem remover registros e cria trilha de auditoria."""
    df = bruto.copy()
    auditoria = []

    for indice, linha in df.iterrows():
        linha_origem = int(linha["Linha_Origem"])
        novo = {}

        # ID
        novo["ID_Pedido"] = padronizar_id(linha["ID_Pedido"])
        # Cliente
        novo["Cliente"] = padronizar_cliente(linha["Cliente"])
        # Produto
        novo["Produto"], motivo_produto = padronizar_produto(linha["Produto"])
        # Categoria depende tambem do produto ja padronizado.
        novo["Categoria"], motivo_categoria = padronizar_categoria(linha["Categoria"], novo["Produto"])
        # Data
        novo["Data_Venda"], motivo_data = converter_data(linha["Data_Venda"])
        # Numericos
        novo["Quantidade"], motivo_qtd = converter_quantidade(linha["Quantidade"])
        novo["Valor_Unitario"], motivo_preco = converter_moeda(linha["Valor_Unitario"])
        novo["Desconto"], motivo_desconto = converter_moeda(linha["Desconto"])
        # Desconto ausente permanece desconhecido; nao presumimos valor zero.
        # Status
        novo["Status_Pagamento"], motivo_status = padronizar_status(linha["Status_Pagamento"])

        motivos = {
            "Produto": motivo_produto, "Categoria": motivo_categoria,
            "Data_Venda": motivo_data, "Quantidade": motivo_qtd,
            "Valor_Unitario": motivo_preco, "Desconto": motivo_desconto,
            "Status_Pagamento": motivo_status,
        }

        for coluna in COLUNAS_ESPERADAS:
            original = linha[coluna]
            tratado = novo[coluna]
            if coluna == "Data_Venda" and pd.notna(tratado):
                tratado_comparacao = tratado.strftime("%Y-%m-%d")
            else:
                tratado_comparacao = tratado
            if pd.isna(original) and pd.isna(tratado):
                continue
            if str(original).strip() != str(tratado_comparacao).strip():
                auditoria.append({
                    "Linha_Origem": linha_origem,
                    "ID_Pedido": novo["ID_Pedido"],
                    "Coluna": coluna,
                    "Valor_Original": original,
                    "Valor_Padronizado": tratado_comparacao,
                    "Regra_Aplicada": motivos.get(coluna, "padronizacao_textual"),
                })

        novo["Linha_Origem"] = linha_origem
        novo["Motivos_Transformacao"] = "; ".join(f"{k}:{v}" for k, v in motivos.items())
        novo["_Problemas"] = []

        if pd.isna(novo["ID_Pedido"]):
            novo["_Problemas"].append("ID ausente ou invalido")
        if pd.isna(novo["Data_Venda"]):
            novo["_Problemas"].append(motivo_data)
        if pd.isna(novo["Cliente"]):
            novo["_Problemas"].append("cliente ausente")
        if pd.isna(novo["Produto"]) or motivo_produto == "produto_nao_catalogado":
            novo["_Problemas"].append(motivo_produto)
        if pd.isna(novo["Categoria"]):
            novo["_Problemas"].append(motivo_categoria)
        if pd.isna(novo["Quantidade"]):
            novo["_Problemas"].append(motivo_qtd)
        elif novo["Quantidade"] <= 0:
            novo["_Problemas"].append("quantidade_zero_ou_negativa")
        if pd.isna(novo["Valor_Unitario"]):
            novo["_Problemas"].append(motivo_preco)
        elif novo["Valor_Unitario"] <= 0:
            novo["_Problemas"].append("preco_zero_ou_negativo")
        if novo["Desconto"] < 0:
            novo["_Problemas"].append("desconto_negativo")
        if pd.isna(novo["Status_Pagamento"]):
            novo["_Problemas"].append(motivo_status)
        if motivo_qtd == "quantidade_com_unidade_revisar":
            novo["_Problemas"].append("unidade_da_quantidade_revisar")

        saida = {k: novo[k] for k in COLUNAS_ESPERADAS}
        saida.update({
            "Linha_Origem": novo["Linha_Origem"],
            "Motivos_Transformacao": novo["Motivos_Transformacao"],
            "_Problemas": novo["_Problemas"],
        })
        # Linha bruta preservada como referencia para rastreabilidade.
        for coluna in COLUNAS_ESPERADAS:
            saida[f"Original_{coluna}"] = linha[coluna]
        auditoria_linha = None
        # Mantem a ordem original da planilha como chave de rastreio.
        novo_registro = saida
        if indice == 0:
            registros = []
        registros.append(novo_registro)

    return pd.DataFrame(registros), pd.DataFrame(auditoria)


def imputar_numericos_por_produto(df, auditoria):
    """Imputa quantidade/preco ausentes usando estatisticas do mesmo produto.

    So aplica quando ha historico suficiente (>= 5 valores validos por produto).
    Cada imputacao fica registrada na auditoria e marcada no motivo da transformacao.
    """
    resultado = df.copy()
    novas_auditorias = []

    for coluna, estatistica in (("Valor_Unitario", "median"), ("Quantidade", "mode")):
        validos = resultado.dropna(subset=["Produto", coluna])
        for produto, grupo in validos.groupby("Produto"):
            valores = grupo[coluna]
            if len(valores) < 5:
                continue
            if estatistica == "median":
                estimativa = float(valores.median())
            else:
                modas = valores.mode()
                if modas.empty:
                    continue
                estimativa = float(modas.iloc[0])
            mascara = resultado["Produto"].eq(produto) & resultado[coluna].isna()
            for idx in resultado.index[mascara]:
                linha = resultado.loc[idx]
                resultado.at[idx, coluna] = estimativa
                motivo = f"{coluna}:imputado_{estatistica}_por_produto"
                atual = str(resultado.at[idx, "Motivos_Transformacao"])
                resultado.at[idx, "Motivos_Transformacao"] = atual + "; " + motivo
                problemas = linha["_Problemas"] if isinstance(linha["_Problemas"], list) else []
                # Remove somente o alerta de ausencia que foi resolvido pela imputacao.
                problemas = [p for p in problemas if not (p == "valor_ausente" and coluna == "Valor_Unitario")
                             and not (p == "quantidade_ausente" and coluna == "Quantidade")]
                resultado.at[idx, "_Problemas"] = problemas
                novas_auditorias.append({
                    "Linha_Origem": linha["Linha_Origem"],
                    "ID_Pedido": linha["ID_Pedido"],
                    "Coluna": coluna,
                    "Valor_Original": pd.NA,
                    "Valor_Padronizado": estimativa,
                    "Regra_Aplicada": motivo,
                })

    if novas_auditorias:
        auditoria = pd.concat([auditoria, pd.DataFrame(novas_auditorias)], ignore_index=True)
    return resultado, auditoria


def reconciliar_duplicatas(df):
    """Consolida IDs repetidos, preenchendo lacunas sem esconder conflitos."""
    trabalho = df.copy()
    sem_id = trabalho[trabalho["ID_Pedido"].isna()].copy()
    com_id = trabalho[trabalho["ID_Pedido"].notna()].copy()

    consolidados = []
    duplicidades = []

    for id_pedido, grupo in com_id.groupby("ID_Pedido", sort=False):
        registro = grupo.iloc[0].copy()
        conflitos = []

        if len(grupo) > 1:
            for coluna in COLUNAS_ESPERADAS:
                valores = grupo[coluna].dropna().tolist()
                # Valores datetime e numericos sao comparados ja convertidos.
                distintos = []
                for valor in valores:
                    chave = valor.isoformat() if isinstance(valor, pd.Timestamp) else str(valor)
                    if chave not in distintos:
                        distintos.append(chave)
                if len(distintos) == 1:
                    if pd.isna(registro[coluna]) and valores:
                        registro[coluna] = valores[0]
                elif len(distintos) > 1:
                    conflitos.append(coluna)
                    # Nao escolhe silenciosamente: deixa o primeiro valor e registra revisao.

            linhas = grupo["Linha_Origem"].astype(int).tolist()
            duplicidades.append({
                "ID_Pedido": id_pedido,
                "Quantidade_Registros": len(grupo),
                "Linhas_Origem": ", ".join(map(str, linhas)),
                "Tipo_Duplicidade": "Conflitante" if conflitos else "Repeticao_Consolidavel",
                "Colunas_Conflitantes": ", ".join(conflitos),
            })
            registro["Linha_Origem"] = ", ".join(map(str, linhas))
            registro["Motivos_Transformacao"] = str(registro["Motivos_Transformacao"]) + "; reconciliacao_duplicata"
            if conflitos:
                registro["_Problemas"] = list(registro["_Problemas"]) + ["duplicidade_com_conflito: " + ", ".join(conflitos)]

        # Remove alertas de ausencia quando a reconciliacao recuperou o campo.
        problemas = registro["_Problemas"] if isinstance(registro["_Problemas"], list) else []
        mapa_ausencias = {
            "Data_Venda": {"data_ausente", "data_relativa_sem_referencia", "data_invalida"},
            "Cliente": {"cliente ausente"},
            "Produto": {"produto_ausente"},
            "Categoria": {"categoria_pendente"},
            "Quantidade": {"quantidade_ausente", "quantidade_invalida"},
            "Valor_Unitario": {"valor_ausente", "valor_invalido"},
            "Status_Pagamento": {"status_ausente", "status_desconhecido"},
        }
        for campo, alertas in mapa_ausencias.items():
            if pd.notna(registro[campo]):
                problemas = [p for p in problemas if p not in alertas]
        registro["_Problemas"] = problemas
        consolidados.append(registro)

    # IDs ausentes tambem permanecem na base, cada linha como registro independente.
    for _, linha in sem_id.iterrows():
        linha = linha.copy()
        linha["ID_Pedido"] = f"SEM-ID-LINHA-{int(linha['Linha_Origem']):04d}"
        linha["_Problemas"] = list(linha["_Problemas"]) + ["ID gerado tecnicamente; confirmar identificador original"]
        consolidados.append(linha)

    resultado = pd.DataFrame(consolidados)
    resultado["Problemas_Qualidade"] = resultado["_Problemas"].apply(lambda x: "; ".join(x) if x else "")
    resultado["Status_Qualidade"] = np.where(resultado["Problemas_Qualidade"].eq(""), "APROVADO", "REVISAR")
    resultado["Valor_Bruto"] = resultado["Quantidade"] * resultado["Valor_Unitario"]
    resultado["Valor_Liquido"] = resultado["Valor_Bruto"] - resultado["Desconto"]

    # Validacao de desconto: maior que o valor bruto precisa de revisao.
    desconto_excessivo = resultado["Desconto"].notna() & resultado["Valor_Bruto"].notna() & (resultado["Desconto"] > resultado["Valor_Bruto"])
    resultado.loc[desconto_excessivo, "Problemas_Qualidade"] = (
        resultado.loc[desconto_excessivo, "Problemas_Qualidade"].astype(str) + "; desconto_maior_que_valor_bruto"
    ).str.strip("; ")
    resultado.loc[desconto_excessivo, "Status_Qualidade"] = "REVISAR"

    resultado["_Problemas"] = resultado["_Problemas"].apply(lambda x: "; ".join(x) if isinstance(x, list) else str(x))
    resultado = resultado.sort_values("ID_Pedido", kind="stable").reset_index(drop=True)

    return resultado, pd.DataFrame(duplicidades)


# =====================================================================
# 5. QUALITY - RELATORIO E GRAFICOS
# =====================================================================

def resumo_qualidade(bruto, tratado, duplicidades):
    total_origem = len(bruto)
    total_final = len(tratado)
    aprovados = int((tratado["Status_Qualidade"] == "APROVADO").sum())
    revisar = int((tratado["Status_Qualidade"] == "REVISAR").sum())
    return pd.DataFrame([
        {"Indicador": "Linhas recebidas", "Valor": total_origem},
        {"Indicador": "Registros apos reconciliacao", "Valor": total_final},
        {"Indicador": "Linhas consolidadas como duplicatas", "Valor": total_origem - total_final},
        {"Indicador": "Grupos de IDs repetidos", "Valor": len(duplicidades)},
        {"Indicador": "Registros aprovados", "Valor": aprovados},
        {"Indicador": "Registros para revisao", "Valor": revisar},
        {"Indicador": "Percentual aprovado", "Valor": round(aprovados / total_final * 100, 2) if total_final else 0},
        {"Indicador": "Percentual preservado da origem", "Valor": 100.0},
    ])


def gerar_grafico(diagnostico, tratado, caminho):
    """Cria um grafico de preenchimento e outro de status de qualidade."""
    diag_final = diagnostico[diagnostico["Etapa"] == "Depois da transformacao"].copy()
    qualidade = tratado["Status_Qualidade"].value_counts().rename_axis("Status").reset_index(name="Quantidade")

    fig, eixos = plt.subplots(1, 2, figsize=(14, 5))
    sns.barplot(data=diag_final, x="Percentual_Preenchido", y="Coluna", ax=eixos[0], color="steelblue")
    eixos[0].set_title("Preenchimento por coluna")
    eixos[0].set_xlabel("Preenchimento (%)")
    eixos[0].set_ylabel("")
    eixos[0].set_xlim(0, 100)

    sns.barplot(data=qualidade, x="Status", y="Quantidade", ax=eixos[1], color="steelblue")
    eixos[1].set_title("Classificacao de qualidade")
    eixos[1].set_xlabel("")
    eixos[1].set_ylabel("Registros")

    fig.suptitle("Relatorio de qualidade - Pipeline de vendas", fontsize=14)
    fig.tight_layout()
    fig.savefig(caminho, dpi=160, bbox_inches="tight")
    plt.close(fig)


def gerar_analise_vendas(tratado, caminho):
    """Gera graficos comerciais sem inventar estoque ou custo dos produtos."""
    pagos = tratado[
        tratado["Status_Pagamento"].eq("Pago")
        & tratado["Status_Qualidade"].eq("APROVADO")
        & tratado["Quantidade"].gt(0)
    ].copy()
    por_produto = (pagos.groupby("Produto", dropna=False)["Quantidade"]
                   .sum().sort_values(ascending=False).reset_index())
    descontos = float(pagos["Desconto"].fillna(0).sum())
    receita_liquida = float(pagos["Valor_Liquido"].fillna(0).sum())

    fig, eixos = plt.subplots(2, 2, figsize=(16, 11))
    sns.barplot(data=por_produto, x="Quantidade", y="Produto", ax=eixos[0, 0], color="#4472C4")
    eixos[0, 0].set_title("Unidades vendidas por produto (pagas e aprovadas)")
    eixos[0, 0].set_xlabel("Unidades")
    eixos[0, 0].set_ylabel("")

    eixos[0, 1].text(0.5, 0.58, "Dado de estoque indisponível", ha="center", va="center",
                      fontsize=17, weight="bold", color="#9C6500")
    eixos[0, 1].text(0.5, 0.40, "A base não contém saldo inicial, compras ou inventário atual.",
                      ha="center", va="center", wrap=True, fontsize=11)
    eixos[0, 1].set_title("Estoque")
    eixos[0, 1].set_axis_off()

    sns.barplot(x=["Descontos concedidos"], y=[descontos], ax=eixos[1, 0], color="#ED7D31")
    eixos[1, 0].set_title(f"Descontos em pedidos pagos: R$ {descontos:,.2f}")
    eixos[1, 0].set_ylabel("R$")
    eixos[1, 0].set_xlabel("")

    eixos[1, 1].text(0.5, 0.60, "Lucro não calculável", ha="center", va="center",
                      fontsize=17, weight="bold", color="#9C0006")
    eixos[1, 1].text(0.5, 0.40,
                      f"Receita líquida apurada: R$ {receita_liquida:,.2f}\nFalta o custo de compra por produto para calcular lucro.",
                      ha="center", va="center", wrap=True, fontsize=11)
    eixos[1, 1].set_title("Lucro")
    eixos[1, 1].set_axis_off()

    fig.suptitle("Análise de vendas", fontsize=18, weight="bold")
    fig.tight_layout(rect=(0, 0, 1, 0.96))
    fig.savefig(caminho, dpi=180, bbox_inches="tight")
    plt.close(fig)


# =====================================================================
# 6. LOAD - EXCEL E SQLITE
# =====================================================================

def salvar_excel(bruto, tratado, diagnostico, auditoria, duplicidades, resumo, caminho):
    """Exporta uma planilha operacional de vendas, com pendencias separadas."""
    revisar = tratado[tratado["Status_Qualidade"] == "REVISAR"].copy()
    colunas_vendas = [
        "ID_Pedido", "Data_Venda", "Cliente", "Produto", "Categoria",
        "Quantidade", "Valor_Unitario", "Desconto", "Valor_Bruto",
        "Valor_Liquido", "Status_Pagamento", "Status_Qualidade", "Problemas_Qualidade",
    ]
    vendas = tratado[colunas_vendas].copy()
    pendencias = revisar[colunas_vendas].copy()

    with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
        vendas.to_excel(writer, sheet_name="Vendas", index=False)
        pendencias.to_excel(writer, sheet_name="Revisar", index=False)

    # Ajusta largura das colunas para facilitar a leitura no Excel.
    from openpyxl import load_workbook
    wb = load_workbook(caminho)
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo
    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.sheet_view.showGridLines = False
        ws.auto_filter.ref = ws.dimensions
        ws.row_dimensions[1].height = 30
        for celula in ws[1]:
            celula.font = Font(name="Aptos", bold=True, color="FFFFFF", size=10)
            celula.fill = PatternFill("solid", fgColor="17365D")
            celula.alignment = Alignment(vertical="center", wrap_text=True)
        for linha in ws.iter_rows(min_row=2):
            for celula in linha:
                celula.font = Font(name="Aptos", size=10, color="243247")
                celula.alignment = Alignment(vertical="top", wrap_text=False)
        # Tabelas com filtros e faixas alternadas facilitam a leitura no Excel.
        if ws.max_row > 1 and ws.max_column > 0:
            ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
            nome = "Tabela" + re.sub(r"[^A-Za-z0-9]", "", ws.title)
            tabela = Table(displayName=nome[:240], ref=ref)
            tabela.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False,
                                                  showLastColumn=False, showRowStripes=True,
                                                  showColumnStripes=False)
            ws.add_table(tabela)
        indices = {cel.value: cel.column for cel in ws[1]}
        if "Data_Venda" in indices:
            for row in range(2, ws.max_row + 1):
                ws.cell(row, indices["Data_Venda"]).number_format = "dd/mm/yyyy"
        for nome_col in ("Valor_Unitario", "Desconto", "Valor_Bruto", "Valor_Liquido"):
            if nome_col in indices:
                for row in range(2, ws.max_row + 1):
                    ws.cell(row, indices[nome_col]).number_format = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
        if "Status_Qualidade" in indices:
            col = indices["Status_Qualidade"]
            for row in range(2, ws.max_row + 1):
                cel = ws.cell(row, col)
                cel.fill = PatternFill("solid", fgColor="E2F0D9" if cel.value == "APROVADO" else "FCE4D6")
        for coluna in ws.columns:
            letra = coluna[0].column_letter
            maior = max((len(str(c.value)) if c.value is not None else 0) for c in coluna[:200])
            ws.column_dimensions[letra].width = min(max(maior + 2, 12), 42)
    wb.save(caminho)


def salvar_sqlite(bruto, tratado, diagnostico, auditoria, duplicidades, caminho):
    """Carrega as camadas em tabelas SQLite, substituindo a execucao anterior."""
    with sqlite3.connect(caminho) as conexao:
        bruto.to_sql("staging_vendas", conexao, if_exists="replace", index=False)
        tratado.drop(columns=["_Problemas"], errors="ignore").to_sql("vendas_padronizadas", conexao, if_exists="replace", index=False)
        tratado[tratado["Status_Qualidade"] == "REVISAR"].drop(columns=["_Problemas"], errors="ignore").to_sql("vendas_revisar", conexao, if_exists="replace", index=False)
        diagnostico.to_sql("diagnostico_colunas", conexao, if_exists="replace", index=False)
        auditoria.to_sql("auditoria_correcoes", conexao, if_exists="replace", index=False)
        duplicidades.to_sql("duplicidades", conexao, if_exists="replace", index=False)


# =====================================================================
# 7. ORQUESTRACAO
# =====================================================================

def main():
    print("=" * 68)
    print("INICIANDO PIPELINE AVANCADO DE ENGENHARIA DE DADOS")
    print("=" * 68)

    # EXTRACT
    bruto = extrair_dados(ARQUIVO_ENTRADA)
    print(f"\n[EXTRACT] {len(bruto)} linhas carregadas da planilha original.")

    # PROFILE inicial
    diag_antes = criar_diagnostico(bruto[COLUNAS_ESPERADAS], "Antes da transformacao")

    # TRANSFORM
    linhas_transformadas, auditoria = transformar_linhas(bruto)
    linhas_transformadas, auditoria = imputar_numericos_por_produto(linhas_transformadas, auditoria)
    tratado, duplicidades = reconciliar_duplicatas(linhas_transformadas)
    diag_depois = criar_diagnostico(tratado[COLUNAS_ESPERADAS], "Depois da transformacao")
    diagnostico = pd.concat([diag_antes, diag_depois], ignore_index=True)

    # Mantem os calculos de qualidade para classificacao dos registros.
    resumo = resumo_qualidade(bruto, tratado, duplicidades)

    # Gera somente a planilha limpa.
    salvar_excel(bruto, tratado, diagnostico, auditoria, duplicidades, resumo, ARQUIVO_EXCEL)


if __name__ == "__main__":
    main()
