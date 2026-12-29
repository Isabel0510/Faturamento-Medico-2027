import io
import hashlib
import re
import unicodedata
from datetime import date
from html import escape
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from difflib import SequenceMatcher

import pandas as pd
import streamlit as st
import requests
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# ============================================================
# CONFIGURAÇÃO
# ============================================================
NOME_SISTEMA = "Sistema de Validação e Faturamento Médico"
VERSAO = "6.2-2027"
PARSER_VERSION = "3.22-crm-alerta"

st.set_page_config(page_title=NOME_SISTEMA, page_icon="📊", layout="wide")

# ============================================================
# FUNÇÕES BÁSICAS
# ============================================================
def normalizar_texto(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    texto = str(valor).strip().lower()
    texto = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii")
    texto = re.sub(r"[^a-z0-9]+", " ", texto)
    return re.sub(r"\s+", " ", texto).strip()


def converter_numero(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return 0.0
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor).strip().replace("R$", "").replace(" ", "")
    if not texto:
        return 0.0
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except Exception:
        return 0.0


def formatar_moeda(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return "—"
    texto = f"{float(valor):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def formatar_numero(valor, casas=0):
    return f"{float(valor):,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def normalizar_codigo(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if isinstance(valor, (int, float)) and float(valor).is_integer():
        return str(int(valor))
    texto = str(valor).strip().upper().replace(" ", "")
    if re.fullmatch(r"\d+[\.,]0", texto):
        texto = texto[:-2]
    return texto


def competencia_valida(texto):
    return bool(re.fullmatch(r"(0[1-9]|1[0-2])/\d{4}", str(texto).strip()))


def proximo(a, b, tolerancia=0.02):
    return abs(float(a) - float(b)) <= tolerancia


# ============================================================
# IDENTIFICAÇÃO DO USUÁRIO E PERFIS DE ACESSO
# ============================================================
def usuarios_configurados():
    try:
        return st.secrets["usuarios"]
    except Exception:
        return {}


def obter_usuario_por_nome(nome_selecionado):
    usuarios = usuarios_configurados()
    nome_n = str(nome_selecionado or "").strip()

    for usuario_id, config in usuarios.items():
        nome = str(config.get("nome", usuario_id)).strip()

        if nome == nome_n:
            return {
                "login": str(usuario_id),
                "nome": nome,
                "perfil": str(config.get("perfil", "Lançador")),
            }

    return None


def usuario_logado_nome():
    return st.session_state.get("usuario_nome", "")


def usuario_logado_perfil():
    return st.session_state.get("usuario_perfil", "")


def fazer_logout():
    chaves = [
        "autenticado", "usuario_login", "usuario_nome", "usuario_perfil",
        "previa_faturamento_drive", "confirmar_substituicao_drive", "confirmar_soma_drive"
    ]
    st.session_state.clear()
    st.rerun()


def exigir_login():
    if st.session_state.get("autenticado", False):
        return

    _, centro, _ = st.columns([1, 1.75, 1])
    with centro:
        with st.container(border=True):
            st.title("Faturamento Médico")
            st.caption("ICISMEP · SERMEP | 2027")
            st.write(
                "Selecione seu nome para continuar. "
                "Essa identificação será usada no histórico dos lançamentos."
            )

            usuarios = usuarios_configurados()

            if not usuarios:
                st.error("Nenhum usuário foi configurado nos Secrets do Streamlit.")
                st.code(
                    '[usuarios.isabel]\n'
                    'nome = "Isabel Resende de Almeida"\n'
                    'perfil = "Administrador"'
                )
                st.stop()

            nomes = sorted(
                [
                    str(config.get("nome", usuario_id)).strip()
                    for usuario_id, config in usuarios.items()
                ]
            )

            nome_selecionado = st.selectbox(
                "Nome",
                ["Selecione seu nome..."] + nomes,
                index=0,
            )

            continuar = st.button(
                "Continuar",
                type="primary",
                use_container_width=True,
            )

            if continuar:
                if nome_selecionado == "Selecione seu nome...":
                    st.warning("Selecione seu nome para continuar.")
                else:
                    usuario = obter_usuario_por_nome(nome_selecionado)

                    if usuario is None:
                        st.error("Não foi possível identificar o usuário selecionado.")
                    else:
                        st.session_state["autenticado"] = True
                        st.session_state["usuario_login"] = usuario["login"]
                        st.session_state["usuario_nome"] = usuario["nome"]
                        st.session_state["usuario_perfil"] = usuario["perfil"]
                        st.rerun()

    st.stop()


def paginas_permitidas(perfil):
    todas = [
        "🏠 Início", "📤 Novo relatório", "🩺 Conferência de médicos e CRM", "🔍 Análise",
        "💰 Faturamento", "👨‍⚕️ Pesquisa de médicos",
        "📚 Histórico", "⚙️ Configurações"
    ]

    permissoes = {
        "Lançador": [
            "🏠 Início", "📤 Novo relatório", "🩺 Conferência de médicos e CRM",
            "🔍 Análise", "💰 Faturamento",
            "👨‍⚕️ Pesquisa de médicos", "📚 Histórico"
        ],
        "Validador": [
            "🏠 Início", "📤 Novo relatório", "🩺 Conferência de médicos e CRM",
            "🔍 Análise",
            "👨‍⚕️ Pesquisa de médicos", "📚 Histórico"
        ],
        "Administrador": todas,
    }

    return permissoes.get(perfil, ["🏠 Início"])

# ============================================================
# CRM E PROFISSIONAL
# ============================================================
def limpar_crm(valor):
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return ""
    if isinstance(valor, (int, float)) and float(valor).is_integer():
        return str(int(valor))
    texto = str(valor).strip()
    return texto[:-2] if re.fullmatch(r"\d+\.0", texto) else texto


def chave_crm(valor):
    return re.sub(r"\D", "", limpar_crm(valor))


def crm_valido(valor):
    return 4 <= len(chave_crm(valor)) <= 10


def chave_profissional(nome, crm):
    """
    Identificador interno do profissional.

    - Se houver CRM válido, usa somente os dígitos do CRM.
    - Se o CRM estiver vazio ou inválido, usa o nome normalizado como chave provisória.
      Assim profissionais sem CRM não são descartados nem agrupados todos
      em uma única chave vazia.
    """
    crm_id = chave_crm(crm)
    if crm_valido(crm):
        uf = re.search(r"\b(AC|AL|AP|AM|BA|CE|DF|ES|GO|MA|MT|MS|MG|PA|PB|PR|PE|PI|RJ|RN|RS|RO|RR|SC|SP|SE|TO)\b", limpar_crm(crm).upper())
        return f"{uf.group(1)}:{crm_id}" if uf else crm_id

    nome_id = normalizar_texto(nome)
    return f"SEMCRM::{nome_id}" if nome_id else ""


def profissional_valido(nome, crm):
    nome_n = normalizar_texto(nome)

    if not nome_n or len(nome_n) < 4 or not re.search(r"[a-z]", nome_n):
        return False

    # Evita que cabeçalhos, totais ou linhas de empresas/clínicas sejam
    # interpretados como profissionais quando o CRM estiver em branco.
    invalidos = [
        "profissionais", "profissional", "nome completo",
        "soma", "subtotal", "total", "total geral",
        "quantidade total", "qtd total", "quant total",
        "valor total", "relatorio", "servicos medicos", "municipio",
        "competencia", "consolidado", "clinica", "empresa", "prestador",
        "desconto", "retencao", "imposto", "iss", "inss"
    ]

    if any(nome_n.startswith(normalizar_texto(x)) for x in invalidos):
        return False

    # A divergência de CRM é um alerta. O leitor exige evidência de
    # produção ou valor quando o número estiver vazio ou inválido.
    return True

# ============================================================
# CABEÇALHO PRINCIPAL
# ============================================================
def linha_e_cabecalho(linha):
    textos = [normalizar_texto(v) for v in linha]
    tem_profissional = any("profission" in t for t in textos)
    tem_crm = any(t == "crm" or t.startswith("crm ") for t in textos)
    return tem_profissional and tem_crm


def localizar_coluna_profissional(linha):
    for i, valor in enumerate(linha):
        if "profission" in normalizar_texto(valor):
            return i
    return None


def localizar_coluna_crm(linha):
    for i, valor in enumerate(linha):
        t = normalizar_texto(valor)
        if t == "crm" or t.startswith("crm "):
            return i
    return None


def localizar_coluna_exata(linha, nomes):
    nomes_n = {normalizar_texto(n) for n in nomes}
    for i, valor in enumerate(linha):
        if normalizar_texto(valor) in nomes_n:
            return i
    return None


def localizar_colunas_modelo_generico(cabecalho):
    return {
        "codigo": localizar_coluna_exata(cabecalho, ["cod do vinculo", "codigo do vinculo", "cod vinculo", "codigo", "cod"]),
        "servico": localizar_coluna_exata(cabecalho, ["vinculo contratual utilizado", "vinculo contratual", "servico", "atividade"]),
        "unidade": localizar_coluna_exata(cabecalho, ["unidade de medida", "unid de medida"]),
        "quantidade": localizar_coluna_exata(cabecalho, ["quant", "quantidade", "qtd"]),
        "valor_unitario": localizar_coluna_exata(cabecalho, ["valor unit", "valor unitario", "valor da unidade"]),
        "valor_bruto": localizar_coluna_exata(cabecalho, ["valor total", "valor bruto", "total bruto"]),
        "valor_final": localizar_coluna_exata(cabecalho, ["valor total final", "valor liquido", "valor final"]),
    }

# ============================================================
# PRODUÇÃO
# ============================================================
def classificar_unidade_medida(valor):
    t = normalizar_texto(valor)
    if "interconsulta" in t: return "Interconsultas"
    if "pacote" in t: return "Pacotes"
    if "plantao" in t: return "Plantoes"
    if "procedimento" in t: return "Procedimentos"
    if "exame" in t or "laudo" in t: return "Exames"
    if "consulta" in t: return "Consultas"
    if t == "hora" or "horas" in t or t.startswith("hora "): return "Horas"
    if t == "mes" or "mensal" in t or t.startswith("mes "): return "Meses"
    if t == "dia" or "diaria" in t or t.startswith("dia "): return "Dias"
    return None


def unidade_por_campo(campo):
    return {
        "Plantoes": "PLANTÃO", "Consultas": "CONSULTA", "Procedimentos": "PROCEDIMENTO",
        "Exames": "EXAME", "Interconsultas": "INTERCONSULTA", "Pacotes": "PACOTE", "Horas": "HORA",
        "Meses": "MÊS", "Dias": "DIA"
    }.get(campo, "")


def ler_valor_monetario(planilha, numero_linha, coluna):
    """
    Lê valores monetários em relatórios onde o cabeçalho fica sobre uma
    coluna com 'R$' e o número aparece na coluna imediatamente à direita.

    Exemplo:
        coluna K -> "R$"
        coluna L -> 28.400,00

    Mantém compatibilidade com relatórios em que o número já está na
    própria coluna detectada.
    """
    if coluna is None:
        return 0.0

    if coluna < 0 or coluna >= planilha.shape[1]:
        return 0.0

    valor_original = planilha.iat[numero_linha, coluna]
    convertido = converter_numero(valor_original)

    if abs(convertido) > 0:
        return convertido

    texto_original = "" if pd.isna(valor_original) else str(valor_original).strip().upper()
    pode_deslocar = (
        not texto_original
        or texto_original in {"R$", "R＄", "$", "RS"}
    )

    if not pode_deslocar:
        return convertido

    # Alguns relatórios separam "R$" e o número em células distintas.
    # Procura somente nas duas colunas seguintes para não capturar
    # valores de outro campo distante.
    for deslocamento in (1, 2):
        candidata = coluna + deslocamento
        if candidata >= planilha.shape[1]:
            break

        valor_candidato = planilha.iat[numero_linha, candidata]

        if valor_parece_numerico(valor_candidato):
            numero = converter_numero(valor_candidato)
            if abs(numero) > 0:
                return numero

        texto_candidato = "" if pd.isna(valor_candidato) else str(valor_candidato).strip().upper()

        # Se houver outro marcador de moeda, continua procurando a próxima.
        if texto_candidato in {"R$", "R＄", "$", "RS", ""}:
            continue

        # Encontrou outro conteúdo textual: não atravessa para outro campo.
        break

    return convertido


def valor_parece_numerico(valor):
    """
    Identifica números reais da planilha sem confundir textos de data/turno
    como '12/09/2026 - Diurno' com quantidade.
    """
    if valor is None:
        return False

    if isinstance(valor, bool):
        return False

    if isinstance(valor, (int, float)):
        try:
            return not pd.isna(valor)
        except Exception:
            return True

    texto = str(valor).strip()

    if not texto:
        return False

    texto = (
        texto
        .replace("R$", "")
        .replace(" ", "")
    )

    # Aceita números no padrão brasileiro e internacional, mas somente
    # quando a célula inteira representa um número.
    return bool(
        re.fullmatch(
            r"-?\d+(?:[.,]\d+)?",
            texto,
        )
    )


def pontuar_coluna_quantidade(
    planilha,
    linha_cabecalho,
    coluna,
):
    """
    Conta quantos valores numéricos aparecem logo abaixo do cabeçalho.
    Para ao encontrar uma linha de SOMA, evitando invadir o bloco seguinte.
    """
    if coluna < 0 or coluna >= planilha.shape[1]:
        return -1

    inicio = linha_cabecalho + 1
    fim = min(
        len(planilha),
        linha_cabecalho + 18,
    )

    pontos = 0

    for linha in range(inicio, fim):
        textos_linha = [
            normalizar_texto(v)
            for v in planilha.iloc[linha].tolist()
        ]

        if any(
            t.startswith("soma")
            for t in textos_linha
            if t
        ):
            break

        valor = planilha.iat[
            linha,
            coluna,
        ]

        if valor_parece_numerico(valor):
            pontos += 1

    return pontos


def ajustar_coluna_quantidade(
    planilha,
    linha_cabecalho,
    coluna_detectada,
    colunas_valor_unitario=None,
):
    """
    Corrige relatórios com cabeçalhos deslocados/mesclados.

    Regra principal:
    - quando existe uma coluna de VALOR UNITÁRIO logo à direita,
      a quantidade fica imediatamente à esquerda dela.

    Isso evita confundir o próprio VALOR UNITÁRIO com a quantidade.
    """
    colunas_valor_unitario = (
        colunas_valor_unitario
        or []
    )

    # Prioridade: estrutura QUANTIDADE | VALOR UNITÁRIO.
    candidatos_valor = [
        coluna
        for coluna in colunas_valor_unitario
        if (
            coluna > coluna_detectada
            and coluna - coluna_detectada <= 3
        )
    ]

    if candidatos_valor:
        coluna_valor = min(
            candidatos_valor
        )
        coluna_quantidade = (
            coluna_valor - 1
        )

        if coluna_quantidade >= 0:
            return coluna_quantidade

    # Fallback para relatórios sem valor unitário identificado.
    candidatos = [
        coluna_detectada,
    ]

    if coluna_detectada + 1 < planilha.shape[1]:
        candidatos.append(
            coluna_detectada + 1
        )

    pontuacoes = {
        coluna: pontuar_coluna_quantidade(
            planilha,
            linha_cabecalho,
            coluna,
        )
        for coluna in candidatos
    }

    melhor = max(
        candidatos,
        key=lambda coluna: (
            pontuacoes[coluna],
            -abs(
                coluna - coluna_detectada
            ),
        ),
    )

    return melhor


def localizar_colunas_producao_multilinha(planilha, linha_cabecalho):
    resultado = {k: [] for k in [
        "Plantoes", "Consultas", "Procedimentos", "Exames", "Interconsultas",
        "Pacotes", "Horas", "Meses", "Dias", "Valor unitario", "Valor bruto", "Valor final"
    ]}
    fim = min(linha_cabecalho + 6, len(planilha))

    for coluna in range(planilha.shape[1]):
        textos = [normalizar_texto(planilha.iat[linha, coluna]) for linha in range(linha_cabecalho, fim)]
        for t in textos:
            if not t:
                continue
            # Quantitativos: aceita variações como "QUANT. DE 5 HORAS",
            # "QUANT. DE MÊS" e "QUANT. DE PLANTÃO".
            tem_quant = ("quant" in t or "qtd" in t or "quantidade" in t)

            if (tem_quant and "hora" in t) or t == "horas":
                resultado["Horas"].append(coluna)
            if (tem_quant and "plantao" in t) or t == "plantoes":
                resultado["Plantoes"].append(coluna)
            if (tem_quant and "interconsulta" in t) or t == "interconsultas":
                resultado["Interconsultas"].append(coluna)
            if (tem_quant and "pacote" in t) or "pacote de consulta" in t or "pacote consultas" in t or t == "pacotes":
                resultado["Pacotes"].append(coluna)
            if ((tem_quant and "consulta" in t) or t == "consultas") and "interconsulta" not in t and "pacote" not in t:
                resultado["Consultas"].append(coluna)
            if (tem_quant and "procedimento" in t) or t == "procedimentos":
                resultado["Procedimentos"].append(coluna)
            if (tem_quant and "exame" in t) or t == "exames":
                resultado["Exames"].append(coluna)
            if (tem_quant and re.search(r"\bmes(?:es)?\b", t)) or t == "meses":
                resultado["Meses"].append(coluna)
            if (tem_quant and re.search(r"\bdia(?:s)?\b", t)) or t == "dias":
                resultado["Dias"].append(coluna)

            # Valor unitário: não depende mais de frases exatas. Isso cobre
            # "VALOR MÊS", "VALOR DE 5 HORAS" e "VALOR PLANTÃO" sem
            # confundir com VALOR TOTAL/FINAL/BRUTO ou descontos.
            eh_valor_unitario = (
                t.startswith("valor")
                and not any(
                    termo in t
                    for termo in [
                        "total", "final", "bruto", "liquido", "desconto"
                    ]
                )
            )

            if eh_valor_unitario:
                resultado["Valor unitario"].append(coluna)
            if t in ["valor total final", "valor final", "valor liquido"]: resultado["Valor final"].append(coluna)
            elif t in ["valor total", "valor bruto", "total bruto"]: resultado["Valor bruto"].append(coluna)

    # Em alguns relatórios FHEMIG, o título da quantidade fica em uma
    # célula mesclada à esquerda da coluna onde estão os números.
    # Ajustamos apenas as colunas de produção; valores financeiros mantêm
    # a posição original.
    campos_quantidade = [
        "Plantoes",
        "Consultas",
        "Procedimentos",
        "Exames",
        "Interconsultas",
        "Pacotes",
        "Horas",
        "Meses",
        "Dias",
    ]

    for campo in campos_quantidade:
        corrigidas = []

        for coluna in resultado[campo]:
            corrigidas.append(
                ajustar_coluna_quantidade(
                    planilha,
                    linha_cabecalho,
                    coluna,
                    resultado["Valor unitario"],
                )
            )

        resultado[campo] = corrigidas

    for campo in resultado:
        resultado[campo] = list(
            dict.fromkeys(
                resultado[campo]
            )
        )

    return resultado

# ============================================================
# NOVO: CÓDIGOS NO TÍTULO DAS ATIVIDADES
# ============================================================
def extrair_codigo_servico_titulo(valor):
    """Ex.: '50. VIDEOLARINGOSCOPIA' -> ('50', 'VIDEOLARINGOSCOPIA')."""
    if valor is None or (isinstance(valor, float) and pd.isna(valor)):
        return "", ""
    texto = str(valor).strip()
    padroes = [
        r"^\s*(\d+(?:[\.,]\d+)?)\s*[\.\-\)]\s*(.+?)\s*$",
        r"^\s*(\d{1,4})\s+([A-Za-zÀ-ÿ].+?)\s*$",
    ]
    for padrao in padroes:
        m = re.match(padrao, texto)
        if m and re.search(r"[A-Za-zÀ-ÿ]", m.group(2)):
            return normalizar_codigo(m.group(1)), m.group(2).strip()
    return "", ""


def localizar_titulo_atividade(planilha, linha_cabecalho, coluna_quantidade):
    """Procura o título numerado da atividade na mesma coluna ou até 2 colunas à esquerda."""
    inicio = max(0, linha_cabecalho - 4)
    fim = min(len(planilha), linha_cabecalho + 5)
    for coluna in [coluna_quantidade, coluna_quantidade - 1, coluna_quantidade - 2]:
        if coluna < 0 or coluna >= planilha.shape[1]:
            continue
        for linha in range(inicio, fim):
            codigo, servico = extrair_codigo_servico_titulo(planilha.iat[linha, coluna])
            if codigo:
                return codigo, servico
    return "", ""


def encontrar_coluna_valor_associada(planilha, linha_cabecalho, coluna_quantidade):
    fim = min(len(planilha), linha_cabecalho + 6)
    for coluna in [coluna_quantidade + 1, coluna_quantidade + 2]:
        if coluna >= planilha.shape[1]:
            continue
        for linha in range(linha_cabecalho, fim):
            t = normalizar_texto(planilha.iat[linha, coluna])
            if t.startswith("valor ") or t in ["valor", "valor unit", "valor unitario"]:
                return coluna
    return None


def extrair_atividades_largas(planilha, numero_linha, linha_cabecalho, colunas_producao, nome, crm, nome_arquivo, nome_aba):
    atividades = []
    for campo in ["Plantoes", "Consultas", "Procedimentos", "Exames", "Interconsultas", "Pacotes", "Horas", "Meses", "Dias"]:
        for coluna_qtd in colunas_producao[campo]:
            quantidade = converter_numero(planilha.iat[numero_linha, coluna_qtd])
            if quantidade == 0:
                continue

            codigo, servico = localizar_titulo_atividade(planilha, linha_cabecalho, coluna_qtd)
            coluna_valor = encontrar_coluna_valor_associada(planilha, linha_cabecalho, coluna_qtd)
            valor_unitario = ler_valor_monetario(
                planilha, numero_linha, coluna_valor
            )

            atividades.append({
                "Profissional": str(nome).strip(),
                "CRM": limpar_crm(crm),
                "CRM_ID": chave_profissional(nome, crm),
                "Codigo": codigo,
                "Servico": servico,
                "Tipo": campo,
                "Unidade de medida": unidade_por_campo(campo),
                "Quantidade": quantidade,
                "Valor unitario": valor_unitario,
                "Valor bruto": 0.0,
                "Valor final": 0.0,
                "Arquivo": nome_arquivo,
                "Aba": nome_aba,
                "Linha do Excel": numero_linha + 1,
            })
    return atividades

# ============================================================
# LEITURA DO RELATÓRIO
# ============================================================
def engine_planilha_por_nome(nome_arquivo):
    """Retorna o engine do pandas conforme o formato do relatório."""
    extensao = str(nome_arquivo or "").strip().lower().rsplit(".", 1)[-1]

    if extensao in {"xlsx", "xlsm"}:
        return "openpyxl"
    if extensao == "ods":
        return "odf"

    raise ValueError(
        "Formato não suportado. Envie um arquivo Excel (.xlsx/.xlsm) ou ODS (.ods)."
    )


def abrir_planilha_pandas(arquivo_bytes, nome_arquivo, sheet_name=None, header=None, dtype=object):
    """Abre Excel ou ODS a partir dos bytes do upload."""
    engine = engine_planilha_por_nome(nome_arquivo)
    try:
        return pd.read_excel(
            io.BytesIO(arquivo_bytes),
            sheet_name=sheet_name,
            header=header,
            dtype=dtype,
            engine=engine,
        )
    except ImportError as erro:
        if engine == "odf":
            raise RuntimeError(
                "Para abrir arquivos ODS, adicione 'odfpy' ao requirements.txt do aplicativo."
            ) from erro
        raise


def listar_abas_planilha(arquivo_bytes, nome_arquivo):
    """Lista abas de arquivos Excel ou ODS."""
    engine = engine_planilha_por_nome(nome_arquivo)
    try:
        excel = pd.ExcelFile(io.BytesIO(arquivo_bytes), engine=engine)
        return excel.sheet_names
    except ImportError as erro:
        if engine == "odf":
            raise RuntimeError(
                "Para abrir arquivos ODS, adicione 'odfpy' ao requirements.txt do aplicativo."
            ) from erro
        raise

def linha_tem_producao_larga(planilha, numero_linha, colunas_prod):
    """Retorna True quando a linha possui algum quantitativo real de produção."""
    for campo in ["Plantoes", "Consultas", "Procedimentos", "Exames", "Interconsultas", "Pacotes", "Horas", "Meses", "Dias"]:
        for coluna in colunas_prod.get(campo, []):
            if abs(converter_numero(planilha.iat[numero_linha, coluna])) > 0:
                return True
    return False


def localizar_linha_producao_associada(planilha, numero_linha, coluna_profissional, colunas_prod):
    """
    Alguns relatórios lançam a produção na linha da CLÍNICA e deixam o nome/CRM
    do médico na linha imediatamente abaixo. Nesses casos, associa os quantitativos
    da clínica ao profissional sem transformar a clínica em um profissional.
    """
    if linha_tem_producao_larga(planilha, numero_linha, colunas_prod):
        return numero_linha

    for deslocamento in (1, 2):
        candidata = numero_linha - deslocamento
        if candidata < 0:
            break

        nome_candidato = normalizar_texto(planilha.iat[candidata, coluna_profissional])
        if not nome_candidato:
            continue

        eh_linha_clinica = (
            nome_candidato.startswith("clinica")
            or nome_candidato.startswith("empresa")
            or nome_candidato.startswith("prestador")
        )

        if eh_linha_clinica and linha_tem_producao_larga(planilha, candidata, colunas_prod):
            return candidata

        # Se encontramos outra linha textual antes de uma clínica, não atravessamos
        # blocos para evitar associar produção ao profissional errado.
        if deslocamento == 1 and not eh_linha_clinica:
            break

    return numero_linha


def numero_desconto(valor):
    """Valor monetário explícito; ausência ou erro não vira zero."""
    if valor is None or pd.isna(valor) or isinstance(valor,bool):
        return None
    if isinstance(valor,(Decimal,int,float)):
        d=Decimal(str(valor))
        return d if d.is_finite() else None
    t=str(valor).strip().replace("R$","").replace("\xa0","").replace(" ","")
    if "," in t:
        t=t.replace(".","").replace(",",".")
    if not re.fullmatch(r"[+-]?\d+(?:\.\d+)?",t):
        return None
    try:
        d=Decimal(t)
        return d if d.is_finite() else None
    except InvalidOperation:
        return None


def localizar_desconto_cabecalho(cabecalho):
    candidatos=[]
    for i,v in enumerate(cabecalho):
        texto=str(v).strip()
        # Não confundir com abatimentos, retenções, descontos extraordinários ou total final.
        m=re.fullmatch(r"desconto(?:\s*(?:de\s*)?\(?\s*(\d+(?:[.,]\d+)?)\s*%\s*\)?)?",texto,re.I)
        if m:
            taxa=Decimal(m.group(1).replace(",","."))/100 if m.group(1) else None
            candidatos.append((i,taxa))
    if len(candidatos)!=1:
        return None,None,"Coluna de desconto não localizada" if not candidatos else "Colunas de desconto ambíguas"
    return candidatos[0][0],candidatos[0][1],""


def ler_profissionais_da_aba(arquivo_bytes, nome_arquivo, nome_aba):
    planilha = abrir_planilha_pandas(arquivo_bytes, nome_arquivo, sheet_name=nome_aba, header=None, dtype=object)

    if planilha.empty:
        return pd.DataFrame(), pd.DataFrame(), {
            "Aba": nome_aba, "Cabeçalhos encontrados": 0, "Lançamentos válidos": 0,
            "Atividades por código": 0, "Códigos reconhecidos": 0,
            "Colunas de horas": 0, "Situação": "Aba vazia"
        }

    cabecalhos = [i for i in range(len(planilha)) if linha_e_cabecalho(planilha.iloc[i].tolist())]
    registros, atividades = [], []
    colunas_horas = set()

    for posicao, linha_cabecalho in enumerate(cabecalhos):
        cabecalho = planilha.iloc[linha_cabecalho].tolist()
        coluna_profissional = localizar_coluna_profissional(cabecalho)
        coluna_crm = localizar_coluna_crm(cabecalho)
        if coluna_profissional is None or coluna_crm is None:
            continue

        colunas_prod = localizar_colunas_producao_multilinha(planilha, linha_cabecalho)
        colunas_gen = localizar_colunas_modelo_generico(cabecalho)
        coluna_desconto,taxa_declarada,problema_desconto=localizar_desconto_cabecalho(cabecalho)
        inicio_registros=len(registros)
        colunas_horas.update(colunas_prod["Horas"])
        linha_final = cabecalhos[posicao + 1] if posicao + 1 < len(cabecalhos) else len(planilha)

        for numero_linha in range(linha_cabecalho + 1, linha_final):
            nome = planilha.iat[numero_linha, coluna_profissional]
            crm = planilha.iat[numero_linha, coluna_crm]

            if not profissional_valido(nome, crm):
                continue

            # CRM ausente ou inválido não elimina produção reconhecida.
            # Ainda exige evidência real para não transformar rodapés em médicos.
            if not crm_valido(crm):
                nome_n = normalizar_texto(nome)
                if any(nome_n == r or nome_n.startswith(r + " ") for r in
                       ("assinatura", "carimbo", "observacao", "observacoes", "responsavel",
                        "secretaria", "secretario", "coordenador", "prefeito", "diretor")):
                    continue
                linha_teste = localizar_linha_producao_associada(
                    planilha, numero_linha, coluna_profissional, colunas_prod
                )

                tem_producao_sem_crm = linha_tem_producao_larga(
                    planilha, linha_teste, colunas_prod
                )

                if not tem_producao_sem_crm:
                    quantidade_generica_teste = (
                        converter_numero(
                            planilha.iat[linha_teste, colunas_gen["quantidade"]]
                        )
                        if colunas_gen["quantidade"] is not None
                        else 0.0
                    )
                    tem_producao_sem_crm = abs(quantidade_generica_teste) > 0

                if not tem_producao_sem_crm:
                    # Alguns modelos trazem apenas valor total por profissional.
                    # Exige coluna monetária explícita, não um número isolado.
                    tem_valor_sem_crm = any(
                        colunas_gen[campo] is not None and
                        abs(ler_valor_monetario(planilha, linha_teste, colunas_gen[campo])) > 0
                        for campo in ("valor_bruto", "valor_final")
                    )
                    if not tem_valor_sem_crm:
                        continue

            producao = {k: 0.0 for k in ["Plantoes", "Consultas", "Procedimentos", "Exames", "Interconsultas", "Pacotes", "Horas", "Meses", "Dias"]}

            # Alguns municípios lançam a quantidade/valor na linha da CLÍNICA
            # e informam o médico + CRM logo abaixo. Para esses relatórios,
            # usamos a linha da clínica como origem dos números, mas mantemos
            # o profissional da linha atual como responsável pelo lançamento.
            linha_producao = localizar_linha_producao_associada(
                planilha, numero_linha, coluna_profissional, colunas_prod
            )

            # Modelo largo: soma os quantitativos na linha efetiva de produção.
            for campo in producao:
                for coluna in colunas_prod[campo]:
                    producao[campo] += converter_numero(planilha.iat[linha_producao, coluna])

            # Modelo largo: cria atividades apenas quando existe quantidade lançada.
            atividades_linha = extrair_atividades_largas(
                planilha, linha_producao, linha_cabecalho, colunas_prod,
                nome, crm, nome_arquivo, nome_aba
            )
            atividades.extend(atividades_linha)

            # Modelo genérico (UNIDADE DE MEDIDA + QUANT + CÓDIGO).
            codigo = planilha.iat[linha_producao, colunas_gen["codigo"]] if colunas_gen["codigo"] is not None else ""
            servico = planilha.iat[linha_producao, colunas_gen["servico"]] if colunas_gen["servico"] is not None else ""
            unidade = planilha.iat[linha_producao, colunas_gen["unidade"]] if colunas_gen["unidade"] is not None else ""
            quantidade = converter_numero(planilha.iat[linha_producao, colunas_gen["quantidade"]]) if colunas_gen["quantidade"] is not None else 0.0
            categoria = classificar_unidade_medida(unidade)

            if categoria and quantidade != 0:
                producao[categoria] += quantidade

            valor_unitario = ler_valor_monetario(
                planilha, linha_producao, colunas_gen["valor_unitario"]
            )
            valor_bruto = ler_valor_monetario(
                planilha, linha_producao, colunas_gen["valor_bruto"]
            )
            valor_final = ler_valor_monetario(
                planilha, linha_producao, colunas_gen["valor_final"]
            )

            codigo_n = "" if pd.isna(codigo) else normalizar_codigo(codigo)
            servico_n = "" if pd.isna(servico) else str(servico).strip()
            unidade_n = "" if pd.isna(unidade) else str(unidade).strip()

            if quantidade != 0 and (codigo_n or servico_n or categoria):
                atividades.append({
                    "Profissional": str(nome).strip(), "CRM": limpar_crm(crm), "CRM_ID": chave_profissional(nome, crm),
                    "Codigo": codigo_n, "Servico": servico_n, "Tipo": categoria or "",
                    "Unidade de medida": unidade_n, "Quantidade": quantidade,
                    "Valor unitario": valor_unitario, "Valor bruto": valor_bruto, "Valor final": valor_final,
                    "Arquivo": nome_arquivo, "Aba": nome_aba, "Linha do Excel": numero_linha + 1,
                })

            # Só considera o médico como "com lançamento" quando existe produção real
            # ou algum valor financeiro preenchido naquela linha.
            tem_producao = any(
                abs(converter_numero(valor)) > 0
                for valor in producao.values()
            )

            tem_valor = (
                abs(converter_numero(valor_bruto)) > 0
                or abs(converter_numero(valor_final)) > 0
            )

            tem_atividade = bool(atividades_linha) or (
                quantidade != 0 and (codigo_n or servico_n or categoria)
            )

            if tem_producao or tem_valor or tem_atividade:
                registros.append({
                    "Profissional": str(nome).strip(),
                    "CRM": limpar_crm(crm),
                    "CRM_ID": chave_profissional(nome, crm),
                    "Arquivo": nome_arquivo,
                    "Aba": nome_aba,
                    "Linha do Excel": numero_linha + 1,
                    **producao,
                    "Valor bruto": valor_bruto,
                    "Valor final": valor_final,
                    "Bruto explícito desconto": numero_desconto(planilha.iat[linha_producao,colunas_gen["valor_bruto"]]) if colunas_gen["valor_bruto"] is not None else None,
                    "Desconto informado": numero_desconto(planilha.iat[linha_producao,coluna_desconto]) if coluna_desconto is not None else None,
                    "Taxa desconto declarada": taxa_declarada,
                    "Problema desconto": problema_desconto,
                    "Bloco desconto": linha_cabecalho+1,
                    "Linha origem desconto": linha_producao+1,
                })

        # Totais explícitos após a última linha de produção: verificam a soma
        # sem contabilizar novamente rodapés nem confundir outros abatimentos.
        bloco=registros[inicio_registros:]
        if bloco and coluna_desconto is not None:
            ultima=max(r["Linha do Excel"] for r in bloco)
            totais=[]
            for i in range(ultima,linha_final):
                rotulos=[normalizar_texto(planilha.iat[i,j]) for j in range(coluna_desconto)]
                comum=any(re.fullmatch(r"total(?: geral)?|soma(?: .*)?",t) for t in rotulos)
                global_=len(cabecalhos)==1 and "valor total dos servicos medicos" in rotulos
                if comum or global_:
                    valor_total_desc=numero_desconto(planilha.iat[i,coluna_desconto])
                    bruto_total=numero_desconto(planilha.iat[i,colunas_gen["valor_bruto"]]) if colunas_gen["valor_bruto"] is not None else None
                    # Ignora tabelas auxiliares de quantitativos (também rotuladas TOTAL).
                    if valor_total_desc is not None or bruto_total is not None:
                        totais.append((i+1,valor_total_desc))
            bloco[0]["Totais desconto declarados"]=totais

    dados = pd.DataFrame(registros)
    atividades_df = pd.DataFrame(atividades)
    codigos_ok = int(atividades_df["Codigo"].astype(str).str.strip().ne("").sum()) if not atividades_df.empty else 0

    diagnostico = {
        "Aba": nome_aba,
        "Cabeçalhos encontrados": len(cabecalhos),
        "Lançamentos válidos": len(dados),
        "Atividades por código": len(atividades_df),
        "Códigos reconhecidos": codigos_ok,
        "Colunas de horas": len(colunas_horas),
        "Situação": "OK" if cabecalhos else "Cabeçalho não reconhecido",
    }
    return dados, atividades_df, diagnostico


def sugerir_abas(nomes_abas, competencia_inicial, competencia_final):
    """
    Sugere as abas correspondentes à competência informada.

    Os relatórios podem nomear as abas por número ("09") ou por mês em
    português ("Set", "Setembro", "Ago-Esp", etc.). A versão anterior
    procurava apenas o número do mês e, quando não encontrava, selecionava
    a primeira aba do arquivo — por isso um relatório de setembro podia
    acabar sendo lido como janeiro.
    """
    if len(nomes_abas) == 1:
        return nomes_abas

    mapa_meses = {
        1: ("01", "jan", "janeiro"),
        2: ("02", "fev", "fevereiro"),
        3: ("03", "mar", "marco"),
        4: ("04", "abr", "abril"),
        5: ("05", "mai", "maio"),
        6: ("06", "jun", "junho"),
        7: ("07", "jul", "julho"),
        8: ("08", "ago", "agosto"),
        9: ("09", "set", "setembro"),
        10: ("10", "out", "outubro"),
        11: ("11", "nov", "novembro"),
        12: ("12", "dez", "dezembro"),
    }

    meses_periodo = []
    for competencia in [competencia_inicial, competencia_final]:
        try:
            mes = int(str(competencia).strip().split("/")[0])
            if mes not in meses_periodo:
                meses_periodo.append(mes)
        except Exception:
            pass

    candidatos = []
    for aba in nomes_abas:
        aba_n = normalizar_texto(aba)
        if aba_n == "modelo":
            continue

        palavras = set(aba_n.split())
        encontrou = False

        for mes in meses_periodo:
            for token in mapa_meses.get(mes, ()):
                token_n = normalizar_texto(token)

                # Abreviações e nomes por extenso são comparados por palavra;
                # números também aceitam nomes como "09-2026".
                if token_n.isdigit():
                    if re.search(rf"(^|\\D){re.escape(token_n)}(\\D|$)", aba_n):
                        encontrou = True
                        break
                elif token_n in palavras:
                    encontrou = True
                    break

            if encontrou:
                break

        if encontrou:
            candidatos.append(aba)

    if candidatos:
        return candidatos

    # Fallback seguro: não escolhe silenciosamente Janeiro para outra
    # competência. Mantém uma única sugestão apenas quando não há como
    # identificar o mês pelo nome da aba.
    for aba in nomes_abas:
        if normalizar_texto(aba) != "modelo":
            return [aba]

    return [nomes_abas[0]]


def processar_relatorio(arquivo_bytes, nome_arquivo, abas):
    resumos, atividades, diagnosticos = [], [], []
    for aba in abas:
        try:
            dados_aba, atividades_aba, diagnostico = ler_profissionais_da_aba(arquivo_bytes, nome_arquivo, aba)
            diagnosticos.append(diagnostico)
            if not dados_aba.empty: resumos.append(dados_aba)
            if not atividades_aba.empty: atividades.append(atividades_aba)
        except Exception as erro:
            diagnosticos.append({
                "Aba": aba, "Cabeçalhos encontrados": 0, "Lançamentos válidos": 0,
                "Atividades por código": 0, "Códigos reconhecidos": 0,
                "Colunas de horas": 0, "Situação": f"ERRO: {erro}"
            })
    dados = pd.concat(resumos, ignore_index=True) if resumos else pd.DataFrame()
    atividades_df = pd.concat(atividades, ignore_index=True) if atividades else pd.DataFrame()
    return dados, atividades_df, pd.DataFrame(diagnosticos)


@st.cache_data(show_spinner=False, max_entries=40)
def listar_abas_planilha_cache(arquivo_bytes, nome_arquivo, parser_version=PARSER_VERSION):
    # O nome do arquivo entra na chave porque define se o engine é Excel ou ODS.
    return listar_abas_planilha(arquivo_bytes, nome_arquivo)


@st.cache_data(show_spinner=False, max_entries=40)
def processar_relatorio_cache(arquivo_bytes, nome_arquivo, abas, parser_version=PARSER_VERSION):
    # parser_version entra na chave do cache e evita reutilizar leitura antiga.
    return processar_relatorio(
        arquivo_bytes,
        nome_arquivo,
        list(abas),
    )


def resumo_por_arquivo(dados, atividades):
    arquivos = []

    if dados is not None and not dados.empty and "Arquivo" in dados.columns:
        arquivos.extend(
            dados["Arquivo"].dropna().astype(str).unique().tolist()
        )

    if atividades is not None and not atividades.empty and "Arquivo" in atividades.columns:
        arquivos.extend(
            atividades["Arquivo"].dropna().astype(str).unique().tolist()
        )

    arquivos = list(dict.fromkeys(arquivos))
    linhas = []

    for nome_arquivo in arquivos:
        dados_arq = (
            dados[dados["Arquivo"].astype(str) == nome_arquivo].copy()
            if dados is not None and not dados.empty and "Arquivo" in dados.columns
            else pd.DataFrame()
        )

        atividades_arq = (
            atividades[atividades["Arquivo"].astype(str) == nome_arquivo].copy()
            if atividades is not None and not atividades.empty and "Arquivo" in atividades.columns
            else pd.DataFrame()
        )

        resumo = resumo_faturamento(
            dados_arq,
            atividades_arq,
        )

        linhas.append({
            "Arquivo": nome_arquivo,
            "Valor total": resumo["Valor total"],
            "Plantões": resumo["Plantoes"],
            "Consultas faturamento": resumo["Consultas faturamento"],
            "Horas": resumo["Horas"],
            "Quant. mês": resumo["Meses"],
            "Pacotes": resumo["Pacotes"],
            "Quant. dia": resumo["Dias"],
            "Profissionais únicos": resumo["Profissionais"],
        })

    return pd.DataFrame(linhas)

# ============================================================
# RELATÓRIOS ANALISADOS NA SESSÃO
# ============================================================
def id_relatorio_sessao(nome_arquivo, arquivo_bytes):
    assinatura = hashlib.sha1(arquivo_bytes).hexdigest()[:10]
    return f"{PARSER_VERSION}::{nome_arquivo}::{assinatura}"


def relatorios_analisados_sessao():
    return st.session_state.setdefault("relatorios_analisados", {})


def rotulo_relatorio_sessao(relatorio_id, relatorio):
    return (
        f"{relatorio.get('arquivo', 'Relatório')} | "
        f"{relatorio.get('municipio', '')} | "
        f"{relatorio.get('competencia', '')}"
    )


def ativar_relatorio_sessao(relatorio_id):
    relatorios = relatorios_analisados_sessao()
    if relatorio_id not in relatorios:
        return False

    relatorio = relatorios[relatorio_id]
    st.session_state.update({
        "relatorio_ativo_id": relatorio_id,
        "dados_relatorio": relatorio["dados"],
        "atividades_relatorio": relatorio["atividades"],
        "diagnostico_relatorio": relatorio["diagnostico"],
        "municipio_relatorio": relatorio["municipio"],
        "responsavel_relatorio": relatorio["responsavel"],
        "observacoes_relatorio": relatorio["observacoes"],
        "data_inicial_relatorio": relatorio["data_inicial"],
        "data_final_relatorio": relatorio["data_final"],
        "periodo_relatorio": relatorio["periodo"],
        "competencia_faturamento": relatorio["competencia"],
        "arquivo_relatorio_atual": relatorio["arquivo"],
    })
    return True


def combinar_relatorios_para_faturamento(ids_selecionados):
    relatorios = relatorios_analisados_sessao()
    selecionados = [
        relatorios[rid]
        for rid in ids_selecionados
        if rid in relatorios
    ]

    if not selecionados:
        return None

    municipios = {normalizar_texto(r.get("municipio", "")) for r in selecionados}
    competencias = {str(r.get("competencia", "")).strip() for r in selecionados}

    if len(municipios) != 1:
        raise ValueError(
            "Para somar no faturamento, selecione somente relatórios do mesmo município/ente."
        )
    if len(competencias) != 1:
        raise ValueError(
            "Para somar no faturamento, selecione somente relatórios da mesma competência."
        )

    dados_lista = [
        r["dados"] for r in selecionados
        if r.get("dados") is not None and not r["dados"].empty
    ]
    atividades_lista = [
        r["atividades"] for r in selecionados
        if r.get("atividades") is not None and not r["atividades"].empty
    ]

    dados = pd.concat(dados_lista, ignore_index=True) if dados_lista else pd.DataFrame()
    atividades = pd.concat(atividades_lista, ignore_index=True) if atividades_lista else pd.DataFrame()
    resumo = resumo_faturamento(dados, atividades)

    por_relatorio = []
    for r in selecionados:
        ri = resumo_faturamento(r["dados"], r["atividades"])
        por_relatorio.append({
            "Arquivo": r["arquivo"],
            "Município / Ente": r["municipio"],
            "Competência": r["competencia"],
            "Valor total": ri["Valor total"],
            "Plantões": ri["Plantoes"],
            "Consultas faturamento": ri["Consultas faturamento"],
            "Horas": ri["Horas"],
            "Quant. mês": ri["Meses"],
            "Pacotes": ri["Pacotes"],
            "Quant. dia": ri["Dias"],
            "Profissionais no relatório": ri["Profissionais"],
        })

    return {
        "selecionados": selecionados,
        "dados": dados,
        "atividades": atividades,
        "resumo": resumo,
        "por_relatorio": pd.DataFrame(por_relatorio),
        "municipio": selecionados[0]["municipio"],
        "competencia": selecionados[0]["competencia"],
    }


# ============================================================
# RESUMOS DA TELA
# ============================================================
def contar_profissionais_unicos(dados):
    return 0 if dados.empty else dados["CRM_ID"].nunique()


def localizar_crms_com_varios_lancamentos(dados):
    if dados.empty:
        return pd.DataFrame()
    contagem = dados.groupby("CRM_ID").size()
    resultado = []
    for crm_id, qtd in contagem[contagem > 1].items():
        grupo = dados[dados["CRM_ID"] == crm_id]
        resultado.append({
            "CRM": grupo.iloc[0]["CRM"],
            "Quantidade de lançamentos": int(qtd),
            "Nome(s) encontrado(s)": " | ".join(dict.fromkeys(grupo["Profissional"].tolist())),
        })
    return pd.DataFrame(resultado)


def medicos_com_lancamento(dados):
    """
    Retorna apenas médicos com lançamento real e soma toda a produção
    do mesmo CRM, mesmo quando o profissional aparece em mais de um bloco.
    """
    colunas_saida = [
        "Profissional",
        "CRM",
        "CRM_ID",
        "Quantidade de linhas",
        "Plantoes",
        "Consultas",
        "Procedimentos",
        "Exames",
        "Interconsultas",
        "Pacotes",
        "Horas",
        "Meses",
        "Dias",
        "Valor bruto",
        "Valor final",
    ]

    if dados is None or dados.empty:
        return pd.DataFrame(
            columns=colunas_saida
        )

    base = dados.copy()

    colunas_producao = [
        "Plantoes",
        "Consultas",
        "Procedimentos",
        "Exames",
        "Interconsultas",
        "Pacotes",
        "Horas",
        "Meses",
        "Dias",
        "Valor bruto",
        "Valor final",
    ]

    for coluna in colunas_producao:
        if coluna not in base.columns:
            base[coluna] = 0

        base[coluna] = pd.to_numeric(
            base[coluna],
            errors="coerce",
        ).fillna(0)

    mascara = (
        base[colunas_producao]
        .abs()
        .sum(axis=1)
        > 0
    )

    base = base[
        mascara
    ].copy()

    if base.empty:
        return pd.DataFrame(
            columns=colunas_saida
        )

    agregacoes = {
        "Profissional": (
            "Profissional",
            "first",
        ),
        "Quantidade de linhas": (
            "Profissional",
            "size",
        ),
    }

    for coluna in colunas_producao:
        agregacoes[coluna] = (
            coluna,
            "sum",
        )

    resultado = (
        base.groupby(
            [
                "CRM_ID",
                "CRM",
            ],
            dropna=False,
            as_index=False,
        )
        .agg(
            **agregacoes
        )
    )

    return resultado[
        colunas_saida
    ].sort_values(
        [
            "Profissional",
            "CRM",
        ],
        kind="stable",
    ).reset_index(
        drop=True
    )


def mostrar_analise(dados, atividades, diagnostico):
    if dados is None or dados.empty:
        st.error("Nenhum profissional válido foi identificado.")
        if diagnostico is not None:
            st.dataframe(diagnostico, use_container_width=True, hide_index=True)
        return

    medicos_ativos = medicos_com_lancamento(dados)

    c1, c2 = st.columns(2)
    c1.metric(
        "👨‍⚕️ Médicos com lançamento",
        len(medicos_ativos),
    )
    c2.metric(
        "📄 Linhas com lançamento",
        len(dados),
    )

    st.subheader("👨‍⚕️ Médicos que realmente tiveram lançamento")
    if medicos_ativos.empty:
        st.warning("Nenhum médico com produção/valor lançado foi identificado.")
    else:
        colunas_medicos = [
            "Profissional",
            "CRM",
        ]

        colunas_quantitativas = [
            "Plantoes",
            "Consultas",
            "Procedimentos",
            "Exames",
            "Interconsultas",
            "Pacotes",
            "Horas",
            "Meses",
            "Dias",
        ]

        # Mostra apenas os tipos de produção que realmente aparecem
        # no relatório, evitando uma tabela cheia de zeros.
        for coluna in colunas_quantitativas:
            if (
                coluna in medicos_ativos.columns
                and pd.to_numeric(
                    medicos_ativos[coluna],
                    errors="coerce",
                ).fillna(0).abs().sum() > 0
            ):
                colunas_medicos.append(
                    coluna
                )

        if (
            "Valor bruto"
            in medicos_ativos.columns
            and pd.to_numeric(
                medicos_ativos["Valor bruto"],
                errors="coerce",
            ).fillna(0).abs().sum() > 0
        ):
            colunas_medicos.append(
                "Valor bruto"
            )

        colunas_medicos.append(
            "Quantidade de linhas"
        )

        tabela_medicos = (
            medicos_ativos[
                colunas_medicos
            ].copy()
        )

        renomear_medicos = {
            "Plantoes": "Plantões",
            "Meses": "Quant. mês",
            "Dias": "Quant. dia",
            "Valor bruto": "Valor bruto",
            "Quantidade de linhas": "Lançamentos",
        }

        tabela_medicos = tabela_medicos.rename(
            columns=renomear_medicos
        )

        st.dataframe(
            tabela_medicos,
            use_container_width=True,
            hide_index=True,
        )

    st.subheader("📊 Produção encontrada")
    plantoes = dados["Plantoes"].sum()
    consultas = dados["Consultas"].sum()
    procedimentos = dados["Procedimentos"].sum()
    exames = dados["Exames"].sum()
    interconsultas = dados["Interconsultas"].sum()
    pacotes = dados["Pacotes"].sum()
    horas = dados["Horas"].sum()
    valor_bruto = dados["Valor bruto"].sum()
    valor_final = dados["Valor final"].sum()
    consultas_faturamento = consultas + procedimentos + exames + interconsultas

    l1 = st.columns(4)
    l1[0].metric("Plantões", formatar_numero(plantoes))
    l1[1].metric("Consultas", formatar_numero(consultas))
    l1[2].metric("Procedimentos", formatar_numero(procedimentos))
    l1[3].metric("Exames", formatar_numero(exames))

    l2 = st.columns(4)
    l2[0].metric("Interconsultas", formatar_numero(interconsultas))
    l2[1].metric("Pacotes", formatar_numero(pacotes))
    l2[2].metric("Horas", formatar_numero(horas, 2))
    l2[3].metric("Consultas p/ faturamento", formatar_numero(consultas_faturamento))

    l3 = st.columns(2)
    l3[0].metric("💰 Valor bruto encontrado", formatar_moeda(valor_bruto))
    l3[1].metric("💰 Valor final encontrado", formatar_moeda(valor_final) if valor_final else "Não informado")

    st.subheader("🔢 Atividades e códigos identificados")
    if atividades is None or atividades.empty:
        st.warning("Nenhuma atividade por código foi identificada.")
    else:
        codigos_ok = int(atividades["Codigo"].astype(str).str.strip().ne("").sum())
        m1, m2, m3 = st.columns(3)
        m1.metric("Atividades encontradas", len(atividades))
        m2.metric("Códigos reconhecidos", codigos_ok)
        m3.metric("Códigos não reconhecidos", len(atividades) - codigos_ok)

        st.dataframe(
            atividades[["Profissional", "CRM", "Codigo", "Servico", "Tipo", "Unidade de medida", "Quantidade", "Valor unitario", "Aba", "Linha do Excel"]],
            use_container_width=True, hide_index=True
        )

    with st.expander("📋 Resumo por linha do relatório"):
        st.dataframe(
            dados[["Profissional", "CRM", "Plantoes", "Consultas", "Procedimentos", "Exames", "Interconsultas", "Pacotes", "Horas", "Valor bruto", "Valor final", "Aba", "Linha do Excel"]],
            use_container_width=True, hide_index=True
        )

    varios = localizar_crms_com_varios_lancamentos(dados)
    if not varios.empty:
        with st.expander("Ver CRMs com mais de um lançamento"):
            st.dataframe(varios, use_container_width=True, hide_index=True)

    with st.expander("🔧 Diagnóstico da leitura"):
        st.dataframe(diagnostico, use_container_width=True, hide_index=True)

# ============================================================
# FATURAMENTO AUTOMÁTICO
# ============================================================

def mes_nome_portugues(numero_mes):
    nomes = {
        1: "JANEIRO", 2: "FEVEREIRO", 3: "MARÇO", 4: "ABRIL",
        5: "MAIO", 6: "JUNHO", 7: "JULHO", 8: "AGOSTO",
        9: "SETEMBRO", 10: "OUTUBRO", 11: "NOVEMBRO", 12: "DEZEMBRO",
    }
    return nomes.get(int(numero_mes), "")


def somar_coluna_segura(dados, coluna):
    if dados is None or dados.empty or coluna not in dados.columns:
        return 0.0
    return float(pd.to_numeric(dados[coluna], errors="coerce").fillna(0).sum())


def calcular_detalhes_valor_total_faturamento(atividades, dados):
    """
    Calcula o valor que deve ir para o faturamento e mantém as duas fontes
    para conferência.

    Regra:
    1) Se o relatório trouxe VALOR BRUTO/TOTAL por linha, esse valor é oficial
       para o lançamento.
    2) Somente quando o relatório não trouxe valor bruto utilizamos
       QUANTIDADE x VALOR UNITÁRIO das atividades.
    """
    valor_bruto_relatorio = round(
        somar_coluna_segura(
            dados,
            "Valor bruto",
        ),
        2,
    )

    valor_calculado_atividades = 0.0

    if atividades is not None and not atividades.empty:
        for _, linha in atividades.iterrows():
            valor_bruto = converter_numero(
                linha.get(
                    "Valor bruto",
                    0,
                )
            )
            quantidade = converter_numero(
                linha.get(
                    "Quantidade",
                    0,
                )
            )
            valor_unitario = converter_numero(
                linha.get(
                    "Valor unitario",
                    0,
                )
            )

            if valor_bruto > 0:
                valor_calculado_atividades += valor_bruto
            elif quantidade > 0 and valor_unitario > 0:
                valor_calculado_atividades += (
                    quantidade * valor_unitario
                )

    valor_calculado_atividades = round(
        valor_calculado_atividades,
        2,
    )

    if valor_bruto_relatorio > 0:
        valor_total = valor_bruto_relatorio
        fonte = "Valor bruto informado no relatório"
    else:
        valor_total = valor_calculado_atividades
        fonte = "Quantidade x valor unitário"

    return {
        "valor_total": round(valor_total, 2),
        "valor_bruto_relatorio": valor_bruto_relatorio,
        "valor_calculado_atividades": valor_calculado_atividades,
        "fonte": fonte,
    }


def calcular_valor_total_faturamento(atividades, dados):
    return calcular_detalhes_valor_total_faturamento(
        atividades,
        dados,
    )["valor_total"]


def montar_historico_medicos(dados, atividades):
    """
    Monta o histórico permanente de médicos a partir apenas das linhas
    que realmente possuem produção/valor. O arquivo original não é salvo.
    """
    if dados is None or dados.empty:
        return []

    base = dados.copy()

    colunas_numericas = [
        "Plantoes",
        "Consultas",
        "Procedimentos",
        "Exames",
        "Interconsultas",
        "Pacotes",
        "Horas",
        "Meses",
        "Dias",
        "Valor bruto",
        "Valor final",
    ]

    for coluna in colunas_numericas:
        if coluna not in base.columns:
            base[coluna] = 0
        base[coluna] = pd.to_numeric(
            base[coluna],
            errors="coerce",
        ).fillna(0)

    # Agrupa descrições/códigos e calcula o valor real por linha.
    # Em vários modelos "largos", o relatório não possui uma coluna simples
    # de VALOR TOTAL por médico. Nesses casos, o valor é QUANTIDADE x VALOR UNITÁRIO.
    detalhes_por_linha = {}
    valores_por_linha = {}

    if atividades is not None and not atividades.empty:
        atividades_base = atividades.copy()

        for _, atividade in atividades_base.iterrows():
            chave = (
                str(atividade.get("Arquivo", "")),
                str(atividade.get("Aba", "")),
                int(converter_numero(atividade.get("Linha do Excel", 0))),
                str(atividade.get("CRM_ID", "")),
            )

            codigo = str(atividade.get("Codigo", "") or "").strip()
            servico = str(atividade.get("Servico", "") or "").strip()
            tipo = str(atividade.get("Tipo", "") or "").strip()
            quantidade = converter_numero(
                atividade.get("Quantidade", 0)
            )
            valor_unitario_atividade = converter_numero(
                atividade.get("Valor unitario", 0)
            )
            valor_bruto_atividade = converter_numero(
                atividade.get("Valor bruto", 0)
            )

            if abs(valor_bruto_atividade) > 0:
                valor_atividade = valor_bruto_atividade
            elif abs(quantidade) > 0 and abs(valor_unitario_atividade) > 0:
                valor_atividade = quantidade * valor_unitario_atividade
            else:
                valor_atividade = 0.0

            if abs(valor_atividade) > 0:
                valores_por_linha[chave] = (
                    valores_por_linha.get(chave, 0.0)
                    + valor_atividade
                )

            partes = []

            if codigo:
                partes.append(codigo)
            if servico:
                partes.append(servico)
            elif tipo:
                partes.append(tipo)

            descricao = " - ".join(partes)

            if quantidade:
                if descricao:
                    descricao += f" ({formatar_numero(quantidade, 2)})"
                else:
                    descricao = f"Quantidade {formatar_numero(quantidade, 2)}"

            if descricao:
                detalhes_por_linha.setdefault(
                    chave,
                    []
                ).append(descricao)

    historico = []

    for _, linha in base.iterrows():
        if not any(
            abs(converter_numero(linha.get(coluna, 0))) > 0
            for coluna in colunas_numericas
        ):
            continue

        chave = (
            str(linha.get("Arquivo", "")),
            str(linha.get("Aba", "")),
            int(converter_numero(linha.get("Linha do Excel", 0))),
            str(linha.get("CRM_ID", "")),
        )

        detalhes = list(
            dict.fromkeys(
                detalhes_por_linha.get(
                    chave,
                    []
                )
            )
        )

        valor_bruto_linha = converter_numero(
            linha.get("Valor bruto", 0)
        )

        # Se o relatório tiver um VALOR TOTAL explícito, preserva esse valor.
        # Caso contrário, usa a soma das atividades da linha.
        if abs(valor_bruto_linha) <= 0:
            valor_bruto_linha = valores_por_linha.get(
                chave,
                0.0,
            )

        historico.append({
            "profissional": str(
                linha.get("Profissional", "")
            ).strip(),
            "crm": str(
                linha.get("CRM", "")
            ).strip(),
            "arquivo": str(
                linha.get("Arquivo", "")
            ).strip(),
            "aba": str(
                linha.get("Aba", "")
            ).strip(),
            "linha_excel": int(
                converter_numero(
                    linha.get("Linha do Excel", 0)
                )
            ),
            "plantoes": float(
                converter_numero(
                    linha.get("Plantoes", 0)
                )
            ),
            "consultas": float(
                converter_numero(
                    linha.get("Consultas", 0)
                )
            ),
            "procedimentos": float(
                converter_numero(
                    linha.get("Procedimentos", 0)
                )
            ),
            "exames": float(
                converter_numero(
                    linha.get("Exames", 0)
                )
            ),
            "interconsultas": float(
                converter_numero(
                    linha.get("Interconsultas", 0)
                )
            ),
            "pacotes": float(
                converter_numero(
                    linha.get("Pacotes", 0)
                )
            ),
            "horas": float(
                converter_numero(
                    linha.get("Horas", 0)
                )
            ),
            "meses": float(
                converter_numero(
                    linha.get("Meses", 0)
                )
            ),
            "dias": float(
                converter_numero(
                    linha.get("Dias", 0)
                )
            ),
            "valor_bruto": round(
                float(valor_bruto_linha),
                2,
            ),
            "valor_final": float(
                converter_numero(
                    linha.get("Valor final", 0)
                )
            ),
            "atividades": " | ".join(
                detalhes
            ),
        })

    return historico


def resumo_faturamento(dados, atividades):
    consultas_faturamento = (
        somar_coluna_segura(dados, "Consultas")
        + somar_coluna_segura(dados, "Procedimentos")
        + somar_coluna_segura(dados, "Exames")
        + somar_coluna_segura(dados, "Interconsultas")
    )

    profissionais = 0
    if dados is not None and not dados.empty and "CRM_ID" in dados.columns:
        ativos = medicos_com_lancamento(dados)
        if not ativos.empty:
            profissionais = int(
                ativos["CRM_ID"]
                .astype(str)
                .str.strip()
                .replace("", pd.NA)
                .dropna()
                .nunique()
            )

    detalhes_valor = calcular_detalhes_valor_total_faturamento(
        atividades,
        dados,
    )

    return {
        "Valor total": detalhes_valor["valor_total"],
        "Valor bruto relatório": detalhes_valor["valor_bruto_relatorio"],
        "Valor calculado atividades": detalhes_valor["valor_calculado_atividades"],
        "Fonte valor total": detalhes_valor["fonte"],
        "Plantoes": somar_coluna_segura(dados, "Plantoes"),
        "Consultas faturamento": consultas_faturamento,
        "Horas": somar_coluna_segura(dados, "Horas"),
        "Meses": somar_coluna_segura(dados, "Meses"),
        "Pacotes": somar_coluna_segura(dados, "Pacotes"),
        "Dias": somar_coluna_segura(dados, "Dias"),
        "Profissionais": profissionais,
    }


def localizar_bloco_mes_planilha(arquivo_bytes, competencia):
    """Localiza o bloco do mês e as linhas de entes/municípios na planilha anual."""
    mes, ano = [int(x) for x in competencia.split("/")]
    nome_mes = mes_nome_portugues(mes)

    workbook = load_workbook(io.BytesIO(arquivo_bytes), data_only=False)

    nome_aba = str(ano) if str(ano) in workbook.sheetnames else workbook.sheetnames[0]
    ws = workbook[nome_aba]

    linha_mes = None
    for linha in range(1, ws.max_row + 1):
        if normalizar_texto(ws.cell(linha, 2).value) == normalizar_texto(nome_mes):
            linha_mes = linha
            break

    if linha_mes is None:
        raise ValueError(f"Não encontrei o mês {nome_mes} na planilha de faturamento.")

    linha_cabecalho = None
    for linha in range(linha_mes + 1, min(linha_mes + 10, ws.max_row) + 1):
        textos = [normalizar_texto(ws.cell(linha, coluna).value) for coluna in range(2, 18)]
        if any("valor total" == t for t in textos) and any("pl realizados" in t for t in textos):
            linha_cabecalho = linha
            break

    if linha_cabecalho is None:
        # Na planilha enviada, o cabeçalho fica duas linhas após o nome do mês.
        linha_cabecalho = linha_mes + 2

    linha_inicio = linha_cabecalho + 1
    linha_subtotal = None
    linha_total = None
    entidades = []

    for linha in range(linha_inicio, ws.max_row + 1):
        nome = ws.cell(linha, 2).value
        nome_n = normalizar_texto(nome)

        if nome_n.startswith("sub total"):
            linha_subtotal = linha
            continue

        if nome_n.startswith("total geral"):
            linha_total = linha
            break

        # Se começou outro mês antes de encontrar o total, encerra o bloco.
        if nome_n in {normalizar_texto(mes_nome_portugues(i)) for i in range(1, 13)}:
            break

        if nome_n:
            entidades.append((linha, str(nome).strip()))

    if linha_subtotal is None:
        raise ValueError("Não encontrei a linha SUB TOTAL do mês selecionado.")

    return {
        "workbook": workbook,
        "sheet_name": nome_aba,
        "linha_mes": linha_mes,
        "linha_cabecalho": linha_cabecalho,
        "linha_inicio": linha_inicio,
        "linha_subtotal": linha_subtotal,
        "linha_total": linha_total,
        "entidades": entidades,
    }


def sugerir_entidade_faturamento(entidades, municipio):
    if not entidades:
        return None

    alvo = normalizar_texto(municipio)

    # Correspondência exata primeiro.
    for _, nome in entidades:
        if normalizar_texto(nome) == alvo:
            return nome

    # FHEMIG normalmente é lançado na linha FHEMIG - BH.
    if "fhemig" in alvo:
        for _, nome in entidades:
            if normalizar_texto(nome) == "fhemig bh":
                return nome

    # Correspondência parcial.
    for _, nome in entidades:
        nome_n = normalizar_texto(nome)
        if alvo and (alvo in nome_n or nome_n in alvo):
            return nome

    return entidades[0][1]


def ler_linha_atual_faturamento(arquivo_bytes, competencia, entidade):
    bloco = localizar_bloco_mes_planilha(arquivo_bytes, competencia)
    ws = bloco["workbook"][bloco["sheet_name"]]

    linha_alvo = None
    for linha, nome in bloco["entidades"]:
        if normalizar_texto(nome) == normalizar_texto(entidade):
            linha_alvo = linha
            break

    if linha_alvo is None:
        raise ValueError("Não encontrei a linha selecionada na planilha de faturamento.")

    return {
        "linha": linha_alvo,
        "Valor total atual": ws.cell(linha_alvo, 3).value,
        "Plantões atuais": ws.cell(linha_alvo, 11).value,
        "Consultas atuais": ws.cell(linha_alvo, 12).value,
        "Horas atuais": ws.cell(linha_alvo, 13).value,
        "Meses atuais": ws.cell(linha_alvo, 14).value,
        "Pacotes atuais": ws.cell(linha_alvo, 15).value,
        "Dias atuais": ws.cell(linha_alvo, 16).value,
        "Profissionais atuais": ws.cell(linha_alvo, 17).value,
    }


def gerar_planilha_faturamento(arquivo_bytes, competencia, entidade, resumo, aplicar_calculos=True):
    bloco = localizar_bloco_mes_planilha(arquivo_bytes, competencia)
    workbook = bloco["workbook"]
    ws = workbook[bloco["sheet_name"]]

    linha_alvo = None
    for linha, nome in bloco["entidades"]:
        if normalizar_texto(nome) == normalizar_texto(entidade):
            linha_alvo = linha
            break

    if linha_alvo is None:
        raise ValueError("Não encontrei a linha selecionada na planilha de faturamento.")

    # C = Valor total
    ws.cell(linha_alvo, 3).value = float(resumo["Valor total"])

    # D a J seguem o padrão financeiro observado na planilha atual.
    # O usuário pode desmarcar essa opção e manter somente produção + valor total.
    if aplicar_calculos:
        ws.cell(linha_alvo, 4).value = f"=C{linha_alvo}-(C{linha_alvo}*1.5%)"
        ws.cell(linha_alvo, 5).value = f"=C{linha_alvo}-(C{linha_alvo}*0.99)"
        ws.cell(linha_alvo, 6).value = f"=C{linha_alvo}-(C{linha_alvo}*3.5%)"
        ws.cell(linha_alvo, 7).value = f"=F{linha_alvo}*3.5/100"
        ws.cell(linha_alvo, 8).value = f"=(F{linha_alvo})*1.5/100"
        ws.cell(linha_alvo, 9).value = f"=F{linha_alvo}-G{linha_alvo}-H{linha_alvo}"
        ws.cell(linha_alvo, 10).value = f"=G{linha_alvo}+H{linha_alvo}"

    # K a Q = produção
    ws.cell(linha_alvo, 11).value = float(resumo["Plantoes"])
    ws.cell(linha_alvo, 12).value = float(resumo["Consultas faturamento"])
    ws.cell(linha_alvo, 13).value = float(resumo["Horas"])
    ws.cell(linha_alvo, 14).value = float(resumo["Meses"])
    ws.cell(linha_alvo, 15).value = float(resumo["Pacotes"])
    ws.cell(linha_alvo, 16).value = float(resumo["Dias"])
    ws.cell(linha_alvo, 17).value = int(resumo["Profissionais"])

    # Atualiza SUB TOTAL e TOTAL GERAL do mês.
    fim_dados = bloco["linha_subtotal"] - 1
    subtotal = bloco["linha_subtotal"]
    total_geral = bloco["linha_total"]

    for coluna in range(3, 18):
        letra = get_column_letter(coluna)
        ws.cell(subtotal, coluna).value = f"=SUM({letra}{bloco['linha_inicio']}:{letra}{fim_dados})"

        if total_geral is not None:
            ws.cell(total_geral, coluna).value = f"={letra}{subtotal}"

    # Solicita recálculo quando o arquivo for aberto no Excel.
    try:
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcMode = "auto"
    except Exception:
        pass

    saida = io.BytesIO()
    workbook.save(saida)
    saida.seek(0)
    return saida.getvalue(), linha_alvo



# ============================================================
# AUDITORIA INDEPENDENTE DE NOMES E CRM
# ============================================================
@st.cache_data(show_spinner=False)
def carregar_base_medicos(caminho="base_medicos.csv"):
    from pathlib import Path
    caminho = Path(__file__).resolve().parent / caminho
    base = pd.read_csv(caminho, sep=";", dtype=str, encoding="utf-8-sig").fillna("")
    base["nome_chave"] = base["Profissional"].map(normalizar_texto)
    base["crm_chave"] = base["CRM"].map(chave_crm)
    return base


def auditar_medicos(dados, base):
    from collections import defaultdict
    por_crm, por_nome = defaultdict(list), defaultdict(list)
    for r in base.to_dict("records"):
        if r["crm_chave"]:
            por_crm[r["crm_chave"]].append(r)
        if r["nome_chave"]:
            por_nome[r["nome_chave"]].append(r)
    resultados = []
    for r in dados.to_dict("records"):
        nome = str(r.get("Profissional", "") or "").strip()
        crm = limpar_crm(r.get("CRM", ""))
        n, c = normalizar_texto(nome), chave_crm(crm)
        candidatos = por_crm.get(c, []) if c else []
        nomes = {x["nome_chave"] for x in candidatos}
        if not c:
            status = "CRM ausente"
            sugestao = ""
        elif candidatos and n in nomes:
            status = "Coincidente na base"
            sugestao = nome
        elif candidatos:
            status = "Nome divergente para CRM"
            sugestao = max(candidatos, key=lambda x: SequenceMatcher(None,n,x["nome_chave"]).ratio())["Profissional"]
        elif n in por_nome:
            status = "CRM divergente para nome"
            sugestao = ", ".join(sorted({str(x["CRM"]) for x in por_nome[n]}))
        else:
            status = "Não localizado na base"
            sugestao = ""
        resultados.append({
            "Situação": status, "Nome no relatório": nome, "CRM no relatório": crm,
            "Referência / sugestão": sugestao,
            "Arquivo": r.get("Arquivo", ""), "Aba": r.get("Aba", ""),
            "Linha do Excel": r.get("Linha do Excel", ""),
        })
    return pd.DataFrame(resultados)


# ============================================================
# INTERFACE 2027 — SEPARADA DA INTEGRAÇÃO LEGADA
# ============================================================
import json
from pathlib import Path

METRICAS = {"valor_total":"Valor total", "plantoes":"Plantoes",
            "consultas":"Consultas faturamento", "horas":"Horas",
            "quant_mes":"Meses", "pacotes":"Pacotes", "quant_dia":"Dias"}
MUNICIPIOS = json.loads(Path(__file__).with_name("municipios_2027.json").read_text(encoding="utf-8"))

def chamada_2027(acao, **kwargs):
    try:
        config = st.secrets["apps_script_2027"]
        url, chave = str(config["url"]), str(config["chave"])
    except Exception:
        raise RuntimeError("Conexão 2027 não configurada. Consulte o guia de instalação.")
    if not url.startswith("https://script.google.com/"):
        raise RuntimeError("Use a URL HTTPS do novo Apps Script.")
    resposta = requests.post(url, json={"chave": chave, "acao": acao,
        "responsavel": usuario_logado_nome(), "perfil": usuario_logado_perfil(), **kwargs}, timeout=60)
    resposta.raise_for_status()
    retorno = resposta.json()
    if not retorno.get("sucesso"):
        raise RuntimeError(retorno.get("mensagem", "Operação recusada."))
    return retorno

def preparar_lancamento(item, parte):
    if not re.fullmatch(r"(?:0[1-9]|1[0-2])/2027", str(item.get("competencia",""))):
        raise ValueError("Somente competências de 2027 podem ser lançadas na planilha de 2027.")
    resumo = resumo_faturamento(item["dados"], item["atividades"])
    medicos = montar_historico_medicos(item["dados"], item["atividades"])
    if not medicos:
        raise ValueError("Nenhum médico com produção válida.")
    for m in medicos:
        # Preserva o CRM tal como foi informado. A chave pelo nome é
        # provisória quando não há número utilizável, não uma correção de cadastro.
        m["crm_id"] = chave_profissional(m["profissional"], m["crm"])
        if not m["crm_id"] or not m["profissional"].strip():
            raise ValueError("Não foi possível identificar um profissional no relatório.")
    return {"arquivo":item["arquivo"], "hash":item["hash"],
            "municipio":item["municipio"], "competencia":item["competencia"],
            "parte":parte.strip(), "medicos":medicos,
            **{k:float(resumo[v]) for k,v in METRICAS.items()}}

def parte_sugerida(nome):
    m = re.search(r'\bparte\s*(\d+)(.*)',Path(nome).stem,flags=re.I)
    if m:
        return f"Parte {int(m.group(1)):02d}{m.group(2)}".strip()
    return ""

# Identificação de relatório: escolha padronizada ou descrição livre.
PARTES_PADRAO = [f"Parte {n:02d}" for n in range(1, 31)]
PARTE_MANUAL = "Outra identificação (digitar manualmente)"


def sugerir_selecao_parte(nome):
    sugestao = parte_sugerida(nome)
    m = re.match(r"^Parte (\d+)(.*)$", sugestao, flags=re.I)
    if m:
        base = f"Parte {int(m.group(1)):02d}"
        if base in PARTES_PADRAO:
            complemento = m.group(2).strip(" \t-_–—")
            return base, complemento, sugestao
        return PARTE_MANUAL, "", sugestao
    return None, "", ""


def montar_identificacao_parte(selecao, complemento="", manual=""):
    if selecao == PARTE_MANUAL:
        return str(manual or "").strip()
    if selecao in PARTES_PADRAO:
        complemento = str(complemento or "").strip(" \t-_–—")
        return f"{selecao} - {complemento}" if complemento else selecao
    return ""


def selecionar_parte(nome_arquivo, chave):
    sugestao, complemento_sugerido, texto_sugerido = sugerir_selecao_parte(nome_arquivo)
    opcoes = PARTES_PADRAO + [PARTE_MANUAL]
    indice = opcoes.index(sugestao) if sugestao in opcoes else None
    selecao = st.selectbox(
        "Parte do relatório",
        options=opcoes,
        index=indice,
        placeholder="Selecione a parte",
        key=f"selecao_parte_{chave}",
        help="Escolha de 01 a 30 ou informe outra identificação."
    )
    if selecao == PARTE_MANUAL:
        manual = st.text_input(
            "Identificação manual",
            value=texto_sugerido,
            placeholder="Ex.: Parte 31, HJK 02, Complementar",
            key=f"parte_manual_{chave}"
        )
        return montar_identificacao_parte(selecao, manual=manual)
    if selecao in PARTES_PADRAO:
        complemento = st.text_input(
            "Unidade ou complemento (opcional)",
            value=complemento_sugerido,
            placeholder="Ex.: MAC, UPA, TFD, complementar",
            key=f"complemento_parte_{chave}"
        )
        return montar_identificacao_parte(selecao, complemento=complemento)
    return ""


def recarregar_historico():
    return chamada_2027("historico")["historico"]

def filtrar_historico(registros, municipio, competencia):
    return [r for r in registros if r["municipio"]==municipio and r["competencia"]==competencia]

# ============================================================
# CONTROLE DE PARTES POR MUNICÍPIO E COMPETÊNCIA
# ============================================================
def numero_parte_registrada(identificacao):
    """Reconhece números de 01 a 30, preservando os complementos no histórico."""
    texto = normalizar_texto(identificacao)
    m = re.match(r"^parte\s*0*(\d+)(?:\s|$)", texto)
    if not m:
        return None
    n = int(m.group(1))
    return n if 1 <= n <= 30 else None


def valor_historico_centavos(valor):
    d=Decimal(str(valor))
    if not d.is_finite():
        raise ValueError("Valor financeiro inválido no histórico.")
    return int((d*100).quantize(Decimal("1"),rounding=ROUND_HALF_UP))


def montar_controle_partes(registros, municipio, competencia):
    """O histórico ativo é a única fonte; não presume que todas as partes são obrigatórias."""
    selecionados = [
        r for r in registros
        if normalizar_texto(r.get("municipio")) == normalizar_texto(municipio)
        and str(r.get("competencia","")) == competencia
    ]
    partes = {n: [] for n in range(1,31)}
    manuais = {}
    for r in selecionados:
        nome = str(r.get("parte","")).strip() or "Sem identificação"
        item = (nome, valor_historico_centavos(r["valor_total"]))
        numero = numero_parte_registrada(nome)
        if numero is not None:
            partes[numero].append(item)
        else:
            manuais.setdefault(normalizar_texto(nome), []).append(item)

    def linha(identificacao, itens):
        return {
            "Parte": identificacao,
            "Situação": "Lançado" if itens else "Sem lançamento",
            "Relatórios": len(itens),
            "Identificações registradas": " | ".join(dict.fromkeys(nome for nome,_ in itens)) or "—",
            "Valor total": sum(v for _,v in itens)/100 if itens else None,
        }
    linhas = [linha(f"Parte {n:02d}",itens) for n,itens in partes.items()]
    extras = [linha(itens[0][0],itens) for itens in manuais.values()]
    extras.sort(key=lambda r: normalizar_texto(r["Parte"]))
    return {
        "partes": linhas,
        "extras": extras,
        "partes_lancadas": sum(bool(itens) for itens in partes.values()),
        "relatorios": len(selecionados),
        "valor_total": sum(valor_historico_centavos(r["valor_total"]) for r in selecionados)/100,
    }


def mostrar_controle_partes(registros, municipio, competencia):
    try:
        controle=montar_controle_partes(registros,municipio,competencia)
    except (InvalidOperation, ValueError, TypeError, KeyError) as erro:
        st.error("Não foi possível consolidar os valores do controle de partes. Confira o histórico.")
        return

    with st.container(border=True):
        st.subheader("Controle de partes")
        st.caption(f"{municipio} | {competencia}")
        c1,c2,c3=st.columns([1,1,1.45])
        c1.metric("Partes numeradas lançadas",controle["partes_lancadas"])
        c2.metric("Relatórios ativos",controle["relatorios"])
        c3.metric("Valor total registrado",formatar_moeda(controle["valor_total"]))
        st.caption("As partes 01 a 30 são opções de acompanhamento; sem lançamento não significa pendência obrigatória.")
        filtro=st.radio("Exibir partes",["Todas","Lançadas","Sem lançamento"],
                        horizontal=True,key="filtro_situacao_partes")
        linhas=controle["partes"]
        if filtro=="Lançadas":
            linhas=[r for r in linhas if r["Situação"]=="Lançado"]
        elif filtro=="Sem lançamento":
            linhas=[r for r in linhas if r["Situação"]=="Sem lançamento"]
        colunas=["Parte","Situação","Relatórios","Identificações registradas","Valor total"]

        def tabela(linhas):
            df=pd.DataFrame(linhas,columns=colunas)
            df["Valor total"]=df["Valor total"].map(lambda v: "—" if pd.isna(v) else formatar_moeda(v))
            df["Situação"]=df["Situação"].map({"Lançado":"● Lançado","Sem lançamento":"○ Sem lançamento"})
            def cor(s):
                return "background-color: #E4F4ED; color: #185F45; font-weight: 600;" if s=="● Lançado" else "color: #617483;"
            if df.empty:
                st.info("Nenhuma parte corresponde a este filtro.")
            else:
                estilo=df.style
                estilo=estilo.map(cor,subset=["Situação"]) if hasattr(estilo,"map") else estilo.applymap(cor,subset=["Situação"])
                st.dataframe(estilo,hide_index=True,use_container_width=True,
                             height=min(610,38+len(df)*36))
        tabela(linhas)
        if controle["extras"]:
            st.markdown("**Outras identificações registradas**")
            st.caption("Relatórios manuais ou partes fora da numeração padrão.")
            tabela(controle["extras"])
        export=pd.DataFrame(controle["partes"]+controle["extras"],columns=colunas)
        export.insert(0,"Competência",competencia)
        export.insert(0,"Município / ente",municipio)
        st.download_button("Exportar controle de partes (CSV)",csv_inconsistencias(export),
                           "controle_de_partes.csv","text/csv",key="exportar_controle_partes")



def render_historico():
    st.title("Histórico de faturamento")
    st.caption("Consulte os relatórios registrados, controle as partes e acompanhe os valores ativos.")
    try:
        registros = recarregar_historico()
    except Exception as e:
        st.warning(str(e)); return
    # Inclui municípios e meses ainda sem lançamento, para permitir acompanhamento.
    municipios_unicos={normalizar_texto(n):n for n in MUNICIPIOS}
    for r in registros:
        nome=str(r.get("municipio","")).strip()
        if nome: municipios_unicos.setdefault(normalizar_texto(nome),nome)
    municipios = ["Todos"] + sorted(municipios_unicos.values(),key=normalizar_texto)
    competencias = ["Todas"] + [f"{m:02d}/2027" for m in range(1,13)]
    x,y=st.columns(2)
    mun=x.selectbox("Município", municipios,key="municipio_historico")
    comp=y.selectbox("Competência", competencias,key="competencia_historico")
    filtrados=[r for r in registros if (mun=="Todos" or normalizar_texto(r["municipio"])==normalizar_texto(mun)) and (comp=="Todas" or r["competencia"]==comp)]
    if mun!="Todos" and comp!="Todas":
        with st.expander("Acompanhar partes 01 a 30"):
            mostrar_controle_partes(registros,mun,comp)
    else:
        st.info("Selecione um município e uma competência específicos para visualizar o controle de partes 01 a 30.")
    st.subheader("Relatórios ativos")
    if mun=="Todos" or comp=="Todas":
        st.metric("Valor dos relatórios ativos (filtro)",formatar_moeda(sum(r["valor_total"] for r in filtrados)))
    if not filtrados: st.info("Nenhum relatório corresponde ao filtro."); return
    colunas={"competencia":"Competência","municipio":"Município","parte":"Parte / unidade","arquivo":"Arquivo","valor_total":"Valor total","responsavel":"Responsável","data":"Data"}
    df=pd.DataFrame(filtrados)
    tabela_historico=df[list(colunas)].rename(columns=colunas).copy()
    tabela_historico["Valor total"]=tabela_historico["Valor total"].map(formatar_moeda)
    st.dataframe(tabela_historico,hide_index=True,use_container_width=True,height=min(520,38+35*len(tabela_historico)))
    st.download_button("Exportar histórico",df[list(colunas)].rename(columns=colunas).to_csv(index=False,sep=";").encode("utf-8-sig"),"historico_2027.csv")
    if usuario_logado_perfil()=="Administrador":
        with st.expander("Excluir um relatório — administrador"):
            selecao=st.selectbox("Relatório ativo", filtrados, format_func=lambda r:f'{r["municipio"]} | {r["competencia"]} | {r["parte"]} | {formatar_moeda(r["valor_total"])}')
            st.warning("A exclusão remove seus registros ativos no Google Sheets e recalcula apenas o município e a competência escolhidos.")
            motivo=st.text_area("Motivo da exclusão",key="motivo_exclusao")
            pronto=st.checkbox("Confirmo a exclusão deste relatório",key=f'excluir_{selecao["id"]}')
            if st.button("Excluir e recalcular",disabled=not (motivo.strip() and pronto)):
                try:
                    chamada_2027("excluir", id=selecao["id"], motivo=motivo)
                    st.session_state.pop("pesquisa_profissionais_2027",None)
                    st.session_state["aviso_2027"]="Relatório excluído; totais recalculados."
                    st.rerun()
                except Exception as e: st.error(str(e))


# ============================================================
# PESQUISA INDEPENDENTE DE PROFISSIONAIS NO HISTÓRICO ATIVO
# ============================================================
def texto_historico(v):
    if v is None or pd.isna(v): return ""
    return str(v).strip()


def identidade_historico_medico(r):
    crm=limpar_crm(r.get("crm",""))
    nome=texto_historico(r.get("profissional"))
    chave=texto_historico(r.get("crm_id"))
    return chave or chave_profissional(nome,crm) or "SEMIDENTIFICACAO"


def opcoes_profissionais_historico(registros):
    grupos={}
    for r in registros:
        identidade=identidade_historico_medico(r)
        g=grupos.setdefault(identidade,{"nomes":set(),"crms":set()})
        nome=texto_historico(r.get("profissional"))
        crm=limpar_crm(r.get("crm",""))
        if nome: g["nomes"].add(nome)
        if crm: g["crms"].add(crm)
    return {k:" / ".join(sorted(g["nomes"],key=normalizar_texto))+" | CRM "+(" / ".join(sorted(g["crms"])) or "não informado")
            for k,g in grupos.items()}


def dados_pesquisa_medicos(registros,municipio="Todos",competencia="Todas",identidade=None):
    selecionados=[r for r in registros
                  if (municipio=="Todos" or normalizar_texto(r.get("municipio"))==normalizar_texto(municipio))
                  and (competencia=="Todas" or texto_historico(r.get("competencia"))==competencia)
                  and (identidade is None or identidade_historico_medico(r)==identidade)]
    grupos={}; linhas=[]; total=Decimal("0"); faltam=0; ids=set()
    for i,r in enumerate(selecionados):
        id_relatorio=texto_historico(r.get("id"))
        # O id do lançamento é a referência do backend. Não une linhas anônimas por suposição.
        chave_id=id_relatorio or f"sem_id_{i}"
        ids.add(chave_id)
        ident=identidade_historico_medico(r)
        mun=texto_historico(r.get("municipio")); comp=texto_historico(r.get("competencia")); parte=texto_historico(r.get("parte"))
        nome=texto_historico(r.get("profissional")); crm=limpar_crm(r.get("crm",""))
        serv=texto_historico(r.get("atividades"))
        valor=numero_desconto(r.get("valor_bruto"))
        valor=valor.quantize(Decimal(".01"),rounding=ROUND_HALF_UP) if valor is not None else None
        if valor is None: faltam+=1
        else: total+=valor
        g=grupos.setdefault((chave_id,ident,mun,comp,parte),{"nomes":set(),"crms":set(),"servicos":{},"total":Decimal("0"),"faltam":0,"arquivo":texto_historico(r.get("arquivo")),"linhas":0})
        if nome: g["nomes"].add(nome)
        if crm: g["crms"].add(crm)
        if serv:
            for x in serv.split(" | "):
                x=x.strip()
                if x: g["servicos"][x]=g["servicos"].get(x,0)+1
        g["linhas"]+=1
        if valor is None: g["faltam"]+=1
        else: g["total"]+=valor
        linhas.append({"Profissional":nome,"CRM":crm,"Competência":comp,"Município":mun,"Parte":parte,
                       "Atividades":serv or "Não identificadas","Valor bruto":valor if valor is not None else None,
                       "Arquivo":texto_historico(r.get("arquivo")),"Aba":texto_historico(r.get("aba")),"Linha":r.get("linha_excel",""),
                       **{titulo:numero_desconto(r.get(chave)) for chave,titulo in (("plantoes","Plantões"),("consultas","Consultas"),("procedimentos","Procedimentos"),("exames","Exames"),("interconsultas","Interconsultas"),("horas","Horas"),("meses","Meses"),("pacotes","Pacotes"),("dias","Dias"))}})
    resumo=[]
    for (id_,ident,mun,comp,parte),g in grupos.items():
        resumo.append({"Profissional":" / ".join(sorted(g["nomes"],key=normalizar_texto)),
                       "CRM":" / ".join(sorted(g["crms"])),"Competência":comp,"Município":mun,"Parte":parte,
                       "Serviços registrados":" | ".join(x+(f" [em {n} registros]" if n>1 else "") for x,n in g["servicos"].items()) or "Não identificados",
                       "Valor bruto":g["total"] if not g["faltam"] else None,"Arquivo":g["arquivo"],"Linhas":g["linhas"]})
    def ordenar(r):
        comp=r["Competência"]
        return (comp[3:7]+comp[:2] if re.fullmatch(r"\d{2}/\d{4}",comp) else comp,
                normalizar_texto(r["Município"]),normalizar_texto(r["Parte"]),normalizar_texto(r["Profissional"]))
    resumo.sort(key=ordenar,reverse=True)
    linhas.sort(key=ordenar,reverse=True)
    return {"resumo":resumo,"linhas":linhas,"total":total,"faltam":faltam,"relatorios":len(ids),
            "municipios":len({normalizar_texto(r.get("municipio")) for r in selecionados if texto_historico(r.get("municipio"))}),
            "profissionais":len({identidade_historico_medico(r) for r in selecionados})}


def pesquisar_historico_medico(busca):
    # API que já existe no Apps Script. Nenhuma gravação, exclusão ou nova aba da planilha.
    resultado=chamada_2027("pesquisar",busca=busca)["medicos"]
    if not isinstance(resultado,list) or any(not isinstance(r,dict) for r in resultado):
        raise ValueError("A consulta retornou um formato inesperado.")
    return resultado


def render_pesquisa_medicos():
    st.title("Pesquisa de profissionais")
    st.caption("Consulte os profissionais nos relatórios ativos já lançados em 2027.")
    esquerda,direita=st.columns([3,1])
    busca=esquerda.text_input("Nome ou CRM",placeholder="Ex.: nome, sobrenome ou número do CRM",key="busca_medicos_2027").strip()
    direita.write("")
    botao=direita.button("Pesquisar / atualizar",type="primary",disabled=not normalizar_texto(busca),use_container_width=True,key="pesquisar_medicos_2027")
    chave_busca=normalizar_texto(busca)
    salvo=st.session_state.get("pesquisa_profissionais_2027",{})
    if botao:
        st.session_state.pop("pesquisa_profissionais_2027",None)
        salvo={}
        try:
            with st.spinner("Consultando o histórico de profissionais…"):
                registros=pesquisar_historico_medico(busca)
            salvo={"busca":chave_busca,"registros":registros,"consulta":st.session_state.get("contador_pesquisa_medicos",0)+1}
            st.session_state["contador_pesquisa_medicos"]=salvo["consulta"]
            st.session_state["pesquisa_profissionais_2027"]=salvo
        except Exception as e:
            st.error(f"Não foi possível consultar o histórico: {e}")
            return
    if not chave_busca:
        st.info("Digite o nome ou CRM do profissional.")
        return
    if salvo.get("busca")!=chave_busca:
        st.info("Clique em Pesquisar / atualizar para consultar os lançamentos.")
        return
    registros=salvo["registros"]
    if not registros:
        st.info("Nenhum lançamento ativo encontrado para esta pesquisa.")
        return
    consulta=salvo["consulta"]
    profissionais=opcoes_profissionais_historico(registros)
    identidade=None
    if len(profissionais)>1:
        st.caption(f"{len(profissionais)} profissionais encontrados. Selecione um nome/CRM para consultar os valores individualmente.")
        identidade=st.selectbox("Profissional",list(sorted(profissionais,key=lambda k:normalizar_texto(profissionais[k]))),format_func=lambda k:profissionais[k],index=None,placeholder="Selecione o profissional",key=f"profissional_pesquisa_{consulta}")
        if identidade is None: return
    else:
        identidade=next(iter(profissionais),None)
        if identidade is not None: st.markdown(f"**{profissionais[identidade]}**")
    sub=[r for r in registros if identidade is None or identidade_historico_medico(r)==identidade]
    municipios=sorted({texto_historico(r.get("municipio")) for r in sub if texto_historico(r.get("municipio"))},key=normalizar_texto)
    comps=sorted({texto_historico(r.get("competencia")) for r in sub if texto_historico(r.get("competencia"))},key=lambda c:c[3:]+c[:2],reverse=True)
    chave_filtro=hashlib.sha256(str(identidade).encode()).hexdigest()[:12]
    m,c=st.columns(2)
    municipio=m.selectbox("Município",["Todos"]+municipios,key=f"municipio_pesquisa_{consulta}_{chave_filtro}")
    competencia=c.selectbox("Competência",["Todas"]+comps,key=f"competencia_pesquisa_{consulta}_{chave_filtro}")
    dados=dados_pesquisa_medicos(sub,municipio,competencia,identidade)
    a,b,c=st.columns([1,1,1.5])
    a.metric("Relatórios ativos",dados["relatorios"])
    b.metric("Municípios",dados["municipios"])
    total_exibido="—" if dados["faltam"] and dados["faltam"]==len(dados["linhas"]) else formatar_moeda(dados["total"])
    c.metric("Valor bruto identificado" if dados["faltam"] else "Valor bruto registrado",total_exibido)
    if dados["faltam"]:
        st.warning(f"{dados['faltam']} linha(s) sem valor bruto identificado. O total exibido é parcial.")
    if not dados["resumo"]:
        st.info("Nenhum relatório corresponde aos filtros.")
        return
    st.subheader("Lançamentos do profissional")
    df=pd.DataFrame(dados["resumo"])
    df["Valor bruto"]=df["Valor bruto"].map(lambda v:"Não identificado" if pd.isna(v) else formatar_moeda(v))
    st.dataframe(df[["Competência","Município","Parte","Profissional","CRM","Serviços registrados","Valor bruto","Linhas","Arquivo"]],
                 hide_index=True,use_container_width=True,height=min(480,38+35*len(df)),
                 column_config={"Serviços registrados":st.column_config.TextColumn(width="large"),"Profissional":st.column_config.TextColumn(width="medium"),"Arquivo":st.column_config.TextColumn(width="medium")})
    st.caption("Valores brutos por profissional e relatório, antes dos descontos. O histórico não comprova pagamento ou repasse ao médico.")
    with st.expander("Detalhamento por linha do relatório"):
        detalhe=pd.DataFrame(dados["linhas"])
        detalhe["Valor bruto"]=detalhe["Valor bruto"].map(lambda v:"Não identificado" if pd.isna(v) else formatar_moeda(v))
        st.dataframe(detalhe,hide_index=True,use_container_width=True,height=min(480,38+35*len(detalhe)))
        st.caption("O histórico armazena os serviços e quantitativos identificados por linha, não o valor individual de cada serviço quando vários serviços estão na mesma linha.")
        st.download_button("Exportar linhas (CSV)",csv_inconsistencias(detalhe),"historico_medico_detalhado.csv","text/csv",key="exportar_linhas_medicos_2027")
    st.download_button("Exportar pesquisa (CSV)",csv_inconsistencias(df),"historico_medico.csv","text/csv",key="exportar_pesquisa_medicos_2027")
    st.caption("Use Pesquisar / atualizar para consultar alterações recentes de lançamentos.")


# ============================================================
# CENTRAL DE INCONSISTÊNCIAS
# ============================================================
COLUNAS_INCONSISTENCIAS = [
    "Gravidade", "Tipo", "Arquivo", "Parte", "Aba", "Linha do Excel",
    "Profissional", "CRM", "Tipo de serviço", "Serviço", "Informado no relatório", "Referência / correção", "Detalhe", "Ação recomendada"
]
CAMPOS_PRODUCAO = ["Plantoes","Consultas","Procedimentos","Exames","Interconsultas","Pacotes","Horas","Meses","Dias"]


def moeda_decimal(v):
    try:
        d = Decimal(str(v))
        return d if d.is_finite() else Decimal("0")
    except (InvalidOperation, ValueError, TypeError):
        return Decimal("0")


def conferir_inconsistencias(item, base):
    """Confere cadastro e cálculos usando apenas a base médica e o relatório."""
    dados, atividades = item["dados"], item["atividades"]
    arquivo, parte = item["arquivo"], item["parte"]
    auditoria = auditar_medicos(dados, base)
    ocorrencias = []
    nomes_base = set(base["nome_chave"].astype(str))
    nomes_por_crm={}; crms_por_nome={}
    for b in base.to_dict("records"):
        n=normalizar_texto(b.get("Profissional",""))
        c=chave_crm(b.get("CRM",""))
        if n and c:
            nomes_por_crm.setdefault(c,set()).add(str(b["Profissional"]).strip())
            crms_por_nome.setdefault(n,set()).add(str(b["CRM"]).strip())
    corretos = 0

    def referencia_cadastro(valores,sem_ref="Sem referência na base"):
        valores=sorted({str(v).strip() for v in valores if str(v).strip()})
        if not valores: return sem_ref
        if len(valores)==1: return valores[0]
        return "Possíveis: "+" / ".join(valores)

    def registrar(gravidade, tipo, detalhe, acao, linha=None, informado="", referencia="", observacao=""):
        linha = linha or {}
        ocorrencias.append({
            "Gravidade": gravidade, "Tipo": tipo, "Arquivo": arquivo, "Parte": parte,
            "Aba": linha.get("Aba", ""), "Linha do Excel": linha.get("Linha do Excel", ""),
            "Profissional": linha.get("Nome no relatório", linha.get("Profissional","")),
            "CRM": linha.get("CRM no relatório", linha.get("CRM","")),
            "Tipo de serviço": categoria_servico(linha.get("Tipo","")) if linha.get("Servico") or linha.get("Tipo") in CAMPOS_PRODUCAO else "Geral / cadastro",
            "Serviço": linha.get("Servico",""),
            "Informado no relatório": informado,
            "Referência / correção": referencia,
            "Observação curta": observacao,
            "Detalhe": detalhe, "Ação recomendada": acao
        })

    for r in auditoria.to_dict("records"):
        situacao = r["Situação"]
        nome, crm = r["Nome no relatório"], r["CRM no relatório"]
        referencia = r["Referência / sugestão"]
        if not crm_valido(crm):
            registrar("Prioritário", "CRM ausente ou inválido",
                      f"CRM informado: {crm or 'não preenchido'}.",
                      "Confira o CRM no relatório original. A identificação pelo nome é provisória.", r,
                      informado=crm or "Não preenchido",
                      referencia=referencia_cadastro(crms_por_nome.get(normalizar_texto(nome),set())),
                      observacao="CRM inválido; confirme o cadastro.")
        elif situacao == "CRM divergente para nome":
            registrar("Prioritário", "CRM divergente",
                      f"O nome consta na base com outro CRM ({referencia}).",
                      "Confirme a identificação do médico e corrija o relatório ou a base autorizada.", r,
                      informado=crm or "Não preenchido",
                      referencia=referencia_cadastro(crms_por_nome.get(normalizar_texto(nome),set())),
                      observacao="CRM cadastrado para este nome.")
        elif situacao == "Nome divergente para CRM":
            if normalizar_texto(nome) in nomes_base:
                registrar("Prioritário", "CRM associado a outro nome",
                          f"O CRM consta na base para {referencia}; o nome informado também está cadastrado.",
                          "Verifique a associação do CRM ao profissional e corrija a origem.", r,
                          informado=f"{nome} · CRM {crm}",
                          referencia="CRM informado → "+referencia_cadastro(nomes_por_crm.get(chave_crm(crm),set()))+"; Nome informado → CRM "+referencia_cadastro(crms_por_nome.get(normalizar_texto(nome),set())),
                          observacao="Conflito de identificação; não corrigir automaticamente.")
            else:
                registrar("Atenção", "Nome divergente",
                          f"Possível diferença de grafia. Referência da base: {referencia}.",
                          "Confira o nome e o CRM antes de prosseguir.", r,
                          informado=nome,
                          referencia=referencia_cadastro(nomes_por_crm.get(chave_crm(crm),set())),
                          observacao="Nome cadastrado para o CRM; confirmar grafia.")
        elif situacao == "Não localizado na base":
            registrar("Atenção", "Profissional não localizado na base",
                      "Nome e CRM não foram localizados na base interna.",
                      "Confirme o cadastro do médico antes de prosseguir.", r,
                      informado=f"{nome} · CRM {crm}",
                      referencia="Sem referência na base",
                      observacao="Conferir cadastro do profissional.")
        elif situacao == "Coincidente na base":
            corretos += 1
        else:
            registrar("Atenção", "Cadastro a conferir", situacao,
                      "Revise os dados do profissional.", r)

    # Uma aba selecionada mas não reconhecida não pode passar silenciosamente.
    diagnostico = item.get("diagnostico")
    if diagnostico is not None and not diagnostico.empty:
        for r in diagnostico.to_dict("records"):
            if r.get("Situação") != "OK" or not r.get("Lançamentos válidos",0):
                registrar("Atenção","Aba sem lançamentos reconhecidos",
                          str(r.get("Situação","Nenhum lançamento encontrado")),
                          "Confirme se a aba selecionada contém dados faturáveis.", r)

    resumo = resumo_faturamento(dados, atividades)
    informado = moeda_decimal(resumo["Valor bruto relatório"])
    valor_lancamento = moeda_decimal(resumo["Valor total"])
    if valor_lancamento <= 0:
        registrar("Prioritário","Valor total não positivo",
                  f"Valor identificado: {formatar_moeda(valor_lancamento)}.",
                  "Confira a origem do valor. A integração pode recusar valores negativos.",
                  informado=formatar_moeda(valor_lancamento),referencia="Não determinável",observacao="Valor total zero ou negativo; confira o relatório.")

    # A verificação matemática é independente do total bruto da atividade.
    # Divergências são alertas; só compara componentes compatíveis.
    bruto_calculado = Decimal("0")
    bruto_por_atividade = Decimal("0")
    cobertura = atividades is not None and not atividades.empty
    quantidades = {k: Decimal("0") for k in CAMPOS_PRODUCAO}
    problemas_preco = 0
    if cobertura:
        for r in atividades.to_dict("records"):
            q = moeda_decimal(r.get("Quantidade"))
            un = moeda_decimal(r.get("Valor unitario"))
            bruto = moeda_decimal(r.get("Valor bruto"))
            tipo = r.get("Tipo")
            if tipo in quantidades: quantidades[tipo] += q
            else: cobertura = False
            if not str(r.get("Codigo","") or "").strip():
                registrar("Atenção","Código não identificado",
                          f"Atividade: {r.get('Servico') or 'sem descrição'}.",
                          "Confirme a identificação do procedimento.",r,informado="Código não preenchido",referencia="Confirmar código do serviço",observacao="Código não identificado.")
            if q <= 0 or un <= 0:
                cobertura = False
                problemas_preco += 1
                registrar("Atenção","Quantidade ou valor unitário não conferível",
                          f"Quantidade: {q}; valor unitário: {formatar_moeda(un)}.",
                          "Confira o lançamento, a unidade de medida e o valor na origem.",r,
                          informado=f"Qtd. {q} · {formatar_moeda(un)}",referencia="Não determinável",observacao="Quantidade ou valor unitário inválido.")
                continue
            calculado = q * un
            bruto_calculado += calculado
            bruto_por_atividade += calculado.quantize(Decimal(".01"), rounding=ROUND_HALF_UP)
            if bruto > 0 and abs(bruto-calculado.quantize(Decimal(".01"),rounding=ROUND_HALF_UP)) > Decimal(".02"):
                registrar("Prioritário","Cálculo da atividade divergente",
                          f"Informado: {formatar_moeda(bruto)}; quantidade × unitário: {formatar_moeda(calculado)}.",
                          "Corrija o valor, a quantidade ou a fórmula original.",r,
                          informado=formatar_moeda(bruto),referencia=formatar_moeda(calculado.quantize(Decimal(".01"),rounding=ROUND_HALF_UP)),observacao="Resultado de quantidade × valor unitário.")

    # Cobertura: todas as categorias precisam coincidir, para não bloquear um
    # relatório somente porque o leitor não encontrou algumas atividades.
    for k in CAMPOS_PRODUCAO:
        qdados = moeda_decimal(somar_coluna_segura(dados,k))
        if abs(qdados-quantidades[k]) > Decimal(".000001"):
            cobertura = False
    calculado_total = bruto_calculado.quantize(Decimal(".01"),rounding=ROUND_HALF_UP)
    if informado > 0 and cobertura and calculado_total > 0:
        diferenca = min(abs(informado-calculado_total), abs(informado-bruto_por_atividade))
        if diferenca > Decimal(".02"):
            registrar("Prioritário","Valor total divergente",
                      f"Bruto informado: {formatar_moeda(informado)}; soma independente: {formatar_moeda(calculado_total)}; diferença: {formatar_moeda(diferenca)}.",
                      "Confira as fórmulas, as quantidades e os valores unitários do relatório.",
                      informado=formatar_moeda(informado),
                      referencia=(formatar_moeda(calculado_total) if calculado_total==bruto_por_atividade else formatar_moeda(calculado_total)+" / "+formatar_moeda(bruto_por_atividade)+" (arredondamento)"),
                      observacao="Soma independente dos valores brutos.")
    elif not cobertura:
        registrar("Atenção","Conferência financeira parcial",
                  "Nem todas as atividades ou valores unitários puderam ser comparados com os totais.",
                  "Confira manualmente os valores e os quantitativos antes de registrar.")

    # Mesmo CRM com nomes distintos no mesmo arquivo: sinaliza sem impedir
    # abreviações legítimas por si só; conflitos com a base são alertas prioritários.
    for _, grupo in dados.groupby("CRM_ID",dropna=False):
        crms = {chave_crm(r) for r in grupo["CRM"] if crm_valido(r)}
        nomes = {normalizar_texto(n) for n in grupo["Profissional"] if normalizar_texto(n)}
        if crms and len(nomes)>1:
            registrar("Atenção","Mesmo CRM com grafias diferentes",
                      "O mesmo identificador médico aparece com mais de uma grafia no relatório.",
                      "Confirme se os registros se referem ao mesmo profissional.",grupo.iloc[0].to_dict(),
                      informado=" / ".join(sorted(set(str(n) for n in grupo["Profissional"]))),
                      referencia=referencia_cadastro(set().union(*(nomes_por_crm.get(c,set()) for c in crms))),
                      observacao="Mesmo CRM em nomes diferentes; confirmar identidade.")

    return {"resumo":resumo, "corretos":corretos, "ocorrencias":ocorrencias,
            "cobertura_financeira":cobertura}


def csv_inconsistencias(df):
    """Protege a exportação CSV de textos interpretados como fórmulas."""
    seguro = df.copy()
    for col in seguro.columns:
        seguro[col] = seguro[col].map(
            lambda v: "'" + v if isinstance(v,str) and v.lstrip().startswith(("=","+","-","@")) else v
        )
    return seguro.to_csv(index=False,sep=";").encode("utf-8-sig")


def categoria_servico(tipo):
    chave=normalizar_texto(tipo)
    return {"plantoes":"Plantões","consultas":"Consultas","procedimentos":"Procedimentos",
            "exames":"Exames","interconsultas":"Interconsultas","pacotes":"Pacotes",
            "horas":"Horas","meses":"Meses","dias":"Dias"}.get(chave,str(tipo or "").strip() or "Não classificado")

def observacao_curta(r):
    if r.get("Observação curta"):
        return r["Observação curta"]
    detalhe=str(r.get("Detalhe") or "")
    if len(detalhe)>170:
        return detalhe[:167].rstrip()+"…"
    return detalhe

def filtro_ocorrencias(ocorrencias,gravidade="Todas",tipo="Todas",categoria="Todos"):
    return [r for r in ocorrencias
            if (gravidade=="Todas" or r["Gravidade"]==gravidade)
            and (tipo=="Todas" or r["Tipo"]==tipo)
            and (categoria=="Todos" or (r.get("Tipo de serviço") or "Geral / cadastro")==categoria)]

def mostrar_central(resultados):
    """Ocorrências são recomendações de conferência, não condições de bloqueio."""
    ocorrencias = [r for item in resultados for r in item["ocorrencias"]]
    prioritarios = sum(r["Gravidade"] == "Prioritário" for r in ocorrencias)
    alertas = len(ocorrencias)
    if not alertas:
        st.success("Nenhum alerta nas verificações realizadas.")
        return 0, 0
    st.warning(f"{alertas} alerta(s) para conferência. Você pode prosseguir com o lançamento após revisá-los.")
    with st.expander("Ver alertas e referências para correção"):
        ocorrencias = sorted(ocorrencias, key=lambda r: 0 if r["Gravidade"] == "Prioritário" else 1)
        busca = st.text_input("Pesquisar nome, CRM ou alerta", key="busca_alerta_simples")
        busca = normalizar_texto(busca)
        resultado = [r for r in ocorrencias if not busca or busca in normalizar_texto(
            " ".join(str(r.get(k, "")) for k in ("Profissional", "CRM", "Parte", "Tipo", "Informado no relatório", "Referência / correção"))
        )]
        if resultado:
            visivel = pd.DataFrame([{
                "Parte": r.get("Parte", ""),
                "Profissional / CRM": " · ".join(str(v) for v in (r.get("Profissional", ""), r.get("CRM", "")) if v),
                "Alerta": r["Tipo"],
                "Informado": r.get("Informado no relatório") or "—",
                "Referência / correção": r.get("Referência / correção") or "—",
                "Observação": observacao_curta(r),
            } for r in resultado])
            st.dataframe(visivel, hide_index=True, use_container_width=True, height=min(385, 38+35*len(visivel)),
                         column_config={"Profissional / CRM": st.column_config.TextColumn(width="large"),
                                        "Observação": st.column_config.TextColumn(width="medium")})
        else:
            st.info("Nenhum alerta corresponde à pesquisa.")
        st.download_button("Baixar todos os alertas (CSV)",
                           csv_inconsistencias(pd.DataFrame(ocorrencias, columns=COLUNAS_INCONSISTENCIAS)),
                           "alertas_faturamento.csv", "text/csv")
    return prioritarios, alertas


def normalizar_competencia_manual(valor):
    """Aceita M/AAAA ou MM/AAAA e devolve MM/AAAA; rejeita datas inválidas."""
    achado = re.fullmatch(r"([0-9]{1,2})\s*/\s*([0-9]{4})", str(valor or "").strip())
    if not achado or not 1 <= int(achado[1]) <= 12 or not 1 <= int(achado[2]) <= 9999:
        return ""
    return f"{int(achado[1]):02d}/{achado[2]}"

def busca_profissional_corresponde(r,busca):
    q=normalizar_texto(busca)
    if not q: return True
    nome=normalizar_texto(r.get("Profissional",""))
    crm=normalizar_texto(r.get("CRM",""))
    # Busca parcial, sem necessidade de acentos, pontuação ou UF do CRM.
    digitos=chave_crm(busca)
    return q in nome or q in crm or (bool(digitos) and digitos in chave_crm(r.get("CRM","")))

def filtrar_atividades_relatorio(atividades, busca="", categoria="Todos", servico="Todos"):
    """Filtros apenas de visualização: não modificam os dados de lançamento."""
    linhas = []
    for r in atividades.to_dict("records"):
        tipo = categoria_servico(r.get("Tipo", ""))
        if categoria != "Todos" and tipo != categoria:
            continue
        if servico != "Todos" and str(r.get("Servico", "")) != servico:
            continue
        if busca_profissional_corresponde(r, busca):
            linhas.append(r)
    return linhas


def resumir_atividades_relatorio(linhas):
    """Agrega quantidades por código, serviço, unidade, tipo e valor unitário informado."""
    grupos = {}
    for r in linhas:
        chave = (str(r.get("Codigo", "")), str(r.get("Servico", "")),
                 categoria_servico(r.get("Tipo", "")), str(r.get("Unidade de medida", "")),
                 moeda_decimal(r.get("Valor unitario")))
        g = grupos.setdefault(chave, {"quantidade": Decimal("0"), "medicos": set()})
        g["quantidade"] += moeda_decimal(r.get("Quantidade"))
        med = chave_profissional(r.get("Profissional", ""), r.get("CRM", ""))
        if med:
            g["medicos"].add(med)
    return [{"Código": k[0], "Serviço": k[1], "Tipo": k[2], "Unidade": k[3],
             "Quantidade": float(g["quantidade"]), "Médicos": len(g["medicos"]),
             "Valor unitário informado": formatar_moeda(k[4])}
            for k, g in grupos.items()]


def mostrar_servicos_relatorio(item):
    atividades = item["atividades"]
    if atividades is None or atividades.empty:
        return
    chave = "servicos_relatorio_" + item["hash"]
    tipos = sorted({categoria_servico(x) for x in atividades["Tipo"]})
    c1, c2 = st.columns([1.6, 1])
    busca = c1.text_input("Pesquisar médico ou CRM", placeholder="Nome, parte do nome ou CRM", key=chave+"_busca")
    categoria = c2.selectbox("Tipo de serviço", ["Todos"]+tipos, key=chave+"_tipo")
    opcoes = sorted({str(r.get("Servico", "")) for r in atividades.to_dict("records")
                    if categoria == "Todos" or categoria_servico(r.get("Tipo", "")) == categoria})
    servico = st.selectbox("Serviço / procedimento", ["Todos"]+opcoes, key=chave+"_servico_"+categoria)
    linhas = filtrar_atividades_relatorio(atividades, busca, categoria, servico)
    if not linhas:
        st.info("Nenhum lançamento corresponde aos filtros.")
        return
    modo = st.radio("Visualização", ["Por serviço", "Por médico"], horizontal=True,
                    index=1 if busca.strip() else 0, key=chave+"_modo_"+("busca" if busca.strip() else "total"))
    if modo == "Por serviço":
        tabela = pd.DataFrame(resumir_atividades_relatorio(linhas))
    else:
        tabela = pd.DataFrame([{"Profissional": r.get("Profissional", ""), "CRM": r.get("CRM", ""),
                               "Código": r.get("Codigo", ""), "Serviço": r.get("Servico", ""),
                               "Unidade": r.get("Unidade de medida", ""),
                               "Quantidade": float(moeda_decimal(r.get("Quantidade"))),
                               "Valor unitário informado": formatar_moeda(moeda_decimal(r.get("Valor unitario")))}
                              for r in linhas])
    st.dataframe(tabela, hide_index=True, use_container_width=True, height=min(420, 38+35*len(tabela)))


# ============================================================
# CONFERÊNCIA DO DESCONTO POR FATURAMENTO ANTERIOR
# ============================================================
def competencia_anterior(competencia):
    m,a=map(int,competencia.split("/"))
    return f"{m-1:02d}/{a}" if m>1 else f"12/{a-1}"


def taxa_desconto_mensal(total_anterior):
    # "Acima de": limites estritos, faixas não acumulativas.
    if total_anterior > Decimal("1500000"): return Decimal(".02")
    if total_anterior > Decimal("1000000"): return Decimal(".015")
    if total_anterior > Decimal("600000"): return Decimal(".01")
    return Decimal("0")


def percentual_desconto(taxa):
    if taxa is None: return "—"
    return format((taxa*100).normalize(),"f").replace(".",",")+"%"


def total_anterior_historico(registros,municipio,comp_anterior):
    selecionados=[r for r in registros if str(r.get("competencia",""))==comp_anterior and normalizar_texto(r.get("municipio"))==normalizar_texto(municipio)]
    if not selecionados: return None,0
    valores=[numero_desconto(r.get("valor_total")) for r in selecionados]
    if any(v is None or v<0 for v in valores): raise ValueError("Valor inválido no histórico anterior.")
    return sum((v.quantize(Decimal(".01"),rounding=ROUND_HALF_UP) for v in valores),Decimal("0")),len(selecionados)


def mostrar_base_desconto(municipio,competencia):
    anterior=competencia_anterior(competencia)
    total=None; quantidade=0; fonte=""
    chave=(municipio,anterior)
    # O histórico ativo é lido diretamente pelo Apps Script do Google Sheets.
    # Snapshot por análise, com atualização explícita para reduzir chamadas.
    ref=st.session_state.get("base_desconto_2027")
    atualizar=st.button("Atualizar base do desconto",key="atualizar_base_desconto")
    if atualizar or not ref or ref["chave"]!=chave:
        ref={"chave":chave,"total":None,"quantidade":0,"erro":""}
        if anterior.endswith("/2027"):
            try:
                total,quantidade=total_anterior_historico(recarregar_historico(),municipio,anterior)
                ref.update(total=total,quantidade=quantidade)
            except Exception:
                ref["erro"]="Não foi possível consultar o histórico ativo."
        else:
            ref["erro"]="O histórico conectado contempla apenas 2027."
        st.session_state["base_desconto_2027"]=ref
    total=ref["total"]; quantidade=ref["quantidade"]
    if total is not None:
        fonte=f"Histórico ativo do Google Sheets ({quantidade} relatório(s))"
        # O valor anterior vem do histórico ativo, sem desconto.
    else:
        st.warning((ref.get("erro") or "Não há relatórios ativos para o mês anterior.")+" Informe o valor bruto anterior da planilha, se disponível.")
        manual=st.text_input(f"Faturamento bruto de {anterior} (R$)",placeholder="Ex.: 1.200.000,00",key=f"base_desconto_manual_{municipio}_{anterior}")
        total=numero_desconto(manual)
        if total is not None and total<0: total=None
        if manual.strip() and total is None:
            st.error("Informe um valor monetário válido e não negativo.")
        fonte="Valor informado manualmente" if total is not None else "Base anterior indisponível"
    taxa=taxa_desconto_mensal(total) if total is not None else None
    valor_texto=formatar_moeda(total) if total is not None else "—"
    st.markdown(f"**Desconto esperado: {percentual_desconto(taxa)}** · Faturamento bruto de {anterior}: {valor_texto}")
    with st.expander("Fonte e faixas do desconto"):
        st.caption(f"Fonte: {fonte}. Confira se o faturamento bruto anterior está fechado. Acima de R$ 600 mil: 1%; R$ 1 milhão: 1,5%; R$ 1,5 milhão: 2%.")
    return {"anterior":anterior,"total":total,"taxa":taxa,"fonte":fonte,"automatico":ref["total"] is not None,"quantidade":quantidade}


def moeda_desconto(d):
    valor=d.quantize(Decimal(".01"),rounding=ROUND_HALF_UP)
    return formatar_moeda(valor if valor else Decimal("0"))


def conferir_desconto_relatorio(item,base_desc):
    taxa=base_desc["taxa"]
    ocorrencias=[]; linhas=[]; incompleto=False; bruto_incompleto=False
    soma_bruto=Decimal("0"); soma_informado=Decimal("0"); soma_esperado=Decimal("0")
    vistos=set(); blocos={}; taxas=set()
    def alerta(tipo,r,informado,referencia,obs):
        ocorrencias.append({"Gravidade":"Atenção","Tipo":tipo,"Arquivo":item["arquivo"],"Parte":item["parte"],
            "Aba":r.get("Aba",""),"Linha do Excel":r.get("Linha do Excel",""),"Profissional":r.get("Profissional",""),
            "CRM":r.get("CRM",""),"Tipo de serviço":"Geral / cadastro","Serviço":"","Informado no relatório":informado,
            "Referência / correção":referencia,"Observação curta":obs,"Detalhe":obs,"Ação recomendada":"Confira o relatório original. O valor bruto do lançamento não será modificado."})
    if taxa is None:
        alerta("Base anterior do desconto indisponível",{},"Não disponível","Faturamento bruto de "+base_desc["anterior"],"Não foi possível confirmar o percentual aplicável.")
    for r in item["dados"].to_dict("records"):
        bloco=(r.get("Aba",""),r.get("Bloco desconto"))
        origem=(bloco,r.get("Linha origem desconto",r.get("Linha do Excel")))
        bruto=numero_desconto(r.get("Bruto explícito desconto"))
        desc=numero_desconto(r.get("Desconto informado"))
        declarada=numero_desconto(r.get("Taxa desconto declarada"))
        problema=r.get("Problema desconto")
        if not isinstance(problema,str): problema=""
        if origem in vistos:
            incompleto=True; bruto_incompleto=True
            if bloco in blocos: blocos[bloco]["incompleto"]=True
            alerta("Origem de desconto compartilhada",r,"Linha de valor repetida","Conferência manual","Mais de um profissional associado à mesma célula; não somar em duplicidade.")
            continue
        vistos.add(origem)
        info=blocos.setdefault(bloco,{"brutos":[],"valores":[],"totais":[],"r":r,"incompleto":False,"declarada":declarada,"problema":problema})
        if isinstance(r.get("Totais desconto declarados"),list):
            info["totais"].extend(r["Totais desconto declarados"])
        if bruto is None or bruto<0:
            incompleto=True; bruto_incompleto=True; info["incompleto"]=True
            alerta("Base do desconto não localizada",r,"Valor bruto indisponível","Conferir valor bruto","Não é possível calcular esta linha com segurança.")
            continue
        if bruto==0 and (desc is None or desc==0):
            continue
        soma_bruto+=bruto; info["brutos"].append(bruto)
        if declarada is not None: taxas.add(declarada)
        esperado=bruto*taxa if taxa is not None else None
        if esperado is not None: soma_esperado+=esperado
        if desc is None:
            incompleto=True; info["incompleto"]=True
            # Um relatório sem coluna, quando a regra é 0%, não prova a ausência de descontos extraordinários.
            if not problema:
                alerta("Desconto não conferível",r,"Valor não identificado",moeda_desconto(esperado) if esperado is not None else "Conferir manualmente","Célula de desconto vazia ou inválida.")
            resultado="Não conferido"
        else:
            soma_informado+=desc; info["valores"].append(desc)
            referencia=taxa if taxa is not None else declarada
            if referencia is not None and abs(desc-bruto*referencia)>Decimal(".0050001"):
                resultado="Divergente" if taxa is not None else "Diverge do cabeçalho"
                alerta("Valor do desconto divergente" if taxa is not None else "Cálculo diverge do desconto declarado",r,
                       moeda_desconto(desc),moeda_desconto(bruto*referencia),
                       "Desconto a maior." if desc>bruto*referencia else "Desconto a menor.")
            else:
                resultado="Coerente" if taxa is not None else "Percentual não confirmado"
        linhas.append({"Aba":r.get("Aba",""),"Linha":r.get("Linha do Excel",""),"Profissional":r.get("Profissional",""),"CRM":r.get("CRM",""),
                      "Bruto":moeda_desconto(bruto),"Desconto informado":moeda_desconto(desc) if desc is not None else "—",
                      "Desconto esperado":moeda_desconto(esperado) if esperado is not None else "—",
                      "Diferença":moeda_desconto(desc-esperado) if desc is not None and esperado is not None else "—","Resultado":resultado})
    for bloco,i in blocos.items():
        r=i["r"]; declarada=i["declarada"]
        if i["problema"] and i["brutos"]:
            esperado_bloco=sum(i["brutos"],Decimal("0"))*taxa if taxa is not None else None
            alerta("Desconto não conferível",{**r,"Profissional":"","CRM":"","Linha do Excel":bloco[1]},
                   "Coluna não identificada",moeda_desconto(esperado_bloco) if esperado_bloco is not None else "Conferência manual",i["problema"]+".")
        if declarada is not None and taxa is not None and declarada!=taxa:
            alerta("Percentual de desconto divergente",{**r,"Profissional":"","CRM":"","Linha do Excel":bloco[1]},
                   percentual_desconto(declarada),percentual_desconto(taxa),"Percentual do cabeçalho diferente da faixa do mês anterior.")
        if i["incompleto"]: continue
        total_linhas=sum(i["valores"],Decimal("0"))
        total_arredondado=sum((x.quantize(Decimal(".01"),rounding=ROUND_HALF_UP) for x in i["valores"]),Decimal("0"))
        for linha,total in i["totais"]:
            if total is None or min(abs(total-total_linhas),abs(total-total_arredondado))>Decimal(".0050001"):
                alerta("Total de desconto divergente",{**r,"Profissional":"","CRM":"","Linha do Excel":linha},
                       moeda_desconto(total) if total is not None else "Total não identificado",moeda_desconto(total_linhas),"Total declarado não corresponde à soma das linhas de desconto.")
    return {"ocorrencias":ocorrencias,"linhas":linhas,"bruto":soma_bruto,
            "informado":None if incompleto else soma_informado,
            "esperado":soma_esperado if taxa is not None and not bruto_incompleto else None,
            "taxas":taxas,"incompleto":incompleto}


def mostrar_resultado_desconto(item,desc,expanded=False):
    with st.expander("Conferência do desconto desta parte",expanded=expanded):
        c1,c2,c3=st.columns(3)
        c1.metric("Desconto no relatório",moeda_desconto(desc["informado"]) if desc["informado"] is not None else "—")
        c2.metric("Desconto esperado",moeda_desconto(desc["esperado"]) if desc["esperado"] is not None else "—")
        c3.metric("Diferença",moeda_desconto(desc["informado"]-desc["esperado"]) if desc["informado"] is not None and desc["esperado"] is not None else "—")
        if desc["taxas"]: st.caption("Percentual identificado no cabeçalho: "+", ".join(percentual_desconto(x) for x in sorted(desc["taxas"])))
        if desc["incompleto"]:
            st.warning("Conferência parcial: há valores ausentes ou ambíguos. Nenhuma diferença total foi presumida.")
        if desc["ocorrencias"]: st.warning(f'{len(desc["ocorrencias"])} alerta(s) de desconto. Confira a Central de Inconsistências.')
        elif not desc["incompleto"]: st.success("Desconto coerente nas linhas e totais identificados.")
        if desc["linhas"]:
            st.dataframe(pd.DataFrame(desc["linhas"]),hide_index=True,use_container_width=True,height=min(420,38+35*len(desc["linhas"])))
        st.caption("Esta conferência é independente do abatimento de valor excedente e não altera o faturamento bruto.")


# ============================================================
# CONFIRMAÇÃO DE LANÇAMENTO — PRÉVIA E RECIBO
# ============================================================
def assinatura_lancamento(payloads,responsavel,perfil):
    # Vincula a aprovação a todo o conteúdo enviado, e não apenas ao nome do arquivo.
    texto=json.dumps([responsavel,perfil,payloads],sort_keys=True,ensure_ascii=False,default=str)
    return hashlib.sha256(texto.encode("utf-8")).hexdigest()


def assinatura_destino(ret):
    # Só usa informações retornadas pela integração atual; não inventa totais.
    conflitos=sorted([(str(x["id"]),str(x["parte"]),str(x.get("hash","")),
                       valor_historico_centavos(x["valor_total"])) for x in ret.get("conflitos",[])])
    return (str(ret["aba"]),int(ret["linha"]),valor_historico_centavos(ret["valor_atual"]),
            bool(ret.get("pode_substituir")),tuple(conflitos))


def montar_previa_lancamento(payloads,ret,substituir=()):
    atual=valor_historico_centavos(ret["valor_atual"])
    ids=set(substituir)
    conflitos=ret.get("conflitos",[])
    if ids and ids!={x["id"] for x in conflitos}:
        raise ValueError("A substituição não corresponde aos conflitos verificados.")
    removidos=[x for x in conflitos if x["id"] in ids]
    anteriores={normalizar_texto(x["parte"]):valor_historico_centavos(x["valor_total"]) for x in removidos}
    linhas=[]
    for p in payloads:
        nome=normalizar_texto(p["parte"])
        novo=valor_historico_centavos(p["valor_total"])
        velho=anteriores.get(nome,0)
        linhas.append({"Parte":p["parte"],"Arquivo":p["arquivo"],
                       "Ação":"Substituir" if nome in anteriores else "Adicionar",
                       "Valor anterior":velho,"Valor do relatório":novo,
                       "Variação":novo-velho})
    entrada=sum(x["Valor do relatório"] for x in linhas)
    retirada=sum(valor_historico_centavos(x["valor_total"]) for x in removidos)
    return {"atual":atual,"entrada":entrada,"retirada":retirada,
            "variacao":entrada-retirada,"projetado":atual+entrada-retirada,"linhas":linhas}


def tabela_previa_lancamento(prev):
    tabela=pd.DataFrame(prev["linhas"])
    for col in ("Valor anterior","Valor do relatório","Variação"):
        tabela[col]=tabela[col].map(lambda v:formatar_moeda(v/100))
    return tabela


def limpar_previa_lancamento():
    st.session_state.pop("previa_2027",None)
    for chave in list(st.session_state):
        if chave.startswith("confirmacao_final_") or chave.startswith("substituir_previa_") or chave.startswith("motivo_previa_"):
            st.session_state.pop(chave,None)


def limpar_formulario_pos_lancamento():
    """Reseta o uploader somente após confirmação do envio, mantendo o recibo."""
    # Streamlit não permite atribuir diretamente ao file_uploader. Alterar
    # sua chave cria um seletor vazio e descarta os anexos da interface.
    st.session_state["geracao_upload_validacao_2027"] = st.session_state.get("geracao_upload_validacao_2027", 0) + 1
    st.session_state.pop("analises_2027", None)
    st.session_state.pop("base_desconto_2027", None)
    limpar_previa_lancamento()


def mostrar_comprovante_lancamento():
    r = st.session_state.get("recibo_lancamento_2027")
    if not r:
        return
    st.success(f'Lançamento confirmado · {r["municipio"]} · {r["competencia"]}. A tela está pronta para o próximo relatório.')
    if r["divergencia"]:
        st.warning("O total retornado pela planilha difere da prévia. Consulte o histórico antes de realizar outro lançamento.")
    with st.expander("Ver comprovante do último lançamento"):
        c1, c2, c3 = st.columns(3)
        c1.metric("Relatórios enviados", len(r["partes"]))
        c2.metric("Total da linha na planilha", formatar_moeda(r["valor_total"]))
        c3.metric("Médicos únicos na linha", formatar_numero(r["profissionais"]))
        st.caption(f'Aba {r["aba"]} · linha {r["linha"]} · responsável: {r["responsavel"]}')
        st.dataframe(pd.DataFrame([{"Parte": x["Parte"], "Ação": x["Ação"],
                                   "Valor registrado": formatar_moeda(x["Valor do relatório"]/100)} for x in r["partes"]]),
                     hide_index=True, use_container_width=True)
        if st.button("Fechar comprovante", key="fechar_recibo_2027"):
            st.session_state.pop("recibo_lancamento_2027", None)
            st.rerun()


def render_confirmacao_lancamento(payloads,municipio,mes,alertas,ocorrencias=(),base_desc=None):
    st.subheader("Lançamento")
    assinatura=assinatura_lancamento(payloads,usuario_logado_nome(),usuario_logado_perfil())
    # Uma única autorização final vale apenas para os relatórios e alertas conferidos.
    revisao=json.dumps([assinatura,alertas,ocorrencias,base_desc],sort_keys=True,ensure_ascii=False,default=str)
    assinatura=hashlib.sha256(revisao.encode("utf-8")).hexdigest()
    previa=st.session_state.get("previa_2027",{})
    if previa and previa.get("assinatura")!=assinatura:
        limpar_previa_lancamento()
        previa={}
    with st.container(border=True):
        st.markdown(f"**Destino: {municipio} · {mes}**")
        st.caption(f"Google Sheets 2027 · {len(payloads)} relatório(s) selecionado(s) · responsável: {usuario_logado_nome()}")
        if st.button("Atualizar prévia e conferir duplicidades" if previa else "Conferir destino e valores",
                     key="consultar_previa_2027",use_container_width=True):
            limpar_previa_lancamento()
            previa={}
            try:
                with st.spinner("Conferindo a linha de destino no Google Sheets…"):
                    ret=chamada_2027("previsualizar",relatorios=payloads)
                    assinatura_destino(ret)
                numero=st.session_state.get("contador_previa_2027",0)+1
                st.session_state["contador_previa_2027"]=numero
                previa={"assinatura":assinatura,"ret":ret,"numero":numero}
                st.session_state["previa_2027"]=previa
            except Exception as e:
                st.error(f"Não foi possível conferir o destino. Nenhum lançamento foi enviado: {e}")
        if not previa:
            st.info("Consulte a linha da planilha para visualizar os valores antes de confirmar.")
            return
        ret=previa["ret"]; numero=previa["numero"]
        st.write(f'**Aba:** {ret["aba"]}  |  **Linha:** {ret["linha"]}  |  **Célula do valor total:** B{ret["linha"]}')
        conflitos=ret.get("conflitos",[])
        substituir=[]
        motivo=""
        if conflitos:
            st.warning("Já existem relatórios ativos com a mesma parte ou arquivo.")
            st.dataframe(pd.DataFrame([{"Parte ativa":c["parte"],"Arquivo":c.get("arquivo",""),"Valor registrado":formatar_moeda(c["valor_total"])} for c in conflitos]),
                         hide_index=True,use_container_width=True)
            if usuario_logado_perfil()!="Administrador" or not ret.get("pode_substituir"):
                st.error("Duplicidade bloqueada. A substituição exige administrador e correspondência única de parte.")
                return
            if not st.checkbox("Substituir os relatórios conflitantes, mantendo o histórico de auditoria",key=f"substituir_previa_{numero}"):
                st.info("Autorize expressamente a substituição para calcular o novo total.")
                return
            substituir=[c["id"] for c in conflitos]
            motivo=st.text_input("Motivo da substituição (obrigatório)",key=f"motivo_previa_{numero}")
        else:
            st.success("Nenhuma duplicidade identificada na consulta.")
        try:
            calc=montar_previa_lancamento(payloads,ret,substituir)
        except Exception as e:
            st.error(f"Não foi possível calcular a prévia: {e}")
            return
        texto_valores = f'Valor atual: {formatar_moeda(calc["atual"]/100)} · Novos relatórios: {formatar_moeda(calc["entrada"]/100)}'
        if substituir:
            texto_valores += f' · Valor retirado: {formatar_moeda(calc["retirada"]/100)}'
        st.caption(texto_valores)
        st.metric("Total previsto após lançamento", formatar_moeda(calc["projetado"]/100))
        st.markdown("**Relatórios que serão registrados**")
        st.dataframe(tabela_previa_lancamento(calc),hide_index=True,use_container_width=True)
        with st.expander("Quantitativos destes relatórios"):
            campos={"plantoes":"Plantões","consultas":"Consultas / procedimentos / exames / laudos","horas":"Horas","quant_mes":"Meses","pacotes":"Pacotes","quant_dia":"Dias"}
            st.dataframe(pd.DataFrame([{"Parte":p["parte"],**{v:p[k] for k,v in campos.items()}} for p in payloads]),hide_index=True,use_container_width=True)
            st.caption("Quantitativos apenas dos arquivos selecionados. O total de médicos únicos e os totais acumulados são recalculados pelo Google Sheets; a fórmula do prestador é preservada.")
        if alertas:
            st.caption(f"{alertas} alerta(s) para revisão. Os dados originais serão mantidos no lançamento.")
        texto_confirmacao="Conferi os relatórios, o município, a competência, as partes e os valores acima"
        if alertas:
            texto_confirmacao+=", incluindo os alertas apresentados"
        if base_desc:
            texto_confirmacao+=". Conferi também a referência do desconto ou a sua indisponibilidade"
        texto_confirmacao+=". Autorizo o lançamento."
        # A autorização é renovada quando a consulta ou a opção de substituição muda.
        chave_final=f"confirmacao_final_{numero}_{int(bool(substituir))}"
        ok=st.checkbox(texto_confirmacao,key=chave_final)
        esquerda,direita=st.columns([1,2])
        if esquerda.button("Cancelar prévia",key="cancelar_previa_2027",use_container_width=True):
            limpar_previa_lancamento()
            st.rerun()
        if direita.button("Confirmar e registrar no Google Sheets",type="primary",key="registrar_final_2027",
                          use_container_width=True,disabled=not ok or bool(substituir and not motivo.strip())):
            # A API existente verifica novamente destino, valores e duplicidades ao gravar.
            # Reconsultamos também antes da gravação para não aprovar uma prévia desatualizada.
            try:
                with st.spinner("Revalidando o destino e a situação da planilha…"):
                    if base_desc and base_desc.get("automatico"):
                        total_anterior,q_anterior=total_anterior_historico(recarregar_historico(),municipio,base_desc["anterior"])
                        if total_anterior!=base_desc["total"] or q_anterior!=base_desc["quantidade"]:
                            limpar_previa_lancamento()
                            st.session_state.pop("base_desconto_2027",None)
                            st.warning("O faturamento anterior mudou. Atualize a conferência do desconto antes de lançar.")
                            return
                    nova=chamada_2027("previsualizar",relatorios=payloads)
                if assinatura_destino(nova)!=assinatura_destino(ret):
                    limpar_previa_lancamento()
                    st.warning("A situação da planilha mudou desde a sua conferência. Atualize a prévia e confirme novamente.")
                    return
            except Exception as e:
                limpar_previa_lancamento()
                st.error(f"Não foi possível revalidar o destino. O lançamento não foi enviado: {e}")
                return
            try:
                with st.spinner("Registrando relatórios no Google Sheets…"):
                    resposta=chamada_2027("lancar",relatorios=payloads,substituir=substituir,motivo=motivo)
                st.session_state.pop("pesquisa_profissionais_2027",None)
                st.session_state["recibo_lancamento_2027"]={
                    "municipio":municipio,"competencia":mes,"aba":ret["aba"],"linha":resposta["linha"],
                    "responsavel":usuario_logado_nome(),"valor_total":resposta["valor_total"],
                    "profissionais":resposta["profissionais"],"partes":calc["linhas"],
                    "divergencia":valor_historico_centavos(resposta["valor_total"])!=calc["projetado"] or int(resposta["linha"])!=int(ret["linha"])}
                limpar_formulario_pos_lancamento()
                st.rerun()
            except Exception as e:
                limpar_previa_lancamento()
                st.error(f"Não foi possível confirmar a resposta do lançamento: {e}. Consulte o histórico antes de tentar novamente, pois o envio pode ter sido concluído.")



# ============================================================
# SUGESTÕES DO NOME DO ARQUIVO (SEMPRE EDITÁVEIS)
# ============================================================
def sugerir_dados_arquivo(nome,municipios):
    stem=Path(nome).stem
    normal=normalizar_texto(stem)
    achados=[m for m in municipios if re.search(r"(?<!\w)"+re.escape(normalizar_texto(m))+r"(?!\w)",normal)]
    # Ex.: FHEMIG - Barbacena é mais específico que Barbacena.
    achados=[m for m in achados if not any(m!=outro and re.search(r"(?<!\w)"+re.escape(normalizar_texto(m))+r"(?!\w)",normalizar_texto(outro)) for outro in achados)]
    mun=achados[0] if len(achados)==1 else None
    padrao_data=r"(?<!\d)(\d{1,2})\s*[./_-]\s*(\d{1,2})\s*[./_-]\s*(20\d{2})(?!\d)"
    datas=[]
    for match in re.finditer(padrao_data,stem):
        try: datas.append(date(int(match[3]),int(match[2]),int(match[1])))
        except ValueError: pass
    if len(datas)==1:
        m=re.search(r"(?<!\d)(\d{1,2})\s+(?:a|até)\s+"+padrao_data,stem,re.I)
        if m:
            try:
                inicio=date(int(m[4]),int(m[3]),int(m[1]))
                if inicio<=datas[0]: datas.insert(0,inicio)
            except ValueError: pass
    sem_datas=re.sub(padrao_data," ",stem)
    meses=set()
    for match in re.finditer(r"(?<!\d)(0?[1-9]|1[0-2])\s*[./_ -]\s*(20\d{2})(?!\d)",sem_datas):
        meses.add(f"{int(match[1]):02d}/{match[2]}")
    nomes_mes={"janeiro":1,"jan":1,"fevereiro":2,"fev":2,"marco":3,"mar":3,"abril":4,"abr":4,
               "maio":5,"mai":5,"junho":6,"jun":6,"julho":7,"jul":7,"agosto":8,"ago":8,
               "setembro":9,"set":9,"outubro":10,"out":10,"novembro":11,"nov":11,"dezembro":12,"dez":12}
    for match in re.finditer(r"\b("+"|".join(nomes_mes)+r")\s+(?:de\s+)?(20\d{2})\b",normalizar_texto(sem_datas)):
        meses.add(f"{nomes_mes[match[1]]:02d}/{match[2]}")
    periodo=(datas[0],datas[1]) if len(datas)==2 and datas[0]<=datas[1] else ()
    # Uma faixa de datas em dois meses não determina a competência de faturamento.
    if not meses and periodo and (periodo[0].year,periodo[0].month)==(periodo[1].year,periodo[1].month):
        meses.add(periodo[0].strftime("%m/%Y"))
    mes=next(iter(meses)) if len(meses)==1 else None
    parte,complemento,_=sugerir_selecao_parte(nome)
    return {"municipio":mun,"competencia":mes,"periodo":periodo,"parte":parte,"complemento":complemento,
            "municipios_encontrados":achados}


def sugestao_comum(sugestoes,campo):
    valores=[x.get(campo) for x in sugestoes]
    return valores[0] if valores and valores[0] and all(v==valores[0] for v in valores) else None


def render_validacao():
    st.title("Validar e lançar relatórios")
    mostrar_comprovante_lancamento()
    with st.container(border=True):
        geracao = st.session_state.get("geracao_upload_validacao_2027", 0)
        arquivos=st.file_uploader("Anexar relatórios",type=["xlsx","xlsm","ods"],accept_multiple_files=True,
                                  key=f"relatorios_validacao_2027_{geracao}")
        if not arquivos:
            st.session_state.pop("analises_2027", None)
            st.session_state.pop("base_desconto_2027", None)
            limpar_previa_lancamento()
            return
        sugestoes=[sugerir_dados_arquivo(a.name,MUNICIPIOS) for a in arquivos or []]
        lote=hashlib.sha256(json.dumps([geracao,[(a.name,hashlib.sha256(a.getvalue()).hexdigest()) for a in arquivos or []]],ensure_ascii=False).encode()).hexdigest()[:24]
        mun_sug=sugestao_comum(sugestoes,"municipio")
        mes_sug=sugestao_comum(sugestoes,"competencia")
        periodo_sug=sugestao_comum(sugestoes,"periodo")
        x,y=st.columns(2)
        municipio=x.selectbox("Município / ente",MUNICIPIOS,index=MUNICIPIOS.index(mun_sug) if mun_sug in MUNICIPIOS else None,placeholder="Selecione a linha de destino",key=f"municipio_validacao_{lote}")
        outra="Outra competência (digitar manualmente)"
        opcoes_mes=[f"{m:02d}/2027" for m in range(1,13)]+[outra]
        escolha=y.selectbox("Competência de faturamento",opcoes_mes,index=opcoes_mes.index(mes_sug) if mes_sug in opcoes_mes else len(opcoes_mes)-1 if mes_sug else None,placeholder="Selecione a competência",key=f"competencia_validacao_{lote}")
        if escolha == outra:
            texto_mes=y.text_input("Informe mês e ano",value=mes_sug or "",placeholder="Ex.: 12/2026",key=f"competencia_manual_validacao_{lote}")
            mes=normalizar_competencia_manual(texto_mes)
            if not mes:
                y.caption("Informe uma competência válida no formato MM/AAAA.")
        else:
            mes=escolha
        if len({s["municipio"] for s in sugestoes if s["municipio"]})>1 or len({s["competencia"] for s in sugestoes if s["competencia"]})>1:
            st.warning("Os nomes dos arquivos sugerem municípios ou competências distintos. Separe os lotes ou confirme o destino correto.")
        if periodo_sug and not mes_sug:
            st.caption("Período identificado no nome do arquivo. A competência de faturamento deve ser selecionada separadamente.")
        somente_consulta=bool(mes and not mes.endswith("/2027"))
        if somente_consulta:
            y.info("Competência de outro ano: validação e consulta disponíveis, sem lançamento na planilha de 2027.")
        st.caption("A conferência de códigos e valores com as tabelas oficiais deve ser feita manualmente.")
        configs=[]
        for idx,a in enumerate(arquivos or []):
            b=a.getvalue()
            h=hashlib.sha256(b).hexdigest()
            try:
                abas=listar_abas_planilha_cache(b,a.name)
                abrir_config = len(arquivos)==1 or idx==0 or not sugestoes[idx].get("parte") or len(abas)!=1
                with st.expander(a.name, expanded=abrir_config):
                    parte=selecionar_parte(a.name, f"{geracao}_{idx}_{h}")
                    escolhidas=st.multiselect("Abas",abas,default=abas if len(abas)==1 else [],key=f"abas_{geracao}_{idx}_{h}")
                configs.append((a.name,b,h,parte,escolhidas))
            except Exception as e: st.error(f"{a.name}: {e}")
    if st.button("Analisar relatórios",type="primary",disabled=not arquivos or not mes,use_container_width=True):
        st.session_state.pop("analises_2027",None)
        st.session_state.pop("base_desconto_2027",None)
        limpar_previa_lancamento()
        st.session_state.pop("recibo_lancamento_2027",None)
        for chave in list(st.session_state):
            if chave.startswith("rev_"):
                st.session_state.pop(chave,None)
        if not mes or not municipio or len(configs)!=len(arquivos) or any(not c[3].strip() or not c[4] for c in configs):
            st.error("Confirme município, parte e abas de todos os arquivos.")
        elif len({c[2] for c in configs})!=len(configs):
            st.error("O mesmo arquivo foi selecionado mais de uma vez.")
        else:
            resultados=[]
            for nome,b,h,parte,abas in configs:
                try:
                    dados,atividades,diagnostico=processar_relatorio_cache(b,nome,tuple(abas),PARSER_VERSION)
                    if dados.empty: raise ValueError("Nenhum lançamento encontrado.")
                    item=dict(arquivo=nome,hash=h,municipio=municipio,competencia=mes,dados=dados,atividades=atividades,diagnostico=diagnostico,parte=parte,abas=tuple(abas),parser_version=PARSER_VERSION)
                    resultados.append(item)
                except Exception as e: st.error(f"{nome}: {e}")
            if len(resultados)==len(configs): st.session_state["analises_2027"]=resultados
    analises=st.session_state.get("analises_2027",[])
    if analises and any(a.get("parser_version") != PARSER_VERSION for a in analises):
        st.session_state.pop("analises_2027",None)
        limpar_previa_lancamento()
        st.info("Analise os relatórios novamente para usar a nova versão.")
        return
    if not analises: return
    if not mes or municipio!=analises[0]["municipio"] or mes!=analises[0]["competencia"] or [c[2] for c in configs]!=[a["hash"] for a in analises] or any(c[3]!=a["parte"] or tuple(c[4])!=a["abas"] for c,a in zip(configs,analises)):
        limpar_previa_lancamento()
        st.warning("Os dados de entrada mudaram. Analise novamente."); return
    try: base=carregar_base_medicos()
    except Exception as e: st.error(f"Base médica indisponível: {e}"); return
    try:
        conferencias=[conferir_inconsistencias(a,base) for a in analises]
    except Exception as erro:
        st.error(f"Não foi possível concluir a validação: {erro}")
        return
    base_desc = mostrar_base_desconto(municipio, mes)
    for a, c in zip(analises, conferencias):
        try:
            desc = conferir_desconto_relatorio(a, base_desc)
            c["desconto"] = desc
            c["ocorrencias"].extend(desc["ocorrencias"])
        except Exception:
            c["ocorrencias"].append({"Gravidade":"Atenção","Tipo":"Desconto não conferido","Arquivo":a["arquivo"],"Parte":a["parte"],"Profissional":"","CRM":"","Informado no relatório":"—","Referência / correção":"Conferência manual","Observação curta":"Não foi possível concluir a leitura dos descontos.","Detalhe":"Não foi possível concluir a leitura dos descontos.","Ação recomendada":"Confira o desconto no relatório original."})

    st.subheader("Resumo do lote")
    payloads, resumo_lote = [], []
    for a, conf in zip(analises, conferencias):
        resumo, desc = conf["resumo"], conf.get("desconto")
        resumo_lote.append({
            "Parte": a["parte"],
            "Valor bruto": formatar_moeda(resumo["Valor total"]),
            "Médicos": resumo["Profissionais"],
            "Desconto informado": moeda_desconto(desc["informado"]) if desc and desc["informado"] is not None else "—",
            "Desconto esperado": moeda_desconto(desc["esperado"]) if desc and desc["esperado"] is not None else "—",
            "Alertas": len(conf["ocorrencias"]),
        })
        # Alertas de cadastro, cálculo e desconto não impedem a preparação.
        if somente_consulta:
            continue
        try:
            payloads.append(preparar_lancamento(a, a["parte"]))
        except Exception as e:
            st.error(f'{a["parte"]}: {e}')

    st.dataframe(pd.DataFrame(resumo_lote), hide_index=True, use_container_width=True,
                 height=min(350, 38+35*len(resumo_lote)))
    if any(not crm_valido(v) for a in analises for v in a["dados"]["CRM"]):
        st.caption("CRM ausente ou inválido: contagem provisória pelo nome. Pode haver diferenças no total de médicos até regularizar o cadastro.")
    _, alertas = mostrar_central(conferencias)
    chave_detalhe = f"mostrar_detalhe_simples_{lote}"
    if st.checkbox("Mostrar detalhes do relatório", key=chave_detalhe):
        detalhe = (st.selectbox("Relatório", list(range(len(analises))),
                                format_func=lambda i: f'{analises[i]["parte"]} — {analises[i]["arquivo"]}',
                                key=f"detalhe_simples_{lote}") if len(analises)>1 else 0)
        a, conf = analises[detalhe], conferencias[detalhe]
        modo = st.radio("Consultar", ["Serviços e quantitativos", "Desconto", "Produção e diagnóstico"],
                        horizontal=True, key=f"tipo_detalhe_simples_{a['hash']}")
        if modo == "Serviços e quantitativos":
            if a.get("atividades") is not None and not a["atividades"].empty:
                mostrar_servicos_relatorio(a)
            else:
                st.info("Nenhuma atividade detalhada identificada.")
        elif modo == "Desconto":
            if conf.get("desconto"):
                mostrar_resultado_desconto(a, conf["desconto"], expanded=True)
            else:
                st.info("Conferência de desconto indisponível.")
        else:
            mostrar_analise(a["dados"], a["atividades"], a["diagnostico"])
    if somente_consulta:
        st.session_state.pop("previa_2027",None)
        st.info("Competência fora de 2027: somente consulta.")
        return
    if usuario_logado_perfil() not in ("Administrador", "Lançador"):
        st.info("Seu perfil pode validar, mas não registrar relatórios.")
        return
    if len(payloads)!=len(analises):
        limpar_previa_lancamento()
        st.error("Não foi possível preparar todos os arquivos para envio. Verifique a leitura dos relatórios.")
        return
    render_confirmacao_lancamento(payloads, municipio, mes, alertas,
                                  ocorrencias=[c["ocorrencias"] for c in conferencias],
                                  base_desc=base_desc)


# ============================================================
# CONFERÊNCIA RÁPIDA — SOMENTE NOMES E CRMS
# ============================================================
def texto_cadastro_rapido(valor):
    if valor is None or pd.isna(valor):
        return ""
    return str(valor).strip()


def colunas_cadastro_rapido(linha):
    """Reconhece o cabeçalho cadastral sem depender das colunas financeiras."""
    nomes = [normalizar_texto(v) for v in linha]
    rotulos_nome = {
        "profissional", "profissionais", "profissional medico", "profissionais medicos",
        "nome", "nome completo", "nome profissional", "nome do profissional",
        "nome do profissional medico", "nome medico", "nome do medico", "nome do a medico a",
        "medico", "medica", "medicos", "medico a", "nome do medico a",
        "medico responsavel", "nome do profissional de saude", "nome dos profissionais",
        "nome dos profissionais medicos", "nome do a profissional"
    }
    rotulos_crm = {
        "crm", "crm uf", "uf crm", "crm mg", "n crm", "no crm", "numero crm",
        "numero do crm", "registro crm", "registro no crm", "crm do profissional"
    }
    nome = next((i for i, v in enumerate(nomes) if v in rotulos_nome), None)
    if nome is None:
        nome = next((i for i, v in enumerate(nomes)
                     if "profission" in v and not any(t in v for t in
                         ("quant", "qtd", "numero", "total", "valor", "crm", "codigo"))), None)
    crm = next((i for i, v in enumerate(nomes)
                if v in rotulos_crm or v.startswith("crm ")), None)
    return nome, crm


def linha_administrativa_cadastro(nome):
    """Ignora rótulos de totais, rodapés e entidades, não pessoas cadastradas."""
    n = normalizar_texto(nome)
    prefixos = (
        "total", "subtotal", "soma", "qtd total", "quantidade total", "valor total",
        "relatorio", "servicos medicos", "competencia", "municipio", "consolidado",
        "clinica", "empresa", "prestador", "desconto", "retencao", "imposto", "iss", "inss",
        "assinatura", "carimbo", "responsavel pelo relatorio", "responsavel tecnico",
        "observacao", "observacoes", "secretaria municipal", "data de emissao",
    )
    return any(n == p or n.startswith(p + " ") for p in prefixos)


def ler_cadastros_rapido(arquivo_bytes, nome_arquivo):
    """Lê exclusivamente as duas colunas necessárias, inclusive CRM vazio/inválido."""
    registros, diagnosticos = [], []
    agrupados = {}
    engine = engine_planilha_por_nome(nome_arquivo)
    try:
        with pd.ExcelFile(io.BytesIO(arquivo_bytes), engine=engine) as excel:
            for aba in excel.sheet_names:
                try:
                    planilha = excel.parse(sheet_name=aba, header=None, dtype=object)
                except Exception as erro:
                    diagnosticos.append({"Arquivo": nome_arquivo, "Aba": aba,
                                         "Situação": f"Não foi possível ler: {erro}"})
                    continue
                if planilha.empty:
                    diagnosticos.append({"Arquivo": nome_arquivo, "Aba": aba, "Situação": "Aba vazia"})
                    continue
                coluna_nome = coluna_crm = None
                achou_cabecalho = False
                quantidade = 0
                for numero, linha in enumerate(planilha.itertuples(index=False, name=None), start=1):
                    # Os modelos podem repetir cabeçalhos ou mudar a ordem das colunas.
                    nc, cc = colunas_cadastro_rapido(linha)
                    if nc is not None and cc is not None:
                        coluna_nome, coluna_crm = nc, cc
                        achou_cabecalho = True
                        continue
                    if coluna_nome is None or coluna_crm is None:
                        continue
                    nome = texto_cadastro_rapido(linha[coluna_nome])
                    crm = limpar_crm(linha[coluna_crm])
                    if not nome and not crm:
                        continue
                    if linha_administrativa_cadastro(nome):
                        continue
                    # Ignora linhas decorativas vazias/pontuação. CRM preenchido,
                    # ainda que inválido, deve ser mantido para conferência.
                    if not crm and not re.search(r"[A-Za-z]", normalizar_texto(nome)):
                        continue
                    if normalizar_texto(nome) in ("profissional", "profissionais", "nome completo", "nome") and not crm:
                        continue
                    quantidade += 1
                    chave = (aba, nome, crm)
                    if chave not in agrupados:
                        agrupados[chave] = {"Profissional": nome, "CRM": crm,
                                            "Arquivo": nome_arquivo, "Aba": aba,
                                            "_linhas": []}
                    agrupados[chave]["_linhas"].append(str(numero))
                if not achou_cabecalho:
                    diagnosticos.append({"Arquivo": nome_arquivo, "Aba": aba,
                                         "Situação": "Cabeçalho de nome e CRM não identificado"})
                elif not quantidade:
                    diagnosticos.append({"Arquivo": nome_arquivo, "Aba": aba,
                                         "Situação": "Nenhum cadastro identificado"})
    except ImportError as erro:
        if engine == "odf":
            raise RuntimeError("Para abrir ODS, adicione 'odfpy' ao requirements.txt.") from erro
        raise
    for r in agrupados.values():
        linhas = ", ".join(r.pop("_linhas"))
        registros.append({**r, "Linhas": linhas})
    return registros, diagnosticos


def auditar_cadastros_rapido(registros, base):
    """Compara nomes e números do relatório com a base interna, sem corrigir a origem."""
    from collections import defaultdict
    por_nome, por_crm = defaultdict(set), defaultdict(set)
    for b in base.to_dict("records"):
        nome, crm = texto_cadastro_rapido(b.get("Profissional")), limpar_crm(b.get("CRM"))
        if nome and crm and crm_valido(crm):
            por_nome[normalizar_texto(nome)].add((nome, crm))
            por_crm[chave_crm(crm)].add((nome, crm))

    def referencia(valores, indice):
        return " / ".join(sorted({v[indice] for v in valores if v[indice]}))

    resultados = []
    for r in registros:
        nome, crm = texto_cadastro_rapido(r["Profissional"]), limpar_crm(r["CRM"])
        n, c = normalizar_texto(nome), chave_crm(crm)
        nomes = por_nome.get(n, set())
        crms = por_crm.get(c, set()) if crm_valido(crm) else set()
        coincidentes = {b for b in crms if normalizar_texto(b[0]) == n} if n else set()
        if not nome or not n:
            situacao = "Nome ausente"
            ref = crms
        elif not crm:
            situacao = "CRM ausente"
            ref = nomes
        elif not crm_valido(crm):
            situacao = "CRM inválido"
            ref = nomes
        elif coincidentes:
            situacao = "Coincidente na base"
            ref = coincidentes
        elif nomes and crms:
            situacao = "Nome e CRM em conflito"
            ref = nomes | crms
        elif crms:
            situacao = "Nome divergente para CRM"
            ref = crms
        elif nomes:
            situacao = "CRM divergente para nome"
            ref = nomes
        else:
            situacao = "Não localizado na base"
            ref = set()
        # Quando nome e CRM apontam para pessoas diferentes, separa claramente
        # a referência pelo CRM informado da referência pelo nome informado.
        if situacao == "Nome e CRM em conflito":
            nome_ref = "CRM informado: " + referencia(crms, 0)
            crm_ref = "Nome informado: " + referencia(nomes, 1)
        else:
            nome_ref = referencia(ref, 0)
            crm_ref = referencia(ref, 1)
        resultados.append({
            "Situação": situacao,
            "Nome no relatório": nome or "Não preenchido",
            "CRM no relatório": crm or "Não preenchido",
            "Nome na base": nome_ref or "—",
            "CRM na base": crm_ref or "—",
            "Arquivo": r["Arquivo"],
            "Aba": r["Aba"],
            "Linhas": r["Linhas"],
        })
    return pd.DataFrame(resultados, columns=[
        "Situação", "Nome no relatório", "CRM no relatório", "Nome na base",
        "CRM na base", "Arquivo", "Aba", "Linhas"
    ])


def render_conferencia_crm_rapida():
    st.title("Conferência rápida de nomes e CRMs")
    st.caption("Anexe os relatórios para comparar os cadastros com a base interna, sem lançar valores.")
    arquivos = st.file_uploader("Anexar relatórios", type=["xlsx", "xlsm", "ods"],
                               accept_multiple_files=True, key="arquivos_crm_rapido")
    if not arquivos:
        st.session_state.pop("cache_crm_rapido_2027", None)
        return
    try:
        base = carregar_base_medicos()
        if base.empty or not (base["nome_chave"].ne("") & base["CRM"].map(crm_valido)).any():
            st.error("A base de médicos não contém cadastros válidos. Não é possível conferir os nomes e CRMs.")
            return
    except Exception as erro:
        st.error(f"Não foi possível carregar a base de médicos: {erro}")
        return

    # Cache só nesta sessão e só com os cadastros extraídos; não armazena
    # os bytes de relatórios no cache nem chama o Apps Script.
    anterior = st.session_state.get("cache_crm_rapido_2027", {})
    atual, registros, diagnosticos = {}, [], []
    vistos = set()
    with st.spinner("Identificando nomes e CRMs..."):
        for arquivo in arquivos:
            dados = arquivo.getvalue()
            chave = (arquivo.name, hashlib.sha256(dados).hexdigest())
            if chave in vistos:
                continue
            vistos.add(chave)
            try:
                resultado = anterior.get(chave)
                if resultado is None:
                    resultado = ler_cadastros_rapido(dados, arquivo.name)
                atual[chave] = resultado
                registros.extend(resultado[0])
                diagnosticos.extend(resultado[1])
            except Exception as erro:
                diagnosticos.append({"Arquivo": arquivo.name, "Aba": "—",
                                     "Situação": f"Não foi possível ler: {erro}"})
    st.session_state["cache_crm_rapido_2027"] = atual

    if diagnosticos:
        st.warning(f"{len(diagnosticos)} aba(s) ou arquivo(s) sem conferência. Confira os detalhes abaixo.")
        with st.expander("Abas e arquivos não conferidos"):
            st.dataframe(pd.DataFrame(diagnosticos), hide_index=True, use_container_width=True)
    if not registros:
        st.info("Nenhum nome ou CRM foi identificado. Confira os cabeçalhos das planilhas.")
        return

    resultado = auditar_cadastros_rapido(registros, base)
    corretos = resultado["Situação"].eq("Coincidente na base")
    c1, c2, c3 = st.columns(3)
    c1.metric("Cadastros identificados", len(resultado))
    c2.metric("Corretos na base", int(corretos.sum()))
    c3.metric("Para conferir", int((~corretos).sum()))
    if corretos.all() and not diagnosticos:
        st.success("Todos os cadastros identificados coincidem com a base interna.")
    elif not corretos.all():
        st.warning("Verifique as divergências e os cadastros não localizados antes de lançar.")

    c1, c2, c3 = st.columns([1.5, 1, 1.2])
    busca = c1.text_input("Pesquisar nome ou CRM", placeholder="Nome, parte do nome ou CRM", key="busca_crm_rapido")
    filtro = c2.selectbox("Exibir", ["Todos", "Somente para conferir", "Somente corretos"], key="situacao_crm_rapido")
    arquivos_opcoes = sorted(resultado["Arquivo"].unique())
    # Inclui todas as origens e permite limitar a visualização sem refazer leitura.
    arquivo_sel = c3.selectbox("Arquivo", ["Todos"] + arquivos_opcoes, key="origem_crm_rapido_" +
                               hashlib.sha256(json.dumps(arquivos_opcoes, ensure_ascii=False).encode()).hexdigest()[:10])

    filtrado = resultado
    if filtro == "Somente para conferir":
        filtrado = filtrado[~corretos]
    elif filtro == "Somente corretos":
        filtrado = filtrado[corretos]
    if arquivo_sel != "Todos":
        filtrado = filtrado[filtrado["Arquivo"].eq(arquivo_sel)]
    q = normalizar_texto(busca)
    if q:
        numero = chave_crm(busca)
        def corresponde(r):
            nomes = [r["Nome no relatório"], r["Nome na base"]]
            crms = [r["CRM no relatório"], r["CRM na base"]]
            return (any(q in normalizar_texto(v) for v in nomes + crms) or
                    bool(numero and any(numero in chave_crm(v) for v in crms)))
        if not filtrado.empty:
            filtrado = filtrado[filtrado.apply(corresponde, axis=1)]
    filtrado = (filtrado.assign(_correto=filtrado["Situação"].eq("Coincidente na base"))
               .sort_values(["_correto", "Arquivo", "Nome no relatório"], kind="stable")
               .drop(columns="_correto"))
    st.caption(f"Exibindo {len(filtrado)} de {len(resultado)} cadastros. Repetições na mesma aba foram agrupadas.")
    if filtrado.empty:
        st.info("Nenhum cadastro encontrado para os filtros selecionados.")
    else:
        st.dataframe(estilizar_situacoes_layout(filtrado, ["Situação"]), hide_index=True, use_container_width=True,
                     height=min(550, 38 + 35 * len(filtrado)),
                     column_config={
                         "Situação": st.column_config.TextColumn(width="medium"),
                         "Nome no relatório": st.column_config.TextColumn(width="large"),
                         "CRM no relatório": st.column_config.TextColumn(width="small"),
                         "Nome na base": st.column_config.TextColumn(width="large"),
                         "CRM na base": st.column_config.TextColumn(width="medium"),
                     })
    pendencias = resultado[~corretos]
    if not pendencias.empty:
        st.download_button("Baixar divergências de nome e CRM", csv_inconsistencias(pendencias),
                           "divergencias_nomes_crm.csv", "text/csv", key="baixar_crm_rapido")
    st.caption("Conferência apenas da base interna. Não consulta o CRM oficial nem registra relatórios no Google Sheets.")


# ============================================================
# LAYOUT E PAINEL DE ACOMPANHAMENTO
# ============================================================
def aplicar_layout():
    st.markdown("""
<style>
    :root {
        --fm-bg: #f3f6fa;
        --fm-surface: #ffffff;
        --fm-ink: #142d40;
        --fm-muted: #4e6274;
        --fm-border: #dce4ec;
        --fm-primary: #0e756d;
        --fm-primary-hover: #095e57;
        --fm-navy: #112c41;
    }
    .stApp {
        background: var(--fm-bg);
        color: var(--fm-ink);
    }
    [data-testid="stHeader"] {
        background: var(--fm-bg);
    }
    [data-testid="stMainBlockContainer"], .block-container {
        max-width: 1460px;
        padding: 2.1rem 2.6rem 3.2rem;
    }
    [data-testid="stMain"] h1 {
        color: var(--fm-ink);
        font-size: clamp(1.8rem, 2.4vw, 2.5rem);
        font-weight: 760;
        letter-spacing: -.045em;
        line-height: 1.16;
        margin-bottom: .2rem;
    }
    [data-testid="stMain"] h2, [data-testid="stMain"] h3 {
        color: var(--fm-ink);
        font-weight: 680;
        letter-spacing: -.026em;
        line-height: 1.3;
    }
    [data-testid="stMain"] h2 { font-size: 1.48rem; }
    [data-testid="stMain"] h3 { font-size: 1.2rem; }
    [data-testid="stMain"] [data-testid="stCaptionContainer"] {
        color: var(--fm-muted);
    }
    [data-testid="stMain"] [data-testid="stWidgetLabel"] p {
        font-weight: 610;
        color: var(--fm-ink);
        font-size: .9rem;
    }
    [data-testid="stSidebar"] {
        background: var(--fm-navy);
        border-right: 1px solid #203e52;
    }
    [data-testid="stSidebar"] [data-testid="stSidebarContent"] {
        padding-top: .1rem;
    }
    [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3, [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] label {
        color: #e8f1f8 !important;
    }
    [data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {
        color: #c1d1dc !important;
    }
    [data-testid="stSidebar"] [role="radiogroup"] { gap: .32rem; }
    [data-testid="stSidebar"] [role="radiogroup"] label {
        min-height: 44px;
        padding: .5rem .65rem;
        border-radius: 8px;
        border-left: 3px solid transparent;
        transition: background-color .15s ease;
    }
    [data-testid="stSidebar"] [role="radiogroup"] label:hover {
        background: #1e4056;
    }
    [data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) {
        background: #24495e;
        border-left-color: #59d7c2;
        font-weight: 650;
    }
    [data-testid="stSidebar"] button {
        color: #e8f1f8;
        background: #1a374c;
        border: 1px solid #426075;
        border-radius: 8px;
    }
    [data-testid="stSidebar"] button:hover,
    [data-testid="stSidebar"] button:focus-visible {
        color: white;
        background: #2c4d61;
        border-color: #77b4c4;
    }
    .brand {
        padding: .65rem .15rem 1rem;
        border-bottom: 1px solid #395568;
        margin-bottom: .8rem;
    }
    .brand-title {
        color: #fff; font-size: 1.25rem; font-weight: 740;
        letter-spacing: -.035em; line-height: 1.2;
    }
    .brand-subtitle {
        color: #bed0dc; font-size: .8rem; margin-top: .42rem;
        letter-spacing: .025em;
    }
    .user-card {
        background: #1a394f;
        border: 1px solid #355368;
        border-radius: 10px;
        padding: .8rem .9rem;
        margin: .15rem 0 .7rem;
        overflow-wrap: anywhere;
    }
    .user-name { color: #fff; font-size: .92rem; font-weight: 650; }
    .user-role { color: #b9ccd9; font-size: .8rem; margin-top: .2rem; }
    [data-testid="stMetric"] {
        background: var(--fm-surface);
        border: 1px solid var(--fm-border);
        border-radius: 12px;
        padding: 1rem 1.15rem;
        min-width: 0;
        min-height: 105px;
        box-shadow: 0 2px 5px rgba(20,45,64,.035);
        border-top: 3px solid #148477;
    }
    [data-testid="stMetricLabel"] p {
        color: var(--fm-muted); font-size: .87rem; font-weight: 570;
    }
    [data-testid="stMetricValue"] {
        color: var(--fm-ink);
        font-size: clamp(1.25rem, 1.85vw, 1.85rem);
        font-weight: 720;
        letter-spacing: -.035em;
        font-variant-numeric: tabular-nums;
    }
    [data-testid="stMetricValue"] > div { white-space: normal; overflow-wrap: anywhere; }
    [data-testid="stVerticalBlockBorderWrapper"],
    [data-testid="stVerticalBlock"] > [data-testid="stContainer"] {
        border-radius: 12px;
    }
    [data-testid="stVerticalBlockBorderWrapper"] {
        background: var(--fm-surface);
    }
    [data-testid="stFileUploaderDropzone"] {
        background: #eef5f7;
        border: 1px dashed #9bb9c2;
        border-radius: 10px;
        padding: 1.25rem;
    }
    [data-testid="stFileUploaderDropzone"]:hover { border-color: #148477; }
    [data-testid="stExpander"] details {
        background: var(--fm-surface);
        border: 1px solid var(--fm-border);
        border-radius: 10px;
    }
    [data-testid="stExpander"] summary { font-weight: 580; }
    [data-testid="stDataFrame"] {
        border-radius: 9px;
        overflow: hidden;
        border: 1px solid var(--fm-border);
    }
    [data-testid="stMain"] input,
    [data-testid="stMain"] textarea {
        font-size: .95rem;
    }
    [data-testid="stMain"] [data-baseweb="input"],
    [data-testid="stMain"] [data-baseweb="select"] > div,
    [data-testid="stMain"] [data-baseweb="textarea"] {
        border-radius: 8px;
    }
    [data-testid="stMain"] [data-baseweb="input"]:focus-within,
    [data-testid="stMain"] [data-baseweb="select"] > div:focus-within,
    [data-testid="stMain"] [data-baseweb="textarea"]:focus-within {
        border-color: #0e756d;
    }
    .stButton button, .stDownloadButton button {
        border-radius: 8px;
        min-height: 42px;
        font-weight: 610;
    }
    .stButton button[kind="primary"] {
        background: var(--fm-primary);
        color: #fff;
        border: 1px solid var(--fm-primary);
    }
    .stButton button[kind="primary"]:hover {
        background: var(--fm-primary-hover);
        border-color: var(--fm-primary-hover);
    }
    .stButton button[kind="primary"]:disabled {
        background: #d6e3e2;
        border-color: #c2d1d0;
        color: #4b6462;
        opacity: 1;
    }
    button:focus-visible { outline: 2px solid #1a9486; outline-offset: 2px; }
    [data-testid="stMain"] hr { border-color: var(--fm-border); }
    .painel-kpis {
        display: grid;
        grid-template-columns: minmax(0, 1.8fr) minmax(0, 1fr) minmax(0, 1fr);
        gap: 14px;
        margin: .15rem 0 .35rem;
    }
    .painel-kpi {
        background: #fff;
        border: 1px solid #dce4ec;
        border-radius: 13px;
        padding: 18px 20px;
        min-width: 0;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        min-height: 117px;
        box-shadow: 0 2px 5px rgba(20,45,64,.04);
    }
    .painel-kpi-principal {
        background: linear-gradient(135deg,#112c41,#174b5c);
        border-color: #193e52;
        color: #fff;
    }
    .painel-kpi-label {
        color: #4e6274;
        font-size: .86rem;
        font-weight: 590;
        line-height: 1.3;
        margin-bottom: .8rem;
    }
    .painel-kpi-valor {
        color: #142d40;
        font-size: clamp(1.45rem, 2.3vw, 2.1rem);
        line-height: 1.17;
        letter-spacing: -.045em;
        font-weight: 740;
        font-variant-numeric: tabular-nums;
        overflow-wrap: anywhere;
    }
    .painel-kpi-principal .painel-kpi-label { color: #d9e7ed; }
    .painel-kpi-principal .painel-kpi-valor {
        color: #fff;
        font-size: clamp(1.55rem, 2.7vw, 2.45rem);
    }
    @media (max-width: 820px) {
        .painel-kpis { grid-template-columns: repeat(2,minmax(0,1fr)); }
        .painel-kpi-principal { grid-column: 1 / -1; }
        .painel-kpi { padding: 14px 16px; min-height: 95px; }
    }
    @media (max-width: 420px) {
        .painel-kpis { grid-template-columns: minmax(0,1fr); gap: 8px; }
        .painel-kpi-principal { grid-column: auto; }
    }
    @media (max-width: 900px) {
        [data-testid="stMainBlockContainer"], .block-container { padding: 1.65rem 1.25rem 2.5rem; }
        [data-testid="stMetric"] { padding: .85rem; min-height: 92px; }
        [data-testid="stMetricValue"] { font-size: 1.3rem; }
    }
    @media (max-width: 540px) {
        [data-testid="stMainBlockContainer"], .block-container { padding: 1.4rem .85rem 2rem; }
        [data-testid="stFileUploaderDropzone"] { padding: .75rem; }
        [data-testid="stMain"] h1 { font-size: 1.75rem; }
    }
</style>
""", unsafe_allow_html=True)


def cor_situacao_layout(valor):
    """Cores de leitura para situações; o texto permanece como informação principal."""
    valor = str(valor)
    if valor in ("Coincidente na base", "Correto", "Sem inconsistências", "Coerente", "Lançado"):
        return "background-color: #e5f4ec; color: #185c40; font-weight: 600;"
    if valor in ("Crítico", "Bloqueado", "CRM inválido", "CRM ausente", "Nome ausente", "Nome e CRM em conflito"):
        return "background-color: #fce8e8; color: #8b2525; font-weight: 600;"
    if valor in ("Atenção", "A conferir", "Parcial", "Não conferido", "Nome divergente para CRM",
                 "CRM divergente para nome", "Não localizado na base"):
        return "background-color: #fff0d7; color: #784a00; font-weight: 600;"
    return ""


def estilizar_situacoes_layout(df, colunas):
    """Mantém a tabela convencional se a versão do pandas não oferecer Styler."""
    try:
        estilo = df.style
        return (estilo.map(cor_situacao_layout, subset=colunas) if hasattr(estilo, "map")
                else estilo.applymap(cor_situacao_layout, subset=colunas))
    except (ImportError, AttributeError):
        return df


def ir_para_pagina_layout(pagina):
    # Callback de botão: a mudança ocorre antes da próxima execução do menu.
    st.session_state["menu_principal_2027"] = pagina


def atalhos_painel_layout():
    esquerda, direita = st.columns(2)
    esquerda.button("Novo lançamento", type="primary", use_container_width=True,
                    key="atalho_lancamento_layout", on_click=ir_para_pagina_layout,
                    args=("Validar relatórios",))
    direita.button("Conferir nomes e CRMs", use_container_width=True,
                   key="atalho_crm_layout", on_click=ir_para_pagina_layout,
                   args=("Conferência rápida de CRM",))


def dados_painel(registros, competencia="Todas as competências"):
    """Agrega apenas o histórico ativo, usando centavos para evitar erros de arredondamento."""
    colunas=["competencia","municipio","parte","valor_total","data"]
    linhas=[]
    for item in registros:
        if competencia!="Todas as competências" and item.get("competencia")!=competencia:
            continue
        municipio=str(item.get("municipio","")).strip()
        if not municipio or "valor_total" not in item:
            raise ValueError("Histórico contém um lançamento sem município ou valor.")
        try:
            valor=Decimal(str(item["valor_total"]))
            if not valor.is_finite(): raise ValueError("Valor não finito.")
            centavos=int((valor*100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
        except (InvalidOperation, ValueError, OverflowError):
            raise ValueError("Histórico contém um valor financeiro inválido.")
        linhas.append({"competencia":item.get("competencia",""),"municipio":municipio,
                       "parte":str(item.get("parte","")),"valor_total":centavos/100,
                       "data":str(item.get("data","")),"centavos":centavos})
    dados=pd.DataFrame(linhas,columns=colunas+["centavos"])
    if dados.empty:
        agrupado=pd.DataFrame(columns=["Município / ente","Valor total","Relatórios","Valor em reais"])
        return dados,agrupado,0.0
    # Consolida grafias equivalentes da mesma entidade, sem fundir municípios distintos.
    dados["chave_municipio"]=dados["municipio"].map(normalizar_texto)
    agrupado=(dados.groupby("chave_municipio",as_index=False)
        .agg(**{"Município / ente":("municipio","first"),"centavos":("centavos","sum"),"Relatórios":("municipio","size")}))
    agrupado["Valor total"]=agrupado["centavos"]/100
    agrupado["Valor em reais"]=agrupado["Valor total"].map(formatar_moeda)
    agrupado=agrupado.sort_values(["Valor total","Município / ente"],ascending=[False,True]).reset_index(drop=True)
    return dados,agrupado,float(dados["centavos"].sum())/100


def painel_indicadores(registros_count, municipios_count, total):
    """Três indicadores, com o valor financeiro como informação principal."""
    st.markdown(
        '<div class="painel-kpis">'
        '<div class="painel-kpi painel-kpi-principal"><div class="painel-kpi-label">Faturamento bruto registrado</div>'
        f'<div class="painel-kpi-valor">{escape(formatar_moeda(total))}</div></div>'
        '<div class="painel-kpi"><div class="painel-kpi-label">Relatórios ativos</div>'
        f'<div class="painel-kpi-valor">{escape(formatar_numero(registros_count))}</div></div>'
        '<div class="painel-kpi"><div class="painel-kpi-label">Municípios / entes com lançamento</div>'
        f'<div class="painel-kpi-valor">{escape(formatar_numero(municipios_count))}</div></div>'
        '</div>', unsafe_allow_html=True)


def municipios_painel(registros, municipios):
    unicos = {normalizar_texto(m): m for m in municipios if str(m).strip()}
    for r in registros:
        nome = str(r.get("municipio", "")).strip()
        if nome:
            unicos.setdefault(normalizar_texto(nome), nome)
    return sorted(unicos.values(), key=normalizar_texto)


def dados_evolucao_painel(dados):
    """Mostra os valores brutos registrados em cada mês, sem inferir fechamento."""
    meses = ("Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez")
    competencias = {f"{i:02d}/2027": nome for i, nome in enumerate(meses, 1)}
    if not set(dados["competencia"]).issubset(competencias):
        raise ValueError("Há competências fora de 2027 no histórico. Consulte a visão por município.")
    grupos = dados.groupby("competencia", dropna=False).agg(centavos=("centavos", "sum"), relatorios=("centavos", "size"))
    resultado = []
    for competencia, nome in competencias.items():
        centavos = int(grupos.loc[competencia, "centavos"]) if competencia in grupos.index else 0
        qtd = int(grupos.loc[competencia, "relatorios"]) if competencia in grupos.index else 0
        resultado.append({"Mês": nome, "Competência": competencia, "Valor total": centavos/100,
                          "Valor em reais": formatar_moeda(centavos/100),
                          "Relatórios": qtd, "Situação": "Com lançamentos" if qtd else "Sem lançamentos"})
    return pd.DataFrame(resultado)


def grafico_evolucao_painel(evolucao):
    tooltip = [{"field": "Competência", "type": "nominal", "title": "Competência"},
               {"field": "Valor em reais", "type": "nominal", "title": "Valor bruto registrado"},
               {"field": "Relatórios", "type": "quantitative", "title": "Relatórios ativos"},
               {"field": "Situação", "type": "nominal", "title": "Situação"}]
    spec = {
        "mark": {"type": "bar", "cornerRadiusTopLeft": 4, "cornerRadiusTopRight": 4},
        "encoding": {
            "x": {"field": "Mês", "type": "ordinal", "title": None,
                  "sort": evolucao["Mês"].tolist(),
                  "axis": {"labelAngle": 0, "labelPadding": 8, "domain": False, "ticks": False}},
            "y": {"field": "Valor total", "type": "quantitative", "title": "Valor bruto (R$)",
                  "scale": {"zero": True},
                  "axis": {"format": "~s", "grid": True, "gridColor": "#E2E8EE", "domain": False,
                           "labelColor": "#4E6274", "titleColor": "#4E6274"}},
            "color": {"condition": {"test": 'datum["Relatórios"] > 0', "value": "#138579"}, "value": "#DCE4EC"},
            "tooltip": tooltip,
        },
        "height": 275,
        "config": {"view": {"stroke": None}, "axis": {"labelFontSize": 12, "titleFontSize": 12}},
    }
    st.vega_lite_chart(evolucao, spec, use_container_width=True)
    st.caption("Meses sem lançamentos ativos aparecem sem barra. Os valores não indicam fechamento da competência.")


def grafico_municipios(agrupado):
    """Barras com valores em reais identificados sem depender do cursor."""
    if agrupado.empty:
        return
    maior = max(0.0, float(agrupado["Valor total"].max()))
    menor = min(0.0, float(agrupado["Valor total"].min()))
    escala = {"domain": [menor * 1.1, max(1.0, maior * 1.38, abs(menor) * .25)], "nice": False}
    tooltip = [
        {"field": "Município / ente", "type": "nominal", "title": "Município / ente"},
        {"field": "Valor em reais", "type": "nominal", "title": "Valor bruto registrado"},
        {"field": "Relatórios", "type": "quantitative", "title": "Relatórios ativos"},
    ]
    spec = {
        "height": max(90, len(agrupado) * 33),
        "encoding": {
            "y": {"field": "Município / ente", "type": "nominal", "title": None,
                  "sort": {"field": "Valor total", "order": "descending"},
                  "axis": {"labelLimit": 210, "labelFontSize": 12, "labelPadding": 9, "ticks": False, "domain": False}},
            "x": {"field": "Valor total", "type": "quantitative", "axis": None, "scale": escala},
            "tooltip": tooltip,
        },
        "layer": [
            {"mark": {"type": "bar", "cornerRadiusEnd": 4, "height": {"band": .62}, "color": "#138579"}},
            {"mark": {"type": "text", "align": "left", "dx": 8, "fontSize": 11, "fontWeight": 600,
                      "color": "#17324A", "clip": False},
             "encoding": {"text": {"field": "Valor em reais", "type": "nominal"}}},
        ],
        "config": {"view": {"stroke": None}, "axis": {"labelColor": "#4E6274"}},
    }
    st.vega_lite_chart(agrupado[["Município / ente", "Valor total", "Relatórios", "Valor em reais"]],
                       spec, use_container_width=True)


def render_painel():
    st.title("Painel de faturamento")
    st.caption("2027 · Relatórios ativos no Google Sheets")
    atalhos_painel_layout()
    try:
        with st.spinner("Atualizando faturamento..."):
            registros = recarregar_historico()
        if not isinstance(registros, list):
            raise ValueError("O histórico retornou em formato inesperado.")
    except Exception as erro:
        st.error("Não foi possível consultar o faturamento. Os valores não serão exibidos até reconectar.")
        with st.expander("Detalhes da conexão"):
            st.write(str(erro))
        if st.button("Tentar novamente"):
            st.rerun()
        return

    meses = ["Todas as competências"] + [f"{m:02d}/2027" for m in range(1, 13)]
    opcoes_municipio = ["Todos"] + municipios_painel(registros, MUNICIPIOS)
    filtro_mes, filtro_municipio, atualizar = st.columns([1.25, 1.65, .75])
    competencia = filtro_mes.selectbox("Competência", meses, key="competencia_painel")
    municipio = filtro_municipio.selectbox("Município / ente", opcoes_municipio, key="municipio_painel_2027")
    with atualizar:
        st.write("")
        st.button("Atualizar", use_container_width=True, key="atualizar_painel")
    fonte = [r for r in registros if municipio == "Todos" or normalizar_texto(r.get("municipio")) == normalizar_texto(municipio)]
    try:
        dados, agrupado, total = dados_painel(fonte, competencia)
    except ValueError as erro:
        st.error(str(erro))
        return
    painel_indicadores(len(dados), len(agrupado), total)
    st.caption("Valores brutos, antes de descontos, considerando somente os filtros selecionados.")

    if dados.empty:
        st.info("Nenhum relatório ativo para esta seleção.")
        return

    # Um único gráfico por vez. Quando há um município escolhido, a série
    # mensal é a visão inicial mais útil (se todas as competências estiverem selecionadas).
    with st.container(border=True):
        if competencia == "Todas as competências":
            modo = st.radio("Visualizar faturamento", ["Por município", "Por competência"],
                            index=1 if municipio != "Todos" else 0, horizontal=True,
                            key=f"visao_grafico_painel_{int(municipio != 'Todos')}")
        else:
            modo = "Por município"
        if modo == "Por competência":
            st.subheader("Evolução do faturamento em 2027")
            try:
                evolucao = dados_evolucao_painel(dados)
            except ValueError as erro:
                st.warning(str(erro))
            else:
                grafico_evolucao_painel(evolucao)
        else:
            st.subheader("Faturamento por município / ente")
            visivel = agrupado.head(8)
            grafico_municipios(visivel)
            if len(visivel) < len(agrupado):
                st.caption(f"Os {len(visivel)} maiores valores de {len(agrupado)} municípios / entes. Os totais incluem todos os resultados filtrados.")
        with st.expander("Consultar valores de todos os municípios"):
            tabela = agrupado[["Município / ente", "Valor em reais", "Relatórios"]].rename(columns={"Valor em reais": "Valor bruto"})
            st.dataframe(tabela, hide_index=True, use_container_width=True, height=min(480, 38+35*len(tabela)))
            st.download_button("Exportar valores (CSV)",
                               tabela.to_csv(index=False, sep=";").encode("utf-8-sig"),
                               "faturamento_por_municipio.csv")

    # A seção de histórico não compete visualmente com o gráfico.
    with st.container(border=True):
        st.subheader("Últimos lançamentos")
        recentes = dados.sort_values("data", ascending=False, kind="stable").head(5).copy()
        recentes["valor_total"] = recentes["valor_total"].map(formatar_moeda)
        st.dataframe(recentes[["municipio", "competencia", "parte", "valor_total"]].rename(columns={
            "municipio": "Município / ente", "competencia": "Competência",
            "parte": "Parte", "valor_total": "Valor bruto"}),
            hide_index=True, use_container_width=True, height=min(220, 38 + 35*len(recentes)),
            column_config={"Município / ente": st.column_config.TextColumn(width="medium")})
        st.button("Consultar histórico completo", key="atalho_historico_layout", use_container_width=True,
                  on_click=ir_para_pagina_layout, args=("Histórico",))


aplicar_layout()
exigir_login()
st.sidebar.markdown('<div class="brand"><div class="brand-title">Faturamento Médico</div><div class="brand-subtitle">ICISMEP · SERMEP | 2027</div></div>',unsafe_allow_html=True)
st.sidebar.markdown(
    '<div class="user-card"><div class="user-name">' + escape(usuario_logado_nome()) +
    '</div><div class="user-role">' + escape(usuario_logado_perfil()) + '</div></div>',
    unsafe_allow_html=True)
rotulos_menu = {
    "Painel inicial": "Painel inicial",
    "Conferência rápida de CRM": "Conferência rápida de CRM",
    "Validar relatórios": "Validar e lançar relatórios",
    "Histórico": "Histórico de lançamentos",
    "Pesquisa de profissionais": "Pesquisa de profissionais",
    "Base cadastral": "Base cadastral",
}
menu=st.sidebar.radio("Navegação", list(rotulos_menu), format_func=rotulos_menu.get,
                      key="menu_principal_2027", label_visibility="collapsed")
st.sidebar.divider()
if st.sidebar.button("Sair",use_container_width=True,key="sair_layout"): fazer_logout()
st.sidebar.caption(f"Versão {VERSAO}")
if aviso:=st.session_state.pop("aviso_2027",None): st.success(aviso)
if menu=="Painel inicial": render_painel()
elif menu=="Conferência rápida de CRM": render_conferencia_crm_rapida()
elif menu=="Validar relatórios": render_validacao()
elif menu=="Histórico": render_historico()
elif menu=="Pesquisa de profissionais": render_pesquisa_medicos()
else:
    st.title("Base cadastral")
    st.caption("Consulte os profissionais da base interna utilizada nas conferências de nome e CRM.")
    try:
        b=carregar_base_medicos()
        st.metric("Registros",len(b))
        q=st.text_input("Buscar nome ou CRM",placeholder="Nome completo, parte do nome ou CRM")
        if q.strip():
            resp=b[b["nome_chave"].str.contains(normalizar_texto(q),regex=False)|b["CRM"].str.contains(q,regex=False)]
            st.caption(f"{len(resp)} registro(s) encontrado(s).")
            st.dataframe(resp.drop(columns=["nome_chave","crm_chave"]),hide_index=True,use_container_width=True,height=min(530,38+35*len(resp)))
    except Exception as e: st.error(str(e))
