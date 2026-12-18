import io
import hashlib
import re
import unicodedata
from datetime import date
from calendar import monthrange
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
VERSAO = "5.6-2027"
PARSER_VERSION = "3.21-leitura-desconto"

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


def competencias_do_periodo(data_inicial, data_final):
    inicio = pd.Period(data_inicial, freq="M")
    fim = pd.Period(data_final, freq="M")
    return [p.strftime("%m/%Y") for p in pd.period_range(inicio, fim, freq="M")]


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

    st.title("Sistema de Faturamento Médico")
    st.caption("SERMEP | 2027")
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
    - Se o CRM estiver vazio, usa o nome normalizado como chave alternativa.
      Assim profissionais sem CRM não são descartados nem agrupados todos
      em uma única chave vazia.
    """
    crm_id = chave_crm(crm)
    if crm_id:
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

    crm_limpo = limpar_crm(crm)

    # CRM preenchido continua precisando ser válido.
    if crm_limpo:
        return crm_valido(crm)

    # CRM vazio não elimina o profissional. A existência de produção/valor
    # será confirmada posteriormente antes de o lançamento ser incluído.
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

            # REGRA DE SEGURANÇA PARA CRM VAZIO:
            # aceita o profissional sem CRM somente quando a própria linha
            # (ou a linha de clínica associada) possui produção quantitativa real.
            # Isso impede que rodapés como "DESCONTO 2%" ou retenções sejam
            # interpretados como profissionais apenas porque possuem valor financeiro.
            if not limpar_crm(crm):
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
from datetime import datetime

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
        if not crm_valido(m["crm"]):
            raise ValueError("Existe CRM ausente ou inválido. Corrija o relatório antes de registrar, para garantir a contagem única.")
        m["crm_id"] = chave_profissional(m["profissional"], m["crm"])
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
        mostrar_controle_partes(registros,mun,comp)
    else:
        st.info("Selecione um município e uma competência específicos para visualizar o controle de partes 01 a 30.")
    st.subheader("Relatórios ativos")
    if mun=="Todos" or comp=="Todas":
        st.metric("Valor dos relatórios ativos (filtro)",formatar_moeda(sum(r["valor_total"] for r in filtrados)))
    if not filtrados: st.info("Nenhum relatório corresponde ao filtro."); return
    colunas={"competencia":"Competência","municipio":"Município","parte":"Parte / unidade","arquivo":"Arquivo","valor_total":"Valor total","responsavel":"Responsável","data":"Data"}
    df=pd.DataFrame(filtrados)
    st.dataframe(df[list(colunas)].rename(columns=colunas),hide_index=True,use_container_width=True)
    st.download_button("Exportar histórico",df[list(colunas)].rename(columns=colunas).to_csv(index=False,sep=";").encode("utf-8-sig"),"historico_2027.csv")
    if usuario_logado_perfil()=="Administrador":
        st.subheader("Excluir um relatório")
        selecao=st.selectbox("Relatório ativo", filtrados, format_func=lambda r:f'{r["municipio"]} | {r["competencia"]} | {r["parte"]} | {formatar_moeda(r["valor_total"])}')
        st.warning("A exclusão remove seus registros ativos no Google Sheets e recalcula apenas o município e a competência escolhidos.")
        motivo=st.text_area("Motivo da exclusão",key="motivo_exclusao")
        pronto=st.checkbox("Confirmo a exclusão deste relatório",key=f'excluir_{selecao["id"]}')
        if st.button("Excluir e recalcular",disabled=not (motivo.strip() and pronto)):
            try:
                chamada_2027("excluir", id=selecao["id"], motivo=motivo)
                st.session_state["aviso_2027"]="Relatório excluído; totais recalculados."
                st.rerun()
            except Exception as e: st.error(str(e))
    with st.expander("Pesquisar médicos nos lançamentos ativos"):
        busca=st.text_input("Nome ou CRM")
        if busca.strip() and st.button("Pesquisar"):
            try:
                dados=chamada_2027("pesquisar",busca=busca)["medicos"]
                st.dataframe(pd.DataFrame(dados),hide_index=True,use_container_width=True)
            except Exception as e: st.error(str(e))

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
    """Classifica evidências da leitura atual; não consulta tabela de preços oficial."""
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
            registrar("Crítico", "CRM ausente ou inválido",
                      f"CRM informado: {crm or 'não preenchido'}.",
                      "Corrija o CRM no relatório original e envie novamente.", r,
                      informado=crm or "Não preenchido",
                      referencia=referencia_cadastro(crms_por_nome.get(normalizar_texto(nome),set())),
                      observacao="CRM inválido; confirme o cadastro.")
        elif situacao == "CRM divergente para nome":
            registrar("Crítico", "CRM divergente",
                      f"O nome consta na base com outro CRM ({referencia}).",
                      "Confirme a identificação do médico e corrija o relatório ou a base autorizada.", r,
                      informado=crm or "Não preenchido",
                      referencia=referencia_cadastro(crms_por_nome.get(normalizar_texto(nome),set())),
                      observacao="CRM cadastrado para este nome.")
        elif situacao == "Nome divergente para CRM":
            if normalizar_texto(nome) in nomes_base:
                registrar("Crítico", "CRM associado a outro nome",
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
        registrar("Crítico","Valor total não positivo",
                  f"Valor identificado: {formatar_moeda(valor_lancamento)}.",
                  "Verifique a planilha e a origem do valor; o sistema não registra valor total zero ou negativo.",
                  informado=formatar_moeda(valor_lancamento),referencia="Não determinável",observacao="Valor total deve ser positivo.")

    # A verificação matemática é independente do total bruto da atividade.
    # Divergências só bloqueiam se os componentes forem comparáveis.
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
                registrar("Crítico","Cálculo da atividade divergente",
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
            registrar("Crítico","Valor total divergente",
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
    # abreviações legítimas por si só. Já os conflitos com a base bloqueiam acima.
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
    ocorrencias = [r for item in resultados for r in item["ocorrencias"]]
    criticos = sum(r["Gravidade"]=="Crítico" for r in ocorrencias)
    alertas = sum(r["Gravidade"]=="Atenção" for r in ocorrencias)
    corretos = sum(item["corretos"] for item in resultados)
    st.subheader("Central de inconsistências")
    c1,c2,c3=st.columns(3)
    c1.metric("Cadastros coincidentes",corretos)
    c2.metric("Alertas",alertas)
    c3.metric("Erros críticos",criticos)
    if criticos:
        st.error(f"Lote bloqueado: {criticos} erro(s) crítico(s). Corrija antes de lançar.")
    elif alertas:
        st.warning("Revise os alertas antes de lançar.")
    else:
        st.success("Nenhuma inconsistência identificada nas verificações realizadas.")
    if ocorrencias:
        ocorrencias=sorted(ocorrencias,key=lambda r: 0 if r["Gravidade"]=="Crítico" else 1)
        g,t,c=st.columns([1,1.6,1.3])
        grav=g.selectbox("Gravidade",["Todas","Crítico","Atenção"],key="central_grav")
        tipo=t.selectbox("Ocorrência",["Todas"]+sorted({r["Tipo"] for r in ocorrencias}),key="central_tipo")
        categoria=c.selectbox("Tipo de serviço",["Todos"]+sorted({r.get("Tipo de serviço") or "Geral / cadastro" for r in ocorrencias}),key="central_categoria")
        resultado=filtro_ocorrencias(ocorrencias,grav,tipo,categoria)
        st.caption(f"Exibindo {len(resultado)} de {len(ocorrencias)} ocorrências. Os filtros não alteram a validação.")
        if resultado:
            visivel=pd.DataFrame([{"Gravidade":r["Gravidade"],"Profissional":r.get("Profissional",""),"CRM":r.get("CRM",""),"Informado no relatório":r.get("Informado no relatório") or "—","Referência / correção":r.get("Referência / correção") or "Conferência manual","Ocorrência":r["Tipo"],"Serviço":r.get("Serviço",""),"Observação":observacao_curta(r),"Parte":r.get("Parte",""),"Linha":r.get("Linha do Excel","")} for r in resultado])
            st.dataframe(visivel,hide_index=True,use_container_width=True,height=min(420,38+35*len(visivel)),column_config={"Profissional":st.column_config.TextColumn(width="medium"),"CRM":st.column_config.TextColumn(width="small"),"Informado no relatório":st.column_config.TextColumn(width="medium"),"Referência / correção":st.column_config.TextColumn(width="medium"),"Observação":st.column_config.TextColumn(width="medium"),"Serviço":st.column_config.TextColumn(width="medium")})
        else:
            st.info("Nenhuma ocorrência corresponde aos filtros.")
        df=pd.DataFrame(ocorrencias,columns=COLUNAS_INCONSISTENCIAS)
        st.download_button("Exportar relatório completo de inconsistências",csv_inconsistencias(df),
                           "inconsistencias_faturamento.csv","text/csv")
    return criticos,alertas


import re, unicodedata
from collections import Counter
from decimal import Decimal
def chave_tabela(s):
    return ' '.join(re.sub(r'[^a-z0-9]+',' ',unicodedata.normalize('NFKD',str(s)).encode('ascii','ignore').decode().lower()).split())

def ler_pdf_oficial(conteudo):
    import fitz
    with fitz.open(stream=conteudo,filetype="pdf") as doc:
        capa=doc[0].get_text(sort=True)
        m=re.search(r'(?m)^\s*(\d+)\s+([\d.]+)\s+(\d{2}/\d{2}/\d{4})\s*$',capa)
        if not m: raise ValueError("Capa da tabela não reconhecida.")
        n,quant,data=int(m[1]),int(m[2].replace('.','')),m[3]
        indice={}
        inicio=1
        for i in range(1,min(len(doc),12)):
            txt=doc[i].get_text(sort=True)
            achados=re.findall(r'Tabela\s+(\d{2,3})\s+([^\n]+?)\s+(\d+)\s*(?=Tabela\s+\d|\n|$)',txt)
            if not achados: break
            for num,nome,total in achados:
                indice[chave_tabela(nome)]=(nome.strip(),int(total))
            inicio=i+1
            if len(indice)==n: break
        if len(indice)!=n or sum(x[1] for x in indice.values())!=quant:
            raise ValueError(f"Índice incompleto: {len(indice)}/{n} tabelas.")
        resultados=[]; atual=None; registro=None
        def fechar():
            nonlocal registro
            if registro:
                if not all(registro[k] for k in ('descricao','tipo','unidade','valor')):
                    raise ValueError(f"Linha incompleta na página {registro['pagina']}.")
                resultados.append(registro); registro=None
        for i in range(inicio,len(doc)):
            pg=doc[i]
            if abs(pg.rect.width-842)>3 or abs(pg.rect.height-595)>3:
                raise ValueError("Dimensões do PDF não reconhecidas.")
            linhas=[]
            for w in sorted(pg.get_text('words'),key=lambda w:(w[1],w[0])):
                if w[1]>554: continue
                if not linhas or abs(w[1]-linhas[-1][0])>2:
                    linhas.append([w[1],[w]])
                else: linhas[-1][1].append(w)
            dentro=atual is not None
            for y,palavras in linhas:
                palavras.sort(key=lambda w:w[0])
                s=' '.join(w[4] for w in palavras)
                titulo=' '.join(w[4] for w in palavras if 125<=w[0]<480)
                # O número grande do cabeçalho vem antes do nome do município.
                # Não é continuação da descrição do último serviço da tabela anterior.
                # A altura da fonte distingue o cabeçalho de números legítimos no serviço.
                numero_cabecalho = any(
                    75 <= w[0] <= 120 and w[3]-w[1] >= 24
                    and re.fullmatch(r"[0-9]{2,3}", w[4])
                    for w in palavras
                )
                if numero_cabecalho:
                    fechar()
                    dentro=False
                if chave_tabela(titulo) in indice and not 'R$' in s:
                    fechar(); atual=chave_tabela(titulo); dentro=False; continue
                if "TIPODESERVIÇO" in re.sub(r"\s+","",s).upper() and "MEDIDA" in re.sub(r"\s+","",s).upper():
                    fechar(); dentro=True; continue
                if not dentro: continue
                if 'Tabela de Serviços Médicos para' in s:
                    fechar(); dentro=False; continue
                colunas=[' '.join(w[4] for w in palavras if a<=w[0]<b) for a,b in [(0,475),(475,605),(605,735),(735,842)]]
                valor=re.fullmatch(r'R\$\s*([\d.]+,\d{2})',colunas[3])
                if valor:
                    fechar()
                    if atual is None: raise ValueError(f"Município não identificado na página {i+1}.")
                    registro=dict(municipio=indice[atual][0],descricao=colunas[0],tipo=colunas[1],unidade=colunas[2],valor=str(Decimal(valor[1].replace('.','').replace(',','.'))),pagina=i+1)
                elif registro and any(colunas[:3]):
                    if colunas[3]: raise ValueError(f"Valor inválido página {i+1}: {s}")
                    for k,c in zip(('descricao','tipo','unidade'),colunas):
                        if c: registro[k]+=' '+c
            fechar()
        cont=Counter(chave_tabela(r['municipio']) for r in resultados)
        diverg=[(a,b,cont[k]) for k,(a,b) in indice.items() if cont[k]!=b]
        if diverg or len(resultados)!=quant:
            raise ValueError(f"Extração incompleta: {len(resultados)}/{quant}; {diverg[:8]}")
        return dict(data=data,tabelas=n,servicos=quant,registros=resultados)

from urllib.parse import urlparse,urljoin
from html.parser import HTMLParser
from html import unescape
from datetime import datetime

ICISMEP_SITE="https://icismep.mg.gov.br"
MESES_OFICIAIS=("janeiro","fevereiro","março","abril","maio","junho","julho","agosto","setembro","outubro","novembro","dezembro")
def url_oficial(url):
    p=urlparse(url)
    if p.scheme!="https" or p.hostname not in ("icismep.mg.gov.br","www.icismep.mg.gov.br") or p.username or p.password or p.port not in (None,443):
        raise ValueError("Endereço externo não autorizado.")
    return url

class LinksPDF(HTMLParser):
    def __init__(self):
        super().__init__(); self.links=[]
    def handle_starttag(self,tag,attrs):
        if tag=="a":
            a=dict(attrs); href=a.get("href","")
            if urlparse(href).path.lower().endswith(".pdf"):
                self.links.append(href)

def obter_oficial(url,limite=20_000_000,params=None):
    # Nunca transmite conteúdo do relatório ao site oficial.
    with requests.get(url_oficial(url),params=params,timeout=(10,60),stream=True,allow_redirects=False,headers={"User-Agent":"Faturamento-Medico-ICISMEP/2027"}) as r:
        r.raise_for_status()
        if r.status_code!=200: raise ValueError("Resposta inesperada do site oficial.")
        partes=[]; tamanho=0
        for bloco in r.iter_content(65536):
            tamanho+=len(bloco)
            if tamanho>limite: raise ValueError("Arquivo oficial excede o limite de leitura.")
            partes.append(bloco)
        return b"".join(partes),r.headers

import re
from decimal import Decimal
from bisect import bisect_left
def ler_pdf_legado(conteudo):
    import fitz
    with fitz.open(stream=conteudo,filetype="pdf") as doc:
        capa=doc[0].get_text()
        if "TABELA DE SERVIÇOS MÉDICOS" not in capa.upper() or "MUNICÍPIOS" not in capa.upper():
            raise ValueError("Cabeçalho histórico não reconhecido.")
        registros=[]; atual=None; seções=set(); erros={}; contagem_moedas=0
        for i,pg in enumerate(doc):
            words=pg.get_text("words")
            moedas=[w for w in words if w[4]=="R$"]
            if not moedas: continue
            if abs(pg.rect.width-595.32)>2 or abs(pg.rect.height-841.92)>2:
                raise ValueError(f"Dimensões da página histórica {i+1} não reconhecidas.")
            # Colunas foram conferidas com as bordas vetoriais do PDF histórico.
            desen=pg.get_drawings()
            hs=[d["rect"] for d in desen if 0<d["rect"].height<=1.5 and d["rect"].width>1.5]
            vs=[d["rect"] for d in desen if 0<d["rect"].width<=1.5 and d["rect"].height>1.5]
            titulos=[]
            for b in pg.get_text("dict")["blocks"]:
                for l in b.get("lines",[]):
                    txt=" ".join("".join(x["text"] for x in l["spans"]).split())
                    m=re.fullmatch(r"SERVIÇOS MÉDICOS EXECUTADOS NAS UNIDADES DE SAÚDE DO MUNICÍPIO DE (.+)",txt,re.I)
                    if m: titulos.append((l["bbox"][1],m[1]))
                    elif txt.upper()=="SERVIÇOS MÉDICOS EXECUTADOS NAS UNIDADES DE SAÚDE DO ICISMEP": titulos.append((l["bbox"][1],"ICISMEP"))
                    elif txt.upper().startswith("SERVIÇOS MÉDICOS EXECUTADOS NAS UNIDADES ASSISTENCIAIS DA FUNDAÇÃO HOSPITALAR") and "FHEMIG" in txt.upper(): titulos.append((l["bbox"][1],"FHEMIG"))
                    elif txt.upper().startswith("SERVIÇOS MÉDICOS EXECUTADOS NAS UNIDADES"):
                        raise ValueError(f"Seção histórica desconhecida: {txt}")
            titulos.sort()
            def mid(w): return ((w[0]+w[2])/2,(w[1]+w[3])/2)
            def celula(a,b,y):
                x=(a+b)/2
                linhas=sorted(set(round((h.y0+h.y1)/2,2) for h in hs if h.x0-0.6<=x<=h.x1+0.6))
                k=bisect_left(linhas,y)
                if k==0 or k==len(linhas): raise ValueError(f"Bordas não encontradas na página {i+1}, coluna {a}.")
                lo,hi=linhas[k-1],linhas[k]
                if hi-lo>700: raise ValueError(f"Célula histórica excessiva na página {i+1}.")
                sel=[w for w in words if a<mid(w)[0]<b and lo<mid(w)[1]<hi]
                sel.sort(key=lambda w:(round(mid(w)[1],1),w[0]))
                # Use ordem por linha com tolerância a diferenças de fonte.
                grupos=[]
                for w in sel:
                    yw=mid(w)[1]
                    if not grupos or abs(yw-grupos[-1][0])>1.2: grupos.append([yw,[w]])
                    else: grupos[-1][1].append(w)
                return " ".join(" ".join(w[4] for w in sorted(g[1],key=lambda w:w[0])) for g in grupos)
            for w in sorted(moedas,key=lambda x:x[1]):
                y=mid(w)[1]
                while titulos and titulos[0][0]<y:
                    _,atual=titulos.pop(0); seções.add(atual)
                if atual is None: raise ValueError("Município não identificado.")
                contagem_moedas+=1
                try:
                    # FHEMIG pode ter coluna adicional de unidade assistencial.
                    colextra=any(abs((r.x0+r.x1)/2-110.7)<1.5 and r.y0<y<r.y1 for r in vs)
                    codigo=celula(18.5,42.4,y)
                    desc=celula(110.7 if colextra else 42.4,397.0,y)
                    if colextra:
                        hospital=celula(42.4,110.7,y)
                        if hospital: desc=hospital+" · "+desc
                    tipo=celula(397.0,452.8,y)
                    unidade=celula(452.8,524.3,y)
                    valor=re.sub(r"\s+","",celula(524.3,575.0,y))
                    m=re.fullmatch(r"R\$([\d.]+,\d{2,6})",valor)
                    if not re.fullmatch(r"\d+[A-Za-z]?",codigo) or not desc or not tipo or not unidade or not m:
                        raise ValueError(f"Registro histórico incompleto página {i+1}: {codigo!r}, {desc!r}, {tipo!r}, {unidade!r}, {valor!r}")
                    registros.append(dict(municipio=atual,codigo=codigo,descricao=desc,tipo=tipo,unidade=unidade,valor=str(Decimal(m[1].replace(".","").replace(",","."))),pagina=i+1))
                except ValueError as e:
                    erros.setdefault(atual,str(e))
            if titulos:
                _,atual=titulos[-1]; seções.add(atual)
        registros=[r for r in registros if r["municipio"] not in erros]
        if not registros: raise ValueError("Nenhum serviço histórico lido.")
        return dict(data="",tabelas=len(seções),servicos=len(registros),registros=registros,formato="histórico",erros_municipios=erros,linhas_moeda=contagem_moedas)


def descobrir_publicacoes(competencia):
    mes,ano=competencia.split("/")
    nome=MESES_OFICIAIS[int(mes)-1]
    prefixos=tuple(chave_tabela(x) for x in ("Tabela de Serviços Médicos para Municípios/Territorialidades Conveniadas","Tabela de Serviços Médicos nos Municípios/Entes não consorciados"))
    consulta=f"{nome} {ano}"; paginas=1; itens=[]; pagina=1
    while pagina<=paginas:
        b,h=obter_oficial(ICISMEP_SITE+"/wp-json/wp/v2/tabela",params={"search":consulta,"per_page":100,"page":pagina,"_fields":"id,slug,link,title"})
        lote=json.loads(b); 
        if not isinstance(lote,list): raise ValueError("Catálogo oficial em formato inesperado.")
        paginas=int(h.get("X-WP-TotalPages","0"))
        if paginas>30: raise ValueError("Catálogo excedeu o limite de busca.")
        if paginas==0 and lote: raise ValueError("Paginação oficial não identificada.")
        itens.extend(lote); pagina+=1
    if len(itens)!=int(h.get("X-WP-Total","-1")): raise ValueError("Busca oficial incompleta.")
    versoes=[]
    for item in itens:
        titulo=unescape(item["title"]["rendered"]); c=chave_tabela(titulo)
        if not c.startswith(prefixos): continue
        if not re.search(r'\b'+re.escape(chave_tabela(nome))+r'(?: de)? '+re.escape(ano)+r'\b',c): continue
        versoes.append(dict(titulo=titulo,link=url_oficial(item["link"])))
    if len({v['link'] for v in versoes})!=len(versoes): raise ValueError("Publicações repetidas no catálogo.")
    return versoes

def data_nome_pdf(url):
    m=re.search(r"(?<![0-9])(\d{2})[.\-](\d{2})[.\-]?(\d{4})(?![0-9])",urlparse(url).path.rsplit("/",1)[-1])
    if m:
        try: return datetime(int(m[3]),int(m[2]),int(m[1])).strftime("%d/%m/%Y")
        except ValueError: pass
    return "Não identificada"

def data_ordem_publicacao(v):
    try: return datetime.strptime(v["data"],"%d/%m/%Y")
    except ValueError: return datetime.max

@st.cache_data(ttl=1800,show_spinner=False,max_entries=18)
def consultar_tabelas_oficiais(competencia, versao_leitor="pdf-2027.3-historico"):
    publicacoes=descobrir_publicacoes(competencia)
    versoes=[]
    for p in publicacoes:
        v=dict(p,data="Não identificada",servicos=0,registros=[],pdf=p["link"])
        try:
            html,_=obter_oficial(p["link"],limite=4_000_000)
            parser=LinksPDF(); parser.feed(html.decode("utf-8",errors="replace"))
            links=list(dict.fromkeys(urljoin(p["link"],l) for l in parser.links))
            if len(links)!=1: raise ValueError(f"PDF não identificado de forma única: {p['titulo']}")
            v["pdf"]=url_oficial(links[0])
            v["data"]=data_nome_pdf(v["pdf"])
            pdf,_=obter_oficial(v["pdf"])
            if not pdf.startswith(b"%PDF-"): raise ValueError("O documento oficial não é PDF.")
            try:
                lido=ler_pdf_oficial(pdf)
                lido["origem_data"]="Capa do PDF"
            except ValueError:
                lido=ler_pdf_legado(pdf)
                lido["data"]=v["data"]
                lido["origem_data"]="Nome do PDF (não determina vigência)"
            v.update(lido,hash=hashlib.sha256(pdf).hexdigest())
        except Exception as erro:
            # Publicação localizada permanece visível, mas jamais é tida como conferida.
            v["erro_leitura"]=str(erro)
        versoes.append(v)
    return sorted(versoes,key=data_ordem_publicacao)

def competencias_do_periodo(inicio,fim):
    """Todos os meses que intersectam o intervalo, inclusive seus extremos."""
    if not isinstance(inicio,date) or not isinstance(fim,date) or inicio>fim:
        raise ValueError("Informe um período válido: início não pode ser posterior ao fim.")
    a=inicio.year*12+inicio.month-1
    b=fim.year*12+fim.month-1
    if b-a>=12:
        raise ValueError("Selecione um período de até 12 competências para uma única análise.")
    return tuple(f"{i%12+1:02d}/{i//12:04d}" for i in range(a,b+1))

def consultar_tabelas_periodo(competencias):
    """Consulta cada mês separadamente; ausência ou falha nunca significa preço validado."""
    versoes=[]; problemas={}
    for comp in competencias:
        try:
            localizadas=consultar_tabelas_oficiais(comp)
            if not localizadas:
                problemas[comp]="Nenhuma publicação localizada para a competência."
                continue
            versoes.extend(dict(v,competencia_publicacao=comp) for v in localizadas)
        except Exception as e:
            problemas[comp]=f"Consulta indisponível: {e}"
    return versoes,problemas

def rotulo_publicacao(i,v):
    comp=v.get("competencia_publicacao","")
    return f'{i+1} · {comp} · {v["data"]}' if comp else f'{i+1} · {v["data"]}'

def leitura_indisponivel_municipio(v,municipio):
    if v.get("erro_leitura"):
        return v["erro_leitura"]
    erros=v.get("erros_municipios",{})
    return next((e for m,e in erros.items() if chave_tabela(m)==chave_tabela(municipio)),"")

def formatar_preco_oficial(valor):
    # Preserva centavos fracionários presentes em documentos históricos.
    d=Decimal(str(valor)); casas=max(2,-d.as_tuple().exponent)
    return "R$ "+format(d,f",.{casas}f").replace(",","X").replace(".",",").replace("X",".")


def chave_servico_oficial(s):
    s=chave_tabela(s)
    return re.sub(r'^servicos atividades realizadas por profissional medico(?: especialista)?\s+','',s)

def comparar_versoes_municipio(versoes,municipio):
    mapas=[]
    for v in versoes:
        mapa={}
        for r in v["registros"]:
            if chave_tabela(r["municipio"])!=chave_tabela(municipio): continue
            k=(r["descricao"],r["tipo"],r["unidade"])
            mapa.setdefault(k,set()).add(r["valor"])
        mapas.append(mapa)
    linhas=[]
    for k in sorted(set().union(*(m.keys() for m in mapas))):
        valores=[m.get(k,set()) for m in mapas]
        if all(x==valores[0] for x in valores): continue
        linha={"Serviço":k[0],"Tipo":k[1],"Unidade":k[2]}
        for i,(v,val) in enumerate(zip(versoes,valores)):
            linha[rotulo_publicacao(i,v)]=" / ".join(formatar_preco_oficial(x) for x in sorted(val)) if val else "Não localizado"
        linhas.append(linha)
    return linhas

def tipo_dia_oficial(t):
    """Equivalências textuais restritas; não confunde feriado com fim de semana."""
    t=chave_tabela(t)
    if t in ("dias de semana","dias da semana","dia de semana","dias uteis","dia util"):
        return "dias uteis"
    if t in ("fim de semana","fins de semana","final de semana","finais de semana"):
        return "final de semana"
    return t

def separar_dia_servico(s):
    """Separa somente qualificadores inequívocos no final da descrição."""
    s=chave_servico_oficial(s)
    m=re.fullmatch(r"(.+?) (dias de semana|dias da semana|dia de semana|dias uteis|dia util|finais de semana|final de semana|fins de semana|fim de semana)",s)
    return (m[1],tipo_dia_oficial(m[2])) if m else (s,"")

def chave_descricao_consulta(s):
    """Equivale a descrição curta e a descrição de atendimento da mesma consulta.
    Não remove especialidades, subtipos, condições ou procedimentos.
    """
    return re.sub(r"^(?:atendimento em|consulta em)\s+","",chave_servico_oficial(s))

def candidatos_servico_oficial(registros,s,u):
    desc=chave_servico_oficial(s)
    base,dia=separar_dia_servico(s)
    unidade=chave_tabela(u)
    candidatos=[]
    for x in registros:
        unidade_ref=chave_tabela(x["unidade"])
        # PLANTÃO sem duração só é compatível com unidades de plantão.
        # Todas as durações candidatas ficam na lista; jamais escolher pelo preço.
        if unidade!=unidade_ref and not (unidade=="plantao" and re.fullmatch(r"plantao [0-9]+ ?(?:h|horas?)",unidade_ref)):
            continue
        desc_ref=chave_servico_oficial(x["descricao"])
        # Consulta e unidade idêntica: especialidade abreviada versus
        # "ATENDIMENTO EM ..." ou "CONSULTA EM ...", sem aproximação por palavras.
        consulta_equivalente=(unidade=="consulta" and unidade_ref=="consulta"
                              and bool(chave_descricao_consulta(s))
                              and chave_descricao_consulta(s)==chave_descricao_consulta(x["descricao"]))
        if desc==desc_ref or consulta_equivalente or (dia and base==desc_ref and tipo_dia_oficial(x["tipo"])==dia):
            candidatos.append(x)
    return candidatos

def chave_atividade_preco(r):
    return (str(r.get("Codigo","")),str(r.get("Servico","")),str(r.get("Unidade de medida","")),moeda_decimal(r.get("Valor unitario")))

def resultado_preco_curto(situacao,unidades_inferidas):
    if situacao.startswith("Valor coincidente"):
        return ("Conferir unidade","Confirmar duração: "+", ".join(sorted(unidades_inferidas))) if unidades_inferidas else ("Coincidente","")
    if situacao.startswith("Valor diferente"):
        return "Divergente","Valor não coincide com as referências."
    if situacao.startswith("Reajuste") or situacao.startswith("Alteração de valor"):
        return "Reajuste","Conferir vigência e quantitativos."
    if "não localizado nas versões" in situacao:
        return "Não localizado","Conferir descrição e unidade."
    if "incompleta" in situacao or "indisponível" in situacao:
        return "Incompleto","Publicação ou leitura pendente."
    if "parte das publicações" in situacao:
        return "Conferir","Serviço presente em parte das versões."
    if "Código" in situacao:
        return "Conferir","Código diferente da referência."
    if "mais de um" in situacao:
        return "Conferir","Mais de uma referência compatível."
    if "valor unitário não identificado" in situacao:
        return "Conferir","Valor unitário não identificado."
    return "Conferir","Conferir descrição, tipo e unidade."

def resumo_precos_oficiais(por_versao):
    valores=sorted(set().union(*por_versao)) if por_versao else []
    if not valores: return "—"
    if len(valores)<=3: return " / ".join(formatar_preco_oficial(x) for x in valores)
    return f"{formatar_preco_oficial(valores[0])} a {formatar_preco_oficial(valores[-1])} ({len(valores)} valores)"

def conferir_precos_publicados(item,versoes):
    # Não usa preço para identificar o serviço, não identifica códigos por inferência.
    ocorrencias=[]; resultados=[]; vistos=set()
    if not versoes:
        return resultados,ocorrencias
    municipio=chave_tabela(item["municipio"])
    problemas=item.get("problemas_tabelas",{})
    multi_mes=len(item.get("competencias_servico",()))>1
    registros_municipio=[[x for x in v["registros"] if chave_tabela(x["municipio"])==municipio] for v in versoes]
    for r in item["atividades"].to_dict("records"):
        s=str(r.get("Servico","")); u=str(r.get("Unidade de medida","")); valor=moeda_decimal(r.get("Valor unitario"))
        codigo=str(r.get("Codigo",""))
        k=chave_atividade_preco(r)
        if k in vistos: continue
        vistos.add(k)
        por_versao=[]; identidades_versao=[]; referencias=[]; ambiguo=False; unidades_inferidas=set(); codigos_divergentes=False; codigos_oficiais=set()
        falhas=[leitura_indisponivel_municipio(v,item["municipio"]) for v in versoes]
        for v,registros_locais in zip(versoes,registros_municipio):
            registros=candidatos_servico_oficial(registros_locais,s,u)
            identidades={(chave_tabela(x["descricao"]),tipo_dia_oficial(x["tipo"]),chave_tabela(x["unidade"])) for x in registros}
            if len(identidades)>1 or len({x["valor"] for x in registros})>1: ambiguo=True
            identidades_versao.append(identidades)
            por_versao.append({Decimal(x["valor"]) for x in registros})
            referencias.append(" / ".join(sorted({f'{x["descricao"]} · {x["tipo"]} · {x["unidade"]} (pág. {x["pagina"]})'+(f' · Código oficial {x["codigo"]}' if x.get("codigo") else "") for x in registros})))
            codigos_oficiais.update(str(x["codigo"]) for x in registros if x.get("codigo"))
            if codigo and any(x.get("codigo") and chave_tabela(x["codigo"])!=chave_tabela(codigo) for x in registros):
                codigos_divergentes=True
            unidades_inferidas.update(x["unidade"] for x in registros if chave_tabela(x["unidade"])!=chave_tabela(u))
        houve_reajuste=bool(por_versao and all(por_versao) and any(p!=por_versao[0] for p in por_versao))
        if problemas:
            situacao="Conferência manual — publicação de parte do período indisponível"
        elif any(falhas):
            situacao="Conferência manual — leitura oficial incompleta para o município"
        elif valor<=0:
            situacao="Conferência manual — valor unitário não identificado"
        elif ambiguo:
            situacao="Conferência manual — mais de um serviço, tipo ou unidade compatível"
        elif not any(por_versao):
            situacao="Conferência manual — serviço/unidade não localizado nas versões"
        elif not all(por_versao):
            situacao="Serviço localizado apenas em parte das publicações — confirmar vigência"
        elif codigos_divergentes:
            situacao="Código do relatório diferente da referência histórica — confirmar cadastro"
        elif any(z!=identidades_versao[0] for z in identidades_versao):
            situacao="Descrição, tipo ou unidade mudou entre publicações — confirmar vigência"
        elif houve_reajuste:
            if not any(valor in p for p in por_versao):
                situacao="Valor diferente de todas as versões encontradas — houve alteração de valor"
            elif multi_mes:
                situacao="Reajuste no período — confirmar quantitativos e valores por mês"
            else:
                situacao="Alteração de valor entre publicações — confirmar vigência"
        elif all(valor in p for p in por_versao):
            situacao="Valor coincidente em todas as versões encontradas"
        else:
            situacao="Valor diferente em todas as versões encontradas"
        notas=[]
        if multi_mes and (houve_reajuste or not all(por_versao) or ambiguo or codigos_divergentes or any(z!=identidades_versao[0] for z in identidades_versao)):
            notas.append("O relatório tem apenas quantitativo agregado. Não é possível determinar a distribuição por competência ou data; solicite a separação antes de confirmar o valor devido.")
        if problemas:
            notas.append("Competências não consultadas integralmente: "+", ".join(problemas)+".")
        if unidades_inferidas:
            notas.append("Relatório informa "+u+" sem duração; unidade(s) oficial(is): "+", ".join(sorted(unidades_inferidas))+". Confirme a duração efetivamente realizada.")
        observacao=" ".join(notas)
        resultado,nota_curta=resultado_preco_curto(situacao,unidades_inferidas)
        linha={"Código do relatório":codigo,"Serviço no relatório":s,"Unidade":u,"Valor informado":formatar_moeda(valor),"Situação":situacao,
               "_chave_preco":k,"Resultado":resultado,"Observação curta":nota_curta,"Valor oficial":resumo_precos_oficiais(por_versao),"_publicacoes":[]}
        for i,(v,p,ref) in enumerate(zip(versoes,por_versao,referencias)):
            linha[rotulo_publicacao(i,v)]="Leitura indisponível" if falhas[i] else (" / ".join(formatar_preco_oficial(x) for x in sorted(p)) if p else "Não localizado")
            linha[f'Referência {i+1}']=ref or "—"
            linha["_publicacoes"].append({"Competência":v.get("competencia_publicacao",""),"Data":v["data"],"Valor":linha[rotulo_publicacao(i,v)],"Referência":ref or "—","PDF":v.get("pdf","")})
        linha["Observação"]=observacao
        resultados.append(linha)
        if not situacao.startswith("Valor coincidente") or unidades_inferidas:
            tipo="Unidade do plantão a confirmar" if situacao.startswith("Valor coincidente") else "Tabela oficial"
            informado_alerta=formatar_moeda(valor)
            ref_alerta=linha["Valor oficial"] if linha["Valor oficial"]!="—" else "Sem referência localizada"
            if tipo=="Unidade do plantão a confirmar":
                informado_alerta=u
                ref_alerta=" / ".join(sorted(unidades_inferidas))+" (confirmar duração)"
            elif situacao.startswith("Código do relatório"):
                informado_alerta=codigo or "Não preenchido"
                ref_alerta=" / ".join(sorted(codigos_oficiais)) or "Sem referência localizada"
            elif problemas or any(falhas) or ambiguo or not all(por_versao) or houve_reajuste or any(z!=identidades_versao[0] for z in identidades_versao):
                if ref_alerta!="Sem referência localizada": ref_alerta+=" (conferir vigência/unidade)"
            ocorrencias.append({"Gravidade":"Atenção","Tipo":tipo,"Arquivo":item["arquivo"],"Parte":item["parte"],"Aba":r.get("Aba",""),"Linha do Excel":r.get("Linha do Excel",""),"Profissional":"","CRM":"","Tipo de serviço":categoria_servico(r.get("Tipo","")),"Serviço":s,"Informado no relatório":informado_alerta,"Referência / correção":ref_alerta,"Observação curta":nota_curta or situacao,"Detalhe":f"{s} | {u} | {formatar_moeda(valor)} — {situacao}"+(" | "+observacao if observacao else ""),"Ação recomendada":"Confirme a duração do plantão." if tipo=="Unidade do plantão a confirmar" else ("Confira os quantitativos por mês e as versões oficiais antes de registrar. Nenhum valor será corrigido automaticamente." if multi_mes else "Confirme descrição, tipo, unidade e versão aplicável. Não autoriza alteração automática.")})
    return resultados,ocorrencias


def mostrar_publicacoes(versoes,municipio,problemas=None):
    problemas=problemas or {}
    if problemas:
        for comp,erro in problemas.items():
            st.warning(f"{comp}: {erro}")
        st.warning("Consulta do período incompleta. Não é possível declarar os valores conferidos para todo o período.")
    if not versoes:
        st.warning("Nenhuma publicação disponível para a conferência. Valores oficiais não conferidos.")
        return
    st.success(f"{len(versoes)} publicação(ões) localizada(s) no catálogo oficial.")
    st.dataframe(pd.DataFrame([{"Competência da tabela":v.get("competencia_publicacao",""),"Versão":v["titulo"],"Data de referência":v["data"],"Origem da data":v.get("origem_data","Não confirmada"),"Serviços lidos":v["servicos"],"Leitura":"Indisponível" if v.get("erro_leitura") else ("Parcial — seções não reconhecidas" if v.get("erros_municipios") else "Concluída"),"PDF":v["pdf"]} for v in versoes]),hide_index=True,use_container_width=True,column_config={"PDF":st.column_config.LinkColumn("PDF oficial")})
    if any(v.get("erro_leitura") or v.get("erros_municipios") for v in versoes):
        st.caption("Arquivos históricos podem ter seções de formato diferente. A leitura parcial nunca é tratada como ausência de serviço.")
        for v in versoes:
            if v.get("erro_leitura"): st.caption(v["titulo"]+": "+v["erro_leitura"])
            elif v.get("erros_municipios"): st.caption(v["data"]+" — seções excluídas: "+", ".join(v["erros_municipios"]))
    if municipio:
        if problemas:
            return
        if any(leitura_indisponivel_municipio(v,municipio) for v in versoes):
            st.warning("A leitura de uma ou mais publicações está incompleta para este município. Consulte os PDFs antes de concluir.")
            return
        alteracoes=comparar_versoes_municipio(versoes,municipio)
        if alteracoes:
            st.caption("Diferenças nas combinações de descrição, tipo e unidade entre publicações; não determinam, por si só, qual é aplicável.")
            st.dataframe(pd.DataFrame(alteracoes),hide_index=True,use_container_width=True)
        elif not any(chave_tabela(r["municipio"])==chave_tabela(municipio) for v in versoes for r in v["registros"]):
            st.warning("Município/ente sem correspondência literal na tabela. Conferência manual.")
        else:
            st.info("Nenhuma alteração detectada entre as versões encontradas para o município.")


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

def filtrar_comparacao(atividades,precos,busca="",categoria="Todos",servico="Todos",resultado="Todos"):
    """Apenas restringe a visualização dos resultados já calculados."""
    mapa={p["_chave_preco"]:p for p in precos}
    grupos={}
    linhas=[]
    for r in atividades.to_dict("records"):
        c=categoria_servico(r.get("Tipo",""))
        s=str(r.get("Servico",""))
        p=mapa.get(chave_atividade_preco(r))
        if p is None: continue
        if categoria!="Todos" and c!=categoria: continue
        if servico!="Todos" and s!=servico: continue
        if resultado!="Todos" and p["Resultado"]!=resultado: continue
        if not busca_profissional_corresponde(r,busca): continue
        k=(p["_chave_preco"],c)
        g=grupos.setdefault(k,{"preco":p,"categoria":c,"quantidade":Decimal("0"),"medicos":set()})
        q=moeda_decimal(r.get("Quantidade"))
        g["quantidade"]+=q
        g["medicos"].add(str(r.get("CRM_ID") or r.get("CRM") or r.get("Profissional","")))
        linhas.append((r,p,c))
    return list(grupos.values()),linhas

def quantidade_curta(q):
    q=Decimal(str(q))
    return float(q) if q.is_finite() else 0.0

def mostrar_comparacao_compacta(item,precos):
    atividades=item["atividades"]
    if atividades is None or atividades.empty:
        st.info("Nenhuma atividade identificada. Consulte os alertas.")
        return
    if not precos:
        st.warning("Tabela oficial não conferida. Você ainda pode pesquisar os profissionais e os serviços do relatório.")
        precos=list({chave_atividade_preco(r):{"_chave_preco":chave_atividade_preco(r),"Serviço no relatório":str(r.get("Servico","")),"Valor informado":formatar_moeda(moeda_decimal(r.get("Valor unitario"))),"Valor oficial":"—","Resultado":"Incompleto","Observação curta":"Publicação indisponível.","Situação":"Valor oficial não conferido.","Observação":"","_publicacoes":[]} for r in atividades.to_dict("records")}.values())
    chave="comparacao_"+item["hash"]
    tipos=sorted({categoria_servico(x) for x in atividades["Tipo"].tolist()})
    c1,c2,c3=st.columns([1.6,1,1])
    busca=c1.text_input("Pesquisar médico ou CRM",placeholder="Nome, parte do nome ou CRM",key=chave+"_busca")
    categoria=c2.selectbox("Tipo de serviço",["Todos"]+tipos,key=chave+"_tipo")
    resultado=c3.selectbox("Resultado",["Todos"]+sorted({r["Resultado"] for r in precos}),key=chave+"_resultado")
    opcoes_servicos=sorted({str(r.get("Servico","")) for r in atividades.to_dict("records") if categoria=="Todos" or categoria_servico(r.get("Tipo",""))==categoria})
    servico=st.selectbox("Serviço / procedimento",["Todos"]+opcoes_servicos,key=chave+"_servico_"+categoria)
    grupos,linhas=filtrar_comparacao(atividades,precos,busca,categoria,servico,resultado)
    st.caption(f"{len(grupos)} serviço(s) / valor(es) e {len(linhas)} lançamento(s) encontrados. A validação considera o relatório inteiro.")
    if not linhas:
        st.info("Nenhum lançamento corresponde aos filtros.")
        return
    modo=st.radio("Visualização",["Por serviço","Por médico"],horizontal=True,index=1 if busca.strip() else 0,key=chave+"_modo_"+("busca" if busca.strip() else "total"))
    if modo=="Por serviço":
        tabela=pd.DataFrame([{"Serviço":g["preco"]["Serviço no relatório"],"Unidade":g["preco"]["_chave_preco"][2],"Tipo":g["categoria"],"Qtd.":quantidade_curta(g["quantidade"]),"Médicos":len(g["medicos"]),"Unit. relatório":g["preco"]["Valor informado"],"Unit. oficial":g["preco"]["Valor oficial"],"Resultado":g["preco"]["Resultado"],"Observação":g["preco"]["Observação curta"]} for g in grupos])
    else:
        tabela=pd.DataFrame([{"Profissional":r.get("Profissional",""),"CRM":r.get("CRM",""),"Serviço":p["Serviço no relatório"],"Unidade":p["_chave_preco"][2],"Qtd.":quantidade_curta(moeda_decimal(r.get("Quantidade"))),"Unit. relatório":p["Valor informado"],"Unit. oficial":p["Valor oficial"],"Resultado":p["Resultado"],"Observação":p["Observação curta"]} for r,p,c in linhas])
    st.dataframe(tabela,hide_index=True,use_container_width=True,height=min(420,38+35*len(tabela)),column_config={"Serviço":st.column_config.TextColumn(width="medium"),"Observação":st.column_config.TextColumn(width="medium")})
    # Um único serviço de cada vez: publicações em linhas, não em dezenas de colunas.
    detalhes={g["preco"]["_chave_preco"]:g["preco"] for g in grupos}
    if any(p["_publicacoes"] for p in detalhes.values()) and st.checkbox("Ver referências oficiais de um serviço",key=chave+"_detalhar"):
        opcoes=list(detalhes)
        escolha=st.selectbox("Escolha o serviço",opcoes,format_func=lambda k:f'{k[1]} · {k[2]} · {formatar_moeda(k[3])}'+(f' · cód. {k[0]}' if k[0] else ""),key=chave+"_ref",index=None,placeholder="Selecione um serviço")
        if escolha in detalhes:
            p=detalhes[escolha]
            st.write(p["Situação"])
            if p.get("Observação"): st.caption(p["Observação"])
            st.dataframe(pd.DataFrame(p["_publicacoes"]),hide_index=True,use_container_width=True,height=min(360,38+35*len(p["_publicacoes"])),column_config={"PDF":st.column_config.LinkColumn("PDF oficial"),"Referência":st.column_config.TextColumn(width="large")})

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
    st.subheader("Conferência do desconto")
    # O histórico ativo é lido diretamente pelo Apps Script do Google Sheets.
    # Snapshot por análise, com atualização explícita para reduzir chamadas.
    ref=st.session_state.get("base_desconto_2027")
    atualizar=st.button("Atualizar faturamento anterior",key="atualizar_base_desconto")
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
        st.caption("Confira se o faturamento anterior está fechado e se todas as partes foram registradas.")
    else:
        st.warning((ref.get("erro") or "Não há relatórios ativos para o mês anterior.")+" Informe o valor bruto anterior da planilha, se disponível.")
        manual=st.text_input(f"Faturamento bruto de {anterior} (R$)",placeholder="Ex.: 1.200.000,00",key=f"base_desconto_manual_{municipio}_{anterior}")
        total=numero_desconto(manual)
        if total is not None and total<0: total=None
        if manual.strip() and total is None:
            st.error("Informe um valor monetário válido e não negativo.")
        fonte="Valor informado manualmente" if total is not None else "Base anterior indisponível"
    taxa=taxa_desconto_mensal(total) if total is not None else None
    c1,c2,c3=st.columns([1,1.4,1])
    c1.metric("Competência anterior",anterior)
    c2.metric("Faturamento bruto anterior",formatar_moeda(total) if total is not None else "—")
    c3.metric("Desconto esperado",percentual_desconto(taxa))
    st.caption(f"Fonte: {fonte}. Critérios: acima de R$ 600 mil (1%), R$ 1 milhão (1,5%) e R$ 1,5 milhão (2%).")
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


def mostrar_resultado_desconto(item,desc):
    with st.expander("Conferência do desconto desta parte",expanded=False):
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


def mostrar_comprovante_lancamento():
    r=st.session_state.get("recibo_lancamento_2027")
    if not r: return
    with st.container(border=True):
        st.success("Lançamento confirmado pelo Google Sheets")
        st.markdown(f'**{r["municipio"]} · {r["competencia"]}**')
        st.caption(f'Aba {r["aba"]} · linha {r["linha"]} · responsável: {r["responsavel"]}')
        c1,c2,c3=st.columns(3)
        c1.metric("Relatórios enviados",len(r["partes"]))
        c2.metric("Total da linha após o lançamento",formatar_moeda(r["valor_total"]))
        c3.metric("Médicos únicos na linha",formatar_numero(r["profissionais"]))
        st.dataframe(pd.DataFrame([{"Parte":x["Parte"],"Ação":x["Ação"],"Valor registrado":formatar_moeda(x["Valor do relatório"]/100)} for x in r["partes"]]),
                     hide_index=True,use_container_width=True)
        if r["divergencia"]:
            st.warning("O total retornado pela planilha difere da prévia. Consulte o histórico antes de realizar outro lançamento.")
        st.caption("Confirmação da resposta da integração; o histórico permanece disponível para consulta.")
        if st.button("Fechar comprovante",key="fechar_recibo_2027"):
            st.session_state.pop("recibo_lancamento_2027",None)
            st.rerun()


def render_confirmacao_lancamento(payloads,municipio,mes,alertas,comps_servico=(),ocorrencias=(),chave_periodo=(),base_desc=None):
    st.subheader("Confirmação de lançamento")
    assinatura=assinatura_lancamento(payloads,usuario_logado_nome(),usuario_logado_perfil())
    # Uma única autorização final vale apenas para os relatórios e alertas conferidos.
    revisao=json.dumps([assinatura,alertas,comps_servico,ocorrencias,chave_periodo],sort_keys=True,ensure_ascii=False,default=str)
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
        colunas=st.columns(4 if substituir else 3)
        colunas[0].metric("Valor atual na linha",formatar_moeda(calc["atual"]/100))
        colunas[1].metric("Valor dos novos relatórios",formatar_moeda(calc["entrada"]/100))
        if substituir:
            colunas[2].metric("Valor retirado",formatar_moeda(calc["retirada"]/100))
        colunas[-1].metric("Total previsto após lançamento",formatar_moeda(calc["projetado"]/100),
                            delta=formatar_moeda(calc["variacao"]/100) if calc["variacao"]>=0 else "-"+formatar_moeda(-calc["variacao"]/100),
                            delta_color="off")
        st.markdown("**Relatórios que serão registrados**")
        st.dataframe(tabela_previa_lancamento(calc),hide_index=True,use_container_width=True)
        with st.expander("Quantitativos destes relatórios"):
            campos={"plantoes":"Plantões","consultas":"Consultas / procedimentos / exames / laudos","horas":"Horas","quant_mes":"Meses","pacotes":"Pacotes","quant_dia":"Dias"}
            st.dataframe(pd.DataFrame([{"Parte":p["parte"],**{v:p[k] for k,v in campos.items()}} for p in payloads]),hide_index=True,use_container_width=True)
            st.caption("Quantitativos apenas dos arquivos selecionados. O total de médicos únicos e os totais acumulados são recalculados pelo Google Sheets; a fórmula do prestador é preservada.")
        if alertas:
            st.warning(f"{alertas} alerta(s) de atenção. Confira antes de autorizar o lançamento; os dados originais não serão corrigidos automaticamente.")
        texto_confirmacao="Conferi os relatórios, o município, a competência, as partes e os valores acima"
        if alertas:
            texto_confirmacao+=", incluindo os alertas de atenção"
        if len(comps_servico)>1:
            texto_confirmacao+=", e a distribuição dos serviços por competência"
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
                st.session_state["recibo_lancamento_2027"]={
                    "municipio":municipio,"competencia":mes,"aba":ret["aba"],"linha":resposta["linha"],
                    "responsavel":usuario_logado_nome(),"valor_total":resposta["valor_total"],
                    "profissionais":resposta["profissionais"],"partes":calc["linhas"],
                    "divergencia":valor_historico_centavos(resposta["valor_total"])!=calc["projetado"] or int(resposta["linha"])!=int(ret["linha"])}
                st.session_state.pop("analises_2027",None)
                limpar_previa_lancamento()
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


# ============================================================
# MENSAGEM DE CONFERÊNCIA PARA O MUNICÍPIO
# ============================================================
def gerar_mensagem_inconsistencias(ocorrencias,municipio,competencia,detalhar=True):
    if not ocorrencias: return ""
    partes=sorted({str(r.get("Parte") or "Não identificada") for r in ocorrencias},key=normalizar_texto)
    texto=["Prezados, boa tarde!","",
           f"Durante a validação dos relatórios de {municipio}, referentes à competência {competencia}, identificamos os seguintes pontos para conferência ({', '.join(partes)}):",""]
    for grav,titulo in (("Crítico","Divergências que exigem correção ou esclarecimento"),("Atenção","Pontos de atenção a conferir")):
        grupo=[r for r in ocorrencias if r.get("Gravidade")==grav]
        if not grupo: continue
        texto.append(titulo+":")
        por_tipo={}
        for r in grupo: por_tipo.setdefault(str(r.get("Tipo") or "Conferência"),[]).append(r)
        for tipo,rs in por_tipo.items():
            texto.append(f"- {tipo} ({len(rs)} ocorrência(s)).")
            if not detalhar: continue
            vistas=set()
            for r in rs:
                identificacao=" | ".join(str(x) for x in [r.get("Parte"),r.get("Profissional"),("CRM "+str(r["CRM"])) if r.get("CRM") else "",r.get("Serviço")] if x)
                a=str(r.get("Informado no relatório") or "").strip()
                b=str(r.get("Referência / correção") or "").strip()
                o=observacao_curta(r).strip()
                # O texto conserva o caráter de referência, sem afirmar correção automática.
                detalhe="; ".join(x for x in [identificacao,f"Informado: {a}" if a and a!="—" else "",f"Referência: {b}" if b and b!="—" else "",o] if x)
                if not detalhe or detalhe in vistas: continue
                vistas.add(detalhe)
                texto.append("  "+detalhe)
        texto.append("")
    texto.extend(["Solicitamos a conferência dos pontos indicados e, quando necessário, o envio do relatório corrigido para prosseguimento do faturamento.","","Atenciosamente,"])
    return "\n".join(texto)


def mostrar_mensagem_inconsistencias(conferencias,municipio,competencia):
    ocorrencias=[r for c in conferencias for r in c["ocorrencias"]]
    if not ocorrencias: return
    with st.expander("Gerar mensagem de inconsistências para o município",expanded=False):
        partes=sorted({str(r.get("Parte") or "Não identificada") for r in ocorrencias},key=normalizar_texto)
        parte=st.selectbox("Relatórios incluídos na mensagem",["Todas as partes"]+partes,key="mensagem_parte_2027") if len(partes)>1 else partes[0]
        selecionadas=[r for r in ocorrencias if parte=="Todas as partes" or str(r.get("Parte") or "Não identificada")==parte]
        detalhar=st.checkbox("Incluir nomes, CRMs e referências identificadas",value=True,key="mensagem_detalhar_2027")
        mensagem=gerar_mensagem_inconsistencias(selecionadas,municipio,competencia,detalhar)
        st.caption("Confira o destinatário e o conteúdo antes de enviar. Nenhum e-mail será enviado pelo sistema.")
        st.code(mensagem,language=None)
        st.download_button("Baixar mensagem (.txt)",mensagem.encode("utf-8"),"mensagem_inconsistencias.txt","text/plain",key="baixar_mensagem_2027")


# ============================================================
# COMPARAÇÃO INDEPENDENTE: ORIGINAL E CORRIGIDO
# ============================================================
def numero_comparacao(v,casas=6):
    d=numero_desconto(v)
    return d.quantize(Decimal(1).scaleb(-casas),rounding=ROUND_HALF_UP) if d is not None else None


def texto_comparacao(v):
    return "" if v is None or pd.isna(v) else str(v).strip()


def total_desconto_comparacao(dados):
    if dados.empty or "Desconto informado" not in dados: return None
    vistos=set(); valores=[]
    for r in dados.to_dict("records"):
        chave=(r.get("Aba"),r.get("Bloco desconto"),r.get("Linha origem desconto",r.get("Linha do Excel")))
        if chave in vistos: return None
        vistos.add(chave)
        bruto=numero_desconto(r.get("Bruto explícito desconto"))
        desconto=numero_desconto(r.get("Desconto informado"))
        if bruto==0 and desconto is None: continue
        if desconto is None: return None
        valores.append(desconto)
    return sum(valores,Decimal("0")).quantize(Decimal(".01"),rounding=ROUND_HALF_UP) if valores else None


def resumo_comparacao_versao(dados,atividades):
    r=resumo_faturamento(dados,atividades)
    resultado={"Valor bruto":numero_comparacao(r["Valor total"],2),"Profissionais":numero_comparacao(r["Profissionais"],0)}
    for k,v in (("Plantões","Plantoes"),("Consultas","Consultas faturamento"),("Horas","Horas"),("Meses","Meses"),("Pacotes","Pacotes"),("Dias","Dias")):
        resultado[k]=numero_comparacao(r[v])
    # Separa os tipos sempre que identificados, sem perder a soma de faturamento.
    resultado.pop("Consultas",None)
    for k,v in (("Consultas","Consultas"),("Procedimentos","Procedimentos"),("Exames","Exames"),("Interconsultas","Interconsultas")):
        resultado[k]=numero_comparacao(somar_coluna_segura(dados,v))
    resultado["Desconto identificado"]=total_desconto_comparacao(dados)
    return resultado


def agrupar_comparacao_medicos(dados):
    grupos={}
    origens=Counter((r.get("Aba"),r.get("Bloco desconto"),r.get("Linha origem desconto",r.get("Linha do Excel"))) for r in dados.to_dict("records"))
    for r in dados.to_dict("records"):
        crm=texto_comparacao(r.get("CRM"))
        nome=texto_comparacao(r.get("Profissional"))
        ident=chave_profissional(nome,crm)
        if not ident: continue
        g=grupos.setdefault(ident,{"nomes":set(),"crms":set(),"bruto":Decimal(0),"desconto":Decimal(0),"desconto_completo":True,"quantidades":{k:Decimal(0) for k in CAMPOS_PRODUCAO}})
        g["nomes"].add(nome); g["crms"].add(crm)
        g["bruto"]+=numero_comparacao(r.get("Valor bruto")) or Decimal(0)
        origem=(r.get("Aba"),r.get("Bloco desconto"),r.get("Linha origem desconto",r.get("Linha do Excel")))
        desc=numero_comparacao(r.get("Desconto informado"))
        if desc is None or origens[origem]>1: g["desconto_completo"]=False
        else: g["desconto"]+=desc
        for k in CAMPOS_PRODUCAO: g["quantidades"][k]+=numero_comparacao(r.get(k)) or Decimal(0)
    return grupos


def agrupar_comparacao_atividades(atividades):
    grupos={}
    if atividades is None or atividades.empty: return grupos
    for r in atividades.to_dict("records"):
        nome=texto_comparacao(r.get("Profissional")); crm=texto_comparacao(r.get("CRM"))
        serv=texto_comparacao(r.get("Servico")); unidade=texto_comparacao(r.get("Unidade de medida")); cod=texto_comparacao(r.get("Codigo"))
        # Mesmo CRM e descrição/unidade comparável; código é um campo que pode mudar.
        chave=(chave_profissional(nome,crm),normalizar_texto(serv) or "codigo:"+normalizar_texto(cod),normalizar_texto(unidade) or normalizar_texto(r.get("Tipo","")))
        g=grupos.setdefault(chave,{"nomes":set(),"crms":set(),"servicos":set(),"unidades":set(),"codigos":set(),"precos":set(),"qtd":Decimal(0),"bruto":Decimal(0)})
        for k,v in (("nomes",nome),("crms",crm),("servicos",serv),("unidades",unidade),("codigos",cod)):
            if v: g[k].add(v)
        un=numero_comparacao(r.get("Valor unitario"))
        q=numero_comparacao(r.get("Quantidade")) or Decimal(0)
        bruto=numero_comparacao(r.get("Valor bruto"))
        if un is not None: g["precos"].add(un)
        g["qtd"]+=q; g["bruto"]+=bruto if bruto is not None and bruto!=0 else q*(un or Decimal(0))
    return grupos


def fmt_comparacao(v,dinheiro=False):
    if v is None: return "Não identificado"
    if dinheiro: return moeda_desconto(v)
    return format(v.normalize(),"f").replace(".",",")


def juntar_comparacao(valores):
    return " / ".join(sorted(str(v) for v in valores if v)) or "—"


def comparar_versoes_relatorio(d1,a1,d2,a2):
    r1=resumo_comparacao_versao(d1,a1); r2=resumo_comparacao_versao(d2,a2)
    resumo=[]
    for campo,x in r1.items():
        y=r2[campo]; moeda=campo in ("Valor bruto","Desconto identificado")
        dif=y-x if x is not None and y is not None else None
        resumo.append({"Indicador":campo,"Original":fmt_comparacao(x,moeda),"Corrigido":fmt_comparacao(y,moeda),"Diferença":fmt_comparacao(dif,moeda)})
    def taxas_declaradas(dados):
        valores={numero_desconto(v) for v in dados.get("Taxa desconto declarada",[])}
        return " / ".join(percentual_desconto(v) for v in sorted(v for v in valores if v is not None)) or "Não identificado"
    t1,t2=taxas_declaradas(d1),taxas_declaradas(d2)
    resumo.append({"Indicador":"Percentual de desconto declarado","Original":t1,"Corrigido":t2,"Diferença":"Alterado" if t1!=t2 else "—"})
    m1=agrupar_comparacao_medicos(d1); m2=agrupar_comparacao_medicos(d2)
    medicos=[]
    zero_m={"nomes":set(),"crms":set(),"bruto":Decimal(0),"desconto":Decimal(0),"desconto_completo":True,"quantidades":{k:Decimal(0) for k in CAMPOS_PRODUCAO}}
    for chave in sorted(set(m1)|set(m2)):
        x=m1.get(chave,zero_m); y=m2.get(chave,zero_m)
        campos=[k for k in CAMPOS_PRODUCAO if x["quantidades"][k]!=y["quantidades"][k]]
        alteracoes=[]
        if x["nomes"]!=y["nomes"]: alteracoes.append("Nome")
        if x["crms"]!=y["crms"]: alteracoes.append("CRM informado")
        if x["bruto"].quantize(Decimal(".01"),rounding=ROUND_HALF_UP)!=y["bruto"].quantize(Decimal(".01"),rounding=ROUND_HALF_UP): alteracoes.append("Bruto")
        dx=x["desconto"].quantize(Decimal(".01"),rounding=ROUND_HALF_UP) if x["desconto_completo"] else None
        dy=y["desconto"].quantize(Decimal(".01"),rounding=ROUND_HALF_UP) if y["desconto_completo"] else None
        if dx!=dy: alteracoes.append("Desconto")
        alteracoes.extend(campos)
        if chave in m1 and chave in m2 and not alteracoes: continue
        medicos.append({"Situação":"Incluído" if chave not in m1 else "Retirado" if chave not in m2 else "Alterado",
                        "Nome original":juntar_comparacao(x["nomes"]),"Nome corrigido":juntar_comparacao(y["nomes"]),
                        "CRM original":juntar_comparacao(x["crms"]),"CRM corrigido":juntar_comparacao(y["crms"]),
                        "Bruto original":moeda_desconto(x["bruto"]),"Bruto corrigido":moeda_desconto(y["bruto"]),
                        "Diferença":moeda_desconto(y["bruto"]-x["bruto"]),"Desconto original":fmt_comparacao(dx,True),
                        "Desconto corrigido":fmt_comparacao(dy,True),"Campos alterados":", ".join(alteracoes),
                        "Quantitativos alterados":"; ".join(f"{k}: {fmt_comparacao(x['quantidades'][k])} → {fmt_comparacao(y['quantidades'][k])}" for k in campos)})
    g1=agrupar_comparacao_atividades(a1); g2=agrupar_comparacao_atividades(a2)
    zero_g={"nomes":set(),"crms":set(),"servicos":set(),"unidades":set(),"codigos":set(),"precos":set(),"qtd":Decimal(0),"bruto":Decimal(0)}
    atividades=[]
    def precos(v):
        return " / ".join("R$ "+format(x.normalize(),"f").replace(".",",") for x in sorted(v)) or "—"
    for chave in sorted(set(g1)|set(g2)):
        x=g1.get(chave,zero_g); y=g2.get(chave,zero_g)
        if chave in g1 and chave in g2 and all(x[k]==y[k] for k in ["servicos","unidades","codigos","precos","qtd","bruto"]): continue
        atividades.append({"Situação":"Incluído" if chave not in g1 else "Retirado" if chave not in g2 else "Alterado",
                           "Profissional":juntar_comparacao(y["nomes"] or x["nomes"]),"CRM":juntar_comparacao(y["crms"] or x["crms"]),
                           "Serviço original":juntar_comparacao(x["servicos"]),"Serviço corrigido":juntar_comparacao(y["servicos"]),"Unidade":juntar_comparacao(y["unidades"] or x["unidades"]),
                           "Código original":juntar_comparacao(x["codigos"]),"Código corrigido":juntar_comparacao(y["codigos"]),
                           "Qtd. original":fmt_comparacao(x["qtd"]),"Qtd. corrigida":fmt_comparacao(y["qtd"]),
                           "Unit. original":precos(x["precos"]),"Unit. corrigido":precos(y["precos"]),
                           "Bruto original":moeda_desconto(x["bruto"]),"Bruto corrigido":moeda_desconto(y["bruto"])})
    return {"resumo":resumo,"medicos":medicos,"atividades":atividades,
            "bruto_original":r1["Valor bruto"],"bruto_corrigido":r2["Valor bruto"]}


def render_comparar_relatorios():
    with st.expander("Comparar original e corrigido",expanded=False):
        st.caption("Compare duas versões da mesma parte. Nenhum destes arquivos será lançado por esta ferramenta.")
        c1,c2=st.columns(2)
        f1=c1.file_uploader("Relatório original",type=["xlsx","xlsm","ods"],key="comp_original_2027")
        f2=c2.file_uploader("Relatório corrigido",type=["xlsx","xlsm","ods"],key="comp_corrigido_2027")
        if f1 is None or f2 is None:
            st.session_state.pop("comparacao_versoes_2027",None)
            return
        sug1,sug2=(sugerir_dados_arquivo(f.name,MUNICIPIOS) for f in (f1,f2))
        if any(sug1[k] and sug2[k] and sug1[k]!=sug2[k] for k in ("municipio","competencia","parte")):
            st.warning("Os nomes sugerem município, competência ou parte diferentes. Confira se são as versões que deseja comparar.")
        cfg=[]
        for col,f,prefixo in ((c1,f1,"original"),(c2,f2,"corrigido")):
            b=f.getvalue(); h=hashlib.sha256(b).hexdigest()
            try:
                abas=listar_abas_planilha_cache(b,f.name)
                escolhidas=col.multiselect("Abas para comparar",abas,default=abas if len(abas)==1 else [],key=f"comp_abas_{prefixo}_{h}")
                cfg.append((f.name,b,h,tuple(escolhidas)))
            except Exception as e:
                col.error(f"Não foi possível abrir o arquivo: {e}")
                st.session_state.pop("comparacao_versoes_2027",None)
                return
        assinatura=tuple((x[0],x[2],x[3]) for x in cfg)
        if st.button("Comparar versões",disabled=not all(x[3] for x in cfg),key="executar_comparacao_2027"):
            st.session_state.pop("comparacao_versoes_2027",None)
            try:
                leituras=[processar_relatorio_cache(b,nome,abas,PARSER_VERSION) for nome,b,h,abas in cfg]
                if any(d.empty for d,a,diag in leituras):
                    raise ValueError("Um dos arquivos não possui lançamentos reconhecidos nas abas selecionadas.")
                (d1,a1,diag1),(d2,a2,diag2)=leituras
                resultado=comparar_versoes_relatorio(d1,a1,d2,a2)
                parcial=any(diag.empty or any(r.get("Situação")!="OK" or not r.get("Lançamentos válidos",0) for r in diag.to_dict("records")) for _,_,diag in leituras)
                parcial_atividades=any(a.empty for _,a,_ in leituras)
                st.session_state["comparacao_versoes_2027"]={"assinatura":assinatura,"resultado":resultado,"parcial":parcial,"parcial_atividades":parcial_atividades}
            except Exception as e: st.error(f"Não foi possível comparar: {e}")
        salvo=st.session_state.get("comparacao_versoes_2027",{})
        if salvo.get("assinatura")!=assinatura: return
        r=salvo["resultado"]
        if salvo["parcial"]: st.warning("Comparação parcial: há abas ou blocos não reconhecidos. Veja apenas os dados lidos.")
        if salvo["parcial_atividades"]: st.warning("Não foi possível identificar atividades em pelo menos uma versão. Confira os serviços manualmente.")
        c1,c2,c3=st.columns(3)
        c1.metric("Bruto original",moeda_desconto(r["bruto_original"]))
        c2.metric("Bruto corrigido",moeda_desconto(r["bruto_corrigido"]))
        c3.metric("Diferença",moeda_desconto(r["bruto_corrigido"]-r["bruto_original"]))
        st.dataframe(pd.DataFrame(r["resumo"]),hide_index=True,use_container_width=True)
        st.caption("A comparação agrupa valores e quantitativos lidos por profissional e serviço, não todas as fórmulas, formatação ou células do Excel. Mudanças de CRM ou descrição podem aparecer como registros retirados e incluídos.")
        st.markdown("**Alterações identificadas**")
        tabm,taba=st.tabs([f'Profissionais ({len(r["medicos"])})',f'Serviços ({len(r["atividades"])})'])
        for tab,campo in ((tabm,"medicos"),(taba,"atividades")):
            with tab:
                if not r[campo]:
                    st.info("Nenhuma diferença identificada nos campos comparados.")
                else:
                    t=pd.DataFrame(r[campo]); st.dataframe(t,hide_index=True,use_container_width=True,height=min(420,38+35*len(t)))
                    st.download_button("Exportar alterações",csv_inconsistencias(t),f"comparacao_{campo}.csv","text/csv",key=f"baixar_comparacao_{campo}_2027")

def render_validacao():
    st.title("Validar e faturar relatórios")
    mostrar_comprovante_lancamento()
    render_comparar_relatorios()
    arquivos=st.file_uploader("Selecione os relatórios",type=["xlsx","xlsm","ods"],accept_multiple_files=True,key="relatorios_validacao_2027")
    sugestoes=[sugerir_dados_arquivo(a.name,MUNICIPIOS) for a in arquivos or []]
    lote=hashlib.sha256(json.dumps([(a.name,hashlib.sha256(a.getvalue()).hexdigest()) for a in arquivos or []],ensure_ascii=False).encode()).hexdigest()[:24]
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
    if mun_sug or mes_sug:
        st.caption("Sugestões pelo nome do arquivo: "+ " | ".join(v for v in [mun_sug,mes_sug] if v)+". Confira e altere se necessário.")
    if len({s["municipio"] for s in sugestoes if s["municipio"]})>1 or len({s["competencia"] for s in sugestoes if s["competencia"]})>1:
        st.warning("Os nomes dos arquivos sugerem municípios ou competências distintos. Separe os lotes ou confirme o destino correto.")
    if periodo_sug and not mes_sug:
        st.caption("Período identificado no nome do arquivo. A competência de faturamento deve ser selecionada separadamente.")
    somente_consulta=bool(mes and not mes.endswith("/2027"))
    if somente_consulta:
        y.info("Competência de outro ano: validação e consulta disponíveis, sem lançamento na planilha de 2027.")
    comps_servico=(mes,) if mes else ()
    periodo=()
    periodo_manual=st.checkbox("Informar período de realização dos serviços",value=bool(periodo_sug),key=f"periodo_manual_{lote}",help="Utilize quando os relatórios abrangem um ou mais meses diferentes da competência de faturamento.")
    if periodo_manual and mes:
        mm,aa=map(int,mes.split("/"))
        c1,c2=st.columns(2)
        inicio=c1.date_input("Início do período",value=periodo_sug[0] if periodo_sug else date(aa,mm,1),format="DD/MM/YYYY",key=f"inicio_servicos_{lote}_{mes}")
        fim=c2.date_input("Fim do período",value=periodo_sug[1] if periodo_sug else date(aa,mm,monthrange(aa,mm)[1]),format="DD/MM/YYYY",key=f"fim_servicos_{lote}_{mes}")
        try:
            comps_servico=competencias_do_periodo(inicio,fim)
            periodo=(inicio.isoformat(),fim.isoformat())
        except ValueError as erro:
            comps_servico=()
            st.error(str(erro))
    chave_periodo=(mes,periodo_manual,periodo,comps_servico)
    if comps_servico:
        st.caption("Competências das tabelas: "+", ".join(comps_servico)+". Lançamento: "+mes+".")
        if len(comps_servico)>1:
            st.info("Relatórios com quantitativo agregado: se houver mudanças de valor, confirme a distribuição dos serviços por mês. O total será lançado apenas na competência de faturamento.")
    with st.expander("Tabelas oficiais ICISMEP · consulta e alterações"):
        st.caption("Busca automática de todas as publicações das competências abrangidas. A comparação não determina a vigência específica de cada serviço.")
        if st.button("Consultar tabelas do período",disabled=not comps_servico):
            st.session_state.pop("consulta_tabelas_competencia",None)
            with st.spinner("Buscando e lendo os PDFs oficiais…"):
                resultado,problemas=consultar_tabelas_periodo(comps_servico)
            st.session_state["consulta_tabelas_competencia"]=(chave_periodo,resultado,problemas)
        consulta=st.session_state.get("consulta_tabelas_competencia")
        if consulta and consulta[0]==chave_periodo and len(consulta)==3:
            st.caption("Resultado da consulta para "+", ".join(comps_servico)+".")
            mostrar_publicacoes(consulta[1],municipio,consulta[2])
    configs=[]
    for idx,a in enumerate(arquivos or []):
        b=a.getvalue()
        h=hashlib.sha256(b).hexdigest()
        try:
            abas=listar_abas_planilha_cache(b,a.name)
            with st.expander(a.name, expanded=True):
                parte=selecionar_parte(a.name, f"{idx}_{h}")
                escolhidas=st.multiselect("Abas",abas,default=abas if len(abas)==1 else [],key=f"abas_{idx}_{h}")
            configs.append((a.name,b,h,parte,escolhidas))
        except Exception as e: st.error(f"{a.name}: {e}")
    if st.button("Analisar relatórios",type="primary",disabled=not arquivos or not mes or not comps_servico):
        st.session_state.pop("analises_2027",None)
        st.session_state.pop("base_desconto_2027",None)
        limpar_previa_lancamento()
        st.session_state.pop("recibo_lancamento_2027",None)
        for chave in list(st.session_state):
            if chave.startswith("rev_"):
                st.session_state.pop(chave,None)
        if not mes or not comps_servico or not municipio or len(configs)!=len(arquivos) or any(not c[3].strip() or not c[4] for c in configs):
            st.error("Confirme município, parte e abas de todos os arquivos.")
        elif len({c[2] for c in configs})!=len(configs):
            st.error("O mesmo arquivo foi selecionado mais de uma vez.")
        else:
            resultados=[]
            with st.spinner("Consultando todas as publicações oficiais do período…"):
                versoes,problemas=consultar_tabelas_periodo(comps_servico)
            for nome,b,h,parte,abas in configs:
                try:
                    dados,atividades,diagnostico=processar_relatorio_cache(b,nome,tuple(abas),PARSER_VERSION)
                    if dados.empty: raise ValueError("Nenhum lançamento encontrado.")
                    item=dict(arquivo=nome,hash=h,municipio=municipio,competencia=mes,dados=dados,atividades=atividades,diagnostico=diagnostico,parte=parte,abas=tuple(abas))
                    item.update(versoes_oficiais=versoes,problemas_tabelas=problemas,competencias_servico=comps_servico,chave_periodo=chave_periodo)
                    resultados.append(item)
                except Exception as e: st.error(f"{nome}: {e}")
            if len(resultados)==len(configs): st.session_state["analises_2027"]=resultados
    analises=st.session_state.get("analises_2027",[])
    if not analises: return
    assinatura=lambda cs: [(c[2],c[3],tuple(c[4])) for c in cs]
    if not comps_servico or chave_periodo!=analises[0].get("chave_periodo") or municipio!=analises[0]["municipio"] or mes!=analises[0]["competencia"] or [c[2] for c in configs]!=[a["hash"] for a in analises] or any(c[3]!=a["parte"] or tuple(c[4])!=a["abas"] for c,a in zip(configs,analises)):
        limpar_previa_lancamento()
        st.warning("Os dados de entrada mudaram. Analise novamente."); return
    try: base=carregar_base_medicos()
    except Exception as e: st.error(f"Base médica indisponível: {e}"); return
    try:
        conferencias=[conferir_inconsistencias(a,base) for a in analises]
        versoes=analises[0].get("versoes_oficiais",[])
        with st.expander("Publicações oficiais e alterações do município",expanded=False):
            mostrar_publicacoes(versoes,municipio,analises[0].get("problemas_tabelas"))
        for a,c in zip(analises,conferencias):
            precos,alertas_precos=conferir_precos_publicados(a,versoes)
            c["precos_oficiais"]=precos
            c["ocorrencias"].extend(alertas_precos)
            if not versoes or not precos:
                c["ocorrencias"].append({"Gravidade":"Atenção","Tipo":"Tabela oficial não conferida","Arquivo":a["arquivo"],"Parte":a["parte"],"Aba":"","Linha do Excel":"","Profissional":"","CRM":"","Informado no relatório":"—","Referência / correção":"Publicação indisponível","Observação curta":"Consultar tabela oficial.","Detalhe":"Não foi possível conferir os preços oficiais do período.","Ação recomendada":"Consulte as publicações manualmente antes de registrar."})
    except Exception as erro:
        st.error(f"Não foi possível concluir a validação: {erro}")
        return
    base_desc=mostrar_base_desconto(municipio,mes)
    for a,c in zip(analises,conferencias):
        try:
            desc=conferir_desconto_relatorio(a,base_desc)
            c["desconto"]=desc
            c["ocorrencias"].extend(desc["ocorrencias"])
        except Exception:
            c["ocorrencias"].append({"Gravidade":"Atenção","Tipo":"Desconto não conferido","Arquivo":a["arquivo"],"Parte":a["parte"],"Profissional":"","CRM":"","Informado no relatório":"—","Referência / correção":"Conferência manual","Observação curta":"Não foi possível concluir a leitura dos descontos.","Detalhe":"Não foi possível concluir a leitura dos descontos.","Ação recomendada":"Confira o desconto no relatório original."})
    criticos,alertas=mostrar_central(conferencias)
    mostrar_mensagem_inconsistencias(conferencias,municipio,mes)
    st.subheader("Conferência e valores por relatório")
    payloads=[]
    for a,conf in zip(analises,conferencias):
        with st.container(border=True):
            resumo=conf["resumo"]
            st.markdown(f'**{a["parte"]} — {a["arquivo"]}**')
            cols=st.columns(3)
            cols[0].metric("Valor bruto",formatar_moeda(resumo["Valor total"]))
            cols[1].metric("Médicos no relatório",resumo["Profissionais"])
            cols[2].metric("Plantões",formatar_numero(resumo["Plantoes"],2))
            erros_item=sum(x["Gravidade"]=="Crítico" for x in conf["ocorrencias"])
            alertas_item=sum(x["Gravidade"]=="Atenção" for x in conf["ocorrencias"])
            if erros_item:
                st.error(f"Bloqueado: {erros_item} ocorrência(s) crítica(s).")
            elif alertas_item:
                st.warning(f"{alertas_item} alerta(s) de atenção; conferência necessária.")
            else:
                st.success("Sem inconsistências nas verificações realizadas.")
            if a.get("atividades") is not None and not a["atividades"].empty:
                with st.expander("Comparação de valores com publicações oficiais",expanded=len(analises)==1):
                    mostrar_comparacao_compacta(a,conf.get("precos_oficiais",[]))
            if conf.get("desconto"):
                mostrar_resultado_desconto(a,conf["desconto"])
            with st.expander("Produção, atividades e diagnóstico"):
                mostrar_analise(a["dados"],a["atividades"],a["diagnostico"])
            if criticos or somente_consulta:
                continue
            try:
                p=preparar_lancamento(a,a["parte"])
                payloads.append(p)
            except Exception as e: st.error(str(e))
    if somente_consulta:
        st.session_state.pop("previa_2027",None)
        st.info("Validação concluída em modo consulta. O lançamento está indisponível para competências fora de 2027.")
        return
    if criticos:
        st.session_state.pop("previa_2027",None)
        st.info("Nenhum relatório do lote será enviado enquanto houver erros críticos.")
        return
    if usuario_logado_perfil() not in ("Administrador","Lançador"):
        st.info("Seu perfil pode validar, mas não registrar relatórios."); return
    if len(payloads)!=len(analises):
        limpar_previa_lancamento()
        st.error("Não foi possível preparar todos os relatórios. Revise os erros antes de registrar."); return
    render_confirmacao_lancamento(payloads,municipio,mes,alertas,
                                  comps_servico=comps_servico,
                                  ocorrencias=[c["ocorrencias"] for c in conferencias],
                                  chave_periodo=(chave_periodo,base_desc),base_desc=base_desc)

# ============================================================
# LAYOUT E PAINEL DE ACOMPANHAMENTO
# ============================================================
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation

def aplicar_layout():
    st.markdown("""
<style>
    .stApp { background-color: #F4F7FA; color: #17324A; }
    [data-testid="stMainBlockContainer"], .block-container {
        max-width: 1440px;
        padding-top: 2.7rem;
        padding-bottom: 3rem;
    }
    [data-testid="stHeader"] { background-color: #F4F7FA; }
    [data-testid="stSidebar"] { background-color: #102D43; }
    [data-testid="stSidebar"] h1, [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3, [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] label { color: #E4EDF4 !important; }
    [data-testid="stSidebar"] [data-testid="stCaptionContainer"] p {
        color: #B6C8D6 !important;
    }
    [data-testid="stSidebar"] [role="radiogroup"] { gap: .5rem; }
    [data-testid="stSidebar"] [role="radiogroup"] label {
        padding: .5rem .55rem; border-radius: 8px;
    }
    [data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) {
        background: #23526A;
    }
    [data-testid="stSidebar"] button { border-radius: 8px; }
    [data-testid="stMain"] h1 { font-size: clamp(1.75rem, 2.5vw, 2.35rem); letter-spacing: -.035em; color: #142F46; }
    [data-testid="stMain"] h2, [data-testid="stMain"] h3 { color: #18364D; letter-spacing: -.02em; }
    [data-testid="stMetric"] {
        background: #FFFFFF;
        border: 1px solid #DCE6ED;
        border-radius: 14px;
        padding: 1.05rem 1.15rem;
        min-width: 0;
        box-shadow: 0 2px 6px rgba(16,45,67,.04);
        border-top: 3px solid #148477;
    }
    [data-testid="stMetricLabel"] p { color: #4D6071; font-size: .86rem; }
    [data-testid="stMetricValue"] { color: #17364B; font-size: clamp(1.3rem, 2.3vw, 2rem); font-weight: 680; }
    [data-testid="stMetricValue"] > div { white-space: normal; overflow-wrap: anywhere; }
    [data-testid="stVerticalBlockBorderWrapper"] {
        background: #FFFFFF;
        border-radius: 14px;
    }
    [data-testid="stDataFrame"] { border-radius: 9px; overflow: hidden; }
    [data-testid="stExpander"] details { background: #FFFFFF; border-radius: 10px; }
    .stButton button[kind="primary"] {
        background: #147A71; border-color: #147A71; color: #FFFFFF;
        font-weight: 600; border-radius: 8px;
    }
    .stButton button[kind="primary"]:hover { background: #0F675F; border-color: #0F675F; }
    .stButton button[kind="primary"]:disabled { opacity: .52; }
    .stButton button, .stDownloadButton button { border-radius: 8px; }
    .brand { border-bottom: 1px solid #335066; margin-bottom: .8rem; padding: .15rem 0 1rem; }
    .brand-title { color: #FFF; font-size: 1.25rem; font-weight: 700; letter-spacing: -.02rem; }
    .brand-subtitle { color: #B6C8D6; font-size: .82rem; margin-top: .25rem; }
    .dashboard-caption { color: #526778; font-size: .93rem; margin-top: -.3rem; }
    @media (max-width: 768px) {
        .block-container { padding: 1.4rem 1rem 2rem; }
        [data-testid="stMetric"] { padding: .8rem; }
    }
</style>
""", unsafe_allow_html=True)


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


def grafico_municipios(agrupado):
    # Vega-Lite faz parte do Streamlit; não exige uma nova dependência do projeto.
    altura=max(220, len(agrupado)*35)
    spec={
        "mark":{"type":"bar","cornerRadiusEnd":5,"height":{"band":0.6},"color":"#16877A"},
        "encoding":{
            "y":{"field":"Município / ente","type":"nominal","title":None,
                 "sort":{"field":"Valor total","order":"descending"},
                 "axis":{"labelLimit":240,"labelFontSize":12,"labelPadding":9,"ticks":False,"domain":False}},
            "x":{"field":"Valor total","type":"quantitative","title":"Valor registrado (R$)",
                 "axis":{"format":".3s","grid":True,"gridColor":"#E3EAF0","domain":False,"labelColor":"#526778"},
                 "scale":{"zero":True}},
            "tooltip":[{"field":"Município / ente","type":"nominal","title":"Município / ente"},
                       {"field":"Valor em reais","type":"nominal","title":"Valor total"},
                       {"field":"Relatórios","type":"quantitative","title":"Relatórios ativos"}]
        },
        "height":altura,
        "config":{"view":{"stroke":None},"axis":{"titleFontSize":12,"titleColor":"#526778"}}
    }
    st.vega_lite_chart(agrupado[["Município / ente","Valor total","Relatórios","Valor em reais"]],
                       spec,use_container_width=True)


def render_painel():
    st.title("Painel de faturamento")
    st.markdown('<p class="dashboard-caption">Acompanhamento dos relatórios ativos e dos valores registrados em 2027.</p>',unsafe_allow_html=True)
    try:
        registros=recarregar_historico()
        if not isinstance(registros,list):
            raise ValueError("O histórico retornou em formato inesperado.")
    except Exception as erro:
        st.error("Não foi possível consultar os dados do faturamento. Nenhum valor será exibido até restabelecer a conexão.")
        with st.expander("Detalhes da conexão"): st.write(str(erro))
        if st.button("Tentar novamente"): st.rerun()
        return
    meses=["Todas as competências"]+[f"{m:02d}/2027" for m in range(1,13)]
    f,refresh=st.columns([3,1])
    competencia=f.selectbox("Competência",meses,key="competencia_painel")
    with refresh:
        st.write("")
        st.button("Atualizar painel",use_container_width=True,key="atualizar_painel")
    try:
        dados,agrupado,total=dados_painel(registros,competencia)
    except ValueError as erro:
        st.error(str(erro)); return
    c1,c2,c3=st.columns([1,1.55,1])
    c1.metric("Relatórios ativos",formatar_numero(len(dados)))
    c2.metric("Valor total registrado",formatar_moeda(total))
    c3.metric("Municípios / entes com lançamento",formatar_numero(len(agrupado)))
    st.caption("Valores brutos dos relatórios ativos, sem os registros excluídos ou substituídos.")
    with st.container(border=True):
        st.subheader("Faturamento por município / ente")
        st.caption("Comparação dos valores registrados na competência selecionada, em ordem decrescente.")
        if agrupado.empty:
            st.info("Ainda não há relatórios ativos para a competência selecionada.")
        else:
            grafico_municipios(agrupado)
            with st.expander("Consultar valores por município / ente"):
                tabela=agrupado[["Município / ente","Valor em reais","Relatórios"]].rename(columns={"Valor em reais":"Valor total"})
                st.dataframe(tabela,hide_index=True,use_container_width=True)
                st.download_button("Exportar valores por município (CSV)",
                    tabela.to_csv(index=False,sep=";").encode("utf-8-sig"),"faturamento_por_municipio.csv")
    if not dados.empty:
        with st.container(border=True):
            st.subheader("Últimos relatórios registrados")
            recentes=dados.sort_values("data",ascending=False).head(10).copy()
            recentes["valor_total"]=recentes["valor_total"].map(formatar_moeda)
            st.dataframe(recentes[["competencia","municipio","parte","valor_total"]].rename(columns={
                "competencia":"Competência","municipio":"Município / ente","parte":"Parte / unidade","valor_total":"Valor total"}),
                hide_index=True,use_container_width=True)


aplicar_layout()
exigir_login()
st.sidebar.markdown('<div class="brand"><div class="brand-title">Faturamento Médico</div><div class="brand-subtitle">ICISMEP · SERMEP | 2027</div></div>',unsafe_allow_html=True)
st.sidebar.caption(f'{usuario_logado_nome()} · {usuario_logado_perfil()}')
menu=st.sidebar.radio("Navegação",["Painel inicial","Validar relatórios","Histórico","Base cadastral"])
st.sidebar.divider()
if st.sidebar.button("Sair",use_container_width=True): fazer_logout()
st.sidebar.caption(f"Versão {VERSAO}")
if aviso:=st.session_state.pop("aviso_2027",None): st.success(aviso)
if menu=="Painel inicial": render_painel()
elif menu=="Validar relatórios": render_validacao()
elif menu=="Histórico": render_historico()
else:
    st.title("Base cadastral")
    st.caption("Base interna de referência. Não é consulta oficial ao CRM.")
    try:
        b=carregar_base_medicos()
        st.metric("Registros",len(b))
        q=st.text_input("Buscar nome ou CRM")
        if q.strip():
            resp=b[b["nome_chave"].str.contains(normalizar_texto(q),regex=False)|b["CRM"].str.contains(q,regex=False)]
            st.dataframe(resp.drop(columns=["nome_chave","crm_chave"]),hide_index=True,use_container_width=True)
    except Exception as e: st.error(str(e))
