import os
import re
import sys
import time
import ctypes
from pathlib import Path
from datetime import datetime

import requests
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment

# ==============================================================================
# CONFIGURAÇÕES
# ==============================================================================
# Chave PÚBLICA do DataJud. O CNJ pode trocar a qualquer momento.
# Chave vigente sempre em: https://datajud-wiki.cnj.jus.br/api-publica/acesso/
# Dá pra sobrescrever sem mexer no código: variável de ambiente DATAJUD_API_KEY
CHAVE_PADRAO = "TXpyMllLSUJIOW84aDU4bldtY2M6ZnQxaTN0WkxRcENaanQzWU9aRGw2dw=="
BASE_URL = "https://api-publica.datajud.cnj.jus.br"

HEADERS = {
    "Authorization": "",
    "Content-Type": "application/json",
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)",
}


def definir_chave(chave):
    """Normaliza a chave (remove espaços/aspas/prefixo 'APIKey') e atualiza o header."""
    chave = str(chave).strip().strip('\'"')
    chave = re.sub(r'^(authorization:\s*)?apikey\s+', '', chave, flags=re.IGNORECASE).strip()
    HEADERS["Authorization"] = f"APIKey {chave}"


definir_chave(os.getenv("DATAJUD_API_KEY", CHAVE_PADRAO))


def notificar_erro_windows(titulo, mensagem):
    """Exibe alerta visual no Windows caso ocorra erro crítico de API."""
    if os.name != "nt":
        return
    try:
        ctypes.windll.user32.MessageBoxW(0, mensagem, titulo, 0x30)
    except Exception:
        pass


# ==============================================================================
# REQUISIÇÃO COM RETRY
# ==============================================================================
def requisitar(session, url, payload, tentativas=3, timeout=60.0):
    """
    POST com retry para timeout, 429 e 5xx.
    Retorna (resposta, erro). Se erro for None, a resposta é HTTP 200.
    401/403 NÃO sofrem retry (chave errada não resolve tentando de novo).
    """
    erro = "Falha de Conexao / Timeout no CNJ"
    for tentativa in range(1, tentativas + 1):
        try:
            resp = session.post(url, json=payload, timeout=timeout)
        except requests.RequestException as e:
            erro = f"Falha de Conexao / Timeout no CNJ ({type(e).__name__})"
            time.sleep(2 * tentativa)
            continue

        if resp.status_code == 200:
            return resp, None
        if resp.status_code in (401, 403):
            return resp, f"HTTP {resp.status_code} - Chave de API recusada"
        if resp.status_code == 429 or resp.status_code >= 500:
            erro = f"HTTP {resp.status_code} no CNJ"
            time.sleep(2 * tentativa)
            continue
        return resp, f"HTTP {resp.status_code} no CNJ"

    return None, erro


# ==============================================================================
# TESTE DE CONEXÃO / AUTENTICAÇÃO
# ==============================================================================
def testar_conexao_api(session):
    """Valida a chave e a conexão. Se a chave for recusada, permite colar uma nova."""
    print("🔍 [Diagnóstico] Validando comunicação com a API do DataJud/CNJ...")
    url_teste = f"{BASE_URL}/api_publica_tjba/_search"
    # Consulta LEVE (busca exata por um número inexistente). match_all varre o índice
    # inteiro do tribunal e estoura timeout no DataJud.
    payload_teste = {"size": 1, "query": {"terms": {"numeroProcesso": ["00000000000000000000"]}}}

    pedidos_de_chave = 0
    while True:
        session.headers.update(HEADERS)
        resp, erro = requisitar(session, url_teste, payload_teste, tentativas=2, timeout=60.0)

        if erro is None:
            print("✅ [Diagnóstico] Autenticação e Conexão confirmadas (Status 200 OK)\n")
            return True

        if resp is not None and resp.status_code in (401, 403):
            print("❌ Chave de API recusada pelo CNJ (provavelmente foi trocada).")
            print("   Pegue a chave atual em: https://datajud-wiki.cnj.jus.br/api-publica/acesso/")
            pedidos_de_chave += 1
            if pedidos_de_chave > 2:
                break
            nova = input("👉 Cole a chave nova aqui (ou ENTER para cancelar): ").strip()
            if not nova:
                break
            definir_chave(nova)
            continue

        # Timeout / 5xx NÃO é problema de chave (chave ruim volta 401 na hora).
        # O DataJud é instável, então segue em frente e tenta as consultas reais.
        print(f"⚠️ A API demorou/falhou no teste ({erro}), mas a chave não foi recusada.")
        print("   Seguindo mesmo assim: as consultas reais têm retry e timeout maior.\n")
        return True

    msg_falha = ("Não foi possível autenticar na API do DataJud.\n"
                 "Confira a chave em datajud-wiki.cnj.jus.br/api-publica/acesso e sua conexão.")
    print(f"\n❌ {msg_falha}")
    notificar_erro_windows("Falha na API CNJ", msg_falha)
    return False


# ==============================================================================
# SANITIZAÇÃO E MAPEAMENTO DE TRIBUNAIS
# ==============================================================================
def sanitizar_numero_cnj(numero_raw):
    if pd.isna(numero_raw):
        return ""
    num_str = re.sub(r'\D', '', str(numero_raw).strip())
    if 10 < len(num_str) <= 20:
        return num_str.zfill(20)
    return num_str


def formatar_numero_cnj(numero):
    """20 dígitos -> NNNNNNN-DD.AAAA.J.TR.OOOO (se não tiver 20 dígitos, devolve como veio)."""
    n = re.sub(r"\D", "", str(numero))
    if len(n) != 20:
        return str(numero)
    return f"{n[:7]}-{n[7:9]}.{n[9:13]}.{n[13]}.{n[14:16]}.{n[16:]}"


MAPA_TJ = {
    "01": "tjac", "02": "tjal", "03": "tjap", "04": "tjam", "05": "tjba",
    "06": "tjce", "07": "tjdft", "08": "tjes", "09": "tjgo", "10": "tjma",
    "11": "tjmt", "12": "tjms", "13": "tjmg", "14": "tjpa", "15": "tjpb",
    "16": "tjpr", "17": "tjpe", "18": "tjpi", "19": "tjrj", "20": "tjrn",
    "21": "tjrs", "22": "tjro", "23": "tjrr", "24": "tjsc", "25": "tjsp",
    "26": "tjse", "27": "tjto",
}


def identificar_endpoint_tribunal(numero_limpo):
    """Formato CNJ: NNNNNNN DD AAAA J TR OOOO  ->  J = posição 13, TR = posições 14-15."""
    if len(numero_limpo) != 20:
        return None
    ramo = numero_limpo[13]
    tribunal = numero_limpo[14:16]

    if ramo == '8':
        sigla = MAPA_TJ.get(tribunal)
        return f"api_publica_{sigla}" if sigla else None
    elif ramo == '5':
        return f"api_publica_trt{int(tribunal)}"
    elif ramo == '4':
        return f"api_publica_trf{int(tribunal)}"
    return None


# ==============================================================================
# DADOS PARA IMPULSIONAMENTO (FASE, ÚLTIMO DOCUMENTO, DIAS PARADO, SUGESTÃO)
# ==============================================================================
LIMITE_DIAS_CONCLUSO = 30   # concluso há mais que isso -> sugerir pedido de andamento
LIMITE_DIAS_ALERTA = 60     # sem movimentação há mais que isso -> sugerir impulsionamento

# A API pública NÃO traz o teor/PDF das peças, só o registro do movimento.
# "Último documento" = último movimento que registra juntada/peça.
PALAVRAS_DOCUMENTO = [
    "juntada", "petição", "peticao", "documento", "certidão", "certidao", "ata",
    "laudo", "ofício", "oficio", "alvará", "alvara", "mandado", "guia",
    "comprovante", "parecer", "contestação", "contestacao", "recurso", "embargos",
    "contrarrazões", "contrarrazoes", "memorial",
]


def parse_data(valor):
    """Aceita '2024-02-01T10:00:00.000Z', '20240201100000' ou '20240201'."""
    if not valor:
        return None
    v = str(valor).strip()
    try:
        if re.fullmatch(r"\d{14}", v):
            return datetime.strptime(v, "%Y%m%d%H%M%S")
        if re.fullmatch(r"\d{8}", v):
            return datetime.strptime(v, "%Y%m%d")
        return datetime.strptime(v[:10], "%Y-%m-%d")
    except ValueError:
        return None


def formatar_data_br(valor):
    dt = parse_data(valor)
    return dt.strftime("%d/%m/%Y") if dt else "N/A"


def texto_complementos(mov):
    """Complementos informados pelo tribunal (ex.: tipo de documento, tipo de decisão)."""
    partes = []
    for c in mov.get("complementosTabelados", []) or []:
        nome = str(c.get("nome", "")).strip()
        valor = str(c.get("descricao") or c.get("valor") or "").strip()
        if nome or valor:
            partes.append(f"{nome}: {valor}" if nome and valor else (nome or valor))
    return "; ".join(partes)


def extrair_ultimo_documento(movimentos_ordenados):
    for m in reversed(movimentos_ordenados):
        nome = str(m.get("nome", "")).strip()
        if any(p in nome.lower() for p in PALAVRAS_DOCUMENTO):
            compl = texto_complementos(m)
            texto = f"{formatar_data_br(m.get('dataHora'))} - {nome}"
            return f"{texto} ({compl})" if compl else texto
    return "Não identificado na API pública"


def identificar_fase(dados, movimentos_ordenados, arquivado, transito):
    classe = str((dados.get("classe") or {}).get("nome", "")).lower()
    grau = str(dados.get("grau", "")).upper()
    nomes = [str(m.get("nome", "")).lower() for m in movimentos_ordenados]
    texto = " | ".join(nomes)
    ultimo = nomes[-1] if nomes else ""

    if arquivado:
        return "ENCERRADO / ARQUIVADO"

    em_execucao = (
        any(t in classe for t in ["cumprimento de sentença", "execução", "liquidação"])
        or any(t in texto for t in ["início do cumprimento", "inicio do cumprimento",
                                    "cumprimento de sentença", "liquidação de sentença"])
    )
    if em_execucao:
        return "CUMPRIMENTO DE SENTENÇA / EXECUÇÃO"

    if transito:
        return "TRÂNSITO EM JULGADO (aguardando baixa/cumprimento)"

    tem_acordao = "acórdão" in texto or "colegiado" in texto
    recursal_classe = any(t in classe for t in ["apelação", "recurso inominado", "agravo", "recurso"])
    if grau in ("G2", "TR", "TRU", "STJ", "STF") or recursal_classe or tem_acordao:
        if "acórdão" in ultimo or "julgado" in ultimo:
            return "RECURSAL - julgado (aguardando trânsito/embargos)"
        if "conclus" in ultimo:
            return "RECURSAL - concluso ao relator"
        return "RECURSAL - aguardando julgamento"

    sentenca = any(t in texto for t in ["sentença", "julgado procedente", "julgado improcedente",
                                        "procedente", "improcedente"])
    if sentenca:
        if any(t in texto for t in ["recurso", "apelação", "contrarrazões", "contrarrazoes"]):
            return "PÓS-SENTENÇA - recurso interposto (1º grau)"
        return "PÓS-SENTENÇA - prazo recursal / aguardando trânsito"

    if "conclus" in ultimo:
        return "CONHECIMENTO - concluso (aguardando decisão/sentença)"
    if any(t in ultimo for t in ["audiência", "audiencia", "perícia", "pericia", "instrução", "instrucao"]):
        return "CONHECIMENTO - instrução (audiência/perícia)"
    if any(t in texto for t in ["citação", "citacao", "contestação", "contestacao", "distribuído", "distribuido"]) \
            and not sentenca:
        return "CONHECIMENTO - fase inicial (citação/contestação)"
    return "CONHECIMENTO - em andamento"


def sugerir_impulsionamento(fase, dias, ultimo_nome):
    if dias is None:
        return "Sem data de movimentação: conferir manualmente no tribunal."
    if fase.startswith("ENCERRADO"):
        return "Sem impulsionamento: conferir baixa, custas e arquivamento interno."
    concluso = "conclus" in str(ultimo_nome).lower()
    if concluso and dias >= LIMITE_DIAS_CONCLUSO:
        return f"Concluso há {dias} dias: petição pedindo andamento/julgamento (verificar prazo excedido)."
    if fase.startswith("RECURSAL") and dias >= LIMITE_DIAS_ALERTA:
        return f"Recurso parado há {dias} dias: pedir inclusão em pauta/julgamento."
    if fase.startswith("CUMPRIMENTO") and dias >= LIMITE_DIAS_CONCLUSO:
        return f"Cumprimento parado há {dias} dias: peticionar pelo prosseguimento ou extinção, conforme o interesse."
    if fase.startswith("TRÂNSITO") and dias >= LIMITE_DIAS_CONCLUSO:
        return f"Trânsito certificado sem baixa há {dias} dias: pedir arquivamento/baixa."
    if dias >= LIMITE_DIAS_ALERTA:
        return f"Sem movimentação há {dias} dias: avaliar petição de impulsionamento."
    return f"Movimentado há {dias} dias: apenas acompanhar."


# ==============================================================================
# MOTOR DE ANÁLISE CONTEXTUAL PROCESSUAL
# ==============================================================================
def analisar_contexto_processual(dados_processo):
    movimentos = dados_processo.get("movimentos", []) or []
    # dataHora pode vir null ou em formatos diferentes; movimentos sem data vão pro começo
    movimentos = [m for m in movimentos if isinstance(m, dict)]
    movimentos_ordenados = sorted(movimentos, key=lambda x: parse_data(x.get("dataHora")) or datetime.min)

    orgao_julgador = dados_processo.get("orgaoJulgador", {}) or {}
    nome_vara_turma = orgao_julgador.get("nome", "Não informado / Não identificado")

    ultimo_mov = movimentos_ordenados[-1] if movimentos_ordenados else {}
    dt_ultimo = parse_data(ultimo_mov.get("dataHora")) if ultimo_mov else None
    data_ultimo_mov = dt_ultimo.date() if dt_ultimo else "N/A"
    desc_ultimo_mov = ultimo_mov.get("nome", "Sem movimentação registrada")

    tem_sentenca = False
    tem_acordao = False

    tem_improcedencia_1o_grau = False
    tem_ilegitimidade = False
    tem_extincao_sem_merito = False
    tem_desistencia_abandono = False

    tem_acordao_provido_coelba = False
    tem_acordao_desprovido_autora = False
    tem_acordao_reformado_contra_coelba = False

    transito_em_julgado = False
    arquivado_definitivo = False
    extincao_execucao = False
    acordo_homologado = False
    custas_pagas_detectadas = False

    for m in movimentos_ordenados:
        codigo = m.get("codigo")
        nome = str(m.get("nome", "")).lower()

        if codigo in [26, 193] or "sentença" in nome or "julgamento" in nome \
                or "procedên" in nome or "improcedên" in nome:
            tem_sentenca = True

        if codigo in [218, 11025, 11026] or "acórdão" in nome or "colegiado" in nome:
            tem_acordao = True

        if "improcedên" in nome or "improcedente" in nome:
            tem_improcedencia_1o_grau = True

        if "ilegitimidade passiva" in nome:
            tem_ilegitimidade = True

        if any(t in nome for t in ["extinto o processo sem resolução", "sem julgamento do mérito", "art. 485"]):
            tem_extincao_sem_merito = True

        if any(t in nome for t in ["desistência", "abandono da causa", "perda do objeto"]):
            tem_desistencia_abandono = True

        # Julgamento de recurso. A checagem NEGATIVA vem primeiro, porque
        # "desprovido", "improvido" e "não provido" também contêm a palavra "provido".
        if "acórdão" in nome or "provimento" in nome or "provido" in nome or "julgamento de recurso" in nome:
            negativo = any(t in nome for t in
                           ["negado provimento", "não provido", "nao provido", "desprovido", "improvido"])
            if negativo:
                if any(t in nome for t in ["recurso do autor", "apelação do autor"]):
                    tem_acordao_desprovido_autora = True
            elif "provido" in nome:
                if any(t in nome for t in ["recurso da coelba", "apelação da coelba", "provido o recurso do réu"]):
                    tem_acordao_provido_coelba = True
                elif any(t in nome for t in ["recurso do autor", "provido o recurso do autor"]):
                    tem_acordao_reformado_contra_coelba = True

        if codigo == 848 or "transito em julgado" in nome or "trânsito em julgado" in nome \
                or "certidão de trânsito" in nome:
            transito_em_julgado = True

        if codigo in [22, 85, 861] or "arquivamento definitivo" in nome or "baixa definitiva" in nome:
            arquivado_definitivo = True

        if "extinta a execução" in nome or "extinto o cumprimento de sentença" in nome \
                or "satisfação da obrigação" in nome:
            extincao_execucao = True

        if "homologado o acordo" in nome or "homologação de acordo" in nome:
            acordo_homologado = True

        if any(t in nome for t in ["custas pagas", "quitação de custas", "comprovante de pagamento de custas",
                                   "guia de custas recolhida"]):
            custas_pagas_detectadas = True

    classificacao = "7. Situação inconclusiva por falta de informações"
    tipo_decisao = "Indeterminada / Em andamento"
    possivel_encerramento = "NÃO"
    grau_confianca = "MÉDIO"
    fundamentacao = "Movimentações sem indicativo claro de decisão definitiva ou encerramento."
    pendencias = "Acompanhar andamento processual."

    if (tem_improcedencia_1o_grau or tem_ilegitimidade or tem_acordao_provido_coelba
            or tem_acordao_desprovido_autora) and not tem_acordao_reformado_contra_coelba:
        tipo_decisao = "Decisão Favorável (Improcedência / Provimento Recursal)"
        classificacao = "1. Decisão favorável à COELBA"

        if transito_em_julgado or arquivado_definitivo:
            possivel_encerramento = "SIM"
            grau_confianca = "ALTO"
            fundamentacao = "Resultado favorável à COELBA com trânsito em julgado ou arquivamento confirmado."
            pendencias = "Verificar baixa no sistema interno."
        else:
            possivel_encerramento = "PENDENTE DE CONFIRMAÇÃO"
            classificacao = "5. Possível encerramento ainda pendente de confirmação"
            grau_confianca = "MÉDIO"
            fundamentacao = "Decisão favorável identificada, pendente de trânsito em julgado."
            pendencias = "Aguardar certidão de trânsito em julgado."

    elif tem_extincao_sem_merito or tem_desistencia_abandono:
        tipo_decisao = "Extinção sem Resolução do Mérito"
        classificacao = "4. Encerramento processual sem análise do mérito"

        if transito_em_julgado or arquivado_definitivo or extincao_execucao:
            possivel_encerramento = "SIM"
            grau_confianca = "ALTO"
            fundamentacao = "Processo extinto sem resolução do mérito e arquivado/baixado."
            pendencias = "Conferir quitação de custas finais."
        else:
            possivel_encerramento = "PENDENTE DE CONFIRMAÇÃO"
            grau_confianca = "MÉDIO"
            fundamentacao = "Processo extinto sem resolução do mérito, aguardando arquivamento."
            pendencias = "Verificar certificação do trânsito."

    elif acordo_homologado or extincao_execucao:
        tipo_decisao = "Homologação de Acordo / Extinção da Execução"
        classificacao = "5. Possível encerramento ainda pendente de confirmação"

        if arquivado_definitivo or transito_em_julgado:
            possivel_encerramento = "SIM"
            classificacao = ("1. Decisão favorável à COELBA" if acordo_homologado
                             else "4. Encerramento processual sem análise do mérito")
            grau_confianca = "ALTO"
            fundamentacao = "Acordo ou obrigação satisfeita com arquivamento definitivo."
            pendencias = "Nenhuma pendência crítica."
        else:
            possivel_encerramento = "PENDENTE DE CONFIRMAÇÃO"
            grau_confianca = "MÉDIO"
            fundamentacao = "Acordo ou extinção de execução registrada, pendente de arquivamento."
            pendencias = "Confirmar quitação total no processo."

    elif tem_acordao_reformado_contra_coelba:
        tipo_decisao = "Acórdão Reformado (Desfavorável)"
        classificacao = "3. Decisão desfavorável"
        possivel_encerramento = "NÃO"
        grau_confianca = "ALTO"
        fundamentacao = "Decisão de 1º grau reformada desfavoravelmente à COELBA."
        pendencias = "Avaliar cabimento de novos recursos."

    else:
        if not (transito_em_julgado or arquivado_definitivo):
            classificacao = "6. Processo que continua ativo ou possui providências pendentes"
            possivel_encerramento = "NÃO"
            fundamentacao = "Processo em trâmite regular sem elementos de encerramento imediato."

    fase = identificar_fase(dados_processo, movimentos_ordenados, arquivado_definitivo, transito_em_julgado)
    dias_parado = (datetime.now() - dt_ultimo).days if dt_ultimo else None
    ultimo_nome = ultimo_mov.get("nome", "") if ultimo_mov else ""
    compl_ultimo = texto_complementos(ultimo_mov) if ultimo_mov else ""
    desc_ultimo_completa = f"{desc_ultimo_mov} ({compl_ultimo})" if compl_ultimo else desc_ultimo_mov

    return {
        "grau": dados_processo.get("grau", "N/A"),
        "classe": (dados_processo.get("classe") or {}).get("nome", "N/A"),
        "fase": fase,
        "ultimo_documento": extrair_ultimo_documento(movimentos_ordenados),
        "dias_sem_movimentacao": dias_parado if dias_parado is not None else "N/A",
        "sugestao_impulsionamento": sugerir_impulsionamento(fase, dias_parado, ultimo_nome),
        "tribunal": dados_processo.get("tribunal", "N/A"),
        "vara_turma_camara": nome_vara_turma,
        "data_ultimo_andamento": data_ultimo_mov,
        "desc_ultimo_andamento": desc_ultimo_completa,
        "tem_sentenca": "SIM" if tem_sentenca else "NÃO",
        "tem_acordao": "SIM" if tem_acordao else "NÃO",
        "tipo_decisao": tipo_decisao,
        "classificacao_coelba": classificacao,
        "possivel_encerramento": possivel_encerramento,
        "transito_em_julgado": "SIM" if transito_em_julgado else "NÃO",
        "arquivamento_definitivo": "SIM" if arquivado_definitivo else "NÃO",
        "custas_pagas": "SIM" if custas_pagas_detectadas else "NÃO / NÃO IDENTIFICADO",
        "fundamentacao": fundamentacao,
        "grau_confianca": grau_confianca,
        "pendencias_conferencia": pendencias,
        "erro_limitacao": "Nenhum",
    }


# ==============================================================================
# LEITURA DA PLANILHA
# ==============================================================================
def carregar_processos_planilha(caminho_arquivo):
    caminho_limpo = caminho_arquivo.strip().strip('\'"').strip()
    if not os.path.exists(caminho_limpo):
        print(f"❌ Arquivo não encontrado: {caminho_limpo}")
        return []

    try:
        if caminho_limpo.lower().endswith((".csv", ".txt")):
            df = pd.read_csv(caminho_limpo, dtype=str, sep=None, engine="python")
        else:
            df = pd.read_excel(caminho_limpo, dtype=str)
    except Exception as e:
        print(f"❌ Não foi possível ler o arquivo: {e}")
        return []

    if df.empty:
        return []

    coluna_alvo = None
    for col in df.columns:
        if any(kw in str(col).lower() for kw in ["processo", "numero", "número", "cnj", "num_proc"]):
            coluna_alvo = col
            break
    if coluna_alvo is None:
        coluna_alvo = df.columns[0]

    print(f"📖 Lendo coluna '{coluna_alvo}' da planilha...")
    processos_brutos = df[coluna_alvo].dropna().tolist()

    # dict.fromkeys remove duplicados mantendo a ordem
    processos_validos = list(dict.fromkeys(
        p for p in (sanitizar_numero_cnj(x) for x in processos_brutos) if p
    ))
    return processos_validos


# ==============================================================================
# CONSULTAS AO DATAJUD
# ==============================================================================
def resultado_erro(p_num, tribunal, erro):
    return {
        "numeroProcesso": p_num,
        "tribunal": tribunal,
        "classificacao_coelba": "7. Situação inconclusiva por falta de informações",
        "erro_limitacao": erro,
    }


def executar_consultas(session, lista_processos):
    resultados = []
    total = len(lista_processos)
    erros_consecutivos = 0

    print(f"\n🚀 Iniciando processamento de {total} processo(s)...")

    for idx, p_num in enumerate(lista_processos, 1):
        endpoint = identificar_endpoint_tribunal(p_num)

        if not endpoint:
            resultados.append(resultado_erro(p_num, "DESCONHECIDO", "Tribunal Invalido ou Nao Mapeado"))
            print(f" Progress: [{idx}/{total}] Processo {p_num} processado.", end="\r")
            continue

        tribunal_sigla = endpoint.replace("api_publica_", "").upper()
        url = f"{BASE_URL}/{endpoint}/_search"
        payload = {"size": 1, "query": {"terms": {"numeroProcesso": [p_num]}}}

        resp, erro = requisitar(session, url, payload)

        if erro is None:
            erros_consecutivos = 0
            hits = resp.json().get("hits", {}).get("hits", [])
            if hits:
                dados = hits[0]["_source"]
                dados["tribunal"] = tribunal_sigla
                res = analisar_contexto_processual(dados)
                res["numeroProcesso"] = p_num
                resultados.append(res)
            else:
                resultados.append({
                    "numeroProcesso": p_num,
                    "tribunal": tribunal_sigla,
                    "vara_turma_camara": "N/A",
                    "data_ultimo_andamento": "N/A",
                    "desc_ultimo_andamento": "Não localizado na base pública",
                    "tem_sentenca": "NÃO",
                    "tem_acordao": "NÃO",
                    "tipo_decisao": "Não encontrado",
                    "classificacao_coelba": "7. Situação inconclusiva por falta de informações",
                    "possivel_encerramento": "NÃO",
                    "transito_em_julgado": "NÃO",
                    "arquivamento_definitivo": "NÃO",
                    "custas_pagas": "NÃO",
                    "fundamentacao": "Sem retorno de dados no endpoint.",
                    "grau_confianca": "BAIXO",
                    "pendencias_conferencia": "Conferir segredo de justiça ou tribunal.",
                    "erro_limitacao": "Processo Não Localizado",
                })
        else:
            # Chave expirou no meio da execução: para tudo e preserva o que já foi feito
            if resp is not None and resp.status_code in (401, 403):
                print("\n❌ Chave recusada durante a execução. Salvando o que já foi processado...")
                notificar_erro_windows("Chave DataJud recusada",
                                       "A chave de API foi recusada durante a execução.\n"
                                       "Atualize a chave e rode novamente.")
                resultados.append(resultado_erro(p_num, tribunal_sigla, erro))
                break

            erros_consecutivos += 1
            resultados.append(resultado_erro(p_num, tribunal_sigla, erro))

            if erros_consecutivos >= 5:
                msg_alerta = (f"Atenção: {erros_consecutivos} consultas consecutivas falharam.\n"
                              f"Verifique a conexão.")
                print(f"\n⚠️ {msg_alerta}")
                notificar_erro_windows("Alerta de Erro de API", msg_alerta)
                erros_consecutivos = 0

        print(f" Progress: [{idx}/{total}] Processo {p_num} processado.", end="\r")
        time.sleep(0.1)

    print(f"\n✅ Consulta finalizada: {len(resultados)} registro(s) processados.")
    return resultados


# ==============================================================================
# EXPORTAÇÃO PARA DOWNLOADS
# ==============================================================================
def exportar_relatorio_excel_downloads(resultados):
    df = pd.DataFrame(resultados)
    if "numeroProcesso" in df.columns:
        df["numeroProcesso"] = df["numeroProcesso"].map(formatar_numero_cnj)

    colunas_ordem = [
        "numeroProcesso", "tribunal", "grau", "classe", "vara_turma_camara", "fase",
        "data_ultimo_andamento", "dias_sem_movimentacao", "desc_ultimo_andamento",
        "ultimo_documento", "sugestao_impulsionamento",
        "tem_sentenca", "tem_acordao", "tipo_decisao",
        "classificacao_coelba", "possivel_encerramento", "transito_em_julgado",
        "arquivamento_definitivo", "custas_pagas", "fundamentacao",
        "grau_confianca", "pendencias_conferencia", "erro_limitacao",
    ]

    for col in colunas_ordem:
        if col not in df.columns:
            df[col] = "N/A"
    df = df[colunas_ordem].fillna("N/A")

    caminho_downloads = Path.home() / "Downloads"
    if not caminho_downloads.exists():
        caminho_downloads = Path.cwd()

    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    caminho_final = caminho_downloads / f"Analise_Encerramentos_COELBA_{timestamp}.xlsx"

    with pd.ExcelWriter(caminho_final, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Análise Encerramento")
        ws = writer.sheets["Análise Encerramento"]

        header_fill = PatternFill(start_color="002060", end_color="002060", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

        for col_num in range(1, len(df.columns) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.auto_filter.ref = ws.dimensions
        ws.freeze_panes = "A2"

        for col in ws.columns:
            max_len = max(len(str(c.value or '')) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 3, 12), 50)

        # Data real no Excel (dá pra ordenar/filtrar) + quebra de linha nos textos longos
        idx_data = list(df.columns).index("data_ultimo_andamento") + 1
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            row[idx_data - 1].number_format = "DD/MM/YYYY"

    print("\n" + "=" * 80)
    print("📊 RELATÓRIO PROCESSUAL GERADO COM SUCESSO!")
    print(f"📁 Salvo em: {caminho_final.resolve()}")
    print("=" * 80)


# ==============================================================================
# EXECUÇÃO INTERATIVA
# ==============================================================================
if __name__ == "__main__":
    print("======================================================================")
    print(" BOT DE ANÁLISE DE ENCERRAMENTO PROCESSUAL – COELBA (v2.2)")
    print("======================================================================")

    with requests.Session() as sessao:
        sessao.headers.update(HEADERS)

        if testar_conexao_api(sessao):
            caminho_excel = input("👉 Arraste ou digite o caminho do arquivo Excel de entrada (.xlsx): ")
            processos_para_consultar = carregar_processos_planilha(caminho_excel)

            if processos_para_consultar:
                resultados = executar_consultas(sessao, processos_para_consultar)
                if resultados:
                    exportar_relatorio_excel_downloads(resultados)
            else:
                print("⚠️ Nenhum processo válido foi encontrado para consultar.")
        else:
            print("\n❌ Execução interrompida devido à falha de comunicação com a API do DataJud.")
            sys.exit(1)
