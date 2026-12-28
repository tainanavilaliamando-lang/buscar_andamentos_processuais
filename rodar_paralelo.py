"""
rodar_paralelo.py  -  EXECUÇÃO RÁPIDA DO BOT COELBA/DATAJUD (sem e-mail)

Usa o seu código que já funciona (o arquivo com a v2.2 do bot, na MESMA pasta)
sem alterá-lo, e acrescenta:
  - consulta em paralelo (bem mais rápido)
  - painel no console: barra de %, quantos deram certo / parcial / não localizado / erro
  - salvamento contínuo: cada resultado é gravado na hora (checkpoint). Se travar ou
    você parar, é só rodar de novo (no mesmo dia) que ele continua de onde parou
  - planilha parcial (CSV) atualizada de tempos em tempos, abrível a qualquer momento
  - segunda passada automática nos erros temporários
  - se for interrompido (Stop/Ctrl+C) ou der erro, gera o Excel com o que já tem
  - impede o Windows de suspender enquanto roda

COMO USAR: rode ESTE arquivo no PyCharm.
"""
import os
import re
import sys
import json
import time
import ctypes
import threading
import traceback
import importlib
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, date
from pathlib import Path

import pandas as pd
import requests

PASTA_SCRIPT = Path(__file__).resolve().parent
sys.path.insert(0, str(PASTA_SCRIPT))

# ==============================================================================
# CONFIGURAÇÕES (pode ajustar)
# ==============================================================================
NUM_WORKERS = 8                  # consultas simultâneas. Se aparecer muito erro/429, baixe p/ 4
TIMEOUT_1A_PASSADA = 30.0        # segundos por tentativa na 1ª passada (rápida)
TENTATIVAS_1A_PASSADA = 2        # os que falharem são retentados na 2ª passada
TIMEOUT_2A_PASSADA = 60.0        # 2ª passada (só os erros): mais paciente
TENTATIVAS_2A_PASSADA = 3
MARCO_PERCENTUAL = 5             # imprime uma linha fixa de resumo a cada X%
SNAPSHOT_A_CADA = 100            # atualiza a planilha parcial (CSV) a cada X resultados
LIMITE_TESTE = None              # ex.: 30 para testar só os 30 primeiros processos
ERROS_SEGUIDOS_PARA_PAUSAR = 10  # disjuntor: muitos erros seguidos -> pausa
PAUSA_DISJUNTOR_SEG = 45

PASTA_PROGRESSO = PASTA_SCRIPT / "progresso_datajud"
PASTA_PROGRESSO.mkdir(exist_ok=True)
ARQ_CHECKPOINT = PASTA_PROGRESSO / "checkpoint.jsonl"
ARQ_PARCIAL = PASTA_PROGRESSO / "parcial_atual.csv"
ARQ_LOG = PASTA_PROGRESSO / "execucao.log"
ARQ_ERROS_ANALISE = PASTA_PROGRESSO / "erros_analise.log"

# ==============================================================================
# LOCALIZA E IMPORTA O CÓDIGO BASE (sem modificar)
# ==============================================================================
FUNCOES_NECESSARIAS = [
    "HEADERS", "BASE_URL", "testar_conexao_api", "carregar_processos_planilha",
    "identificar_endpoint_tribunal", "analisar_contexto_processual", "requisitar",
    "resultado_erro", "exportar_relatorio_excel_downloads",
]
ASSINATURAS = ["def requisitar(", "def analisar_contexto_processual(",
               "def exportar_relatorio_excel_downloads(", "def carregar_processos_planilha("]


def importar_base():
    """Acha sozinho, na pasta, o arquivo do bot (qualquer nome) que tem as funções necessárias."""
    meu_nome = Path(__file__).name
    candidatos = []
    # Só vale arquivo que NÃO seja este e que realmente contenha as funções do bot
    # (evita importar a si mesmo se este arquivo foi salvo com o nome do código base)
    for arq in sorted(PASTA_SCRIPT.glob("*.py")):
        if arq.name == meu_nome:
            continue
        try:
            texto = arq.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            continue
        if all(a in texto for a in ASSINATURAS):
            candidatos.append(arq.stem)
    # nomes conhecidos primeiro
    candidatos.sort(key=lambda n: (n not in ("BOOTPROCESSOS", "bot_coelba_datajud"), n))

    desatualizados = []
    for nome in candidatos:
        try:
            modulo = importlib.import_module(nome)
        except Exception as e:
            print(f"⚠️ Não consegui importar '{nome}.py': {type(e).__name__}: {e}")
            continue
        faltando = [f for f in FUNCOES_NECESSARIAS if not hasattr(modulo, f)]
        if faltando:
            desatualizados.append((nome, faltando))
            continue
        print(f"🧩 Usando o código base: {nome}.py")
        return modulo

    if desatualizados:
        for nome, faltando in desatualizados:
            print(f"❌ '{nome}.py' está desatualizado, faltam: {', '.join(faltando)}")
        print("   Use a versão mais recente (v2.2) do bot nesta mesma pasta.")
    else:
        print("❌ Não achei, nesta pasta, o arquivo do bot (o que tem 'def requisitar' e "
              "'def analisar_contexto_processual').")
        print(f"   Pasta: {PASTA_SCRIPT}")
        print(f"   Este arquivo ({meu_nome}) é só o EXECUTOR; o código base precisa estar em OUTRO arquivo")
        print("   na mesma pasta (ex.: bot_coelba_datajud.py). Não salve os dois com o mesmo nome.")
    sys.exit(1)


base = importar_base()

# ==============================================================================
# ESTADO GLOBAL
# ==============================================================================
LOCK = threading.Lock()
LOCK_ARQ = threading.Lock()
RESULTADOS = {}   # processo -> dict do resultado
STATUS = {}       # processo -> status
ABORTAR = threading.Event()
STATUS_FINAIS = {"COMPLETO", "PARCIAL", "NAO_LOCALIZADO", "INVALIDO", "ERRO_ANALISE"}
_pausa_ate = 0.0
_erros_seguidos = 0
_local = threading.local()

ROTULOS = {
    "COMPLETO": "✅ Deram certo (completos)",
    "PARCIAL": "🟡 Parciais (achados, sem movimentos)",
    "NAO_LOCALIZADO": "🔎 Não localizados",
    "INVALIDO": "⚠️ Número/tribunal inválido",
    "ERRO_TEMPORARIO": "❌ Erros de conexão/API",
    "ERRO_CHAVE": "🔑 Chave recusada",
    "ERRO_ANALISE": "🐞 Erro ao analisar",
    "PENDENTE": "⏳ Pendentes",
}


class ExecucaoAbortada(Exception):
    pass


# ==============================================================================
# LOG / FORMATAÇÃO
# ==============================================================================
def log(msg):
    linha = f"[{datetime.now():%d/%m %H:%M:%S}] {msg}"
    print("\r" + " " * 140 + "\r" + linha)
    try:
        with LOCK_ARQ:
            with open(ARQ_LOG, "a", encoding="utf-8") as f:
                f.write(linha + "\n")
    except Exception:
        pass


def fmt_dur(seg):
    seg = int(max(seg, 0))
    h, resto = divmod(seg, 3600)
    m, s = divmod(resto, 60)
    return f"{h}h{m:02d}min" if h else f"{m}min{s:02d}s"


def barra(pct, largura=20):
    cheio = int(largura * pct / 100)
    return "█" * cheio + "░" * (largura - cheio)


# ==============================================================================
# WINDOWS: NÃO SUSPENDER
# ==============================================================================
def manter_acordado(ativar=True):
    if os.name != "nt":
        return
    try:
        ES_CONTINUOUS, ES_SYSTEM_REQUIRED = 0x80000000, 0x00000001
        ctypes.windll.kernel32.SetThreadExecutionState(
            ES_CONTINUOUS | ES_SYSTEM_REQUIRED if ativar else ES_CONTINUOUS
        )
    except Exception:
        pass


# ==============================================================================
# STATUS + CHECKPOINT
# ==============================================================================
def classificar_status(res):
    erro = str(res.get("erro_limitacao", ""))
    if erro == "Nenhum":
        return "PARCIAL" if res.get("data_ultimo_andamento") in ("N/A", None) else "COMPLETO"
    if erro == "Processo Não Localizado":
        return "NAO_LOCALIZADO"
    if erro.startswith("Tribunal Invalido"):
        return "INVALIDO"
    if erro.startswith("Erro de analise"):
        return "ERRO_ANALISE"
    if "HTTP 401" in erro or "HTTP 403" in erro:
        return "ERRO_CHAVE"
    return "ERRO_TEMPORARIO"


def _restaurar_datas(res):
    v = res.get("data_ultimo_andamento")
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
        try:
            res["data_ultimo_andamento"] = date.fromisoformat(v)
        except ValueError:
            pass
    return res


def preparar_checkpoint():
    """Checkpoint de outro dia é arquivado (dados velhos); do mesmo dia é retomado."""
    if ARQ_CHECKPOINT.exists():
        mod = datetime.fromtimestamp(ARQ_CHECKPOINT.stat().st_mtime).date()
        if mod != date.today():
            ARQ_CHECKPOINT.replace(PASTA_PROGRESSO / f"checkpoint_{mod}.jsonl.bak")


def carregar_checkpoint():
    carregados = 0
    if not ARQ_CHECKPOINT.exists():
        return 0
    with open(ARQ_CHECKPOINT, "r", encoding="utf-8") as f:
        for linha in f:
            try:
                item = json.loads(linha)
                p, st, res = item["p"], item["status"], item["res"]
            except Exception:
                continue   # linha cortada por queda de energia, ignora
            RESULTADOS[p] = _restaurar_datas(res)
            STATUS[p] = st
            carregados += 1
    return carregados


def registrar(p, res, st):
    with LOCK:
        RESULTADOS[p] = res
        STATUS[p] = st
    linha = json.dumps({"p": p, "status": st, "res": res}, ensure_ascii=False, default=str)
    with LOCK_ARQ:
        with open(ARQ_CHECKPOINT, "a", encoding="utf-8") as f:
            f.write(linha + "\n")


def com_numero_formatado(lista):
    """Cópia da lista com o número do processo no padrão CNJ (só para saída; não mexe no checkpoint)."""
    fmt = getattr(base, "formatar_numero_cnj", None)
    if fmt is None:
        return lista
    return [{**r, "numeroProcesso": fmt(r.get("numeroProcesso", ""))} for r in lista]


def salvar_parcial(ordem):
    """Planilha parcial (CSV) atualizada de tempos em tempos. Pode abrir no Excel a qualquer hora."""
    try:
        lista = [RESULTADOS[p] for p in ordem if p in RESULTADOS]
        if not lista:
            return
        tmp = ARQ_PARCIAL.with_suffix(".tmp")
        pd.DataFrame(com_numero_formatado(lista)).to_csv(tmp, index=False, encoding="utf-8-sig")
        tmp.replace(ARQ_PARCIAL)
    except Exception:
        pass   # se o CSV estiver aberto no Excel, tenta de novo na próxima


# ==============================================================================
# CONSULTA DE UM PROCESSO (mesma lógica do código original)
# ==============================================================================
def sessao_da_thread():
    s = getattr(_local, "s", None)
    if s is None:
        s = requests.Session()
        s.headers.update(base.HEADERS)
        adaptador = requests.adapters.HTTPAdapter(pool_connections=4, pool_maxsize=4)
        s.mount("https://", adaptador)
        _local.s = s
    return s


def consultar_um(p_num, session, tentativas, timeout):
    endpoint = base.identificar_endpoint_tribunal(p_num)
    if not endpoint:
        return base.resultado_erro(p_num, "DESCONHECIDO", "Tribunal Invalido ou Nao Mapeado")

    sigla = endpoint.replace("api_publica_", "").upper()
    url = f"{base.BASE_URL}/{endpoint}/_search"
    payload = {"size": 1, "query": {"terms": {"numeroProcesso": [p_num]}}}

    resp, erro = base.requisitar(session, url, payload, tentativas=tentativas, timeout=timeout)
    if erro is not None:
        return base.resultado_erro(p_num, sigla, erro)

    try:
        hits = resp.json().get("hits", {}).get("hits", [])
    except ValueError:
        return base.resultado_erro(p_num, sigla, "Resposta invalida do CNJ (JSON)")

    if not hits:
        return {
            "numeroProcesso": p_num, "tribunal": sigla, "vara_turma_camara": "N/A",
            "data_ultimo_andamento": "N/A", "desc_ultimo_andamento": "Não localizado na base pública",
            "tem_sentenca": "NÃO", "tem_acordao": "NÃO", "tipo_decisao": "Não encontrado",
            "classificacao_coelba": "7. Situação inconclusiva por falta de informações",
            "possivel_encerramento": "NÃO", "transito_em_julgado": "NÃO",
            "arquivamento_definitivo": "NÃO", "custas_pagas": "NÃO",
            "fundamentacao": "Sem retorno de dados no endpoint.", "grau_confianca": "BAIXO",
            "pendencias_conferencia": "Conferir segredo de justiça ou tribunal.",
            "erro_limitacao": "Processo Não Localizado",
        }

    try:
        dados = hits[0]["_source"]
        dados["tribunal"] = sigla
        res = base.analisar_contexto_processual(dados)
        res["numeroProcesso"] = p_num
        return res
    except Exception as e:
        with LOCK_ARQ:
            with open(ARQ_ERROS_ANALISE, "a", encoding="utf-8") as f:
                f.write(f"--- {p_num} ---\n{traceback.format_exc()}\n")
        return base.resultado_erro(p_num, sigla, f"Erro de analise: {type(e).__name__}: {e}")


# ==============================================================================
# DISJUNTOR (pausa automática se a API começar a falhar em sequência)
# ==============================================================================
def aguardar_freio():
    while not ABORTAR.is_set():
        restante = _pausa_ate - time.time()
        if restante <= 0:
            return
        time.sleep(min(restante, 2))


def atualizar_freio(status):
    global _pausa_ate, _erros_seguidos
    pausar = False
    with LOCK:
        if status == "ERRO_TEMPORARIO":
            _erros_seguidos += 1
            if _erros_seguidos >= ERROS_SEGUIDOS_PARA_PAUSAR and time.time() > _pausa_ate:
                _pausa_ate = time.time() + PAUSA_DISJUNTOR_SEG
                _erros_seguidos = 0
                pausar = True
        else:
            _erros_seguidos = 0
    if pausar:
        log(f"⏸️ Muitos erros seguidos: pausando {PAUSA_DISJUNTOR_SEG}s para a API se recuperar "
            f"(se isso se repetir, baixe NUM_WORKERS).")


def tarefa(p_num, tentativas, timeout):
    if ABORTAR.is_set():
        return p_num, None
    aguardar_freio()
    if ABORTAR.is_set():
        return p_num, None
    res = consultar_um(p_num, sessao_da_thread(), tentativas, timeout)
    st = classificar_status(res)
    atualizar_freio(st)
    if st == "ERRO_CHAVE":
        ABORTAR.set()
    return p_num, res


# ==============================================================================
# PAINEL NO CONSOLE
# ==============================================================================
def contagens(ordem):
    return Counter(STATUS.get(p, "PENDENTE") for p in ordem)


def texto_contagens(ordem):
    cont = contagens(ordem)
    linhas = [f"   {ROTULOS[k]}: {cont[k]}" for k in ROTULOS if cont.get(k)]
    return "\n".join(linhas) if linhas else "   (nada processado ainda)"


def numeros_painel(ordem):
    cont = contagens(ordem)
    certo = cont.get("COMPLETO", 0)
    parcial = cont.get("PARCIAL", 0)
    nloc = cont.get("NAO_LOCALIZADO", 0) + cont.get("INVALIDO", 0)
    erros = cont.get("ERRO_TEMPORARIO", 0) + cont.get("ERRO_ANALISE", 0) + cont.get("ERRO_CHAVE", 0)
    return certo, parcial, nloc, erros


def linha_painel(ordem, t_ini, feitos_sessao, restantes):
    total = len(ordem)
    feitos_total = sum(1 for p in ordem if p in STATUS)
    pct = feitos_total * 100 / total
    certo, parcial, nloc, erros = numeros_painel(ordem)
    decorrido = time.time() - t_ini
    vel = feitos_sessao / decorrido * 60 if decorrido > 0 else 0
    eta = fmt_dur(restantes / (vel / 60)) if vel > 0 else "..."
    print(f"\r[{barra(pct)}] {pct:5.1f}% {feitos_total}/{total} | ✅{certo} 🟡{parcial} 🔎{nloc} ❌{erros} "
          f"| {vel:.0f}/min | resta ~{eta}   ", end="", flush=True)


def linha_marco(ordem, t_ini, feitos_sessao, restantes):
    total = len(ordem)
    feitos_total = sum(1 for p in ordem if p in STATUS)
    certo, parcial, nloc, erros = numeros_painel(ordem)
    decorrido = time.time() - t_ini
    vel = feitos_sessao / decorrido * 60 if decorrido > 0 else 0
    eta = fmt_dur(restantes / (vel / 60)) if vel > 0 else "..."
    log(f"📊 {feitos_total * 100 / total:.0f}% ({feitos_total}/{total}) | ✅ {certo} certos | "
        f"🟡 {parcial} parciais | 🔎 {nloc} não localizados | ❌ {erros} erros | "
        f"{vel:.0f}/min | decorrido {fmt_dur(decorrido)} | resta ~{eta}")


# ==============================================================================
# PASSADA DE PROCESSAMENTO
# ==============================================================================
def processar_passada(lista, ordem, workers, tentativas, timeout, marcos=True):
    if not lista:
        return
    total = len(ordem)
    conj_lista = set(lista)
    ja_feitos = sum(1 for p in ordem if p in STATUS and p not in conj_lista)
    t_ini = time.time()
    ultimo_print = 0.0
    feitos = 0
    proximo_marco = (int(ja_feitos * 100 / total) // MARCO_PERCENTUAL + 1) * MARCO_PERCENTUAL

    with ThreadPoolExecutor(max_workers=workers) as ex:
        futuros = [ex.submit(tarefa, p, tentativas, timeout) for p in lista]
        for fut in as_completed(futuros):
            try:
                p, res = fut.result()
            except Exception as e:
                log(f"⚠️ Falha inesperada numa consulta: {type(e).__name__}: {e}")
                continue
            if res is None:
                continue
            registrar(p, res, classificar_status(res))
            feitos += 1

            if feitos % SNAPSHOT_A_CADA == 0:
                salvar_parcial(ordem)

            agora = time.time()
            if agora - ultimo_print >= 1 or feitos == len(lista):
                linha_painel(ordem, t_ini, feitos, len(lista) - feitos)
                ultimo_print = agora

            if marcos:
                pct = (ja_feitos + feitos) * 100 / total
                if pct >= proximo_marco:
                    linha_marco(ordem, t_ini, feitos, len(lista) - feitos)
                    while proximo_marco <= pct:
                        proximo_marco += MARCO_PERCENTUAL
    print()
    salvar_parcial(ordem)
    if ABORTAR.is_set():
        raise ExecucaoAbortada("A chave do DataJud foi recusada durante a execução (401/403). "
                               "Pegue a chave nova em datajud-wiki.cnj.jus.br/api-publica/acesso")


# ==============================================================================
# RELATÓRIO FINAL
# ==============================================================================
def resumo_final(ordem, lista):
    linhas = [texto_contagens(ordem), ""]
    cls = Counter(str(r.get("classificacao_coelba", "N/A")) for r in lista)
    linhas.append("Classificação:")
    linhas += [f"   {k}: {v}" for k, v in sorted(cls.items())]
    fases = Counter(str(r.get("fase", "N/A")) for r in lista if r.get("fase"))
    if fases:
        linhas += ["", "Fases (principais):"]
        linhas += [f"   {k}: {v}" for k, v in fases.most_common(8)]
    imp = sum(1 for r in lista
              if str(r.get("sugestao_impulsionamento", "")).strip()
              and not str(r["sugestao_impulsionamento"]).startswith(("Movimentado há", "Sem impulsionamento")))
    linhas += ["", f"🚀 Candidatos a impulsionamento: {imp}"]

    avisos = []
    total = max(len(ordem), 1)
    if cls.get("7. Situação inconclusiva por falta de informações", 0) / total > 0.5:
        avisos.append("Mais da metade ficou 'inconclusiva': vale conferir se há erros de API ou processos sem movimentos.")
    cont = contagens(ordem)
    erros = cont.get("ERRO_TEMPORARIO", 0) + cont.get("ERRO_ANALISE", 0) + cont.get("PENDENTE", 0)
    if erros / total > 0.1:
        avisos.append(f"{erros} processos com erro/pendentes (>10%): rode de novo hoje mesmo para tentar só eles.")
    if avisos:
        linhas += ["", "⚠️ ATENÇÃO:"] + [f"   - {a}" for a in avisos]
    return "\n".join(linhas)


def finalizar(ordem, t_inicio, motivo=None):
    if not ordem:
        return
    lista = [RESULTADOS[p] if p in RESULTADOS
             else base.resultado_erro(p, "N/A", "Pendente - execucao interrompida") for p in ordem]

    carimbo = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    csv_backup = PASTA_PROGRESSO / f"backup_resultados_{carimbo}.csv"
    try:
        pd.DataFrame(com_numero_formatado(lista)).to_csv(csv_backup, index=False, encoding="utf-8-sig")
    except Exception as e:
        log(f"⚠️ Não consegui gerar o CSV de backup: {e}")

    try:
        base.exportar_relatorio_excel_downloads(lista)
    except Exception as e:
        log(f"⚠️ Falha ao gerar o Excel: {type(e).__name__}: {e}")
        print(f"   Os dados estão salvos em: {csv_backup}")

    print("\n" + "=" * 80)
    print("⛔ EXECUÇÃO INTERROMPIDA - RELATÓRIO PARCIAL" if motivo else "🏁 EXECUÇÃO CONCLUÍDA")
    if motivo:
        print(f"Motivo: {motivo}")
    print("=" * 80)
    print(resumo_final(ordem, lista))
    print(f"\n⏱ Tempo total: {fmt_dur(time.time() - t_inicio)}")
    print(f"💾 Backup bruto: {csv_backup}")
    print(f"💾 Checkpoint:   {ARQ_CHECKPOINT}")
    print("=" * 80)


# ==============================================================================
# PRINCIPAL
# ==============================================================================
def main():
    print("=" * 70)
    print(" EXECUÇÃO RÁPIDA: COELBA / DATAJUD  (paralelo + painel + checkpoint)")
    print("=" * 70)

    with requests.Session() as s_teste:
        s_teste.headers.update(base.HEADERS)
        if not base.testar_conexao_api(s_teste):
            print("\n❌ Execução interrompida: falha na API do DataJud.")
            sys.exit(1)

    caminho = input("👉 Arraste ou digite o caminho do arquivo Excel de entrada (.xlsx): ")
    processos = base.carregar_processos_planilha(caminho)
    if not processos:
        print("⚠️ Nenhum processo válido foi encontrado.")
        sys.exit(1)
    if LIMITE_TESTE:
        processos = processos[:LIMITE_TESTE]
        print(f"🧪 MODO TESTE: só {len(processos)} processos.")

    ordem = list(processos)
    preparar_checkpoint()
    carregar_checkpoint()
    pendentes = [p for p in ordem if STATUS.get(p) not in STATUS_FINAIS]
    ja_ok = len(ordem) - len(pendentes)
    if ja_ok:
        log(f"♻️ Retomando: {ja_ok} processos já estavam salvos; faltam {len(pendentes)}.")

    t_inicio = time.time()
    manter_acordado(True)
    log(f"🚀 Iniciando {len(pendentes)} consultas com {NUM_WORKERS} em paralelo "
        f"(total na lista: {len(ordem)}). Tudo é salvo em: {PASTA_PROGRESSO}")

    try:
        processar_passada(pendentes, ordem, NUM_WORKERS, TENTATIVAS_1A_PASSADA, TIMEOUT_1A_PASSADA)

        # 2ª passada automática: só os erros temporários, com menos pressão na API
        erros_temp = [p for p in ordem if STATUS.get(p) == "ERRO_TEMPORARIO"]
        if erros_temp:
            log(f"🔁 Reprocessando {len(erros_temp)} erros temporários (aguardando 10s)...")
            time.sleep(10)
            processar_passada(erros_temp, ordem, max(1, NUM_WORKERS // 2),
                              TENTATIVAS_2A_PASSADA, TIMEOUT_2A_PASSADA, marcos=False)

        finalizar(ordem, t_inicio)
    except ExecucaoAbortada as e:
        log(f"⛔ {e}")
        finalizar(ordem, t_inicio, motivo=str(e))
    except KeyboardInterrupt:
        ABORTAR.set()
        log("⛔ Interrompido manualmente.")
        finalizar(ordem, t_inicio, motivo="Interrompido manualmente (Stop/Ctrl+C).")
    except Exception:
        ABORTAR.set()
        tb = traceback.format_exc()
        log(tb)
        finalizar(ordem, t_inicio, motivo="Erro inesperado:\n" + tb)
    finally:
        manter_acordado(False)


if __name__ == "__main__":
    main()
