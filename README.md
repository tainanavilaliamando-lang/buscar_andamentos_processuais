# Bot de Análise de Encerramento Processual – DataJud / CNJ

Ferramenta em Python para consulta automatizada de processos judiciais na **API Pública do DataJud (CNJ)**, com motor de análise contextual para identificar possíveis encerramentos, classificar resultados, mapear a fase atual e sugerir ações de impulsionamento.

O projeto é dividido em dois scripts complementares:
* **`bot_coelba_datajud.py`** (v2.2): núcleo de integração com o DataJud, higienização/mapeamento de tribunais, motor de análise processual e exportação de relatório Excel formatado.
* **`rodar_paralelo.py`**: executor rápido que importa automaticamente o código base (sem alterá-lo) para rodar consultas em paralelo com painel em tempo real, checkpoint contínuo e retentativa automática.

---

## Principais Funcionalidades

### Consulta e Mapeamento (`bot_coelba_datajud.py`)
* **Leitura flexível de entrada:** aceita planilhas `.xlsx`, `.csv` ou `.txt`, identificando automaticamente a coluna de números de processo (ex.: `processo`, `numero`, `cnj`, `num_proc`) e removendo duplicados.
* **Sanitização e roteamento automático:** limpa e padroniza números no formato CNJ (20 dígitos) e identifica o endpoint correto para os 27 Tribunais de Justiça (TJs), TRTs e TRFs.
* **Diagnóstico e resiliência:** valida a conexão antes de iniciar, faz *retry* automático em erros temporários (timeout, `429` e `5xx`) e permite informar uma nova chave em caso de erro `401`/`403`.
* **Motor de análise contextual:** varre os movimentos ordenados cronologicamente para detectar[cite: 2]:
  * Sentenças e acórdãos (diferenciando decisões favoráveis, desfavoráveis, desprovidas e reformadas)[cite: 2];
  * Improcedência, ilegitimidade passiva, extinção sem resolução de mérito, desistência/abandono e perda de objeto[cite: 2];
  * Acordo homologado, extinção da execução/cumprimento de sentença e pagamento/quitação de custas[cite: 2];
  * Trânsito em julgado e arquivamento/baixa definitiva[cite: 2].
* **Fase e impulsionamento:** identifica a fase atual (Conhecimento, Pós-sentença, Recursal, Cumprimento/Execução, Trânsito ou Encerrado), extrai o último registro de documento, calcula dias sem movimentação e gera sugestões de impulsionamento[cite: 2].
* **Relatório Excel formatado:** gera o arquivo `Analise_Encerramentos_COELBA_YYYY-MM-DD_HHMMSS.xlsx` na pasta `Downloads` (ou diretório atual) com cabeçalho estilizado, filtro automático, painel congelado, quebra de texto, largura ajustada e datas reais do Excel[cite: 2].

### Execução Paralela e Resiliente (`rodar_paralelo.py`)
* **Consultas simultâneas:** usa `ThreadPoolExecutor` (padrão: `NUM_WORKERS = 8`) com sessões `requests` por thread.
* **Painel no console:** barra de progresso, percentual, velocidade (`proc/min`), ETA e contadores ao vivo (completos, parciais, não localizados e erros).
* **Checkpoint contínuo:** salva cada resultado imediatamente em `progresso_datajud/checkpoint.jsonl`. Se o script for interrompido, basta rodar novamente no mesmo dia para retomar de onde parou (checkpoints de dias anteriores são arquivados como `.bak`).
* **Snapshot parcial e backups:** atualiza `progresso_datajud/parcial_atual.csv` a cada 100 resultados e gera CSV de backup + Excel parcial mesmo em caso de interrupção (`Ctrl+C`/erro).
* **Disjuntor e segunda passada:** pausa automaticamente por 45s após 10 erros seguidos para aliviar a API e executa uma 2ª passada automática nos erros temporários com menos threads e timeout maior.
* **Prevenção de suspensão (Windows):** impede o sistema de hibernar enquanto as consultas estão em execução.

---

## Classificações Geradas

Cada processo recebe uma classificação de acordo com as movimentações encontradas[cite: 2]:
1. `1. Decisão favorável à COELBA`
2. `3. Decisão desfavorável`
3. `4. Encerramento processual sem análise do mérito`
4. `5. Possível encerramento ainda pendente de confirmação`
5. `6. Processo que continua ativo ou possui providências pendentes`
6. `7. Situação inconclusiva por falta de informações`

*(Acompanhada de grau de confiança, fundamentação, pendências de conferência e indicação de `SIM`, `NÃO` ou `PENDENTE DE CONFIRMAÇÃO` para possível encerramento[cite: 2].)*

---

## Requisitos

* Python 3.9+
* Dependências:
  ```bash
  pip install requests pandas openpyxl
