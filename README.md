# NexusWBS: Framework Modular de Automação ERP & Consolidador Analítico

## 1. Contexto Geral

No cenário industrial moderno, a gestão de **Planos de Estrutura de Projeto (PTE / WBS - Work Breakdown Structure)** exige o cruzamento constante de múltiplos relatórios dispersos no ERP (SAP), como ordens de produção, dados mestre de materiais, características de engenharia e cronogramas de suprimentos. Realizar essa consolidação manualmente consome horas produtivas e introduz riscos severos de erros operacionais.

Este repositório é um projeto de portfólio em **Python** que demonstra padrões comuns de engenharia de dados aplicados a relatórios de ERP: extração paralela, limpeza de dados, regras de negócio e geração de relatórios.

As regras de negócio descritas aqui servem para ilustrar a arquitetura da solução. Conexões e diretórios são configurados por variáveis de ambiente, com valores genéricos. O projeto conta com um **Modo de Demonstração (Demo Mode)**, que gera dados sintéticos e permite testes offline em qualquer sistema operacional (incluindo macOS e Linux), sem depender da interface do SAP GUI.

---

## 2. Pipeline de Saneamento e Limpeza de Dados (Data Cleansing)

Um dos maiores desafios ao lidar com relatórios exportados diretamente de bases legadas de ERPs é a inconsistência estrutural dos dados. O módulo consolidador deste projeto implementa uma esteira rigorosa de **Saneamento e Limpeza de Dados** utilizando as bibliotecas `Pandas` e `NumPy`, garantindo a integridade analítica da saída final:

*   **Normalização de Identificadores Métricos:** Strings cruciais como números de Ordens (`Ordem`), códigos de obras (`Obra`) e identificadores de planejadores (`Respon.ctrl.produção`) passam por um processo rígido de preenchimento de zeros à esquerda (`zfill`), eliminando truncamentos causados pela conversão automática para tipos numéricos float.
*   **Parsing e Tratamento Temporal Coerente:** Campos de datas com múltiplos formatos de entrada ou preenchidos com strings vazias, valores textuais nulos ("nan", "NaN", "None") são convertidos defensivamente com regras de `coerce`, gerando marcadores de tempo consistentes ou instâncias tratáveis de `NaT` (Not a Time), impedindo a quebra catastrófica do pipeline em loops iterativos.
*   **Limpeza de Ruídos Textuais:** Filtros avançados com expressões regulares removem sufixos indesejados (como o padrão decimal `.0` gerado por engines de planilhas) e reescrevem descrições padronizadas de justificativas históricas em lote.
*   **Deduplicação Orientada a Negócio:** Agregações matriciais robustas (`groupby` combinados com regras dinâmicas de `first`, `min` e `max`) limpam redundâncias geradas pelo empilhamento de bases diárias corrompidas ou duplicadas, mantendo o histórico de tratamento intacto.

---

## 3. Motor de Regras de Negócio (Rule Engine)

Muito além de um simples unificador de tabelas, o core analítico do pipeline funciona como um **Motor de Regras** autônomo, processando dados tratados para tomar decisões lógicas automáticas sobre o status de planejamento das ordens atrasadas:

1.  **Cálculo Dinâmico de Deadlines Industriais:** Integrado a uma classe utilitária de calendário (`BusinessCalendar`), o sistema mapeia o planejador responsável e adiciona prazos de tolerância calculados estritamente sobre **dias úteis**, ignorando finais de semana e feriados nacionais configurados.
2.  **Rastreabilidade de Falta de Insumos:** Cruza automaticamente as ordens ativas com listas analíticas de suprimentos em atraso (compras). Se um componente crítico possui um impacto real na produção, o sistema gera dinamicamente textos descritivos detalhando a quantidade de materiais faltantes e a data máxima estimada de chegada do fornecedor.
3.  **Identificação de Inconsistências de Programação:** Detecta quando a data de reprogramação sugerida pelo cálculo automático do ERP encontra-se em um período retroativo (no passado) e redefine a ação proposta para evitar loops infinitos de replanejamento na fábrica.
4.  **Tratamento de Bloqueios de Sistema:** Avalia o status de sistema das ordens (como o indicador bloqueante **CNPA**) e determina que a data base deve ser preservada, mitigando tentativas inúteis de modificações em ordens já restritas.
5.  **Mapeamento de Planos de Corte:** Varre os históricos de ordens mecânicas estruturais para consolidar e vincular os códigos de programas de corte ativos ao relatório geral de controle.

---

## 4. Arquitetura Técnica & Funcionalidades Principais

*   **Orquestração Paralela de Rede (Multithreading):** O extrator dispara conexões concorrentes a sessões independentes da API COM do SAP GUI Scripting usando as primitivas de Threads do Python. Isso possibilita o download simultâneo do relatório de ordens e da base de mensagens de exceção de planejamento, otimizando o tempo de execução de rede em mais de 60%.
*   **Persistência Histórica Otimizada:** As saídas intermediárias limpas e unificadas são salvas utilizando o formato colunar compactado **Parquet** via `PyArrow`, garantindo alta velocidade de leitura para o merge diferencial das bases históricas (D-1 contra o dia atual).
*   **Geração Inteligente de Planilhas Formatadas:** Em vez de gerar arquivos CSV puros e sem formatação, o projeto usa um modelo em Excel e utiliza a biblioteca `openpyxl` para injetar os dados normalizados. 
*   **Validação de Dados Dinâmica (Drop-down Lists):** O script aplica de forma programática regras de `DataValidation` diretamente nas células da coluna de Ações Sugeridas. Isso força a criação de listas suspensas (drop-downs) nativas do Excel no arquivo gerado, garantindo que o planejador humano na ponta responda apenas com termos padronizados pelo negócio.

---

## 5. Estrutura Estrutural do Repositório

```text
├── poc_sap_automation.py       # Arquivo monolítico e autocontido (Modo Live/Demo)
├── App.py                      # Orquestrador principal da aplicação modularizada
├── main_mestreOrdem.py         # Ponto de entrada operacional do pipeline
├── requirements.txt            # Dependências obrigatórias de terceiros
├── sap/
│   └── automacao_SAP.py        # Módulo de automação de interface gráfica do ERP
├── loader/
│   └── load_data.py            # Carregador defensivo de arquivos IO
├── trataments/
│   ├── Coois.py                # Saneamento analítico da base de ordens
│   ├── MsgExc.py               # Processador e esteira de prazos de mensagens de exceção
│   ├── TratamentoResponsaveis.py# Consolidador de históricos e logs de planejadores
│   └── MestreOrdens.py         # Mapeador macro e exportador de templates openpyxl
├── preenchimentos/
│   ├── PreenchimentoMsgListaFaltas.py # Motor de regras de escassez de suprimentos
│   ├── PreenchimentoStatusCNPA.py     # Lógica de status restritivos do sistema
│   └── PreenchimentoMsgPlanoCorte.py  # Consolidador de ordens estruturais de corte
└── util/
    ├── calendario.py           # Motor de cálculo de calendários em dias úteis
    └── AjustaTipos.py          # Padronizador de tipos primitivos (Data/String/Num)
```

---

## 6. Como Executar a Demonstração

O modo demo gera dados sintéticos e roda em qualquer sistema operacional, sem SAP.

```bash
git clone https://github.com/Ruanan-Terra/DataForge-ERP.git
cd DataForge-ERP
pip install -r requirements.txt
python poc_sap_automation.py --mode demo
```

O relatório final é salvo em `data/BasesFinaisConsulta/`.
