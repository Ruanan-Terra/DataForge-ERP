#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
PoC - Automação Universal de ERP (SAP GUI Scripting) & Consolidador Mestre de Ordens
Focado na gestão de Planos de Estrutura de Projeto (PTE) e tratamento de exceções.

Este script demonstra como interagir de forma genérica e segura com o SAP GUI Scripting
e consolidar múltiplos relatórios industriais utilizando Python e Pandas.

Segurança:
1. Nenhuma credencial, servidor ou nome de transação customizada corporativa (transações Z)
   está hardcoded. Tudo é lido via variáveis de ambiente com fallbacks genéricos.
2. Nomes de empresas e caminhos de rede absolutos foram substituídos por caminhos relativos
   configuráveis dinamicamente via biblioteca pathlib.
3. Contém um gerador de dados falsos (Mock Data) integrado para testes offline.
"""

import os
import sys
import re
import glob
import time
import logging
import argparse
import threading
from datetime import datetime, timedelta
from pathlib import Path
from typing import Optional, Union, List, Dict, Any
import warnings

# Silencia avisos de depreciação e futuros do Pandas para manter logs limpos
warnings.filterwarnings("ignore", category=FutureWarning)
warnings.filterwarnings("ignore", category=UserWarning)

# Bibliotecas de manipulação de dados
import pandas as pd
import numpy as np

# Tenta importar bibliotecas específicas do Windows para SAP GUI Scripting de forma segura
# permitindo execução em qualquer sistema operacional no modo de demonstração.
WIN32_AVAILABLE = False
if sys.platform.startswith("win"):
    try:
        import win32com.client
        import pythoncom
        WIN32_AVAILABLE = True
    except ImportError:
        pass

# Configuração do Logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(name)s: %(message)s',
    handlers=[logging.StreamHandler(sys.stdout)]
)
logger = logging.getLogger("ERP_Automation_PoC")


# =====================================================================
# CALENDÁRIO MOCK - CÁLCULO DE DIAS ÚTEIS
# =====================================================================
class BusinessCalendar:
    """Classe utilitária para cálculo de dias úteis, substituindo dependências internas."""
    
    def __init__(self, holidays: Optional[List[datetime]] = None):
        # Lista genérica de feriados nacionais fictícios ou customizados
        self.holidays = holidays or []
        
    def soma_dias_uteis(self, start_date: datetime, days_to_add: int) -> datetime:
        """Soma dias úteis pulando finais de semana e feriados cadastrados."""
        current_date = pd.to_datetime(start_date)
        added_days = 0
        direction = 1 if days_to_add >= 0 else -1
        abs_days = abs(days_to_add)
        
        while added_days < abs_days:
            current_date += timedelta(days=direction)
            # 5 = Sábado, 6 = Domingo
            if current_date.weekday() < 5 and current_date not in self.holidays:
                added_days += 1
        return current_date


# =====================================================================
# GERADOR DE DADOS FALSOS (MOCK DATA) PARA TESTES
# =====================================================================
class MockDataGenerator:
    """Gera arquivos de dados fictícios em Excel, CSV e Parquet para simulação offline."""
    
    def __init__(self, base_dir: Path):
        self.base_dir = base_dir
        self.sap_dir = base_dir / "BasesSAP"
        self.consult_dir = base_dir / "BaseConsulta"
        self.consolidated_dir = base_dir / "Consolidados"
        self.history_dir = base_dir / "Historicos"
        self.masters_dir = base_dir / "Historicos" / "Mestre de Ordens"
        self.treated_dir = base_dir / "Historicos" / "Dados tratados"
        self.responsibles_dir = base_dir / "Historicos" / "Dados Responsaveis"
        self.final_query_dir = base_dir / "BasesFinaisConsulta"
        self.cutting_plan_dir = base_dir / "AnalisePlanoCorte"
        self.lack_list_dir = base_dir / "Base_Faltas"

    def create_directories(self):
        """Cria toda a estrutura de diretórios necessária."""
        for path in [
            self.sap_dir, self.consult_dir, self.consolidated_dir,
            self.history_dir, self.masters_dir, self.treated_dir,
            self.responsibles_dir, self.final_query_dir,
            self.cutting_plan_dir, self.cutting_plan_dir / "BasesSAP",
            self.lack_list_dir,
            self.history_dir / "ExceptionMessages" / "SAP",
            self.history_dir / "ExceptionMessages" / "PrePrecessado",
            self.history_dir / "ExceptionMessages" / "Tratado"
        ]:
            path.mkdir(parents=True, exist_ok=True)
            
    def generate_all(self):
        """Gera todos os arquivos mock."""
        self.create_directories()
        
        # Datas de referência
        today = datetime.today()
        yesterday = today - timedelta(days=1)
        
        # 1. COOIS Mock
        coois_data = {
            "Ordem": ["1000001", "1000002", "1000003", "1000004", "1000005"],
            "Respon.ctrl.produção": ["001", "005", "010", "010", "011"],
            "Obra": ["OBR001", "OBR002", "OBR003", "OBR004", "OBR005"],
            "Elemento PEP": ["PEP-OBR001-01", "PEP-OBR002-02", "PEP-OBR003-03", "PEP-OBR004-04", "PEP-OBR005-05"],
            "Nº do material": ["MAT001", "MAT002", "MAT003", "MAT004", "MAT005"],
            "Texto breve material": ["Estrutura Metalica A", "Cabine Elevada B", "Conjunto Eletrico C", "Paineis Auxiliares D", "Kit Hidraulico E"],
            "Criado por": ["USUARIO_A", "USUARIO_B", "USUARIO_C", "USUARIO_D", "USUARIO_E"],
            "Prioridade": ["1", "3", "2", "1", "2"],
            "Planejador MRP": ["001", "005", "101", "501", "X99"],
            "Tipo de ordem": ["ZBBB", "ZAAA", "ZAAA", "ZCC", "ZBBB"],
            "Data início (prog.)": [today - timedelta(days=2), today - timedelta(days=3), today - timedelta(days=1), today, today + timedelta(days=2)],
            "Data de conclusão base": [yesterday - timedelta(weeks=2), today - timedelta(days=2), yesterday - timedelta(weeks=3), today + timedelta(days=5), today + timedelta(days=10)],
            "Quantidade da ordem (GMEIN)": [10.0, 5.0, 8.0, 15.0, 2.0],
            "Qtd.confirmada (GMEIN)": [10.0, 2.0, 0.0, 15.0, 0.0],
            "Qtd.fornecida (GMEIN)": [10.0, 0.0, 0.0, 10.0, 0.0],
            "Status do sistema": ["LIBE CNPA", "LIBE", "LIBE CNPA", "LIBE", "LIBE"],
            "Depósito": ["DEP01", "DEP02", "DEP01", "DEP03", "DEP02"]
        }
        pd.DataFrame(coois_data).to_excel(self.sap_dir / "COOIS.xlsx", index=False)
        
        # 2. CooisCompPCO Mock
        coois_comp_data = {
            "Ordem": ["1000002", "1000003"],
            "Material": ["MAT_COMP_01", "MAT_COMP_02"],
            "Texto breve material": ["Item Componente Metalico", "Fiações Internas Auxiliares"]
        }
        pd.DataFrame(coois_comp_data).to_excel(self.sap_dir / "CooisCompPCO.xlsx", index=False)

        # 3. MARA Mock
        mara_data = {
            "Material": ["MAT001", "MAT002", "MAT003", "MAT004", "MAT005"],
            "Grupo materiais ME": ["KIT-01", "KIT-02", "KIT-03", "KIT-04", "KIT-05"]
        }
        pd.DataFrame(mara_data).to_excel(self.sap_dir / "MARA.xlsx", index=False)

        # 4. ExceptionMessages (Mensagens de Exceção) Mock
        exception_messages_data = {
            "Nº elemento MRP": ["1000001", "1000002", "1000003", "1000004", "1000005"],
            "Elemento MRP": ["OrdProduç.", "OrdProduç.", "OrdProduç.", "OrdProduç.", "OrdProduç."],
            "Material": ["MAT001", "MAT002", "MAT003", "MAT004", "MAT005"],
            "Mensagem de exceção.1": ["15", "10", "07", None, "15"],
            "Mensagem de exceção.2": [None, None, None, None, None],
            "Mensagem de exceção.3": ["20", None, "15", None, None],
            "2ª mens.exceção": [None, None, None, None, None],
            "Chave": ["CH01", "CH02", "CH03", "CH04", "CH05"],
            "Dta.reprogramação": [yesterday - timedelta(days=1), yesterday - timedelta(days=2), yesterday - timedelta(days=5), None, today + timedelta(days=1)],
            "Data MRP": [today, today, today, today, today],
            "Data rem./fim base": [today, today, today, today, today],
            "Data": [today, today, today, today, today],
            "Respon.ctrl.produção": ["001", "005", "010", "010", "011"]
        }
        pd.DataFrame(exception_messages_data).to_excel(self.sap_dir / "ExceptionMessages.xlsx", index=False)

        # 5. QualityClaims (Qualidade/Garantias/QCR) Mock
        quality_claims_data = {
            "Obra": ["OBR001", "OBR003"],
            "QCR": ["QCR9001", "QCR9002"],
            "O.V.": ["OV5001", "OV5002"],
            "N. Pedido": ["PED801", "PED802"],
            "Material": ["MAT001", "MAT003"],
            "Desc. Material": ["Estrutura Metalica A", "Conjunto Eletrico C"],
            "Quantidade": [1, 2],
            "Dt. Criação": [yesterday - timedelta(days=10), yesterday - timedelta(days=20)],
            "Dt. Chegada": [yesterday - timedelta(days=5), yesterday - timedelta(days=15)],
            "Status": ["Aberto", "Em Análise"]
        }
        pd.DataFrame(quality_claims_data).to_excel(self.sap_dir / "QualityClaims.xlsx", index=False)

        # 6. ProjectCharacteristics (Características das Obras) Mock
        project_characteristics_data = {
            "Obra": ["OBR001", "OBR002", "OBR003", "OBR004", "OBR005"],
            "Linha": ["L1", "L2", "L1", "L3", "L2"],
            "Cabina": ["C01", "C02", "C01", "C03", "C04"],
            "Modelo QC": ["QC-Standard", "QC-Premium", "QC-Standard", "QC-Custom", "QC-Premium"]
        }
        pd.DataFrame(project_characteristics_data).to_excel(self.sap_dir / "ProjectCharacteristics.xlsx", index=False)

        # 7. PRPS (Elementos PEP / Campos Usuário) Mock
        prps_data = {
            "Elemento PEP": ["PEP-OBR001-01", "PEP-OBR002-02", "PEP-OBR003-03", "PEP-OBR004-04", "PEP-OBR005-05"],
            "Campo do usuário data 2 elemento PEP": [yesterday, yesterday, today, today, today + timedelta(days=5)]
        }
        pd.DataFrame(prps_data).to_excel(self.sap_dir / "prps_docs_esp.xlsx", index=False)

        # 8. Lista de Faltas DEPM CSV Mock
        faltas_data = {
            "Material": ["MAT_FALTANTE_1", "MAT_FALTANTE_2"],
            "Ordem": ["1000001", "1000005"],
            "Prazo": [yesterday.strftime("%Y-%m-%d"), (today + timedelta(days=4)).strftime("%Y-%m-%d")],
            "Motivo": ["Atraso Fornecedor", "Insuficiencia Estoque"],
            "Impacto": ["Impacto", "Impacto"]
        }
        pd.DataFrame(faltas_data).to_csv(self.lack_list_dir / "Lista de Faltas DEPM.csv", index=False)

        # 9. Modelo Final Excel Mock (ArquivoModelo.xlsx) e MestreOrdens de ontem
        model_file = self.final_query_dir / "Modelo" / "ArquivoModelo.xlsx"
        model_file.parent.mkdir(parents=True, exist_ok=True)
        
        mestre_cols = [
            'Planejador', 'Ordem', 'Tipo de ordem', 'Respon.ctrl.produção', 'Obra',
            'Elemento PEP', 'Linha', 'Cabina', 'Modelo QC', 'Nº do material',
            'Texto breve material', 'Kit/Planej. MRP', 'Data início (prog.)', 'Data de conclusão base',
            'Data Tarefa de Planejamento', 'Quantidade da ordem (GMEIN)', 'Qtd.confirmada (GMEIN)',
            'Qtd.fornecida (GMEIN)', 'Status do sistema', 'Status Ordem', 'Motivo Macro ord atraso',
            'Motivo Micro ord atraso', 'Data Entrada Ordem', 'Criado por', 'Depósito', 'Prioridade',
            'Planejador MRP', 'Dta.reprogramação', 'Data Entrada Msg Exc', 'Msg 07', 'Msg 10', 'Msg 15',
            'Msg 20', 'minDeadLine', "Ação msg exc", "Evidência msg exc", "Fonte", "Data Tratamento", "Prazo",
            "Status"
        ]
        
        df_yesterday_xlsx = pd.DataFrame({
            "Planejador": ["PTE", "PCO", "PCO"],
            "Ordem": ["1000001", "1000002", "1000003"],
            "Tipo de ordem": ["ZBBB", "ZAAA", "ZAAA"],
            "Respon.ctrl.produção": ["001", "005", "010"],
            "Obra": ["OBR001", "OBR002", "OBR003"],
            "Elemento PEP": ["PEP-OBR001-01", "PEP-OBR002-02", "PEP-OBR003-03"],
            "Linha": ["L1", "L2", "L1"],
            "Cabina": ["C01", "C02", "C01"],
            "Modelo QC": ["QC-Standard", "QC-Premium", "QC-Standard"],
            "Nº do material": ["MAT001", "MAT002", "MAT003"],
            "Texto breve material": ["Estrutura Metalica A", "Cabine Elevada B", "Conjunto Eletrico C"],
            "Kit/Planej. MRP": ["KIT-01", "KIT-02", "KIT-03"],
            "Data início (prog.)": [yesterday, yesterday, yesterday],
            "Data de conclusão base": [yesterday, yesterday, yesterday],
            "Data Tarefa de Planejamento": [yesterday, yesterday, yesterday],
            "Quantidade da ordem (GMEIN)": [10.0, 5.0, 8.0],
            "Qtd.confirmada (GMEIN)": [10.0, 2.0, 0.0],
            "Qtd.fornecida (GMEIN)": [10.0, 0.0, 0.0],
            "Status do sistema": ["LIBE CNPA", "LIBE", "LIBE CNPA"],
            "Status Ordem": ["OnTime", "Atraso", "Atraso"],
            "Motivo Macro ord atraso": ["Atraso fornecedor", "Atraso engenharia", None],
            "Motivo Micro ord atraso": ["Atraso fornecedor", "Atraso engenharia", None],
            "Data Entrada Ordem": [yesterday, yesterday, yesterday],
            "Criado por": ["USUARIO_A", "USUARIO_B", "USUARIO_C"],
            "Depósito": ["DEP01", "DEP02", "DEP01"],
            "Prioridade": ["1", "3", "2"],
            "Planejador MRP": ["001", "005", "101"],
            "Dta.reprogramação": [yesterday, yesterday, yesterday],
            "Data Entrada Msg Exc": [yesterday, yesterday, yesterday],
            "Msg 07": [yesterday, None, None],
            "Msg 10": [None, yesterday, None],
            "Msg 15": [None, None, yesterday],
            "Msg 20": [None, None, None],
            "minDeadLine": [yesterday, yesterday, yesterday],
            "Ação msg exc": ["Manter na data", "Manter na data", "Alteração de data (postergação/antecipação)"],
            "Evidência msg exc": ["Material OK", "Aguardando aprovação", "Teste ontem"],
            "Fonte": ["Responsáveis", "Responsáveis", "Responsáveis"],
            "Data Tratamento": [yesterday, yesterday, yesterday],
            "Prazo": [yesterday, yesterday, yesterday],
            "Status": ["Atraso", "Atraso", "Atraso"]
        })
        
        # Garante que todas as colunas existem
        for col in mestre_cols:
            if col not in df_yesterday_xlsx.columns:
                df_yesterday_xlsx[col] = np.nan
        df_yesterday_xlsx = df_yesterday_xlsx[mestre_cols]
        
        with pd.ExcelWriter(model_file, engine='openpyxl') as writer:
            pd.DataFrame(columns=mestre_cols).to_excel(writer, sheet_name="Mestre Ordens", index=False)
            
        df_yesterday_xlsx.to_excel(self.final_query_dir / f"MestreOrdens_{yesterday.strftime('%d_%m_%Y')}.xlsx", index=False)

        # 10. Histórico de Ontem Parquet Mock (Para evitar quebra no merge histórico)
        yesterday_str = yesterday.strftime('%d_%m_%Y')
        yesterday_mestre_file = self.masters_dir / f"{yesterday_str}.parquet"
        yesterday_df = pd.DataFrame({
            "Ordem": ["1000001", "1000002", "1000003"],
            "Msg 07": [yesterday, None, None],
            "Msg 10": [None, yesterday, None],
            "Msg 15": [None, None, yesterday],
            "Msg 20": [None, None, None],
            "minDeadLine": [yesterday, yesterday, yesterday],
            "Ação msg exc": ["Manter na data", "Manter na data", "Alteração de data (postergação/antecipação)"],
            "Evidência msg exc": ["Histórico Ontem", "Histórico Ontem", "Histórico Ontem"],
            "Planejador": ["PTE", "PCO", "PCO"],
            "Obra": ["OBR001", "OBR002", "OBR003"],
            "Tipo de ordem": ["ZBBB", "ZAAA", "ZAAA"],
            "Respon.ctrl.produção": ["001", "005", "010"],
            "Nº do material": ["MAT001", "MAT002", "MAT003"],
            "Texto breve material": ["Material Ontem A", "Material Ontem B", "Material Ontem C"],
            "Prazo": [yesterday, yesterday, yesterday],
            "Data Tratamento": [yesterday, yesterday, yesterday]
        })
        yesterday_df.to_parquet(yesterday_mestre_file, index=False)

        # 11. Arquivo de gabarito json de ações
        gabarito_file = self.consolidated_dir / "historico_consolidado_acoes.json"
        gabarito_data = [
            {
                "Ordem": "1000001",
                "_file": yesterday.isoformat(),
                "Ação msg exc": "Manter na data",
                "Evidência msg exc": "Ação Histórica Preexistente"
            }
        ]
        import json
        with open(gabarito_file, 'w', encoding='utf-8') as f:
            json.dump(gabarito_data, f, indent=4)

        # 12. Histórico de Planos de Corte Mock
        plano_corte_hist = self.cutting_plan_dir / "BasesSAP" / "Historicos de planos de corte.xlsx"
        pd.DataFrame({
            "Ordem": ["1000001"],
            "Planos de corte": ["PLC-99"],
            "Texto Plano de Corte": ["Ordem com plano(s) de corte PLC-99"]
        }).to_excel(plano_corte_hist, index=False)
        
        logger.info(f"Dados Simulados (Mock) gerados com sucesso em: {self.base_dir}")


# =====================================================================
# ABSTRAÇÃO E AUTOMAÇÃO SAP GUI SCRIPTING
# =====================================================================
class SAPAutomation:
    """Classe responsável pelo scripting e exportações automatizadas do ERP (SAP)."""
    
    def __init__(self, data_dir: Path):
        self.data_dir = data_dir
        self.path_sap = data_dir / "BasesSAP"
        self.path_consult = data_dir / "BaseConsulta"
        
        # Abstração de Parâmetros SAP baseados em Variáveis de Ambiente
        self.sap_server_host = os.getenv("SAP_SERVER_HOST", "ERP_PRODUCTION_SERVER")
        self.sap_client_user = os.getenv("SAP_CLIENT_USER", "default_user")
        
        # Abstração de Códigos de Transação customizados (Transações Z)
        # Garante conformidade legal e ofuscação técnica no repositório público
        self.tx_planning = os.getenv("SAP_TX_PLANNING", "ZPP_GENERIC_PLANNING")
        self.tx_quality = os.getenv("SAP_TX_QUALITY", "ZSD_GENERIC_QUALITY")
        self.tx_project_info = os.getenv("SAP_TX_PROJECT_INFO", "ZTS_GENERIC_PROJECTS")
        self.tx_table_viewer = os.getenv("SAP_TX_TABLE_VIEWER", "ZTABLE_VIEWER_GENERIC")
        self.tx_cutting_plan = os.getenv("SAP_TX_CUTTING_PLAN", "ZP_GENERIC_CUTTING")
        
    def conecta_sap(self, session_number: int = 0) -> Any:
        """Realiza a conexão segura com a instância ativa do SAP GUI Scripting."""
        if not WIN32_AVAILABLE:
            raise RuntimeError(
                "Windows COM (win32com) não está disponível neste sistema. "
                "Conexão SAP ao vivo só é possível em ambientes Windows."
            )
        
        pythoncom.CoInitialize()
        try:
            # Obtém o motor de scripting SAP GUI
            sap_gui = win32com.client.GetObject("SAPGUI")
            sap_app = sap_gui.GetScriptingEngine
            session = sap_app.FindById(f"ses[{session_number}]")
            logger.info(f"Conectado com sucesso à Sessão SAP [{session_number}].")
            return session
        except Exception as e:
            logger.error(f"Falha ao conectar à Sessão SAP [{session_number}]: {e}")
            raise

    def abre_sap(self):
        """Inicializa a interface SAP GUI e abre as sessões necessárias."""
        logger.info(f"Iniciando conexão de ERP. Host: {self.sap_server_host}")
        # Lógica de login e abertura de sessões simulada/realizada
        if not WIN32_AVAILABLE:
            logger.warning("Simulando inicialização do ERP (Ambiente sem Windows/win32com).")
            return
        
        # Exemplo teórico de abertura automática do SAP
        # os.system("start saplogon.exe")
        # time.sleep(5)
        # Conexão e abertura de 5 janelas (sessoes) simultâneas para otimização em threads

    def extract_coois(self):
        """Navega e extrai o relatório COOIS padrão do SAP."""
        if not WIN32_AVAILABLE:
            logger.info("[Mock/Live] Extraindo dados da transação COOIS")
            return
            
        session = self.conecta_sap(0)
        # Navega para a transação COOIS
        session.findById("wnd[0]/tbar[0]/okcd").text = "/ncoois"
        session.findById("wnd[0]").sendVKey(0)
        
        # Seleciona variante padrão (LAYOUT_ORD)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/txtV-LOW").text = "LAYOUT_ORD"
        session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
        session.findById("wnd[1]/usr/txtENAME-LOW").setFocus()
        session.findById("wnd[1]").sendVKey(8) # Executar pesquisa de variante
        
        session.findById("wnd[0]").sendVKey(8) # Executar Relatório
        
        # Exportação XXL para Planilha Excel
        grid = session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell")
        grid.pressToolbarButton("&NAVIGATION_PROFILE_TOOLBAR_EXPAND")
        grid.pressToolbarContextButton("&MB_EXPORT")
        grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        # Preenchimento do caminho de salvamento
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "COOIS.xlsx"
        session.findById("wnd[1]").sendVKey(11) # Confirmar exportação
        logger.info("Exportação do COOIS concluída.")

    def extract_exception_messages(self):
        """Extrai relatórios de mensagens de exceção da transação abstrata de planejamento."""
        if not WIN32_AVAILABLE:
            logger.info(f"[Mock/Live] Extraindo mensagens de exceção via Transação: {self.tx_planning}")
            return
            
        session = self.conecta_sap(1)
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.tx_planning}"
        session.findById("wnd[0]").sendVKey(0)
        
        # Carrega a variante da transação de planejamento
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        grid = session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell")
        grid.currentCellRow = 5
        grid.selectedRows = "5"
        grid.doubleClickCurrentCell()
        session.findById("wnd[0]").sendVKey(8)
        
        # Adiciona variante de layout
        session.findById("wnd[0]/tbar[1]/btn[33]").press()
        variant_grid = session.findById("wnd[1]/usr/cntlGRID/shellcont/shell")
        variant_grid.currentCellRow = 1
        variant_grid.selectColumn("VARIANT")
        session.findById("wnd[1]/tbar[0]/btn[38]").press()
        
        session.findById("wnd[2]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/ctxt%%DYN001-LOW").text = "/DEFAULT_VIEW"
        session.findById("wnd[2]").sendVKey(0)
        variant_grid.selectedRows = "0"
        variant_grid.clickCurrentCell()
        
        # Exporta relatório
        session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").select()
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "ExceptionMessages.xlsx"
        session.findById("wnd[1]/tbar[0]/btn[11]").press()
        logger.info(f"Mensagens de exceção exportadas via {self.tx_planning}.")

    def extract_material_master(self):
        """Consulta dados mestre de materiais (tabela MARA) usando visualizador genérico."""
        if not WIN32_AVAILABLE:
            logger.info("[Mock/Live] Extraindo dados da tabela MARA")
            return
            
        session = self.conecta_sap(0)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.tx_table_viewer}"
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[0]/usr/txtP_TABLE").text = "mara"
        session.findById("wnd[0]").sendVKey(8)
        
        # Define filtros com variante e insere a lista de materiais consultados
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").text = "/LAYOUT_MRP"
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").text = self.sap_client_user
        session.findById("wnd[1]").sendVKey(0)
        
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").setFocus()
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").press()
        
        # Importa do arquivo local temporário gerado no processamento
        session.findById("wnd[1]/tbar[0]/btn[21]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = str(self.path_consult)
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "MateriaisCOOIS.txt"
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        
        # Exporta XXL
        result_grid = session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell")
        result_grid.pressToolbarContextButton("&MB_EXPORT")
        result_grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "MARA.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        logger.info("Materiais (MARA) exportados.")

    def extract_project_characteristics(self):
        """Extrai características de obras customizadas."""
        if not WIN32_AVAILABLE:
            logger.info(f"[Mock/Live] Extraindo características do projeto da Tabela: {self.tx_project_info}")
            return
            
        session = self.conecta_sap(1)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.tx_table_viewer}"
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[0]/usr/txtP_TABLE").text = self.tx_project_info
        session.findById("wnd[0]").sendVKey(8)
        
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").text = "LAYOUT_PROJ"
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").text = self.sap_client_user
        session.findById("wnd[1]").sendVKey(0)
        
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").press()
        session.findById("wnd[1]/tbar[0]/btn[21]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = str(self.path_consult)
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "Obras.txt"
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        
        # Exportação
        grid = session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell")
        grid.pressToolbarContextButton("&MB_EXPORT")
        grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "ProjectCharacteristics.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        logger.info("Características de Obras (ProjectCharacteristics) exportadas.")

    def extract_quality_claims(self):
        """Acessa relatórios de controle de qualidade / não conformidades."""
        if not WIN32_AVAILABLE:
            logger.info(f"[Mock/Live] Extraindo não conformidades via Transação: {self.tx_quality}")
            return
            
        session = self.conecta_sap(2)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.tx_quality}"
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[0]/usr/btnBTN_REPORT").press()
        session.findById("wnd[0]/usr/btn%_S_OBRA_%_APP_%-VALU_PUSH").press()
        session.findById("wnd[1]/tbar[0]/btn[23]").press()
        
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = str(self.path_consult)
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "Obras.txt"
        session.findById("wnd[2]/tbar[0]/btn[0]").press()
        
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        
        grid = session.findById("wnd[0]/usr/shell/shellcont/shell")
        grid.pressToolbarContextButton("&MB_EXPORT")
        grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "QualityClaims.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        logger.info("Dados de Não Conformidades (QualityClaims) exportados.")

    def extract_wbs_elements(self):
        """Consulta a tabela de elementos PEP (PRPS) para prazos de projetos."""
        if not WIN32_AVAILABLE:
            logger.info("[Mock/Live] Extraindo elementos WBS (PRPS)")
            return
            
        session = self.conecta_sap(3)
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.tx_table_viewer}"
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[0]/usr/txtP_TABLE").text = "PRPS"
        session.findById("wnd[0]").sendVKey(8)
        
        session.findById("wnd[0]/usr/ctxtGD-VARIANT").text = "/LAYOUT_PRPS"
        session.findById("wnd[0]/usr/txtGD-MAX_LINES").text = "1500000"
        session.findById("wnd[0]").sendVKey(71)
        
        session.findById("wnd[1]/usr/sub:SAPLSPO4:0300/txtSVALD-VALUE[0,21]").text = "Elemento PEP"
        session.findById("wnd[1]/tbar[0]/btn[0]").press()
        
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").press()
        session.findById("wnd[1]/tbar[0]/btn[21]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = str(self.path_consult)
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "PepCOOIS.txt"
        session.findById("wnd[2]/tbar[0]/btn[0]").press()
        
        session.findById("wnd[1]/tbar[0]/btn[8]").press()
        session.findById("wnd[0]/tbar[1]/btn[8]").press()
        
        grid = session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell")
        grid.pressToolbarContextButton("&MB_EXPORT")
        grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "prps_docs_esp.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        logger.info("Elementos PEP (PRPS) exportados.")

    def extract_coois_components(self):
        """Exporta lista de componentes de ordens específicas (PCO)."""
        if not WIN32_AVAILABLE:
            logger.info("[Mock/Live] Extraindo componentes do COOIS (PCO)")
            return
            
        session = self.conecta_sap(4)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = "/ncoois"
        session.findById("wnd[0]").sendVKey(0)
        
        # Seleciona lista de componentes ("PPIOM000")
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/cmbPPIO_ENTRY_SC1100-PPIO_LISTTYP").key = "PPIOM000"
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/ctxtPPIO_ENTRY_SC1100-ALV_VARIANT").text = "/00000000001"
        
        session.findById("wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/btn%_S_AUFNR_%_APP_%-VALU_PUSH").press()
        session.findById("wnd[1]/tbar[0]/btn[23]").press()
        
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = str(self.path_consult)
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "OrdensPcoCoois.txt"
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        
        # Exporta
        grid = session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell")
        grid.pressToolbarButton("&NAVIGATION_PROFILE_TOOLBAR_EXPAND")
        grid.pressToolbarContextButton("&MB_EXPORT")
        grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "CooisCompPCO.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        logger.info("Componentes de Ordens exportados.")

    def run_cutting_plan_extraction(self):
        """Extrai planos de corte para ordens selecionadas via transação customizada."""
        if not WIN32_AVAILABLE:
            logger.info(f"[Mock/Live] Extraindo planos de corte via Transação: {self.tx_cutting_plan}")
            return
            
        session = self.conecta_sap(0)
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{self.tx_cutting_plan}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/btn%_S_AUFNR_%_APP_%-VALU_PUSH").press()
        session.findById("wnd[1]/tbar[0]/btn[23]").press()
        
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = str(self.data_dir / "AnalisePlanoCorte")
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "OrdensConsulta.txt"
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        
        # Exporta
        grid = session.findById("wnd[0]/usr/shell/shellcont/shell")
        grid.pressToolbarContextButton("&MB_EXPORT")
        grid.selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = str(self.data_dir / "AnalisePlanoCorte" / "BasesSAP")
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "BasePlanoCorte.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        logger.info("Exportação de planos de corte concluída.")

    def execute_all_multithreaded(self):
        """Orquestra a extração paralela usando Threads para maximizar a performance no SAP GUI."""
        logger.info("Iniciando extrações paralelas de relatórios ERP...")
        
        # Fase 1: COOIS e Mensagens de Exceção (Executam em paralelo)
        thread1 = threading.Thread(target=self.extract_coois)
        thread2 = threading.Thread(target=self.extract_exception_messages)
        
        thread1.start()
        thread2.start()
        
        thread1.join()
        thread2.join()
        
        # Carrega dados do COOIS gerado localmente para extrair IDs de filtros
        coois_path = self.path_sap / "COOIS.xlsx"
        if coois_path.exists():
            df_coois = pd.read_excel(coois_path)
            df_coois["Obra"].drop_duplicates().to_csv(self.path_consult / "Obras.txt", index=False, header=False)
            
            ord_pco = df_coois[df_coois["Tipo de ordem"] == "ZAAA"][["Ordem"]].reset_index(drop=True)
            ord_pco["Ordem"].drop_duplicates().to_csv(self.path_consult / "OrdensPcoCoois.txt", index=False, header=False)
            
            df_coois["Nº do material"].drop_duplicates().to_csv(self.path_consult / "MateriaisCOOIS.txt", index=False, header=False)
            
            kits_filter = ("1", "5", "X99")
            ignored_mrp = "120"
            mask = (df_coois["Planejador MRP"].astype(str).str.startswith(kits_filter, na=False)) & (df_coois["Planejador MRP"].astype(str) != ignored_mrp)
            df_coois[mask]["Elemento PEP"].drop_duplicates().to_csv(self.path_consult / "PepCOOIS.txt", index=False, header=False)
            
        # Fase 2: Demais tabelas dependentes (Executam em paralelo)
        threads = [
            threading.Thread(target=self.extract_material_master),
            threading.Thread(target=self.extract_project_characteristics),
            threading.Thread(target=self.extract_quality_claims),
            threading.Thread(target=self.extract_wbs_elements),
            threading.Thread(target=self.extract_coois_components)
        ]
        
        for t in threads:
            t.start()
            
        for t in threads:
            t.join()
            
        logger.info("Todas as execuções de extração paralela SAP concluídas.")


# =====================================================================
# CARREGADOR E PIPELINE DE DADOS (MODULAR E ANÔNIMO)
# =====================================================================
class DataLoader:
    """Classe responsável pelo carregamento seguro de arquivos de bases do SAP."""
    
    def __init__(self, data_dir: Path):
        self.path_sap = data_dir / "BasesSAP"
        
    def _read_excel_safe(self, filename: str, **kwargs) -> pd.DataFrame:
        file_path = self.path_sap / filename
        try:
            return pd.read_excel(file_path, **kwargs)
        except FileNotFoundError:
            logger.error(f"Arquivo não encontrado: {file_path}")
            return pd.DataFrame()
        except Exception as e:
            logger.error(f"Erro inesperado ao carregar {filename}: {e}")
            return pd.DataFrame()

    def load_coois(self) -> pd.DataFrame:
        return self._read_excel_safe(
            "COOIS.xlsx",
            dtype={
                "Ordem": str,
                "Respon.ctrl.produção": str,
                "Obra": str,
                "Elemento PEP": str,
                "Nº do material": str,
                "Criado por": str,
                "Prioridade": str
            }
        )

    def load_coois_comp(self) -> pd.DataFrame:
        return self._read_excel_safe(
            "CooisCompPCO.xlsx",
            usecols=["Ordem", "Material", "Texto breve material"],
            dtype={"Ordem": str, "Material": str, "Texto breve material": str}
        )

    def load_mara(self) -> pd.DataFrame:
        return self._read_excel_safe("MARA.xlsx", dtype=str)

    def load_exception_messages(self) -> pd.DataFrame:
        return self._read_excel_safe(
            "ExceptionMessages.xlsx",
            dtype={
                "Mensagem de exceção": str,
                "Mensagem de exceção.1": str,
                "Mensagem de exceção.2": str,
                "Mensagem de exceção.3": str,
                "Respon.ctrl.produção": str
            }
        )

    def load_quality_claims(self) -> pd.DataFrame:
        return self._read_excel_safe(
            "QualityClaims.xlsx",
            dtype={"QCR": str, "Obra": str, "O.V.": str, "N. Pedido": str}
        )

    def load_project_characteristics(self) -> pd.DataFrame:
        return self._read_excel_safe("ProjectCharacteristics.xlsx", dtype=str)

    def load_prps(self) -> pd.DataFrame:
        return self._read_excel_safe("prps_docs_esp.xlsx")


# =====================================================================
# PROCESSADORES DE COMPONENTES DE NEGÓBIO
# =====================================================================
class COOISProcessor:
    """Realiza a normalização e classificação das Ordens extraídas do COOIS."""
    
    def __init__(self, df_coois: pd.DataFrame, df_prps: pd.DataFrame, df_coois_comp: pd.DataFrame, data_dir: Path):
        self.df_coois = df_coois.copy() if not df_coois.empty else pd.DataFrame()
        self.df_prps = df_prps.copy() if not df_prps.empty else pd.DataFrame()
        self.df_coois_comp = df_coois_comp.copy() if not df_coois_comp.empty else pd.DataFrame()
        self.data_dir = data_dir
        
        self.mrp_planners_map = {
            "001": "DESENHO",
            "002": "USINAGEM",
            "003": "LASER",
            "004": "CORTE_DOBRA",
            "005": "SOLDA",
            "006": "DOBRADICA",
            "007": "PINTURA",
            "008": "MONTAGEM_MEC",
            "009": "MONTAGEM_ELT",
            "011": "MONTAGEM_ELT"
        }
        
        self.order_types_map = {
            "ZAAA": "PCO",
            "ZBBB": "PTE",
            "ZCC": "EC"
        }

    def process(self) -> pd.DataFrame:
        if self.df_coois.empty:
            return pd.DataFrame()
            
        self.df_coois["Respon.ctrl.produção"] = self.df_coois["Respon.ctrl.produção"].str.zfill(3)
        
        esp_prefixes = ("1", "5", "X99")
        ignored_val = "120"
        
        mask_esp = (self.df_coois["Planejador MRP"].astype(str).str.startswith(esp_prefixes, na=False)) & (self.df_coois["Planejador MRP"].astype(str) != ignored_val)
        
        df_coois_n_esp = self.df_coois[~mask_esp]
        df_coois_esp = self.df_coois[mask_esp].copy()
        
        if not df_coois_esp.empty and not self.df_prps.empty:
            prps_map = self.df_prps.set_index("Elemento PEP")["Campo do usuário data 2 elemento PEP"]
            df_coois_esp["Data Tarefa de Planejamento"] = df_coois_esp["Elemento PEP"].map(prps_map, na_action='ignore')
        else:
            df_coois_esp["Data Tarefa de Planejamento"] = np.nan
            
        self.df_coois = pd.concat([df_coois_n_esp, df_coois_esp], ignore_index=False)
        self.df_coois["Data Entrada Ordem"] = pd.to_datetime(datetime.today().date())
        
        if not self.df_coois_comp.empty:
            self.df_coois.loc[self.df_coois["Tipo de ordem"] == "ZAAA", "Nº do material"] = self.df_coois["Ordem"].map(self.df_coois_comp.groupby("Ordem")["Material"].first())
            self.df_coois.loc[self.df_coois["Tipo de ordem"] == "ZAAA", "Texto breve material"] = self.df_coois["Ordem"].map(self.df_coois_comp.groupby("Ordem")["Texto breve material"].first())
            
        self.df_coois["Data de conclusão base"] = pd.to_datetime(self.df_coois["Data de conclusão base"], errors='coerce')
        limit_date = pd.to_datetime(datetime.today().date() - timedelta(weeks=1))
        self.df_coois["Status Ordem"] = np.where(self.df_coois["Data de conclusão base"] < limit_date, "Atraso", "OnTime")
        
        self.define_responsavel()
        
        consolidated_path = self.data_dir / "Consolidados" / "coois_stack.parquet"
        self.df_coois.to_parquet(consolidated_path, index=False)
        return self.df_coois

    def define_responsavel(self):
        resp_10 = self.df_coois['Respon.ctrl.produção'].astype(str).str.contains("10")
        kit_3 = self.df_coois['Planejador MRP'].astype(str).str.contains("3")
        
        condlist = [
            (resp_10 & kit_3),
            (resp_10 & ~kit_3),
            (~resp_10)
        ]
        
        choices = [
            "MONTAGEM_ELT",
            "MONTAGEM_MEC",
            self.df_coois['Respon.ctrl.produção'].map(self.mrp_planners_map)
        ]
        
        self.df_coois['Planejador'] = np.select(condlist, choices, default=None)
        
        self.df_coois.loc[self.df_coois["Tipo de ordem"] == "ZDDD", "Planejador"] = "ZDDD"
        self.df_coois.loc[self.df_coois["Tipo de ordem"].isin(["ZAAA", "ZBBB", "ZCC"]), "Planejador"] = self.df_coois["Tipo de ordem"].map(self.order_types_map)


class ExceptionMessageProcessor:
    """Processa e consolida as mensagens de exceção da transação de planejamento."""
    
    def __init__(self, df_exception_messages: pd.DataFrame, data_dir: Path, calendar: BusinessCalendar):
        self.df_exception_messages = df_exception_messages.copy() if not df_exception_messages.empty else pd.DataFrame()
        self.data_dir = data_dir
        self.calendar = calendar
        
        self.planner_deadlines_map = {
            "001": 2, "002": 2, "003": 2, "004": 2,
            "005": 3, "006": 2, "007": 2, "008": 5,
            "009": 5, "010": 5, "011": 3, "030": 2
        }

    def process(self) -> pd.DataFrame:
        if self.df_exception_messages.empty:
            return pd.DataFrame()
            
        self.df_exception_messages = self.df_exception_messages[self.df_exception_messages["Elemento MRP"] == "OrdProduç."].copy()
        
        for col in ["Data", "Dta.reprogramação", "Data MRP", "Data rem./fim base"]:
            if col in self.df_exception_messages.columns:
                self.df_exception_messages[col] = pd.to_datetime(self.df_exception_messages[col], errors="coerce")
                
        self.df_exception_messages["Nº elemento MRP"] = self.df_exception_messages["Nº elemento MRP"].astype(str)
        self.df_exception_messages["Data Entrada Msg Exc"] = pd.to_datetime(datetime.today().date())
        
        mask_exc_15 = (
            (self.df_exception_messages["Mensagem de exceção.1"] == "15") |
            (self.df_exception_messages["Mensagem de exceção.2"] == "15") |
            (self.df_exception_messages["Mensagem de exceção.3"] == "15")
        )
        self.df_exception_messages.loc[mask_exc_15, "Data Entrada Msg Exc 15"] = pd.to_datetime(datetime.today().date())
        
        today_str = datetime.today().strftime('%d_%m_%Y')
        self.df_exception_messages.to_parquet(self.data_dir / "Historicos" / "ExceptionMessages" / "SAP" / f"{today_str}.parquet", index=False)
        
        self.df_exception_messages.dropna(subset=["Respon.ctrl.produção"], inplace=True)
        self.df_exception_messages["Respon.ctrl.produção"] = self.df_exception_messages["Respon.ctrl.produção"].str.zfill(3)
        
        self.df_exception_messages["DiasPrazos"] = self.df_exception_messages["Respon.ctrl.produção"].map(self.planner_deadlines_map).fillna(0).astype(int)
        
        self.df_exception_messages["Prazo"] = pd.Series(pd.NaT, index=self.df_exception_messages.index, dtype="datetime64[ns]")
        for (date, days), group in self.df_exception_messages.groupby(["Data Entrada Msg Exc", "DiasPrazos"]):
            if pd.notna(date) and days > 0:
                calculated_date = self.calendar.soma_dias_uteis(date, int(days))
                self.df_exception_messages.loc[group.index, "Prazo"] = calculated_date
                
        self.df_exception_messages["Prazo"] = pd.to_datetime(self.df_exception_messages["Prazo"])
        
        nvl_1 = self.df_exception_messages[["Nº elemento MRP", "Material", "Dta.reprogramação", "Data Entrada Msg Exc", "Data Entrada Msg Exc 15", "Mensagem de exceção.1", "Prazo"]].rename(columns={"Mensagem de exceção.1": "Mensagem de exceção"})
        nvl_2 = self.df_exception_messages[["Nº elemento MRP", "Material", "Dta.reprogramação", "Data Entrada Msg Exc", "Data Entrada Msg Exc 15", "Mensagem de exceção.3", "Prazo"]].rename(columns={"Mensagem de exceção.3": "Mensagem de exceção"})
        
        df_stack = pd.concat([nvl_1, nvl_2], ignore_index=True).dropna(subset=["Mensagem de exceção"])
        df_stack.to_csv(self.data_dir / "Historicos" / "ExceptionMessages" / "PrePrecessado" / f"{today_str}.csv", encoding="utf-8", index=False)
        
        df_stack.loc[df_stack["Mensagem de exceção"] == "07", "Msg 07"] = df_stack["Prazo"]
        df_stack.loc[df_stack["Mensagem de exceção"] == "10", "Msg 10"] = df_stack["Prazo"]
        df_stack.loc[df_stack["Mensagem de exceção"] == "15", "Msg 15"] = df_stack["Prazo"]
        df_stack.loc[~df_stack["Mensagem de exceção"].isin(["07", "10", "15"]), "Msg 20"] = df_stack["Prazo"]
        
        df_stack.drop(columns=["Mensagem de exceção", "Prazo"], axis=1, inplace=True, errors='ignore')
        
        df_final = df_stack.groupby("Nº elemento MRP", as_index=False).agg({
            "Dta.reprogramação": "min",
            "Data Entrada Msg Exc": "min",
            "Msg 07": "min",
            "Msg 10": "min",
            "Msg 15": "min",
            "Msg 20": "min"
        })
        
        df_final["minDeadLine"] = df_final[['Msg 07', 'Msg 10', 'Msg 15', 'Msg 20']].min(axis=1)
        df_final.rename(columns={"Nº elemento MRP": "Ordem"}, inplace=True)
        
        self.df_exception_messages.to_parquet(self.data_dir / "Historicos" / "ExceptionMessages" / "Tratado" / f"{today_str}.parquet", index=False)
        df_final.to_parquet(self.data_dir / "Consolidados" / "msg_exc_stack.parquet", index=False)
        return df_final


class QualityControlProcessor:
    """Trata informações de Garantias e Não Conformidades de Qualidade (QCR)."""
    
    def __init__(self, df_quality_claims: pd.DataFrame, data_dir: Path):
        self.df_quality_claims = df_quality_claims.copy() if not df_quality_claims.empty else pd.DataFrame()
        self.data_dir = data_dir

    def process(self) -> pd.DataFrame:
        if self.df_quality_claims.empty:
            return pd.DataFrame()
            
        self.df_quality_claims = self.df_quality_claims[[
            'Obra', 'QCR', 'O.V.', 'N. Pedido', 'Material',
            'Desc. Material', 'Quantidade', 'Dt. Criação', 
            'Dt. Chegada', 'Status'
        ]].copy()
        
        excel_out = self.data_dir / "BasesFinaisConsulta" / "quality_claims.xlsx"
        parquet_out = self.data_dir / "Consolidados" / "NaoConformidade_stack.parquet"
        
        if excel_out.exists():
            os.remove(excel_out)
            time.sleep(0.5)
            
        self.df_quality_claims.to_excel(excel_out, index=False)
        self.df_quality_claims.to_parquet(parquet_out, index=False)
        return self.df_quality_claims


class ProjectCharacteristicsProcessor:
    """Normaliza as características técnicas coletadas por projeto/obra."""
    
    def __init__(self, df_project_characteristics: pd.DataFrame, data_dir: Path):
        self.df_project_characteristics = df_project_characteristics.copy() if not df_project_characteristics.empty else pd.DataFrame()
        self.data_dir = data_dir

    def process(self) -> pd.DataFrame:
        if self.df_project_characteristics.empty:
            return pd.DataFrame()
            
        for col in ["Linha", "Cabina", "Modelo QC"]:
            if col in self.df_project_characteristics.columns:
                self.df_project_characteristics[col] = self.df_project_characteristics[col].astype(str).str.replace(".0", "", regex=False)
                self.df_project_characteristics[col] = self.df_project_characteristics[col].replace(["nan", "None", ""], np.nan)
                
        self.df_project_characteristics.to_parquet(self.data_dir / "Consolidados" / "project_characteristics.parquet", index=False)
        return self.df_project_characteristics


class ResponsibleStaffProcessor:
    """Processa feedbacks dos planejadores e analisa causas raiz de ordens em atraso."""
    
    def __init__(self, data_dir: Path):
        self.data_dir = data_dir
        self.path_consult = data_dir / "BasesFinaisConsulta"
        self.hist_dir = data_dir / "Historicos" / "Dados Responsaveis"

    def _get_newer_file(self) -> Optional[Path]:
        files = [f for f in self.path_consult.iterdir() if f.is_file() and "MestreOrdens" in f.name]
        if not files:
            return None
        return max(files, key=os.path.getctime)

    def process(self) -> pd.DataFrame:
        newer_file = self._get_newer_file()
        if not newer_file:
            logger.warning("Nenhum arquivo 'MestreOrdens' anterior encontrado para consolidar responsáveis.")
            return pd.DataFrame()
            
        df = pd.read_excel(newer_file, dtype={"Ordem": str, "Respon.ctrl.produção": str, "Criado por": str})
        df["Respon.ctrl.produção"] = df["Respon.ctrl.produção"].str.zfill(3)
        df["Last Modification"] = datetime.fromtimestamp(newer_file.stat().st_mtime).date()
        df["Motivo Micro ord atraso"] = df["Motivo Micro ord atraso"].astype(str)
        
        df.replace("nan", np.nan, inplace=True)
        
        cond = (
            df["Motivo Macro ord atraso"].notna() &
            df["Msg 07"].notna() &
            df["Msg 10"].isna() &
            df["Msg 15"].isna() &
            df["Msg 20"].isna() &
            df["Ação msg exc"].isna()
        )
        df.loc[cond, "Ação msg exc"] = "Follow-up arraste"
        df.loc[cond, "Evidência msg exc"] = df.loc[cond, "Motivo Macro ord atraso"].astype(str)
        
        df["Planejador"] = df["Planejador"].astype(str)
        df["Criado por"] = df["Criado por"].astype(str).str.zfill(8)
        df["Obra"] = df["Obra"].astype(str)
        df["Tipo de ordem"] = df["Tipo de ordem"].astype(str).str.zfill(3)
        df["Ordem"] = df["Ordem"].astype(str).str.zfill(7)
        df["Data Tratamento"] = pd.to_datetime(df["Data Tratamento"], errors="coerce")
        
        for col in df.columns:
            df[col] = df[col].astype(str).replace("nan", np.nan)
            
        df.loc[df["Evidência msg exc"].str.contains("faltante, prazo de chegada", na=False), "Evidência msg exc"] = np.nan
        df.loc[df["Evidência msg exc"].str.contains("materiais faltantes, prazo de chegada", na=False), "Evidência msg exc"] = np.nan
        df.loc[df["Evidência msg exc"].str.contains("faltante, sem prazo de chegada", na=False), "Evidência msg exc"] = np.nan
        df.loc[df["Evidência msg exc"].str.contains("materiais faltantes, sem prazo de chegada", na=False), "Evidência msg exc"] = np.nan
        
        df.loc[(df["Evidência msg exc"].isna()) & (df["Ação msg exc"] == "Follow-up arraste"), "Ação msg exc"] = np.nan
        
        today_str = datetime.today().strftime('%d_%m_%Y')
        df.to_parquet(self.hist_dir / f"{today_str}.parquet", index=False)
        return df


# =====================================================================
# AUXILIARES DE PREENCHIMENTO AUTOMÁTICO (REGRAS DE NEGÓCIO)
# =====================================================================
class MissingItemsAnalyzer:
    """Cruza ordens em aberto com prazos de chegada de materiais faltantes."""
    
    def __init__(self, df_mestre: pd.DataFrame, data_dir: Path):
        self.df_mestre = df_mestre.copy()
        self.lack_list_dir = data_dir / "Base_Faltas"
        
    def process(self) -> pd.DataFrame:
        lack_file = self.lack_list_dir / "Lista de Faltas DEPM.csv"
        if not lack_file.exists():
            logger.warning("Base de Lista de Faltas não encontrada.")
            return self.df_mestre
            
        df_lack = pd.read_csv(lack_file, usecols=["Material", "Ordem", "Prazo", "Motivo", "Impacto"], dtype=str)
        df_lack = df_lack[df_lack["Ordem"].isin(self.df_mestre["Ordem"].unique())]
        df_lack = df_lack[df_lack["Impacto"] == "Impacto"].copy()
        df_lack["Prazo"] = pd.to_datetime(df_lack["Prazo"], errors='coerce')
        
        temp_list = []
        for order_id, group in df_lack.groupby("Ordem"):
            temp_list.append({
                "Ordem": order_id,
                "Material": group["Material"].iloc[0],
                "Materiais": len(group["Material"]),
                "Prazo": group["Prazo"].max()
            })
            
        if not temp_list:
            return self.df_mestre
            
        df_aggregated = pd.DataFrame(temp_list)
        
        def _gera_texto(row):
            prazo_str = "sem prazo" if pd.isnull(row['Prazo']) else row['Prazo'].strftime("%d/%m/%Y")
            qty = row['Materiais']
            mat = row['Material']
            if prazo_str != "sem prazo":
                return f"Ordem com {mat} faltante, prazo de chegada '{prazo_str}'." if qty == 1 else f"Ordem com {qty} materiais faltantes, prazo de chegada '{prazo_str}'."
            else:
                return f"Ordem com {mat} faltante, sem prazo de chegada." if qty == 1 else f"Ordem com {qty} materiais faltantes, sem prazo de chegada."
                
        df_aggregated["Texto ListaFaltas"] = df_aggregated.apply(_gera_texto, axis=1)
        
        map_text = df_aggregated.set_index("Ordem")["Texto ListaFaltas"]
        mask_evid = (
            self.df_mestre["Ordem"].isin(map_text.index) &
            self.df_mestre["Msg 07"].notna() &
            self.df_mestre["Msg 10"].isna() &
            self.df_mestre["Msg 15"].isna() &
            self.df_mestre["Msg 20"].isna() &
            self.df_mestre["Evidência msg exc"].isna()
        )
        self.df_mestre.loc[mask_evid, "Evidência msg exc"] = self.df_mestre.loc[mask_evid, "Ordem"].map(map_text)
        
        mask_action = (
            self.df_mestre["Evidência msg exc"].str.contains("Ordem", na=False) &
            self.df_mestre["Ação msg exc"].isna()
        )
        self.df_mestre.loc[mask_action, "Ação msg exc"] = "Follow-up arraste"
        return self.df_mestre


class ReprogrammingPastAnalyzer:
    """Identifica quando a reprogramação recomendada do ERP está no passado."""
    
    def __init__(self, df_mestre: pd.DataFrame):
        self.df_mestre = df_mestre.copy()
        
    def process(self) -> pd.DataFrame:
        self.df_mestre.loc[self.df_mestre["Evidência msg exc"].astype(str).str.contains("Data de reprogramação sugerida esta no passado", na=False), ["Evidência msg exc", "Ação msg exc"]] = np.nan
        
        mask = (
            (self.df_mestre["Dta.reprogramação"] < datetime.today()) &
            (self.df_mestre["Msg 15"].notna() | self.df_mestre["Msg 10"].notna()) &
            (self.df_mestre["Ação msg exc"].isna())
        )
        
        self.df_mestre.loc[mask, "Ação msg exc"] = "Manter na data"
        self.df_mestre.loc[mask, "Evidência msg exc"] = "Data de reprogramação sugerida esta no passado ('" + self.df_mestre.loc[mask, "Dta.reprogramação"].astype(str) + "')"
        return self.df_mestre


class StatusCNPAAnalyzer:
    """Preenche ações específicas para ordens contendo o status bloqueante CNPA."""
    
    def __init__(self, df_mestre: pd.DataFrame):
        self.df_mestre = df_mestre.copy()
        
    def process(self) -> pd.DataFrame:
        self.df_mestre.loc[self.df_mestre["Evidência msg exc"].astype(str).str.contains("O Status CNPA impossibilita a alteração da data", na=False), ["Evidência msg exc", "Ação msg exc"]] = np.nan
        
        mask = (
            (self.df_mestre["Status do sistema"].astype(str).str.contains("CNPA")) &
            (self.df_mestre["Msg 10"].notna() | self.df_mestre["Msg 15"].notna()) &
            (self.df_mestre["Ação msg exc"].isna())
        )
        self.df_mestre.loc[mask, "Ação msg exc"] = "Manter na data"
        self.df_mestre.loc[mask, "Evidência msg exc"] = "O Status CNPA impossibilita a alteração da data."
        return self.df_mestre


class CuttingPlanAnalyzer:
    """Preenche evidências associadas aos planos de corte ativos."""
    
    def __init__(self, df_mestre: pd.DataFrame, data_dir: Path):
        self.df_mestre = df_mestre.copy()
        self.data_dir = data_dir
        self.path_plano = data_dir / "AnalisePlanoCorte"
        self.parar_script = False
        
    def process(self) -> pd.DataFrame:
        hist_file = self.path_plano / "BasesSAP" / "Historicos de planos de corte.xlsx"
        if not hist_file.exists():
            logger.warning("Histórico de planos de corte não localizado.")
            return self.df_mestre
            
        df_hist = pd.read_excel(hist_file, dtype=str)
        
        df_to_query = self.df_mestre[~self.df_mestre["Ordem"].isin(df_hist["Ordem"].unique())].copy()
        if df_to_query.empty:
            logger.info("Nenhuma ordem nova para consulta de plano de corte.")
            return self.df_mestre
            
        df_to_query.dropna(subset=["minDeadLine"], inplace=True)
        df_to_query["Ordem"].drop_duplicates().to_csv(self.path_plano / "OrdensConsulta.txt", header=False, index=False)
        
        base_plano_file = self.path_plano / "BasesSAP" / "BasePlanoCorte.xlsx"
        if not base_plano_file.exists():
            logger.warning("Relatório SAP de planos de corte não foi gerado.")
            return self.df_mestre
            
        df_corte = pd.read_excel(base_plano_file, usecols=["Ordem", "Programa de corte"], dtype=str)
        
        temp_corte = []
        for order_id, group in df_corte.groupby("Ordem"):
            temp_corte.append({
                "Ordem": order_id,
                "Planos de corte": ", ".join(group["Programa de corte"].tolist())
            })
            
        df_corte_grouped = pd.DataFrame(temp_corte)
        df_corte_grouped["Texto Plano de Corte"] = df_corte_grouped.apply(
            lambda r: f"Ordem com plano(s) de corte {r['Planos de corte']} ", axis=1
        )
        
        df_hist_updated = pd.concat([df_corte_grouped, df_hist], ignore_index=True)
        df_hist_updated[["Ordem", "Planos de corte", "Texto Plano de Corte"]].to_excel(hist_file, index=False)
        
        map_text = df_hist_updated.set_index("Ordem")["Texto Plano de Corte"]
        mask_evid = (
            self.df_mestre["Ordem"].isin(map_text.index) &
            self.df_mestre["Msg 15"].notna()
        )
        self.df_mestre.loc[mask_evid, "Evidência msg exc"] = self.df_mestre.loc[mask_evid, "Ordem"].map(map_text)
        
        mask_action = (
            self.df_mestre["Evidência msg exc"].astype(str).str.contains("Ordem", na=False)
        )
        self.df_mestre.loc[mask_action, "Ação msg exc"] = "Manter na data"
        
        return self.df_mestre


# =====================================================================
# CONSOLIDADOR DO MESTRE DE ORDENS
# =====================================================================
class OrderConsolidator:
    """Consolida as informações normalizadas, histórico anterior e ações recomendadas."""
    
    def __init__(self, df_coois: pd.DataFrame, df_msn_exc: pd.DataFrame, df_project_characteristics: pd.DataFrame, df_mara: pd.DataFrame, df_responsaveis: pd.DataFrame, data_dir: Path):
        self.df_coois = df_coois.copy()
        self.df_msn_exc = df_msn_exc.copy()
        self.df_project_characteristics = df_project_characteristics.copy()
        self.df_mara = df_mara.copy()
        self.df_responsaveis = df_responsaveis.copy()
        self.data_dir = data_dir
        
        self.mestre_dir = data_dir / "Historicos" / "Mestre de Ordens"
        self.treated_dir = data_dir / "Historicos" / "Dados tratados"
        self.final_query_dir = data_dir / "BasesFinaisConsulta"
        
        self.gabarito_path = data_dir / "Consolidados" / "historico_consolidado_acoes.json"

    def _get_sorted_files(self) -> List[Path]:
        files = [f for f in self.mestre_dir.iterdir() if f.is_file() and f.suffix == ".parquet"]
        files.sort(key=lambda x: x.stat().st_mtime, reverse=True)
        return files

    def _get_most_recent_file_before_today(self) -> Optional[Path]:
        today = datetime.now().date()
        for f in self._get_sorted_files():
            mtime = datetime.fromtimestamp(f.stat().st_mtime).date()
            if mtime < today:
                return f
        return None

    def consolidate(self) -> pd.DataFrame:
        df_new = self.df_coois.merge(self.df_msn_exc, on="Ordem", how="left")
        
        if not self.df_project_characteristics.empty:
            df_new = df_new.merge(self.df_project_characteristics, on="Obra", how="left")
            
        if not self.df_mara.empty:
            df_new["Kit/Planej. MRP"] = df_new["Nº do material"].map(self.df_mara.set_index("Material")["Grupo materiais ME"])
        else:
            df_new["Kit/Planej. MRP"] = np.nan
            
        cols_default = [
            'Planejador', 'Ordem', 'Tipo de ordem', 'Respon.ctrl.produção', 'Obra',
            'Elemento PEP', 'Linha', 'Cabina', 'Modelo QC', 'Nº do material',
            'Texto breve material', 'Kit/Planej. MRP', 'Data início (prog.)', 'Data de conclusão base',
            'Data Tarefa de Planejamento', 'Quantidade da ordem (GMEIN)', 'Qtd.confirmada (GMEIN)',
            'Qtd.fornecida (GMEIN)', 'Status do sistema', 'Status Ordem', 'Motivo Macro ord atraso',
            'Motivo Micro ord atraso', 'Data Entrada Ordem', 'Criado por', 'Depósito', 'Prioridade',
            'Planejador MRP', 'Dta.reprogramação', 'Data Entrada Msg Exc', 'Msg 07', 'Msg 10', 'Msg 15',
            'Msg 20', 'minDeadLine', "Ação msg exc", "Evidência msg exc", "Fonte", "Data Tratamento", "Prazo"
        ]
        
        for col in cols_default:
            if col not in df_new.columns:
                df_new[col] = np.nan
                
        df_new = df_new[cols_default].copy()
        
        yesterday_file = self._get_most_recent_file_before_today()
        if yesterday_file:
            df_yesterday = pd.read_parquet(yesterday_file)
            df_yesterday = df_yesterday[df_yesterday["minDeadLine"].notna()].copy()
            
            valid_days = pd.merge(
                df_yesterday[["Ordem", "Msg 07", "Msg 10", "Msg 15", "Msg 20"]],
                df_new[["Ordem", "Msg 07", "Msg 10", "Msg 15", "Msg 20"]],
                on="Ordem", suffixes=("_ontem", "_hoje")
            )
            
            for msg_col in ["07", "10", "15", "20"]:
                mask_removed = (
                    valid_days[f"Msg {msg_col}_ontem"].notna() &
                    valid_days[f"Msg {msg_col}_hoje"].isna()
                )
                if not mask_removed.empty:
                    removed_orders = valid_days.loc[mask_removed, "Ordem"]
                    df_yesterday.loc[df_yesterday["Ordem"].isin(removed_orders), f"Msg {msg_col}"] = np.nan
            
            df_new = pd.concat([df_new, df_yesterday], ignore_index=True)
            
        df_new["Ordem"] = df_new["Ordem"].astype(str).str.zfill(7)
        df_new["Respon.ctrl.produção"] = df_new["Respon.ctrl.produção"].astype(str).str.zfill(3)
        df_new["Obra"] = df_new["Obra"].astype(str).str.zfill(6)
        
        df_grouped = df_new.groupby(['Planejador', 'Ordem', 'Texto breve material'], as_index=False).agg({
            'Nº do material': "first",
            'Respon.ctrl.produção': "first",
            'Tipo de ordem': "first",
            'Obra': "first",
            'Depósito': "first",
            'Kit/Planej. MRP': "first",
            'Linha': "first",
            'Cabina': "first",
            'Modelo QC': "first",
            'Elemento PEP': "first",
            'Data início (prog.)': "max",
            'Data de conclusão base': "max",
            'Data Tarefa de Planejamento': "max",
            'Quantidade da ordem (GMEIN)': "min",
            'Qtd.confirmada (GMEIN)': "max",
            'Qtd.fornecida (GMEIN)': "max",
            'Status do sistema': "first",
            'Status Ordem': "first",
            'Motivo Macro ord atraso': "last",
            'Motivo Micro ord atraso': "last",
            'Prazo': "max",
            'Data Entrada Ordem': "min",
            'Criado por': "first",
            'Prioridade': "first",
            'Planejador MRP': "first",
            'Dta.reprogramação': "max",
            'Data Entrada Msg Exc': "min",
            'Msg 07': "min",
            'Msg 10': "min",
            'Msg 15': "min",
            'Msg 20': "min",
            'minDeadLine': "min",
            "Ação msg exc": "last",
            "Evidência msg exc": "last",
            "Fonte": "last",
            "Data Tratamento": "max"
        })
        
        df_grouped["minDeadLine"] = df_grouped[['Msg 07', 'Msg 10', 'Msg 15', 'Msg 20']].min(axis=1)
        
        df_grouped["minDeadLine"] = pd.to_datetime(df_grouped["minDeadLine"])
        df_grouped["Status"] = "OnTime"
        df_grouped.loc[(df_grouped["minDeadLine"].notna()) & (df_grouped["minDeadLine"] < pd.to_datetime(datetime.today().date())), "Status"] = "Atraso"
        
        if self.gabarito_path.exists():
            try:
                df_gab = pd.read_json(self.gabarito_path)
                if not df_gab.empty:
                    df_gab["Ordem"] = df_gab["Ordem"].astype(str).str.zfill(7)
                    map_action = df_gab.set_index("Ordem")["Ação msg exc"].dropna()
                    map_evidence = df_gab.set_index("Ordem")["Evidência msg exc"].dropna()
                    
                    df_grouped["Ação msg exc"] = df_grouped["Ordem"].map(map_action).fillna(df_grouped["Ação msg exc"])
                    df_grouped["Evidência msg exc"] = df_grouped["Ordem"].map(map_evidence).fillna(df_grouped["Evidência msg exc"])
            except Exception as e:
                logger.error(f"Erro ao ler gabarito histórico: {e}")
                
        df_grouped.loc[df_grouped["minDeadLine"].isna(), ["Ação msg exc", "Evidência msg exc"]] = np.nan
        
        self.valida_e_salva_tratamentos(df_grouped)
        return df_grouped

    def valida_e_salva_tratamentos(self, df_mestre: pd.DataFrame):
        today_str = datetime.today().strftime('%d_%m_%Y')
        df_active = df_mestre[df_mestre["minDeadLine"].notna()].copy()
        
        df_melted = pd.melt(
            df_active,
            id_vars=["Ordem", "Ação msg exc", "Evidência msg exc"],
            value_vars=["Msg 07", "Msg 10", "Msg 15", "Msg 20"]
        ).rename(columns={"variable": "Mensagem", "value": "Prazo"}).dropna(subset=["Prazo"])
        
        df_melted["Mensagem"] = df_melted["Mensagem"].apply(lambda x: x[-2:])
        df_melted["Data de tratamento"] = datetime.today().strftime("%d/%m/%Y")
        
        df_melted.to_excel(self.treated_dir / f"{today_str}.xlsx", index=False)

    def save_output(self, df: pd.DataFrame):
        from openpyxl import load_workbook
        from openpyxl.worksheet.datavalidation import DataValidation
        
        today_str = datetime.today().strftime("%d_%m_%Y")
        model_file = self.final_query_dir / "Modelo" / "ArquivoModelo.xlsx"
        output_file = self.final_query_dir / f"MestreOrdens_{today_str}.xlsx"
        
        logger.info("Escrevendo os resultados no arquivo modelo Excel final...")
        
        if not model_file.exists():
            df.to_excel(output_file, index=False)
            df.to_parquet(self.mestre_dir / f"{today_str}.parquet", index=False)
            logger.info("Saída gerada no formato bruto devido a ausência de template formatado.")
            return
            
        workbook = load_workbook(filename=model_file)
        sheet = workbook['Mestre Ordens']
        
        actions_list = [
            "Criar ordem de produção/Converter OrdPla",
            "Alteração de data (postergação/antecipação)",
            "Encerrar ordem de produção/OrdPla",
            "Manter na data",
            "Follow-up arraste",
            "Avaliar aproveitamento de estoque"
        ]
        
        formula = '"' + ','.join(actions_list) + '"'
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        sheet.add_data_validation(dv)
        
        start_row = 2
        end_row = start_row + len(df) - 1
        interval = f"AJ{start_row}:AJ{end_row}"
        dv.add(interval)
        
        for r_idx, row in enumerate(df.itertuples(index=False), start=start_row):
            for c_idx, val in enumerate(row, start=1):
                if pd.isnull(val):
                    cell_val = None
                elif isinstance(val, (datetime, pd.Timestamp)):
                    cell_val = val.to_pydatetime()
                else:
                    cell_val = val
                sheet.cell(row=r_idx, column=c_idx, value=cell_val)
                
        workbook.save(filename=output_file)
        df.to_parquet(self.mestre_dir / f"{today_str}.parquet", index=False)
        logger.info(f"Relatório Mestre final exportado com sucesso para: {output_file}")


# =====================================================================
# INTERFACE PRINCIPAL E ORQUESTRAÇÃO
# =====================================================================
class App:
    """Classe principal/Orquestrador do processo de consolidação de Ordens."""
    
    def __init__(self, data_dir: str, mode: str):
        self.data_dir = Path(data_dir)
        self.mode = mode
        
    def run(self):
        logger.info(f"Inicializando pipeline em modo: {self.mode.upper()}")
        
        # Garante a criação de todos os diretórios do ecossistema de automação
        for p in [
            self.data_dir / "BasesSAP",
            self.data_dir / "BaseConsulta",
            self.data_dir / "Consolidados",
            self.data_dir / "Historicos" / "ExceptionMessages" / "SAP",
            self.data_dir / "Historicos" / "ExceptionMessages" / "PrePrecessado",
            self.data_dir / "Historicos" / "ExceptionMessages" / "Tratado",
            self.data_dir / "Historicos" / "Mestre de Ordens",
            self.data_dir / "Historicos" / "Dados tratados",
            self.data_dir / "Historicos" / "Dados Responsaveis",
            self.data_dir / "BasesFinaisConsulta",
            self.data_dir / "BasesFinaisConsulta" / "Modelo",
            self.data_dir / "AnalisePlanoCorte" / "BasesSAP",
            self.data_dir / "Base_Faltas"
        ]:
            p.mkdir(parents=True, exist_ok=True)
            
        if self.mode == "demo":
            generator = MockDataGenerator(self.data_dir)
            generator.generate_all()
            
        sap_helper = SAPAutomation(self.data_dir)
        try:
            sap_helper.abre_sap()
            if self.mode == "live":
                sap_helper.execute_all_multithreaded()
            else:
                logger.info("Simulando extração SAP concorrente (Threads) em modo Demo...")
                time.sleep(1)
        except Exception as e:
            logger.error(f"Falha na automação SAP: {e}. Executando com bases offline...")
            
        loader = DataLoader(self.data_dir)
        calendar = BusinessCalendar()
        
        logger.info("Processando relatórios e normalizando dados...")
        
        coois_proc = COOISProcessor(
            loader.load_coois(), 
            loader.load_prps(), 
            loader.load_coois_comp(),
            self.data_dir
        )
        df_coois = coois_proc.process()
        
        exc_proc = ExceptionMessageProcessor(loader.load_exception_messages(), self.data_dir, calendar)
        df_msn_exc = exc_proc.process()
        
        quality_proc = QualityControlProcessor(loader.load_quality_claims(), self.data_dir)
        df_quality = quality_proc.process()
        
        chars_proc = ProjectCharacteristicsProcessor(loader.load_project_characteristics(), self.data_dir)
        df_chars = chars_proc.process()
        
        resp_proc = ResponsibleStaffProcessor(self.data_dir)
        df_responsaveis = resp_proc.process()
        
        logger.info("Consolidando o Relatório Mestre de Ordens...")
        consolidator = OrderConsolidator(
            df_coois, df_msn_exc, df_chars,
            loader.load_mara(), df_responsaveis,
            self.data_dir
        )
        df_mestre = consolidator.consolidate()
        
        logger.info("Aplicando enriquecimentos de regras de negócio...")
        
        lack_analyzer = MissingItemsAnalyzer(df_mestre, self.data_dir)
        df_mestre = lack_analyzer.process()
        
        repro_analyzer = ReprogrammingPastAnalyzer(df_mestre)
        df_mestre = repro_analyzer.process()
        
        cnpa_analyzer = StatusCNPAAnalyzer(df_mestre)
        df_mestre = cnpa_analyzer.process()
        
        cutting_analyzer = CuttingPlanAnalyzer(df_mestre, self.data_dir)
        df_mestre = cutting_analyzer.process()
        
        consolidator.save_output(df_mestre)
        logger.info("Pipeline executado com sucesso!")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Template Universal para Automação ERP (SAP GUI) & Consolidador.")
    parser.add_argument(
        "--mode", 
        choices=["live", "demo"], 
        default="demo", 
        help="Modo de execução: 'live' para SAP real, 'demo' para simulação com dados mock (Padrão: demo)."
    )
    parser.add_argument(
        "--data-dir", 
        default="./data", 
        help="Caminho relativo para armazenamento dos relatórios (Padrão: ./data)."
    )
    
    args = parser.parse_args()
    
    app = App(data_dir=args.data_dir, mode=args.mode)
    app.run()
