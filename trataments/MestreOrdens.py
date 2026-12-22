import pandas as pd
import numpy as np
import os
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

from util.AjustaTipos import AjusteBases
from util.File import PATH
from util.GabaritoAcaoMsgExc import GestaoAcaoMsgExc
user_profile_path = os.path.expanduser("~")

class MestreOrdens:
    
    @staticmethod
    def gera_lista_acoes():
        gab_acao = GestaoAcaoMsgExc()
        return gab_acao.define_ordens()
    
    def __init__(self, df_coois, df_msn_exc, df_project_characteristics, df_mara, df_responsaveis, log):
        self.log = log
        
        self.path = os.getenv("ERP_DATA_DIR", "./data")# [Diretório de Rede Genérico]
        self.tratamentos = os.getenv("ERP_DATA_DIR", "./data") + "/Historicos/Dados tratados"# [Diretório de Rede Genérico]
        self.mestre_final = os.getenv("ERP_DATA_DIR", "./data") + "/Historicos/Mestre de Ordens"# [Diretório de Rede Genérico]
        
        self.df_coois = df_coois.copy()
        self.df_coois["Motivo Macro ord atraso"] = None
        self.df_coois["Motivo Micro ord atraso"] = None
        self.df_coois["Prazo"] = None

        self.df_msn_exc = df_msn_exc.copy()
        self.df_msn_exc["Fonte"] = "SAP"
        self.df_msn_exc["Ação msg exc"] = None
        self.df_msn_exc["Evidência msg exc"] = None
        self.df_msn_exc["Data Tratamento"] = None

        self.df_project_characteristics = df_project_characteristics.copy()
        self.df_mara = df_mara.copy()
        self.df_responsaveis = df_responsaveis.copy()
        self.df_responsaveis["Fonte"] = "Responsáveis"
        self.df_responsaveis["Data Tratamento"] = None
        self.df_responsaveis = AjusteBases().tipos_responsaveis(self.df_responsaveis)

        self.the_most_creat_file = PATH().the_most_file_before_today(self.mestre_final)
        self.gabarito_acoes = self.gera_lista_acoes()

    def agrupador(self):
        self.df_new = self.df_coois.merge(self.df_msn_exc, on = "Ordem", how = "left")
        self.df_new = self.df_new.merge(self.df_project_characteristics, on = "Obra", how = "left")
        self.df_new["Kit/Planej. MRP"] = self.df_new["Nº do material"].map(self.df_mara.set_index("Material")["Grupo materiais ME"])

        self.df_new = self.df_new[['Planejador', 'Ordem', 'Tipo de ordem', 'Respon.ctrl.produção', 'Obra',
                                   'Elemento PEP', 'Linha', 'Cabina', 'Modelo QC', 'Nº do material',
                                   'Texto breve material', 'Kit/Planej. MRP',
                                   'Data início (prog.)', 'Data de conclusão base',
                                   'Data Tarefa de Planejamento', 'Quantidade da ordem (GMEIN)',
                                   'Qtd.confirmada (GMEIN)', 'Qtd.fornecida (GMEIN)', 'Status do sistema', 'Status Ordem',
                                   'Motivo Macro ord atraso', 'Motivo Micro ord atraso', 'Data Entrada Ordem',
                                   'Criado por', 'Depósito','Prioridade', 'Planejador MRP',
                                   'Dta.reprogramação', 'Data Entrada Msg Exc', 'Msg 07', 'Msg 10', 'Msg 15', 'Msg 20',
                                   'minDeadLine', "Ação msg exc", "Evidência msg exc", "Fonte", "Data Tratamento", "Prazo"
                                    ]]

    def agrupa_hist_novos_dados(self):
        self.df_ontem = pd.read_parquet(self.the_most_creat_file)
        self.df_ontem = self.df_ontem[self.df_ontem["minDeadLine"].notna()]
        
        # --- Mapeia todas as ordens/msg exc que existem no arquivo do dia anterior mas não no arquivo do dia atual --- #
        valid_dias = (pd.merge(self.df_ontem[["Ordem", "Msg 07", "Msg 10", "Msg 15", "Msg 20", "Ação msg exc", "Evidência msg exc"]],
                               self.df_new[["Ordem", "Msg 07", "Msg 10", "Msg 15", "Msg 20", "Ação msg exc", "Evidência msg exc"]],
                               on='Ordem',
                               suffixes=('_ontem', '_hoje')))
        
        # --- Filtra todas as ordens/msg exc que existem apenas no arquivo do dia anterior --- #
        mask_s_hj_07 = valid_dias[(valid_dias["Msg 07_ontem"].notna()) & (valid_dias["Msg 07_hoje"].isna())]
        mask_s_hj_10 = valid_dias[(valid_dias["Msg 10_ontem"].notna()) & (valid_dias["Msg 10_hoje"].isna())]
        mask_s_hj_15 = valid_dias[(valid_dias["Msg 15_ontem"].notna()) & (valid_dias["Msg 15_hoje"].isna())]
        mask_s_hj_20 = valid_dias[(valid_dias["Msg 20_ontem"].notna()) & (valid_dias["Msg 20_hoje"].isna())]
        
        # --- Utiliza as ordens filtradas que só existem em D-1 para substituir a sua data por "None" evitando a continuidade dela na base --- #
        self.df_ontem.loc[self.df_ontem["Ordem"].isin(mask_s_hj_07["Ordem"]), "Msg 07"] = None
        self.df_ontem.loc[self.df_ontem["Ordem"].isin(mask_s_hj_10["Ordem"]), "Msg 10"] = None
        self.df_ontem.loc[self.df_ontem["Ordem"].isin(mask_s_hj_15["Ordem"]), "Msg 15"] = None
        self.df_ontem.loc[self.df_ontem["Ordem"].isin(mask_s_hj_20["Ordem"]), "Msg 20"] = None
        
        # --- Empilha os DataFrames com a data ja ajustada --- #
        self.df_new = pd.concat([self.df_new, self.df_ontem], ignore_index = True)

        self.df_new["Prazo"] = pd.to_datetime(self.df_new["Prazo"], errors="coerce")
        self.df_new["Data Tratamento"] = pd.to_datetime(self.df_new["Data Tratamento"], errors="coerce")

        self.df_new["Planejador"] = self.df_new["Planejador"].astype(str)
        self.df_new["Obra"] = self.df_new["Obra"].str.zfill(6)
        self.df_new["Ordem"] = self.df_new["Ordem"].str.zfill(7)
        self.df_new["Tipo de ordem"] = self.df_new["Tipo de ordem"].astype(str)
        self.df_new["Respon.ctrl.produção"] = self.df_new["Respon.ctrl.produção"].str.zfill(3)
        self.df_new["Nº do material"] = self.df_new["Nº do material"].astype(str)
        self.df_new["Texto breve material"] = self.df_new["Texto breve material"].astype(str)
        
    def regre_negocio(self):
        self.df_new = self.df_new[self.df_new["Ordem"].isin(self.df_coois["Ordem"].unique())]
        self.df_new = self.df_new.groupby([
                             'Planejador',
                             'Ordem',
                             'Texto breve material'], as_index=False).agg({
                                                'Nº do material' : "first",
                                                'Respon.ctrl.produção' : "first",
                                                'Tipo de ordem' : "first",
                                                'Obra' : "first",
                                                'Depósito' : "first",
                                                'Kit/Planej. MRP' : "first",
                                                'Linha' : "first",
                                                'Cabina' : "first",
                                                'Modelo QC' : "first",
                                                'Elemento PEP' : "first",
                                                'Data início (prog.)' : "max",
                                                'Data de conclusão base' : "max",
                                                'Data Tarefa de Planejamento' : "max",
                                                'Quantidade da ordem (GMEIN)' : "min",
                                                'Qtd.confirmada (GMEIN)' : "max",
                                                'Qtd.fornecida (GMEIN)' : "max",
                                                'Status do sistema' : "first",
                                                'Status Ordem' : "first",
                                                'Motivo Macro ord atraso' : "last",
                                                'Motivo Micro ord atraso' : "last",
                                                'Prazo' : "max",
                                                'Data Entrada Ordem' : "min",
                                                'Criado por' : "first",
                                                'Prioridade' : "first",
                                                'Planejador MRP' : "first",
                                                'Dta.reprogramação' : "max",
                                                'Data Entrada Msg Exc' : "min",
                                                'Msg 07' : "min",
                                                'Msg 10' : "min",
                                                'Msg 15' : "min",
                                                'Msg 20' : "min",
                                                'minDeadLine' : "min",
                                                "Ação msg exc" : "last",
                                                "Evidência msg exc" : "last",
                                                "Fonte" : "last",
                                                "Data Tratamento" : "max"
                                            })
        self.df_new["minDeadLine"] = self.df_new[['Msg 07', 'Msg 10', 'Msg 15', 'Msg 20']].min(axis=1)
        
    def define_status(self):
        self.df_new["minDeadLine"] = pd.to_datetime(self.df_new["minDeadLine"])
        self.df_new.loc[self.df_new["minDeadLine"].notna(), "Status"] = "OnTime"
        self.df_new.loc[(self.df_new["minDeadLine"].notna()) & (self.df_new["minDeadLine"] < pd.to_datetime(datetime.today().date())), "Status"] = "Atraso"

        self.df_new["Prioridade"] = self.df_new["Prioridade"].astype(str)

    def bata_trataments(self):
        self.df_new["Criado por"] = self.df_new["Criado por"].astype(str)
        for col in ["Linha", "Cabina", "Modelo QC"]:
            self.df_new[col] = self.df_new[col].astype(str)
            self.df_new[col] = self.df_new[col].str.replace('.0', '', regex=False)
            self.df_new[col].replace(['nan', 'None', ''], np.nan, inplace=True)
            self.df_new[col] = pd.to_numeric(self.df_new[col], errors='coerce')
        self.df_new.replace(to_replace=["nan", "NaN", "NAN", "None"], value=None, inplace=True)
        
        self.df_new["Data início (prog.)"] = pd.to_datetime(self.df_new["Data início (prog.)"], errors='coerce')

    def ajusta_preenchimentos(self):
        self.df_new["Ação msg exc"] = self.df_new["Ordem"].map(self.gabarito_acoes.set_index(["Ordem"])["Ação msg exc"].dropna())
        self.df_new["Evidência msg exc"] = self.df_new["Ordem"].map(self.gabarito_acoes.set_index(["Ordem"])["Evidência msg exc"].dropna())
        
        self.df_new.loc[self.df_new["minDeadLine"].isna(), "Ação msg exc"] = None
        self.df_new.loc[self.df_new["minDeadLine"].isna(), "Evidência msg exc"] = None
     
    def valida_tratamentos(self):
        # --- Pegar dados do dia anterior
        self.df_ontem = pd.read_parquet(self.the_most_creat_file, columns = ["Ordem","Msg 07", "Msg 10", "Msg 15", "Msg 20",
                                                                             "minDeadLine", "Ação msg exc", "Evidência msg exc"])
        self.df_ontem = self.df_ontem[self.df_ontem["minDeadLine"].notna()]
        
        # --- Pegar msg de exc do dia de hoje
        self.df_validacao = self.df_new[self.df_new["minDeadLine"].notna()]
        
        # --- Mudar o empilhamento para msg exc e não por ordem
        self.df_ontem_unstack = (pd.melt(self.df_ontem, id_vars=["Ordem", "Ação msg exc", "Evidência msg exc"], value_vars=["Msg 07", "Msg 10", "Msg 15", "Msg 20"])
                                 .rename(columns={"variable" : "Mensagem", "value" : "Prazo"})
                                 .dropna(subset=["Prazo"]))
        self.df_validacao_unstack = (pd.melt(self.df_validacao, id_vars=["Ordem", "Ação msg exc", "Evidência msg exc"], value_vars=["Msg 07", "Msg 10", "Msg 15", "Msg 20"])
                                     .rename(columns={"variable" : "Mensagem", "value" : "Prazo"})
                                     .dropna(subset=["Prazo"]))
        
        self.df_ontem_unstack["Mensagem"] = self.df_ontem_unstack["Mensagem"].apply(lambda x : x[-2:])
        self.df_validacao_unstack["Mensagem"] = self.df_validacao_unstack["Mensagem"].apply(lambda x : x[-2:])
        
        # --- Lógica de comparação e atualização (vetorizada) ---
        merged_df = pd.merge(
            self.df_ontem_unstack,
            self.df_validacao_unstack[['Ordem', 'Mensagem']].drop_duplicates(),
            on=['Ordem', 'Mensagem'],
            how='left',
            indicator=True
        )
        
        ontem = pd.to_datetime(datetime.fromtimestamp(os.path.getmtime(self.the_most_creat_file)).date()).strftime("%d/%m/%Y")

        merged_df['Data de tratamento'] = np.where(
            merged_df['_merge'] == 'left_only',
            ontem,
            pd.NaT
        )

        # merged_df.drop(columns=['_merge'], inplace=True)
        
        # --- Registra no histórico
        # try:
        # [Diretório Corporativo Genérico]
        #     merged_df.to_excel(os.path.join(self.tratamentos_old, f"{datetime.today().strftime('%d_%m_%Y')}.xlsx"), index=False)
        # finally:
        merged_df.to_excel(os.path.join(self.tratamentos, f"{datetime.today().strftime('%d_%m_%Y')}.xlsx"), index=False)

    def save(self, df):
        hoje = datetime.today().strftime("%d_%m_%Y")
        caminho_arquivo_excel = os.getenv("ERP_DATA_DIR", "./data") + "/BasesFinaisConsulta/Modelo/ArquivoModelo.xlsx"
        caminho_arquivo_saida = os.getenv("ERP_DATA_DIR", "./data") + f"/BasesFinaisConsulta/MestreOrdens_{hoje}.xlsx"
        nome_aba = 'Mestre Ordens'
        coluna_alvo_validacao = 'AJ'
        linha_inicial_dados = 2

        opcoes_validacao = ["Criar ordem de produção/Converter OrdPla",
                            "Alteração de data (postergação/antecipação)",
                            "Encerrar ordem de produção/OrdPla",
                            "Manter na data",
                            "Follow-up arraste",
                            "Avaliar aproveitamento de estoque"]

        # --- Carregar o Workbook e a Planilha ---
        self.log.info("Carregando o arquivo modelo...")
        workbook = load_workbook(filename=caminho_arquivo_excel)
        sheet = workbook[nome_aba]

        # --- Criar e aplicar a validação de dados ---
        self.log.info("Criando e aplicando a nova regra de validação de dados...")

        formula_da_lista = '"' + ','.join(opcoes_validacao) + '"'
        dv = DataValidation(type="list", formula1=formula_da_lista, allow_blank=True)
        sheet.add_data_validation(dv)

        # Verifica se o DataFrame tem dados antes de aplicar a regra
        if not df.empty:
            # Calcula a última linha com base no tamanho do DataFrame
            ultima_linha_dados = linha_inicial_dados + len(df) - 1
            intervalo_alvo = f"{coluna_alvo_validacao}{linha_inicial_dados}:{coluna_alvo_validacao}{ultima_linha_dados}"
            self.log.info(f"A regra será aplicada ao intervalo: {intervalo_alvo}")
            
            # Aplica a regra de validação ao intervalo de células desejado
            dv.add(intervalo_alvo)
        else:
            self.log.info("DataFrame está vazio. Nenhuma validação de dados foi aplicada.")

        # --- Escrever os dados do DataFrame na planilha ---
        self.log.info(f"Escrevendo {len(df)} linhas de dados na planilha...")
        coluna_inicial = 1
        for r_idx, row in enumerate(df.itertuples(), start=linha_inicial_dados):
            for c_idx, value in enumerate(row[1:], start=coluna_inicial):
                sheet.cell(row=r_idx, column=c_idx, value=value)

        # --- Salvar o arquivo final ---
        self.log.info("Salvando o arquivo final...")
                
        workbook.save(filename=caminho_arquivo_saida)
        df.to_parquet(os.path.join(self.mestre_final, f"{datetime.today().strftime('%d_%m_%Y')}.parquet"), index = False)

        self.log.info(f"Arquivo '{caminho_arquivo_saida}' salvo com sucesso!")

if __name__ == "__main__":
    pass