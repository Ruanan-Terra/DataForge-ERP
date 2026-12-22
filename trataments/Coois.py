import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from util import calendario
import os
from loader.load_data import LoadData
import warnings
import re

warnings.filterwarnings(action="ignore", category = Warning)
calend = calendario.Calendario()
user_profile_path = os.path.expanduser("~")


class COOIS:
    def __init__(self, df_coois, df_prps, df_coois_comp):
        self.df_coois = df_coois.copy()
        self.df_prps = df_prps.copy()
        self.df_coois_comp = df_coois_comp.copy()
# [Diretório Corporativo Genérico]
# [Diretório Corporativo Genérico]
        self.path = os.getenv("ERP_DATA_DIR", "./data")# [Diretório de Rede Genérico]
        self.path_sap = os.path.join(self.path, "BasesSAP")
        self.path_consolidado = os.path.join(self.path, "Consolidados")

        self.mrp_planejador = {
            "001" : "PROJETO",
            "002" : "USINAGEM",
            "003" : "CORTE_LASER",
            "004" : "DOBRA_PRENSA",
            "005" : "SOLDA_ESTRUTURA",
            "006" : "ESTAMPARIA",
            "007" : "PINTURA_PO",
            "008" : "LINHA_MONTAGEM_A",
            "009" : "LINHA_MONTAGEM_B",
            "011" : "LINHA_MONTAGEM_B",
        } # "010" é definido em uma função "np.where"
        self.docs_tp_ordem = {
            "ZAAA" : "AAA",
            "ZBBB" : "BBB",
            "ZCC" : "BBB"
        }

    def date_normalizer(self):
        df_coois_n_esp = self.df_coois[(~self.df_coois["Planejador MRP"].str.startswith(("1", "5", "X99"), na=False) | (self.df_coois["Planejador MRP"].astype(str) == "120"))]
        df_coois_esp = self.df_coois[(self.df_coois["Planejador MRP"].str.startswith(("1", "5", "X99"))) & (self.df_coois["Planejador MRP"].astype(str) != "120")]
        df_coois_esp["Data Tarefa de Planejamento"] = df_coois_esp["Elemento PEP"].map(self.df_prps.set_index("Elemento PEP")["Campo do usuário data 2 elemento PEP"], na_action='ignore')

        self.df_coois = pd.concat([df_coois_n_esp, df_coois_esp], ignore_index=False)
        self.df_coois["Data Entrada Ordem"] = pd.to_datetime(datetime.today().date())

        self.df_coois.loc[self.df_coois["Tipo de ordem"] == "ZAAA", "Nº do material"] = self.df_coois["Ordem"].map(self.df_coois_comp.groupby("Ordem")["Material"].first())
        self.df_coois.loc[self.df_coois["Tipo de ordem"] == "ZAAA", "Texto breve material"] = self.df_coois["Ordem"].map(self.df_coois_comp.groupby("Ordem")["Texto breve material"].first())

        self.df_coois["Status Ordem"] = np.where(self.df_coois["Data de conclusão base"] < pd.to_datetime(datetime.today().date() - timedelta(weeks=1)), "Atraso", "OnTime")

    def define_responsavel(self):
        """_summary_
        Sequencia de execução:
        - Se o responsável for 010 gera uma nova condição
        - - Se o Plan. MRP tiver 3 é da 'MONT.ELETRICA'
        - - Se o Plan. MRP não tiver 3 é 'MONT.MECANICA'
        - Outros casos que o responsável não seja 10 deve seguir a lógica de 'map' com o dicionário 'self.mrp_planejador'
        - Caso possua o tipo de Ordem 'ZDDD' automaticamente é definido como 'ZDDD'
        - Caso seja um dos seguintes valore ['ZAAA', 'ZBBB', 'ZCC'], segue para um 'map' com uma segunda lista de valores 'self.docs_tp_ordem'
        """
        resp_10 = self.df_coois['Respon.ctrl.produção'].astype(str).str.contains("10") # 001, 002, 003, 004, 005, 006, 007, 008, 009, 010, 011
            # -> resp_10.dtypes => 
        kit_3 = self.df_coois['Planejador MRP'].str.contains("3")
        
        condlist = [((resp_10) & (kit_3)),
                    ((resp_10) & ~(kit_3)),
                    (~(resp_10))]
        choicelist =["MONT.ELETRICA",
                     "MONT.MECANICA",
                     self.df_coois['Respon.ctrl.produção'].map(self.mrp_planejador)]
        
        self.df_coois['Planejador'] = np.select(condlist, choicelist)
        self.df_coois.loc[self.df_coois["Tipo de ordem"] == "ZAAA", "Planejador"] = "ZAAA"
        self.df_coois["Planejador"] = np.where(self.df_coois["Tipo de ordem"] == "ZAAA", "ZAAA", self.df_coois['Planejador'])

        # Depois sobrescreve apenas as linhas com tipos específicos
        self.df_coois.loc[
            self.df_coois["Tipo de ordem"].isin(["ZAAA", "ZBBB", "ZCC"]),
            "Planejador"
        ] = self.df_coois["Tipo de ordem"].map(self.docs_tp_ordem)

    def file_generetor(self):
        self.df_coois.to_parquet(os.path.join(self.path_consolidado, "coois_stack.parquet"))
        self.df_coois = pd.read_parquet(os.getenv("ERP_DATA_DIR", "./data") + "/Consolidados/coois_stack.parquet")# [Diretório de Rede Genérico]


if __name__ == "__main__":
    self = COOIS(LoadData().load_coois().df, LoadData().load_prps().df, LoadData().load_coois_comp().df)
    # self.date_normalizer()
    # self.file_generetor()
