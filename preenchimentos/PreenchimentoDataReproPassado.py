import win32com.client
import pandas as pd
import numpy as np
import os
import datetime
import pythoncom
user_profile_path = os.path.expanduser("~")

class DataReprogramacaoPassado:
    def __init__(self, mestre):
        self.path = os.getenv("ERP_DATA_DIR", "./data")# [Diretório de Rede Genérico]
        self.path_list_faltas = os.getenv("ERP_DATA_DIR", "./data") + "/Base_Faltas"# [Diretório de Rede Genérico]
        self.df_mestre = mestre.copy()
    
    def preenche_dados(self):
        
        self.df_mestre.loc[self.df_mestre["Evidência msg exc"].str.contains("Data de reprogramação sugerida esta no passado", na = False), "Evidência msg exc"] = None
        self.df_mestre.loc[self.df_mestre["Evidência msg exc"].str.contains("Data de reprogramação sugerida esta no passado", na = False), "Ação msg exc"] = None
        
        mask = (self.df_mestre["Dta.reprogramação"] < datetime.datetime.today()) & (self.df_mestre["Msg 15"].notna() | self.df_mestre["Msg 10"].notna()) & (self.df_mestre["Ação msg exc"].isna())
        self.df_mestre.loc[mask, "Ação msg exc"] = "Manter na data"
        self.df_mestre.loc[mask, "Evidência msg exc"] = "Data de reprogramação sugerida esta no passado ('" + self.df_mestre.loc[mask, "Dta.reprogramação"].astype(str) + "')"

# if __name__ == "__main__":
#     self = AnaliseListaFaltas()
#     self.define_ordens_consulta()
#     self.tratamento_basico()
#     self.preenche_dados()
#     self.save_new_datas()



