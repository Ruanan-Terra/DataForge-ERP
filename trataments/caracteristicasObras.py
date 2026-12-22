import pandas as pd
import numpy as np
from datetime import datetime
from util import calendario
import os
from loader.load_data import LoadData
import warnings
warnings.filterwarnings(action="ignore", category = Warning)
user_profile_path = os.path.expanduser("~")

class ProjectCharacteristicsProcessor:
    def __init__(self, df_project_characteristics):
        self.df_project_characteristics = df_project_characteristics.copy()
        self.path = os.getenv("ERP_DATA_DIR", "./data")# [Diretório de Rede Genérico]
        self.path_sap = os.path.join(self.path, "BasesSAP")
        self.path_consolidado = os.path.join(self.path, "Consolidados")

    def data_normalize(self):
        self.df_project_characteristics = self.df_project_characteristics[self.df_project_characteristics["Número do Equipamento"] != 0]
        del self.df_project_characteristics["Nome característica.3"]
        self.df_project_characteristics = self.df_project_characteristics.rename(columns = {"Número do Equipamento" : "Obra",
                                                            "Nome característica" : "Linha",
                                                            "Nome característica.1" : "Cabina",
                                                            "Nome característica.2" : "Modelo QC"})
        self.df_project_characteristics.dropna(subset = ["Linha", "Cabina", "Modelo QC"], how='all', inplace = True)
        self.df_project_characteristics.sort_values(["Linha", "Cabina", "Modelo QC"], inplace = True)
        self.df_project_characteristics.drop_duplicates(subset = ["Obra"], keep = "first", inplace = True)
        self.df_project_characteristics["Obra"] = self.df_project_characteristics["Obra"].astype(str)
        self.df_project_characteristics.reset_index(drop = True, inplace = True)
    
    def file_generetor(self):
        self.df_project_characteristics.to_parquet(os.path.join(self.path_consolidado, "caracteristicas_stack.parquet"))
if __name__ == "__main__":
    data = LoadData()
    self = ProjectCharacteristicsProcessor(data.load_project_characteristics().df)