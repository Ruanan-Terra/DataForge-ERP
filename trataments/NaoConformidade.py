import pandas as pd
import numpy as np
from datetime import datetime
from util import calendario
import os
from loader.load_data import LoadData
import warnings


warnings.filterwarnings(action="ignore", category = Warning)
user_profile_path = os.path.expanduser("~")

calend = calendario.Calendario()

class QualityControlProcessor:
    def __init__(self, df_quality_claims, df_coois):
        self.df_quality_claims = df_quality_claims.copy()
        self.df_coois = df_coois.copy()

        self.path = os.getenv("ERP_DATA_DIR", "./data") + "/BasesSAP"# [Diretório de Rede Genérico]
        self.path_hist = os.getenv("ERP_DATA_DIR", "./data") + "/Historicos/ExceptionMessages"# [Diretório de Rede Genérico]
        self.path_consolidado = os.getenv("ERP_DATA_DIR", "./data") + "/Consolidados"# [Diretório de Rede Genérico]

        self.path_hist_sap = os.path.join(self.path_hist, "SAP")
        self.path_hist_tratad = os.path.join(self.path_hist, "Tratado")

    def data_normalizer(self):
        self.df_quality_claims = self.df_quality_claims[['Obra', 'QCR', 'O.V.', 'N. Pedido', 'Material',
                                        'Desc. Material', 'Quantidade', 'Dt. Criação', 
                                        'Dt. Chegada', 'Status']]
            
    def file_generetor(self):
        # try: 
        # [Diretório Corporativo Genérico]
        # [Diretório Corporativo Genérico]
        # finally:
        from time import sleep
        os.remove(os.getenv("ERP_DATA_DIR", "./data") + "/BasesFinaisConsulta/quality_claims.xlsx")
        sleep(2)
        
        self.df_quality_claims.to_excel(os.getenv("ERP_DATA_DIR", "./data") + "/BasesFinaisConsulta/quality_claims.xlsx", index = False)# [Diretório de Rede Genérico]
        self.df_quality_claims.to_parquet(os.path.join(self.path_consolidado, "NaoConformidade_stack.parquet"))
if __name__ == "__main__":
    self = QualityControlProcessor(LoadData().load_quality_claims().df, LoadData().load_coois().df)
    self.data_normalizer()
    self.file_generetor()
