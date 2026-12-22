import pandas as pd
import numpy as np
from datetime import datetime
import os

from loader.load_data import LoadData

class MestreOrdens:
    def __init__(self, df_coois, df_mara, df_exception_messages, df_quality_claims, df_project_characteristics):
        self.df_coois = df_coois
        self.df_mara = df_mara
        self.df_exception_messages = df_exception_messages
        self.df_quality_claims = df_quality_claims
        self.df_project_characteristics = df_project_characteristics

        self.path = os.getenv("ERP_DATA_DIR", "./data") + "/BasesSAP"
        self.df = pd.DataFrame()

    def data_normalizer(self):
        ### COOIS
        self.df_coois["Data início (prog.)"] = pd.to_datetime(self.df_coois["Data início (prog.)"], errors = "coerce")
        self.df_coois["Data de conclusão base"] = pd.to_datetime(self.df_coois["Data de conclusão base"], errors = "coerce")
        self.df_coois["Data Tarefa de Planejamento"] = pd.to_datetime(self.df_coois["Data Tarefa de Planejamento"], errors = "coerce")


        self.df_exception_messages = self.df_exception_messages[self.df_exception_messages["Elemento MRP"] == "OrdProduç."]
        self.df_exception_messages.loc[:, "Data"] = pd.to_datetime(self.df_exception_messages["Data"], errors="coerce")
        self.df_exception_messages.loc[:, "Dta.reprogramação"] = pd.to_datetime(self.df_exception_messages["Dta.reprogramação"], errors="coerce")
        self.df_exception_messages.loc[:, "Data MRP"] = pd.to_datetime(self.df_exception_messages["Data MRP"], errors="coerce")
        self.df_exception_messages.loc[:, "Data rem./fim base"] = pd.to_datetime(self.df_exception_messages["Data rem./fim base"], errors="coerce")
        self.df_exception_messages["Nº elemento MRP"] = self.df_exception_messages["Nº elemento MRP"].astype(str)
        

        self.df_quality_claims = self.df_quality_claims[["QCR", "O.V.", "Obra", "Material", "Status"]]
        self.df_quality_claims["QCR"] = self.df_quality_claims["QCR"].astype(str)
        self.df_quality_claims["O.V."] = self.df_quality_claims["O.V."].astype(str)
        self.df_quality_claims["Obra"] = self.df_quality_claims["Obra"].astype(str)
        self.df_quality_claims = self.df_quality_claims[['QCR', 'Obra', 'Material', 'Desc. Material', 'Quantidade',
                                        'Operação', 'O.V.', 'N. Pedido', 'Status']]

        self.df_project_characteristics = self.df_project_characteristics[self.df_project_characteristics["Número do Equipamento"] != 0]
        del self.df_project_characteristics["Nome característica.3"]
        self.df_project_characteristics = self.df_project_characteristics.rename(columns = {"Número do Equipamento" : "Obra",
                                                          "Nome característica" : "Linha",
                                                          "Nome característica.1" : "Cabina",
                                                          "Nome característica.2" : "Modelo QC"})

    def msg_exc_tratament(self):
        self.df_exception_messages = self.df_exception_messages[["Nº elemento MRP", "Material", "Mensagem de exceção.1", "Chave", "Dta.reprogramação"]]

if __name__ == "__main__":
    data = LoadData()
    self = MestreOrdens(data.load_coois().df,
                        data.load_mara().df,
                        data.load_exception_messages().df,
                        data.load_quality_claims().df,
                        data.load_project_characteristics().df)