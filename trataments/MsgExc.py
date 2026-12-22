import pandas as pd
import numpy as np
from datetime import datetime
from util import calendario
import os
from loader.load_data import LoadData
import warnings

warnings.filterwarnings(action="ignore", category = Warning)
calend = calendario.Calendario()
user_profile_path = os.path.expanduser("~")

class MensagemExcecao:
    def __init__(self, df_exception_messages):
        self.df_exception_messages = df_exception_messages.copy()

        self.path = os.getenv("ERP_DATA_DIR", "./data") + "/BasesSAP"# [Diretório de Rede Genérico]
        self.path_hist = os.getenv("ERP_DATA_DIR", "./data") + "/Historicos/ExceptionMessages"# [Diretório de Rede Genérico]
        self.path_consolidado = os.getenv("ERP_DATA_DIR", "./data") + "/Consolidados"# [Diretório de Rede Genérico]

        self.path_hist_sap = os.path.join(self.path_hist, "SAP")
        self.path_hist_tratad = os.path.join(self.path_hist, "Tratado")
        self.path_hist_prec = os.path.join(self.path_hist, "PrePrecessado")
        self.dict_resp_contr = {"001" : 2,
                                "002" : 2,
                                "003" : 2,
                                "004" : 2,
                                "005" : 3,
                                "006" : 2,
                                "007" : 2,
                                "008" : 5,
                                "009" : 5,
                                "010" : 5,
                                "011" : 3,
                                "030" : 2}
        
    def data_normalizer(self):
        self.df_exception_messages = self.df_exception_messages[self.df_exception_messages["Elemento MRP"] == "OrdProduç."]
        self.df_exception_messages.loc[:, "Data"] = pd.to_datetime(self.df_exception_messages["Data"], errors="coerce")
        self.df_exception_messages.loc[:, "Dta.reprogramação"] = pd.to_datetime(self.df_exception_messages["Dta.reprogramação"], errors="coerce")
        self.df_exception_messages.loc[:, "Data MRP"] = pd.to_datetime(self.df_exception_messages["Data MRP"], errors="coerce")
        self.df_exception_messages.loc[:, "Data rem./fim base"] = pd.to_datetime(self.df_exception_messages["Data rem./fim base"], errors="coerce")
        self.df_exception_messages["Nº elemento MRP"] = self.df_exception_messages["Nº elemento MRP"].astype(str)

    def msg_exc_tratament(self):
        self.df_exception_messages = self.df_exception_messages[["Nº elemento MRP", "Material", "Mensagem de exceção.1", "Chave", "Dta.reprogramação",
                                         "2ª mens.exceção", "Mensagem de exceção.2", "Mensagem de exceção.3", "Respon.ctrl.produção"]]
        self.df_exception_messages["Data Entrada Msg Exc"] = pd.to_datetime(datetime.today().date())
        
        self.df_exception_messages.loc[
            (self.df_exception_messages["Mensagem de exceção.1"] == "15") |
            (self.df_exception_messages["Mensagem de exceção.2"] == "15") |
            (self.df_exception_messages["Mensagem de exceção.3"] == "15"), "Data Entrada Msg Exc 15"] = pd.to_datetime(datetime.today().date())
        

    def gera_hist_sap(self):
        # try:
        # [Diretório Corporativo Genérico]
        #     self.df_exception_messages.to_parquet(os.path.join(self.path_hist_sap_old, f"{datetime.today().strftime('%d_%m_%Y')}.parquet"), index = False)
        # finally:
        self.df_exception_messages.to_parquet(os.path.join(self.path_hist_sap, f"{datetime.today().strftime('%d_%m_%Y')}.parquet"), index = False)

    def define_deadline(self):
        self.df_msg_exc = self.df_exception_messages.copy()
        self.df_msg_exc.dropna(subset=["Respon.ctrl.produção"], inplace=True)

        # self.df_msg_exc["DiasPrazos"] = (self.df_msg_exc["Respon.ctrl.produção"].map(self.dict_resp_contr)).astype(int)
        mapeados = self.df_msg_exc["Respon.ctrl.produção"].map(self.dict_resp_contr)
        mapeados_filled = mapeados.fillna(0)
        self.df_msg_exc["DiasPrazos"] = mapeados_filled.astype(int)

        for (date, diasprazo), _ in self.df_msg_exc.groupby(["Data Entrada Msg Exc", "DiasPrazos"]):
            self.df_msg_exc.loc[(self.df_msg_exc["Data Entrada Msg Exc"] == date) & (self.df_msg_exc["DiasPrazos"] == diasprazo),"Prazo"] = calend.soma_dias_uteis(pd.to_datetime(date), int(diasprazo))
        del self.df_msg_exc["DiasPrazos"]

        self.df_msg_exc["Prazo"] = pd.to_datetime(self.df_msg_exc["Prazo"], errors="coerce")

    def stack_base(self):
        nvl_1 = self.df_msg_exc[["Nº elemento MRP", "Material", "Dta.reprogramação", "Data Entrada Msg Exc", "Data Entrada Msg Exc 15", "Mensagem de exceção.1", "Prazo"]].rename(columns={"Mensagem de exceção.1" : "Mensagem de exceção"})
        nvl_2 = self.df_msg_exc[["Nº elemento MRP", "Material", "Dta.reprogramação", "Data Entrada Msg Exc", "Data Entrada Msg Exc 15", "Mensagem de exceção.3", "Prazo"]].rename(columns={"Mensagem de exceção.3" : "Mensagem de exceção"})

        self.df_stack = pd.concat([nvl_1, nvl_2], ignore_index=True).dropna(subset=["Mensagem de exceção"])
        # try:
        # [Diretório Corporativo Genérico]
        #     self.df_stack.to_csv(os.path.join(self.path_hist_prec_old, f"{datetime.today().strftime('%d_%m_%Y')}.csv"), encoding="utf-8")
        # finally:
        self.df_stack.to_csv(os.path.join(self.path_hist_prec, f"{datetime.today().strftime('%d_%m_%Y')}.csv"), encoding="utf-8")

    def gera_base_prazos(self):
        self.df_stack.loc[self.df_stack["Mensagem de exceção"] == "07", "Msg 07"] = self.df_stack["Prazo"]
        self.df_stack.loc[self.df_stack["Mensagem de exceção"] == "10", "Msg 10"] = self.df_stack["Prazo"]
        self.df_stack.loc[self.df_stack["Mensagem de exceção"] == "15", "Msg 15"] = self.df_stack["Prazo"]
        self.df_stack.loc[~self.df_stack["Mensagem de exceção"].isin(["07", "10", "15"]), "Msg 20"] = self.df_stack["Prazo"]

        self.df_stack.drop(columns=["Mensagem de exceção", "Prazo"], axis=1, inplace=True)

        self.df_stack = self.df_stack.groupby(["Nº elemento MRP"], as_index=False).agg({
                                                                    "Dta.reprogramação" : "min",
                                                                    "Data Entrada Msg Exc" : "min",
                                                                    "Msg 07" : "min",
                                                                    "Msg 10" : "min",
                                                                    "Msg 15" : "min",
                                                                    "Msg 20" : "min",
                                                                    # "Status" : "first",
                                                                })
        self.df_stack["minDeadLine"] = self.df_stack[['Msg 07', 'Msg 10', 'Msg 15', 'Msg 20']].min(axis=1)
        self.df_stack.rename(columns = {"Nº elemento MRP" : "Ordem"}, inplace=True)
    
    def file_generetor(self):
        # try:
        # [Diretório Corporativo Genérico]
        # [Diretório Corporativo Genérico]
        #     self.df_msg_exc.to_parquet(os.path.join(self.path_hist_tratad_old, f"{datetime.today().strftime('%d_%m_%Y')}.parquet"), index = False)
        #     self.df_stack.to_parquet(os.path.join(self.path_consolidado_old, "msg_exc_stack.parquet"), index=False)
        # finally:
        self.df_msg_exc.to_parquet(os.path.join(self.path_hist_tratad, f"{datetime.today().strftime('%d_%m_%Y')}.parquet"), index = False)
        self.df_stack.to_parquet(os.path.join(self.path_consolidado, "msg_exc_stack.parquet"), index=False)
if __name__ == "__main__":
    self = MensagemExcecao(LoadData().load_exception_messages().df)
    # self.data_normalizer()
    # self.msg_exc_tratament()
    # self.gera_hist_sap()
    # self.define_deadline()
    # self.stack_base()
    # self.gera_base_prazos()
    # self.file_generetor()


