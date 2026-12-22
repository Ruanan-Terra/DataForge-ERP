import pandas as pd
import numpy as np
import os
from datetime import datetime, timedelta
import warnings
from pathlib import Path
from typing import Optional, Union

warnings.filterwarnings(action="ignore", category=Warning)
user_profile_path = os.path.expanduser("~")

class TrataResponsavel:
    def __init__(self):
        self.path = Path(os.getenv("ERP_DATA_DIR", "./data"))# [Diretório de Rede Genérico]
        self.tratamentos = Path(os.getenv("ERP_DATA_DIR", "./data")) / "Historicos" / "Dados tratados"# [Diretório de Rede Genérico]
        self.hist_responsaveis = Path(os.getenv("ERP_DATA_DIR", "./data")) / "Historicos" / "Dados Responsaveis"# [Diretório de Rede Genérico]

    @staticmethod
    def _get_newer_file(path_files: Union[str, Path]) -> Optional[Path]:
        # path_files = Path(self.path, "BasesFinaisConsulta")
        path = Path(path_files)
        files_ = [f for f in path.iterdir() if f.is_file()]
        
        for temp_file in files_:
            if not "MestreOrdens" in str(temp_file):  
                files_.remove(temp_file)
                
        newer_file = max(files_, key=os.path.getctime)
        return newer_file
        
    def agrega_dados(self):
        self.df_responsaveis = pd.read_excel(self._get_newer_file(Path(self.path, "BasesFinaisConsulta")), dtype = {"Ordem" : str,
                                                                                                                    "Respon.ctrl.produção" : str,
                                                                                                                    "Criado por" : str})

        self.df_responsaveis["Respon.ctrl.produção"] = self.df_responsaveis["Respon.ctrl.produção"].str.zfill(3)
        self.df_responsaveis["Last Modification"] = datetime.fromtimestamp(os.path.getmtime(self._get_newer_file(Path(self.path, "BasesFinaisConsulta")))).date()
        self.df_responsaveis["Motivo Micro ord atraso"] = self.df_responsaveis["Motivo Micro ord atraso"].astype(str)

    def analise_ordem_atraso_x_msn_exc(self):
        self.df_responsaveis.replace("nan", None, inplace=True)

        cond = (
            self.df_responsaveis["Motivo Macro ord atraso"].notna() &
            self.df_responsaveis["Msg 07"].notna() &
            self.df_responsaveis["Msg 10"].isna() &
            self.df_responsaveis["Msg 15"].isna() &
            self.df_responsaveis["Msg 20"].isna() &
            self.df_responsaveis["Ação msg exc"].isna()
        )

        self.df_responsaveis.loc[cond, "Ação msg exc"] = "Follow-up arraste"
        self.df_responsaveis.loc[cond, "Evidência msg exc"] = (self.df_responsaveis.loc[cond, "Motivo Macro ord atraso"].astype(str))

    def data_types(self):

        self.df_responsaveis["Planejador"] = self.df_responsaveis["Planejador"].astype(str)
        self.df_responsaveis["Criado por"] = self.df_responsaveis["Criado por"].astype(str).str.zfill(8)
        self.df_responsaveis["Obra"] = self.df_responsaveis["Obra"].astype(str)
        self.df_responsaveis["Tipo de ordem"] = self.df_responsaveis["Tipo de ordem"].astype(str).str.zfill(3)
        self.df_responsaveis["Respon.ctrl.produção"] = self.df_responsaveis["Respon.ctrl.produção"].astype(str).str.zfill(3)
        self.df_responsaveis["Ordem"] = self.df_responsaveis["Ordem"].astype(str).str.zfill(7)
        self.df_responsaveis["Nº do material"] = self.df_responsaveis["Nº do material"].astype(str)
        self.df_responsaveis["Texto breve material"] = self.df_responsaveis["Texto breve material"].astype(str)
        self.df_responsaveis["Data Tratamento"] = pd.to_datetime(self.df_responsaveis["Data Tratamento"], errors="coerce")
        self.df_responsaveis['Depósito'] = self.df_responsaveis['Depósito'].astype(str)
        self.df_responsaveis['Status'] = self.df_responsaveis['Status'].astype(str)  # conversão para string
        self.df_responsaveis['Prazo'] = pd.to_datetime(self.df_responsaveis['Prazo'], errors="coerce").astype(str)
        for col in self.df_responsaveis.columns:
            self.df_responsaveis[col] = self.df_responsaveis[col].astype(str)  # conversão para string
            self.df_responsaveis[col] = self.df_responsaveis[col].replace("nan", None)

    def salva_hist_completo(self):
        self.df_responsaveis.to_parquet(os.path.join(self.hist_responsaveis, f"{datetime.today().strftime('%d_%m_%Y')}.parquet"))

    def _filtra_retorno(self):
        self.df_responsaveis.loc[self.df_responsaveis["Evidência msg exc"].str.contains("faltante, prazo de chegada", na=False), "Evidência msg exc"] = None
        self.df_responsaveis.loc[self.df_responsaveis["Evidência msg exc"].str.contains("materiais faltantes, prazo de chegada", na=False), "Evidência msg exc"] = None
        self.df_responsaveis.loc[self.df_responsaveis["Evidência msg exc"].str.contains("faltante, sem prazo de chegada.", na=False), "Evidência msg exc"] = None
        self.df_responsaveis.loc[self.df_responsaveis["Evidência msg exc"].str.contains("materiais faltantes, sem prazo de chegada.", na=False), "Evidência msg exc"] = None
        
        self.df_responsaveis.loc[(self.df_responsaveis["Evidência msg exc"].isna()) & (self.df_responsaveis["Ação msg exc"] == "Follow-up arraste"), "Ação msg exc"] = None

    def retorna_ordens_pendentes(self):
        '''
        Ordens Pendentes, sempre retirando dados na lista de falta para serem sobreescritos futuramente (por conta de mudanças de prazos)
        '''
        self._filtra_retorno()
        return self.df_responsaveis
 
if __name__ == "__main__":
    self = TrataResponsavel()
    # self.agrega_dados()
    # self.analise_ordem_atraso_x_msn_exc()
    # self.data_types()
    # self.salva_hist_completo()
    # self.retorna_ordens_pendentes()

