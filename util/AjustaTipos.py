import pandas as pd
import numpy as np
from datetime import datetime
import time
import os

class AjusteBases:
    def __init__(self):
        pass
    
    def tipos_responsaveis(self, df_responsaveis):
        df_responsaveis["Planejador"] = df_responsaveis["Planejador"].astype("category")
        df_responsaveis["Ordem"] = df_responsaveis["Ordem"].astype(str).str.zfill(7)
        df_responsaveis["Tipo de ordem"] = df_responsaveis["Tipo de ordem"].astype(str).str.zfill(4)
        df_responsaveis["Respon.ctrl.produção"] = df_responsaveis["Respon.ctrl.produção"].astype(str).str.zfill(3)
        df_responsaveis["Nº do material"] = df_responsaveis["Nº do material"].astype(str)
        df_responsaveis["Texto breve material"] = df_responsaveis["Texto breve material"].astype(str)
        df_responsaveis['Obra'] = df_responsaveis['Obra'].str.replace('.0', '', regex=False)
        df_responsaveis["Depósito"] = df_responsaveis["Depósito"].astype(str)
        df_responsaveis["Kit/Planej. MRP"] = df_responsaveis["Kit/Planej. MRP"].astype(str)
        df_responsaveis["Linha"] = df_responsaveis['Linha'].astype(str).str.replace('.0', '', regex=False).str.replace('nan', '', regex=False)
        df_responsaveis["Cabina"] = df_responsaveis['Cabina'].astype(str).str.replace('.0', '', regex=False).str.replace('nan', '', regex=False)
        df_responsaveis["Modelo QC"] = df_responsaveis['Modelo QC'].astype(str).str.replace('.0', '', regex=False).str.replace('nan', '', regex=False)
        df_responsaveis["Elemento PEP"] = df_responsaveis['Elemento PEP'].str.replace('nan', '', regex=False)
        df_responsaveis["Data de conclusão base"] = pd.to_datetime(df_responsaveis["Data de conclusão base"], errors = "coerce")
        df_responsaveis["Data Tarefa de Planejamento"] = pd.to_datetime(df_responsaveis["Data Tarefa de Planejamento"], errors = "coerce")
        df_responsaveis['Data início (prog.)'] = pd.to_datetime(df_responsaveis['Data início (prog.)'], errors='coerce')
        df_responsaveis["Quantidade da ordem (GMEIN)"] = pd.to_numeric(df_responsaveis["Quantidade da ordem (GMEIN)"], errors="coerce")
        df_responsaveis["Qtd.confirmada (GMEIN)"] = pd.to_numeric(df_responsaveis["Qtd.confirmada (GMEIN)"], errors="coerce")
        df_responsaveis["Qtd.fornecida (GMEIN)"] = pd.to_numeric(df_responsaveis["Qtd.fornecida (GMEIN)"], errors="coerce")
        df_responsaveis["Status do sistema"] = df_responsaveis["Status do sistema"].astype(str)
        df_responsaveis["Status Ordem"] = df_responsaveis["Status Ordem"].astype(str)
        df_responsaveis["Motivo Macro ord atraso"] = df_responsaveis['Motivo Macro ord atraso'].str.replace('nan', '', regex=False)
        df_responsaveis["Motivo Micro ord atraso"] = df_responsaveis['Motivo Micro ord atraso'].str.replace('nan', '', regex=False)
        df_responsaveis["Prazo"] = pd.to_datetime(df_responsaveis["Prazo"], errors = "coerce")
        df_responsaveis["Data Entrada Ordem"] = pd.to_datetime(df_responsaveis["Data Entrada Ordem"], errors = "coerce")
        df_responsaveis["Criado por"] = df_responsaveis['Criado por'].str.replace('.0', '', regex=False).str.replace('nan', '', regex=False)
        df_responsaveis["Prioridade"] = df_responsaveis['Prioridade'].astype(str).str.replace('.0', '', regex=False).str.replace('nan', '', regex=False)
        df_responsaveis["Planejador MRP"] = df_responsaveis["Planejador MRP"].astype(str)
        df_responsaveis["Dta.reprogramação"] = pd.to_datetime(df_responsaveis["Dta.reprogramação"], errors = "coerce")
        df_responsaveis["Data Entrada Msg Exc"] = pd.to_datetime(df_responsaveis["Data Entrada Msg Exc"], errors = "coerce")
        df_responsaveis["Msg 07"] = pd.to_datetime(df_responsaveis["Msg 07"], errors = "coerce")
        df_responsaveis["Msg 10"] = pd.to_datetime(df_responsaveis["Msg 10"], errors = "coerce")
        df_responsaveis["Msg 15"] = pd.to_datetime(df_responsaveis["Msg 15"], errors = "coerce")
        df_responsaveis["Msg 20"] = pd.to_datetime(df_responsaveis["Msg 20"], errors = "coerce")
        df_responsaveis["minDeadLine"] = pd.to_datetime(df_responsaveis["minDeadLine"], errors = "coerce")
        df_responsaveis["Ação msg exc"] = df_responsaveis["Ação msg exc"].astype(str).replace("nan", None).replace("None", None)
        df_responsaveis["Evidência msg exc"] = df_responsaveis["Evidência msg exc"].astype(str).replace("nan", None).replace("None", None)
        df_responsaveis["Depósito"] = df_responsaveis["Depósito"].astype(str)
        df_responsaveis["Status"] = df_responsaveis["Status"].astype(str)
        return df_responsaveis

