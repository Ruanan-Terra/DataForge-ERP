import pandas as pd
import numpy as np
from datetime import datetime
import os
import warnings

warnings.filterwarnings(action="ignore")

list_hist = []

path = os.getenv("ERP_DATA_DIR", "./data") + "/Historicos/Mestre de Ordens"

for file_ in os.listdir(path):
    # break
    df_temp = pd.read_parquet(os.path.join(path, file_))
    df_temp["Arquivo Fonte"] = pd.to_datetime(file_[:-8].replace("_", "/"))
    
    list_hist.append(df_temp)

final_df = pd.concat(list_hist, ignore_index=False)

final_df["Arquivo Fonte"] = pd.to_datetime(final_df["Arquivo Fonte"], format="%d/%m/%y")

final_df = final_df[final_df["minDeadLine"].notna()]

df_agrupado = []
final_df = final_df[final_df["Ordem"] == "6688385"]

for value, table in final_df.groupby(["Ordem"]):
    dict_table = {
        "Ordem": value[0],
        "Planejador": table["Planejador"].iloc[0],
        "Tipo de ordem": table["Tipo de ordem"].iloc[0],
        "Primeira aparição na BASE": table["Arquivo Fonte"].min(),
        "Última aparição no SAP": table["Arquivo Fonte"].max(),
        "Prazo 07": table["Msg 07"].min(),
        "Prazo 10": table["Msg 10"].min(),
        "Prazo 15": table["Msg 15"].min(),
        "Prazo 20": table["Msg 20"].min(),
        "Maior data sem preenchimento de Ação": table[table["Ação msg exc"].isna()]["Arquivo Fonte"].max(),
        "Ação": table["Ação msg exc"].iloc[0],
        "Evidência": table["Evidência msg exc"].iloc[0],
    }
    df_agrupado.append(dict_table)

df_final_teste = pd.DataFrame(df_agrupado)
print(df_final_teste.head())
