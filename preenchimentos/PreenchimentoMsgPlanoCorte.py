import win32com.client
import pandas as pd
import numpy as np
import os
import pythoncom

user_profile_path = os.path.expanduser("~")

class AnalisePlanoCorte:
    def __init__(self, df_mestre):
        # [Diretório Corporativo Genérico]
        #self.path = os.getenv("ERP_DATA_DIR", "./data")
        self.path = os.getenv("ERP_DATA_DIR", "./data")# [Diretório de Rede Genérico]
        self.df_mestre = df_mestre.copy()
        
    def conecta_sap(self, session_number = 0):
        ### <<< FAZ A CONEXÃO COM O SAP ### <<<
        pythoncom.CoInitialize()
        # Conexão SAP
        sap_g = win32com.client.GetObject("SAPGUI").GetScriptingEngine
        session = sap_g.FindById(f'ses[{session_number}]')  # Janela escolhida
        return session
    
    def le_historico_planos(self):
        self.df_hist = pd.read_excel(os.path.join(self.path, "AnalisePlanoCorte", "BasesSAP", "Historicos de planos de corte.xlsx"),dtype=str)

    # def define_ordens_consulta(self):
    #     self.df_mestre = pd.read_excel(os.path.join(self.path, "BasesFinaisConsulta", "MestreOrdens.xlsx"))

    def regra_negocio(self):
        self.df_mestre_ = self.df_mestre[~self.df_mestre["Ordem"].isin(self.df_hist["Ordem"].unique())].copy()
        if self.df_mestre.empty:
            self.parar_script = True

    def gera_base_consulta(self):
        self.df_mestre_.dropna(subset="minDeadLine", inplace=True)
        # try:
        # [Diretório Corporativo Genérico]
        #     self.df_mestre_["Ordem"].drop_duplicates().to_csv(os.path.join(self.path_old, "AnalisePlanoCorte", "OrdensConsulta.txt"), header=False, index=False)
        # finally:
        self.df_mestre_["Ordem"].drop_duplicates().to_csv(os.path.join(self.path, "AnalisePlanoCorte", "OrdensConsulta.txt"), header=False, index=False)

    def extrai_planos(self, set_session):
        session = self.conecta_sap(set_session)
        session.findById("wnd[0]/tbar[0]/okcd").text = "/nextrai_planos"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/btn%_S_AUFNR_%_APP_%-VALU_PUSH").press()
        session.findById("wnd[1]/tbar[0]/btn[23]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = os.path.join(self.path, "AnalisePlanoCorte")
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "OrdensConsulta.txt"
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = 18
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/shell/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/shell/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = os.path.join(self.path, "AnalisePlanoCorte", "BasesSAP")
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "BasePlanoCorte.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 19
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 19
        session.findById("wnd[1]").sendVKey(11)
    
    def tratamento_basico(self):
        self.df = pd.read_excel(os.path.join(self.path, "AnalisePlanoCorte", "BasesSAP", "BasePlanoCorte.xlsx"),
                           usecols=["Ordem", "Programa de corte"],
                           dtype=str)

        lista_temp = []
        for ordem, table in self.df.groupby("Ordem"):
            lista_temp.append({
                "Ordem": ordem,
                "Planos de corte": ", ".join(table["Programa de corte"].tolist())
            })

        # AQUI: não precisa de concat, o DataFrame já sai pronto
        self.df = pd.DataFrame(lista_temp)

        self.df["Texto Plano de Corte"] = self.df.apply(
                                            lambda row: (
                                                f"Ordem com plano(s) de corte {row['Planos de corte']} "
                                            ),
                                            axis=1
                                        )

    def agrega_plano_hist(self):
        self.df = pd.concat([self.df, self.df_hist], ignore_index=True)
        
    def gera_hist(self):
        # try:
        # [Diretório Corporativo Genérico]
        #     self.df[["Ordem", "Planos de corte", "Texto Plano de Corte"]].to_excel(os.path.join(self.path_old, "AnalisePlanoCorte", "BasesSAP", "Historicos de planos de corte.xlsx"), index=False)
        # finally:
        self.df[["Ordem", "Planos de corte", "Texto Plano de Corte"]].to_excel(os.path.join(self.path, "AnalisePlanoCorte", "BasesSAP", "Historicos de planos de corte.xlsx"), index=False)

    
    def preenche_dados(self):
        self.df = self.df[["Ordem", "Planos de corte", "Texto Plano de Corte"]]
        
        # df_master = pd.read_excel(
        #     os.path.join(self.path, "BasesFinaisConsulta", "MestreOrdens.xlsx"),
        #     dtype={"Ordem" : str}
        # )

        # 2) mapeamento texto→ordem
        map_texto = self.df.set_index("Ordem")["Texto Plano de Corte"]

        mask_evid = (
            self.df_mestre["Ordem"].isin(map_texto.index) &
            self.df_mestre["Msg 15"].notna() 
            # self.df_mestre["Evidência msg exc"].isna()    # <— só onde está em branco
        )
        self.df_mestre.loc[mask_evid, "Evidência msg exc"] = (
            self.df_mestre.loc[mask_evid, "Ordem"].map(map_texto)
        )

        mask_acao = (
            self.df_mestre["Evidência msg exc"].str.contains("Ordem", na = False)
            # self.df_mestre["Ação msg exc"].isna()         # <— só onde está em branco
        )
        self.df_mestre.loc[mask_acao, "Ação msg exc"] = "Manter na data"

        self.df_MestreOrdensFinal = self.df_mestre.copy()


# if __name__ == "__main__":
#     self = AnalisePlanoCorte(status_cnpa.df_mestre)
#     self.le_historico_planos()
#     self.define_ordens_consulta()
#     self.regra_negocio()
#     self.gera_base_consulta()
#     self.extrai_planos(0)
#     self.tratamento_basico()
#     self.agrega_plano_hist()
#     self.gera_hist()
#     self.preenche_dados()



