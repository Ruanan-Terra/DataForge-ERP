import win32com.client
import pandas as pd
import numpy as np
import os
import pythoncom
from util import sap_gui as sap
from util import excel_util as util
from util import logger_helper as logger_
import threading
import time
import shutil
user_profile_path = os.path.expanduser("~")


class ExtracaoSAP:
    def __init__(self, log):
        self.log = log
        # [Diretório Local Genérico]
        self.path_sap = os.getenv("ERP_DATA_DIR", "./data") + "/BasesSAP"
        # [Diretório Corporativo Genérico]
        self.path_consult = os.getenv("ERP_DATA_DIR", "./data") + "/BaseConsulta"
               
    def conecta_sap(self, session_number = 0):
        ### <<< FAZ A CONEXÃO COM O SAP ### <<<
        pythoncom.CoInitialize()
        # Conexão SAP
        sap_g = win32com.client.GetObject("SAPGUI").GetScriptingEngine
        session = sap_g.FindById(f'ses[{session_number}]')  # Janela escolhida
        return session

    def abre_sap(self):
        inst_sap = sap.SapGui(self.log)

        util.fecha_excel()
        inst_sap.login()
        inst_sap.abre_sessoes(5)

    def extract_coois(self):
        session = self.conecta_sap(0)
        session.findById("wnd[0]/tbar[0]/okcd").text = "/ncoois"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/txtV-LOW").text = "LAYOUT_ORD"
        session.findById("wnd[1]/usr/txtENAME-LOW").text = ""
        session.findById("wnd[1]/usr/txtENAME-LOW").setFocus()
        session.findById("wnd[1]/usr/txtENAME-LOW").caretPosition = 0
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").pressToolbarButton("&NAVIGATION_PROFILE_TOOLBAR_EXPAND")
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "COOIS.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 10
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()
       
        df = pd.read_excel(os.path.join(self.path_sap, "COOIS.xlsx"))
       
        df["Obra"].drop_duplicates().to_csv(os.path.join(self.path_consult, "Obras.txt"), index=False, header=False)
        
        ord_pco = df[df["Tipo de ordem"] == "ZAAA"][["Ordem"]].reset_index(drop = True)
        
        ord_pco["Ordem"].drop_duplicates().to_csv(os.path.join(self.path_consult, "OrdensPcoCoois.txt"), index=False, header=False)
        
        df["Nº do material"].drop_duplicates().to_csv(os.path.join(self.path_consult, "MateriaisCOOIS.txt"), index=False, header=False)
        

        kits_esp = ("1", "5", "X99")
        kit_ignorar = "120"
        
        df[(df["Planejador MRP"].str.startswith(kits_esp)) & (df["Planejador MRP"] != kit_ignorar)]["Elemento PEP"].drop_duplicates().to_csv(os.path.join(self.path_consult, "PepCOOIS.txt"), index=False, header=False)

    def extract_exception_messages(self):
        session = self.conecta_sap(1)
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{os.getenv('SAP_TX_PLANNING', 'ZPP_GENERIC_PLANNING')}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").currentCellRow = 5
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "5"
        session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").doubleClickCurrentCell()
        session.findById("wnd[0]").sendVKey(8)
        ###########################################################################################################
        session.findById("wnd[0]/tbar[1]/btn[33]").press()
        session.findById("wnd[1]/usr/cntlGRID/shellcont/shell").currentCellRow = 1
        session.findById("wnd[1]/usr/cntlGRID/shellcont/shell").selectColumn("VARIANT")
        session.findById("wnd[1]/usr/cntlGRID/shellcont/shell").selectedRows = ""
        session.findById("wnd[1]/tbar[0]/btn[38]").press()
        session.findById("wnd[2]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/ctxt%%DYN001-LOW").text = "/LAYOUT"
        session.findById("wnd[2]/usr/ssub%_SUBSCREEN_FREESEL:SAPLSSEL:1105/ctxt%%DYN001-LOW").caretPosition = 4
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]/usr/cntlGRID/shellcont/shell").selectedRows = "0"
        session.findById("wnd[1]/usr/cntlGRID/shellcont/shell").clickCurrentCell()
        ###########################################################################################################
        session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").select()
        # session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "ExceptionMessages.xlsx"
        session.findById("wnd[1]/tbar[0]/btn[11]").press()
        util.fecha_excel()


    def extract_material_master(self):
        session = self.conecta_sap(0)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{os.getenv('SAP_TX_TABLE_VIEWER', 'ZTABLE_VIEWER_GENERIC')}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/txtP_TABLE").text = "mara"
        session.findById("wnd[0]/usr/txtP_TABLE").caretPosition = 4
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").text = "/LAYOUT_MRP"
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").text = os.getenv("SAP_USER_ID", "DEMO_USER")
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").setFocus()
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").caretPosition = 8
        session.findById("wnd[1]").sendVKey(0)
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").setFocus()
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").press()
        session.findById("wnd[1]/tbar[0]/btn[21]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = self.path_consult
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "MateriaisCOOIS.txt"
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = 18
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "MARA.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 9
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()


    def extract_project_characteristics(self):
        session = self.conecta_sap(1)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{os.getenv('SAP_TX_TABLE_VIEWER', 'ZTABLE_VIEWER_GENERIC')}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/txtP_TABLE").text = os.getenv("SAP_TX_PROJECT_INFO", "ZTS_GENERIC_PROJECTS")
        session.findById("wnd[0]/usr/txtP_TABLE").caretPosition = 7
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/mbar/menu[2]/menu[0]/menu[0]").select()
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").text = "LAYOUT_PROJ"
        session.findById("wnd[1]/usr/txtGS_SE16N_LT-UNAME").text = os.getenv("SAP_USER_ID", "DEMO_USER")
        session.findById("wnd[1]/usr/ctxtGS_SE16N_LT-NAME").caretPosition = 8
        session.findById("wnd[1]").sendVKey(0)
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").setFocus()
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").press()
        session.findById("wnd[1]/tbar[0]/btn[21]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = self.path_consult
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "Obras.txt"
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = 9
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "ProjectCharacteristics.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 12
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()
        


    def extract_quality_claims(self):
        session = self.conecta_sap(2)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{os.getenv('SAP_TX_QUALITY', 'ZSD_GENERIC_QUALITY')}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/btnBTN_REPORT").press()
        session.findById("wnd[0]/usr/btn%_S_OBRA_%_APP_%-VALU_PUSH").press()
        session.findById("wnd[1]/tbar[0]/btn[23]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = self.path_consult
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "Obras.txt"
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = 9
        session.findById("wnd[2]/tbar[0]/btn[0]").press()
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/shell/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/shell/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "QualityClaims.xlsx"
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()

    def extract_wbs_elements(self):
        '''Acessa a tabela PRPS informando o elemento PEP das ordens dos kits especiais. Essas são ordens com os seguintes filtros:
        Tipo de Ordem: ZEEE ou ZFFF ou ZGGG
        Planejador MRP: 1* ou 5* ou X99'''

        session = self.conecta_sap(3)
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{os.getenv('SAP_TX_TABLE_VIEWER', 'ZTABLE_VIEWER_GENERIC')}"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/txtP_TABLE").text = "PRPS"
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/ctxtGD-VARIANT").text = "/LAYOUT_PRPS"
        session.findById("wnd[0]/usr/ctxtGD-VARIANT").caretPosition = len("/LAYOUT_PRPS")
        session.findById("wnd[0]/usr/txtGD-MAX_LINES").text = "1.519.756"
        session.findById("wnd[0]").sendVKey(71)
        session.findById("wnd[1]/usr/sub:SAPLSPO4:0300/txtSVALD-VALUE[0,21]").text = "Elemento PEP"
        session.findById("wnd[1]/usr/sub:SAPLSPO4:0300/txtSVALD-VALUE[0,21]").caretPosition = len("Elemento PEP")
        session.findById("wnd[1]/tbar[0]/btn[0]").press()

        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").setFocus()
        session.findById("wnd[0]/usr/tblSAPLSE16NSELFIELDS_TC/btnPUSH[4,1]").press()

        session.findById("wnd[1]/tbar[0]/btn[21]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = self.path_consult
        session.findById("wnd[2]/usr/ctxtDY_PATH").caretPosition = len(self.path_consult)
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "PepCOOIS.txt"
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = len("PepCOOIS")
        session.findById("wnd[2]/tbar[0]/btn[0]").press()
        session.findById("wnd[1]/tbar[0]/btn[8]").press()
        session.findById("wnd[0]/tbar[1]/btn[8]").press()
        

        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlRESULT_LIST/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_PATH").caretPosition = len(self.path_sap)
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "prps_docs_esp.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 10
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()
        
    def extract_coois_components(self):
        session = self.conecta_sap(4)
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = "/ncoois"
        session.findById("wnd[0]").sendVKey(0)
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/cmbPPIO_ENTRY_SC1100-PPIO_LISTTYP").key = "PPIOM000"
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/ctxtPPIO_ENTRY_SC1100-ALV_VARIANT").text = "/00000000001"
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/ctxtPPIO_ENTRY_SC1100-ALV_VARIANT").setFocus()
        session.findById("wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/ctxtPPIO_ENTRY_SC1100-ALV_VARIANT").caretPosition = 5
        session.findById("wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/btn%_S_AUFNR_%_APP_%-VALU_PUSH").press()
        session.findById("wnd[1]/tbar[0]/btn[23]").press()
        session.findById("wnd[2]/usr/ctxtDY_PATH").text = self.path_consult
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = "OrdensPcoCoois.txt"
        session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = 18
        session.findById("wnd[2]").sendVKey(0)
        session.findById("wnd[1]").sendVKey(8)
        session.findById("wnd[0]").sendVKey(8)
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").pressToolbarButton("&NAVIGATION_PROFILE_TOOLBAR_EXPAND")
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").pressToolbarContextButton("&MB_EXPORT")
        session.findById("wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell").selectContextMenuItem("&XXL")
        session.findById("wnd[0]").sendVKey(0)
        # except: pass
        session.findById("wnd[1]/usr/ctxtDY_PATH").text = self.path_sap
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = "CooisCompPCO.xlsx"
        session.findById("wnd[1]/usr/ctxtDY_FILENAME").caretPosition = 17
        session.findById("wnd[1]").sendVKey(11)
        util.fecha_excel()


    def executor(self):
        # Função 1
        def tarefa1():
            self.extract_coois()

        # Função 2
        def tarefa2():
            self.extract_exception_messages()

        # Criando as threads
        thread1 = threading.Thread(target=tarefa1)
        thread2 = threading.Thread(target=tarefa2)

        # Iniciando as threads
        thread1.start()
        thread2.start()

        # Aguardando as threads terminarem
        thread1.join()
        thread2.join()

        # Função 5
        def tarefa3():
            self.extract_material_master()

        # Função 4
        def tarefa4():
            self.extract_project_characteristics()

        # Função 5
        def tarefa5():
            self.extract_quality_claims()

        # Função 6
        def tarefa6():
            self.extract_wbs_elements()

        # Função 7
        def tarefa7():
            self.extract_coois_components()

        # Criando as threads
        thread3 = threading.Thread(target=tarefa3)
        thread4 = threading.Thread(target=tarefa4)
        thread5 = threading.Thread(target=tarefa5)
        thread6 = threading.Thread(target=tarefa6)
        thread7 = threading.Thread(target=tarefa7)

        # Iniciando as threads
        thread3.start()
        thread4.start()
        thread5.start()
        thread6.start()
        thread7.start()

        # Aguardando as threads terminarem
        thread3.join()
        thread4.join()
        thread5.join()
        thread6.join()
        thread7.join()
        
        util.fecha_excel()
        print("Execuções simultâneas concluídas.")

if __name__ == "__main__":
    self = ExtracaoSAP("log")
    # self.abre_sap()
    # self.executor()
