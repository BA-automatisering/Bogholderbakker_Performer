"""This module contains the main process of the robot."""

import os
import time
import datetime
from datetime import date
import random 
import string
import subprocess
import re
import json
from collections import Counter
from robot_framework import globals
from robot_framework import reset
from robot_framework.BA_functions import get_client_func

from OpenOrchestrator.orchestrator_connection.connection import OrchestratorConnection
from OpenOrchestrator.database.queues import QueueElement
from OpenOrchestrator.database.queues import QueueStatus

from selenium import webdriver
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.by import By
from selenium.common.exceptions import TimeoutException
import pyautogui
import win32com.client
#import new_password
from openpyxl import load_workbook, workbook
from pywinauto import Application
from pywinauto.keyboard import send_keys
from pywinauto import mouse
import win32clipboard
import win32gui
import win32con
import win32api
import multiprocessing
import pythoncom


from robot_framework.exceptions import BusinessError

n = 0

# pylint: disable-next=unused-argument
def process(orchestrator_connection: OrchestratorConnection, queue_element: QueueElement | None = None) -> None:
    """Do the primary process of the robot."""
    #orchestrator_connection.log_trace("Running process...")
    
    def more_than_200(session, id_str):
        try:
            return session.findById(id_str)
        except Exception:
            return None
    
    def goto_bogholderbakker_i_SAP():
        #orchestrator_connection.log_trace("goto_bogholderbakker_i_SAP started...")
        time.sleep(3)
        obj_sess = get_client_func.get_client()
        obj_sess.findById("wnd[0]").maximize()
        obj_sess.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell").expandNode("0000001203")
        obj_sess.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell").selectedNode = "0000001204"
        obj_sess.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell").topNode = "0000000354"
        obj_sess.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell").doubleClickNode("0000001204")
        
        btn = more_than_200(obj_sess, "wnd[1]/usr/btnDY_VAROPTION3")
        if btn:
            btn.press()
        else:
            print("Not more than 200 in inboks")
            
        obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell").expandNode("          5")
        obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell").topNode = "          1"
        obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell").expandNode("         24")
        obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell").topNode = "          1"
    
    def go_to_specific_bakke():
        #orchestrator_connection.log_trace("go_to_specifik_bakkke started...")
        #obj_sess = get_client()
        obj_sess = get_client_func.get_client()
        
        tree = obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell")
        node_keys = tree.GetAllNodeKeys()
        selectedNodeList = []
        for key in node_keys:
            #print(key, "-", tree.GetNodeTextByKey(key)) #Viser sammenhæng mellem navn og nummer
            selectedNodeList.append({"key":key,"name":tree.GetNodeTextByKey(key)})
            
        id = next((p for p in selectedNodeList if p["name"].lower() == globals.aktuel_bogholderbakke.lower()), None)

        if not id == None:
            for x in id.items():
                if x[0] == "key":
                    nr = x[1]

            obj_sess.findById("wnd[0]").maximize()
            obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell").selectedNode = "         24"
            obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[0]/shell").selectedNode = nr  #Her er nummer som passer med navnet

        else:
            orchestrator_connection.log_trace(f"Bogholderbakken '{globals.aktuel_bogholderbakke}' er ikke aktuel lige nu...")
            print(f"Bogholderbakken '{globals.aktuel_bogholderbakke}' er ikke aktuel lige nu...")
            raise BusinessError(f"Bogholderbakken '{globals.aktuel_bogholderbakke}' er ikke aktuel lige nu...")
        
    def add_queue_items_to_queue(target, source):
        # Prepare references and data for the bulk creation function
        references = tuple(item["Reference"] for item in queue_items)  # Extract references as a tuple
        data = tuple(json.dumps(item["SpecificContent"], ensure_ascii=False) for item in queue_items)  # Convert SpecificContent to JSON strings

        # Bulk add queue items to OpenOrchestrator
       
        try:
            orchestrator_connection.bulk_create_queue_elements(target, references, data, created_by=source)
            orchestrator_connection.log_info(f"Successfully added {len(queue_items)} items to the queue.")
        except Exception as e:
            print(f"An error occurred while adding items to the queue: {str(e)}")
            orchestrator_connection.log_error(f"An error occurred while adding items to the queue: {str(e)}")
        
    def wait_for_element(session, element_id, timeout=30, interval=0.5):
        start = time.time()

        while time.time() - start < timeout:
            try:
                return session.findById(element_id)
            except:
                time.sleep(interval)

        orchestrator_connection.log_error(f"Element ikke fundet inden for {timeout} sekunder: {element_id}")
        raise TimeoutError(f"Element ikke fundet inden for {timeout} sekunder: {element_id}")
    
    def press_sap_button(obj_sess, button="APRO", timeout=20):
        grid_id = (
            "wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/"
            "shellcont[1]/shell/shellcont[0]/shell"
        )

        start = time.monotonic()
        last_error = None

        while time.monotonic() - start < timeout:
            try:
                # Vent på at SAP ikke er optaget
                if obj_sess.Busy:
                    time.sleep(0.5)
                    print("Busy")
                    continue

                # Find tabellen igen
                grid = obj_sess.findById(grid_id) #Aktiveret igen 04-11-2026

                # Tryk på knappen
                grid.pressToolbarButton(button)
                print("Tryk på knappen")

                return True

            except Exception as e:
                last_error = e
                time.sleep(0.5)
                orchestrator_connection.log_error(f"Kunne ikke trykke på SAP-knappen '{button}' " + f"inden for {timeout} sekunder. " + f"Sidste fejl: {last_error}")
                print((f"Kunne ikke trykke på SAP-knappen '{button}' " + f"inden for {timeout} sekunder. " + f"Sidste fejl: {last_error}"))

        raise TimeoutError(
            f"Kunne ikke trykke på SAP-knappen '{button}' "
            f"inden for {timeout} sekunder. "
            f"Sidste fejl: {last_error}"
        )
    
    
    specific_content = json.loads(queue_element.data)
    # Assign variables from SpecificContent
    invoiceNo = specific_content.get("invoiceNo", None)
    title = specific_content.get("title", None).strip()
    eanNr = specific_content.get("eanNr", None)
    fakturabeløb = specific_content.get("fakturabeløb", None)
    leverandør = specific_content.get("leverandør", None)
    queue_type = specific_content.get("type", None)
    if queue_type == None:
        queue_type=""
    
    if globals.queue_start == True:
        if not globals.aktuel_Queue == "Bogholderbakke_FakturaKontrolCenter":
            goto_bogholderbakker_i_SAP()
            go_to_specific_bakke()
            globals.queue_start = False
        
    globals.item_count += 1
    orchestrator_connection.log_trace(str(globals.item_count)+" NEW: "+title)
    print(str(globals.item_count)+" NEW: "+title)
    time.sleep(1)
    
    if not globals.aktuel_bogholderbakke == "FakturaKontrolCenter":
        time.sleep(1)
        try:
            obj_sess = get_client_func.get_client()
            #obj_sess.findById("wnd[0]/mbar/menu[3]/menu[6]").select()
            obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").selectedRows = "0"
            obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").selectionChanged
            time.sleep(1)
            try:
                grid = wait_for_element(
                    obj_sess,
                    "wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell",
                    timeout=20
                )
            except Exception as e:
                orchestrator_connection.log_error(f"Fejltype: {type(e).__name__}"+" "+f"Fejlbeskrivelse: {e}")
                raise
                
            time.sleep(1)
            nr = 0
            nr2 = -1
            data = []
            for r in range(grid.RowCount):
                a = grid.GetCellValue(r,"WI_TEXT")
                data.append({
                    "no": nr,
                    "title": a
                })
                nr += 1
            id = next((p for p in data if p["title"].lower() == title.lower()), None)
        
            try:
                nr2 = id["no"]
                orchestrator_connection.log_trace(str(globals.item_count)+" Nr i liste = "+str(nr2))
                time.sleep(1)
                obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").currentCellColumn = "WI_TEXT"
                time.sleep(1)
                obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").selectedRows = nr2
                time.sleep(1)
                obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").selectionChanged
                time.sleep(1)
                orchestrator_connection.log_trace(str(globals.item_count)+" Er valgt, men endnu ikke åbnet")
                press_sap_button(obj_sess, "APRO", timeout=20) #for 'Haandter afvist' åbnes WebViev
                
                time.sleep(1)
                
                
                if queue_element.queue_name=="Bogholderbakke_NulBeløb":
                    obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("", "", "SAPEVENT:DECI:0001")
                    obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").setFocus
                    obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").caretPosition = 10

                    invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                    if invoiceNo == invoiceNo_txt:
                        print("invoiceNo_txt "+invoiceNo_txt+" Korrekt er åbnet")
                        obj_sess.findById("wnd[0]/mbar/menu[0]/menu[6]").select() #Klik Slet
                        sbar = obj_sess.findById("wnd[0]/sbar")
                        print("invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
                        orchestrator_connection.log_trace(str(globals.item_count)+" TYPE: "+sbar.MessageType+" - "+sbar.Text)
                        time.sleep(2)
                        #obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").pressToolbarButton("EREF") #Hvad sker her?
                        orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, sbar.Text)
                    #time.sleep(2)
                
                if queue_element.queue_name=="Bogholderbakke_XML":
                    obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0002")
                    
                    invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                    if invoiceNo == invoiceNo_txt:
                        obj_sess.findById("wnd[0]/mbar/menu[0]/menu[3]").select() #Gem forudregistreret bilag
                        i = 1
                        while i < 6:
                            sbar = obj_sess.findById("wnd[0]/sbar")
                            print("TYPE: "+sbar.MessageType+" - Text: "+sbar.Text)
                            orchestrator_connection.log_trace(str(globals.item_count)+" TYPE: "+sbar.MessageType+" - "+sbar.Text)
                            if i == 5 or (not sbar.MessageType == "E" and not sbar.MessageType == "W") :
                                break
                            pyautogui.press('enter')
                            time.sleep(1)
                            i += 1
                            
                        try:
                            invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                            if invoiceNo == invoiceNo_txt:
                                obj_sess.findById("wnd[0]/tbar[0]/btn[12]").press() #Afbryd - rød knap
                                obj_sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press() #Ja
                                obj_sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press() #Fortsæt
                        except:
                            print("Er tilbage ved listen...")
                            #orchestrator_connection.log_trace("Er tilbage ved listen...")
                        
                        #sbar = obj_sess.findById("wnd[0]/sbar") #Behøves ikke her
                        print("invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
                        orchestrator_connection.log_trace(str(globals.item_count)+" TYPE: "+sbar.MessageType+" - "+sbar.Text)
                        orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, sbar.Text)
                        time.sleep(1)
                    else:
                        print("Forkert er åbnet")
                        orchestrator_connection.log_trace("invoiceNo: "+invoiceNo+" - denne er ikke åbnet...")
                        raise BusinessError("Forkert faktura valgt...")
                        
                if queue_element.queue_name=="Bogholderbakke_DobbeltFaktura":
                    #obj_sess = get_client()
                    obj_sess = get_client_func.get_client()
                    obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0002")
                    
                    #Træk direkte fra siden
                    grid = obj_sess.findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell")
                    
                    tmp = []
                    for r in range(grid.RowCount):
                        FakNo = grid.GetCellValue(r,"BELNR")
                        Reference = grid.GetCellValue(r,"XBLNR")
                        FakturaBruttoBelob = grid.GetCellValue(r,"RMWWR")
                        Fakturaudsteder = grid.GetCellValue(r,"LIFNR")
                        Regnskabsaar = grid.GetCellValue(r,"GJAHR")
                        Bilagsdato = grid.GetCellValue(r,"BLDAT")
                        EAN = grid.GetCellValue(r,"BKTXT")
                        tmp.append({
                            'FakNo':FakNo,
                            'Reference':Reference, 
                            'FakturaBruttoBelob':FakturaBruttoBelob, 
                            'Fakturaudsteder':Fakturaudsteder, 
                            'Regnskabsaar':Regnskabsaar, 
                            'Bilagsdato':Bilagsdato, 
                            'EAN':EAN})
                    
                    resultat = Counter(d["FakNo"] for d in tmp)
                    correct = invoiceNo in Counter(d["FakNo"] for d in tmp)
                    if not correct:
                        print("Forkert er valgt...")
                        orchestrator_connection.log_trace("Forkert er valgt... her skal laves ERROR")
                    #print("FakNo")
                    #print(resultat)
                    
                    
                    noOfRowsTotal = len(tmp)
                    noOfRowsFakturaNr = len(Counter(d["FakNo"] for d in tmp))
                    noOfRowsReference = len(Counter(d["Reference"] for d in tmp))
                    noOfRowsFakturabeloeb = len(Counter(d["FakturaBruttoBelob"] for d in tmp))
                    noOfRowsFakturaudsteder = len(Counter(d["Fakturaudsteder"] for d in tmp))
                    noOfRowsAar = len(Counter(d["Regnskabsaar"] for d in tmp))
                    noOfRowsBilagsdato = len(Counter(d["Bilagsdato"] for d in tmp))
                    noOfRowsEAN = len(Counter(d["EAN"] for d in tmp))
                    
                    rule = 0
                    if (noOfRowsTotal == noOfRowsFakturaNr and noOfRowsReference == 1 and noOfRowsFakturabeloeb == 1 and noOfRowsFakturaudsteder == 1 and noOfRowsAar == 1 and noOfRowsEAN == 1 and noOfRowsTotal > 1):
                        rule = 1
                    if noOfRowsTotal == 1:
                        rule = 2
                    if (noOfRowsTotal == noOfRowsFakturaNr and noOfRowsReference == 1 and noOfRowsFakturabeloeb == 1 and noOfRowsFakturaudsteder == 1 and noOfRowsAar > 1 and noOfRowsTotal > 1):    
                        rule = 3
                    if (noOfRowsTotal == noOfRowsFakturaNr and noOfRowsReference == 1 and noOfRowsFakturabeloeb == 1 and noOfRowsFakturaudsteder == 1 and noOfRowsAar == 1 and not noOfRowsEAN == 1 and noOfRowsTotal > 1):
                        rule = 4    
                    if (rule == 0):
                        rule = 5
                    
                    match rule:
                        case 1:
                            print("Kontrol af faktura - rule 1 - slettes...")
                            #orchestrator_connection.log_trace("Kontrol af faktura - rule 1 - slettes...")
                            
                            #Bilag slettes her...
                            obj_sess.findById("wnd[0]/tbar[0]/btn[3]").press()
                            obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0001")
                            invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                            print("invoiceNo_txt "+invoiceNo_txt)
                    
                            if invoiceNo == invoiceNo_txt:
                                #print("Korrekt er åbnet...")
                                obj_sess.findById("wnd[0]/mbar/menu[0]/menu[6]").select() #Klik Slet
                                sbar = obj_sess.findById("wnd[0]/sbar")
                                print("invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
                                orchestrator_connection.log_trace(str(globals.item_count)+" TYPE: "+sbar.MessageType+" - "+sbar.Text)
                                orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, sbar.Text)
                            else:
                                print("Korrekt faktura IKKE åbnet...")
                                orchestrator_connection.log_trace("Korrekt faktura IKKE åbnet...")
                                raise BusinessError("Forkert faktura valgt...") 
                            
                        case 2:
                            print("Kun 1 faktura - rule 2 - kø-element til Faktura Kontrol Center")
                            orchestrator_connection.log_trace(str(globals.item_count)+" Kun 1 faktura - rule 2 - kø-element til 'Faktura Kontrol Center' samt manuelliste")
                            #Til manuel liste
                            globals.manuelliste.append({
                                "Område": "Fakturabeslut 03 - Kontroller dob fakt",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Kun en faktura; derfor slettes den ikke... frigives til Bruger senere i dag"
                            })
                            #Kø-element til Faktura Kontrol Center
                            row_data = {
                            "invoiceNo": invoiceNo,
                            "title": title
                            }
                            queue_items =[]
                            queue_items.append({
                                "SpecificContent": row_data,
                                "Reference": row_data["invoiceNo"]
                            })
                            add_queue_items_to_queue("Bogholderbakke_FakturaKontrolCenter","DobbeltFaktura")
                            
                            row_data = {
                                'Bakke':"FakturaKontrolCenter",
                                'Queue':"Bogholderbakke_FakturaKontrolCenter"
                            }
                            queue_items =[]
                            queue_items.append({
                                "SpecificContent": row_data,
                                "Reference": date.today().strftime("%d.%m.%Y")
                            })
                            add_queue_items_to_queue("Bogholderbakker_Skal_Behandles", "Bogholderbakker_Performer")
                            
                            obj_sess.findById("wnd[0]/tbar[0]/btn[3]").press()
                            obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0000")
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Kun 1 faktura - frigives til bruger senere i dag")
                            
                        case 3:
                            print("Aarstal ikke ens - rule 3 - manuelliste - frigives ikke til Bruger... Antal bilagsdato "+str(noOfRowsBilagsdato))
                            orchestrator_connection.log_trace(str(globals.item_count)+" Aarstal ikke ens - rule 3 - manuelliste - frigives ikke til Bruger...")
                            globals.manuelliste.append({
                                "Område": "Fakturabeslut 03 - Kontroller dob fakt",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Fakturaer er fra forskellige regnskabsår - ingen er slettet. Vil IKKE blive frigivet til Bruger senere i dag..."
                            })
                            obj_sess.findById("wnd[0]/tbar[0]/btn[3]").press()
                            obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0000")
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Fakturaer er fra forskellige regnskabsår - ingen er slettet")

                        case 4:
                            print("Forskellige EAN... - rule 4")
                            orchestrator_connection.log_trace(str(globals.item_count)+" Forskellige EAN numre... - rule 4")
                            globals.manuelliste.append({
                                "Område": "Fakturabeslut 03 - Kontroller dob fakt",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Forskellige EAN numre..."
                            })
                            obj_sess.findById("wnd[0]/tbar[0]/btn[3]").press()
                            obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0000")
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Forskellige EAN numre... på manuelliste")
                            
                        case 5:
                            print("Ingen rule valgt endnu... - rule 5")
                            orchestrator_connection.log_trace(str(globals.item_count)+" Ingen rule valgt endnu... - rule 5")
                            globals.manuelliste.append({
                                "Område": "Fakturabeslut 03 - Kontroller dob fakt",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Robotten har ingen regler for denne..."
                            })
                            obj_sess.findById("wnd[0]/tbar[0]/btn[3]").press()
                            obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0000")
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Ingen regel er valgt (rule 4)")
                                
                        case _:
                            print("Alt andet...")
                            orchestrator_connection.log_trace("Alt andet...")
                            obj_sess.findById("wnd[0]/tbar[0]/btn[3]").press()
                            obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0000")
                        
                    time.sleep(2)
                    #orchestrator_connection.log_trace("Rule: "+str(rule))
                        
                if queue_element.queue_name=="Bogholderbakke_HåndterAfvist":
                    reset.kill_edge(orchestrator_connection)
                    time.sleep(1)
                    orchestrator_connection.log_trace(str(globals.item_count)+" Bilagsvisning time1: "+datetime.datetime.now().strftime("%M-%S"))
                    app = Application(backend="uia").connect(
                        title_re="Bilagsvisning",
                        timeout=60
                    )
                    window = app.window(title_re="Bilagsvisning")
                    window.set_focus()
                    orchestrator_connection.log_trace(str(globals.item_count)+" Bilagsvisning time2: "+datetime.datetime.now().strftime("%M-%S"))
                    reset.kill_webview2(orchestrator_connection) #Hvis aktiv åbner og lukker Teams efter hvert kø-element
                    time.sleep(1)
                    obj_sess = get_client_func.get_client()
                    #print("obj_sess= "+str(obj_sess))
                    #if not str(obj_sess) == "<COMObject <unknown>>":
                    #    obj_sess = get_client_func.get_client()
                    #    orchestrator_connection.log_trace("obj_sess kaldt igen...")
                    time.sleep(1)
                    obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0002") #Fortsæt til manuel bogføring eller sletning
                    time.sleep(1)
                    orchestrator_connection.log_trace(str(globals.item_count)+" Fortsæt til manuel bogføring eller sletning")
                    #Tjek om den korrekte er åbnet
                    container = obj_sess.findById("wnd[0]/usr/subHEADER_AND_ITEMS:SAPLMR1M:6005/subVENDOR_DATA:SAPLMR1M:6510")
                    children = container.Children
                    
                    leverndør_txt = (children.ElementAt(1)).Text
                    if not leverandør == ("leverandør "+leverndør_txt):
                        leverndør_txt = (children.ElementAt(3)).Text
                    
                    invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                    print("invoiceNo_txt "+invoiceNo_txt)
                    
                    #if leverandør == ("leverandør "+leverndør_txt) and invoiceNo == invoiceNo_txt:
                    if (leverndør_txt.count(leverandør[11:])>0) and invoiceNo == invoiceNo_txt:
                        print("Korrekt er åbnet...")
                        orchestrator_connection.log_trace(str(globals.item_count)+" Korrekt er åbnet...")
                        KreditorLinje = (children.ElementAt(0)).Text
                        KreditorLinje = KreditorLinje.split(" ")
                        x = KreditorLinje[1]
                        while x[:1] == "0":
                            x = x[1:]
                        
                        if len(x) < 5:
                            print("Internt bilag - slettes ikke...")
                            orchestrator_connection.log_trace(str(globals.item_count)+" Internt bilag - slettes ikke...")
                            globals.manuelliste.append({
                                "Område": "Fakturabeslut 08 - Haandter afvist faktura",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Internt bilag - slettes ikke"
                            })
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Internt bilag - slettes ikke...")
                            obj_sess.findById("wnd[0]/tbar[0]/btn[12]").press() #Afbryd - rød knap
                            obj_sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press() #Ja
                            obj_sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press() #Fortsæt
                            
                        else:
                            obj_sess.findById("wnd[0]/mbar/menu[0]/menu[6]").select() #Klik Slet 
                            time.sleep(2)
                            sbar = obj_sess.findById("wnd[0]/sbar")
                            print(str(globals.item_count)+" invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
                            orchestrator_connection.log_trace(str(globals.item_count)+" TYPE: "+sbar.MessageType+" - "+sbar.Text)
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, sbar.Text+" "+queue_type)
                            
                    else:    
                        print("Korrekt faktura IKKE åbnet...")
                        orchestrator_connection.log_trace(str(globals.item_count)+" Korrekt faktura IKKE åbnet... laver et nyt køelement")
                        orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Korrekt faktura IKKE åbnet... laver et nyt køelement")
                        
                        queue_items =[]
                        queue_items.append({
                            "SpecificContent": row_data,
                            "Reference": row_data["invoiceNo"]
                        })
                        add_queue_items_to_queue("Bogholderbakke_HåndterAfvist","HaandterafvistFaktura_korrekt_ikke_åbnet")
                    
                    #reset.kill_webview2(orchestrator_connection)
                    #reset.kill_edge(orchestrator_connection)
                    time.sleep(1)
                    
                if queue_element.queue_name=="Bogholderbakke_ÆndreFaktura":
                    def Bogføringsperiode_Moms():
                        info = ""
                        try:
                            obj_sess.findById("wnd[1]/tbar[0]/btn[0]").press() #Klik 'eneste knap' til mulig bogføringsperiode
                            info = info + " Bogføring-vises"
                        except:
                            info = info + " Bogføring-vises-ikke"   
                        try:
                            obj_sess.findById("wnd[1]/usr/btnBUTTON_2").press() #NEJ, til 'ikke momsbærende ændres til momsbærende...'
                            info = info + " MOMS-vises"
                        except:
                            info = info + " MOMS-vises-ikke"
                        print(info)
                        #orchestrator_connection.log_trace(info)
                            
                    invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                    if invoiceNo == invoiceNo_txt:
                        print("Korrekt åbnet...")
                        obj_sess.findById("wnd[0]/mbar/menu[0]/menu[3]").select() #Gem forudregistreret bilag
                        Bogføringsperiode_Moms()
                        Laeg_tilbage = 0
                        Status = ""
                        i = 1
                        time.sleep(1)
                        while i < 6:
                            sbar = obj_sess.findById("wnd[0]/sbar")
                            print("TYPE: "+sbar.MessageType+" - Text: "+sbar.Text)
                            Status = sbar.Text
                            if i == 5 or (not sbar.MessageType == "E" and not sbar.MessageType == "W") :
                                break
                            else:
                                if sbar.MessageType == "E":
                                    print("rød") #Læg tilbage - gøres når tilbage ved listen
                                    Laeg_tilbage = 1
                                    orchestrator_connection.log_trace("TYPE: "+sbar.MessageType+" - Text: "+sbar.Text)
                                    break
                                if sbar.MessageType == "W":
                                    print("gul") #Enter
                                    sbar = obj_sess.findById("wnd[0]/sbar")
                                    print("TYPE: "+sbar.MessageType+" - Text: "+sbar.Text)
                                    Status = sbar.Text
                                    orchestrator_connection.log_trace(str(globals.item_count)+" TYPE: "+sbar.MessageType+" - "+sbar.Text)
                                    pyautogui.press('enter')
                                    time.sleep(1)
                                    
                            Bogføringsperiode_Moms()
                            time.sleep(1)
                            i += 1
                        time.sleep(1)

                        try:
                            invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                            if invoiceNo == invoiceNo_txt:
                                obj_sess.findById("wnd[0]/tbar[0]/btn[12]").press() #Afbryd - rød knap
                                obj_sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press() #Ja
                                obj_sess.findById("wnd[1]/usr/btnSPOP-OPTION1").press() #Fortsæt
                                
                                
                        except:
                            print("Er tilbage ved listen...")
                            #orchestrator_connection.log_trace("Er tilbage ved listen...")
                            
                        if Laeg_tilbage == 1:
                            obj_sess.findById("wnd[0]/usr/cntlSINWP_CONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[0]/shell").pressToolbarButton("ABCK")
                            orchestrator_connection.log_trace("Dokument lagt tilbage..")
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Lagt tilbage...")
                            globals.manuelliste.append({
                                "Område": "Fakturahandl.07: Ændre faktura",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Lagt tilbage..."
                            })
                        else:
                            orchestrator_connection.log_trace(str(globals.item_count)+" - "+Status)
                            orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, Status)
                            globals.manuelliste.append({
                                "Område": "Fakturahandl.07: Ændre faktura",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": Status
                            })
                    
                    else:
                        print("Ikke korrekt valgt")
                        raise BusinessError("Forkert faktura valgt...")        
                                    
                if queue_element.queue_name=="Bogholderbakke_KombitFaktura":
                    reset.kill_edge(orchestrator_connection)
                    time.sleep(1)
                    orchestrator_connection.log_trace(str(globals.item_count)+" Bilagsvisning time1: "+datetime.datetime.now().strftime("%M-%S"))
                    app = Application(backend="uia").connect(
                        title_re="Bilagsvisning",
                        timeout=60
                    )
                    window = app.window(title_re="Bilagsvisning")
                    window.set_focus()
                    orchestrator_connection.log_trace(str(globals.item_count)+" Bilagsvisning time2: "+datetime.datetime.now().strftime("%M-%S"))
                    reset.kill_webview2(orchestrator_connection) #Hvis aktiv åbner og lukker Teams efter hvert kø-element
                    time.sleep(1)
                    obj_sess = get_client_func.get_client()
                    obj_sess.findById("wnd[0]/usr/cntlSWU20300CONTAINER/shellcont/shell").sapEvent("","","SAPEVENT:DECI:0002")
                    time.sleep(1)
                    invoiceNo_txt = obj_sess.findById("wnd[0]/usr/txtRBKPV-BELNR").Text
                    print("invoiceNo_txt "+invoiceNo_txt)
                    
                    if invoiceNo == invoiceNo_txt:
                        #Hvis eksistere 'Afslut behandling' så klik Afbryd
                        obj_sess.findById("wnd[0]/mbar/menu[0]/menu[6]").select() #Klik Slet
                        time.sleep(2)
                        sbar = obj_sess.findById("wnd[0]/sbar")
                        print(str(globals.item_count)+" invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
                        orchestrator_connection.log_trace(str(globals.item_count)+" "+sbar.Text)
                        orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, sbar.Text)
                        if not sbar.MessageType == "S":
                            globals.manuelliste.append({
                                "Område": "Kombit Fakturaer",
                                "Fakturanr": invoiceNo,
                                "Beskrivelse": "Det lykkedes ikke at slette fakturaen..."
                            })
                    else:
                        orchestrator_connection.log_trace(str(globals.item_count)+" Forkert faktura valgt...")
                        raise BusinessError("Forkert faktura valgt...")
                        
            except Exception as e:
                orchestrator_connection.log_trace(str(globals.item_count)+" Opslaget gav intet resultat... Title "+title)
                #orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Opslaget gav intet resultat... Title "+title)
                raise BusinessError("Opslag gav intet resultat") #fejlen sendes videre til linje 608
                
        except Exception as e:
            orchestrator_connection.log_error(f"Er sendt videre "+"Fejltype: {type(e).__name__}"+" "+f"Fejlbeskrivelse: {e}")
            orchestrator_connection.log_error(f"An error occurred2: {e}")
            if globals.aktuel_bogholderbakke=="Fakturabeslut.08: Håndter afvist faktura":
                if globals.new_element_no<4:
                    orchestrator_connection.log_error(str(globals.item_count)+" "+f"An error occurred2: {e}"+"... laver et nyt køelement")
                    row_data = {
                            "title": title,
                            "invoiceNo": invoiceNo,
                            "eanNr": eanNr,
                            "fakturabeløb": fakturabeløb,
                            "leverandør": leverandør
                            }
                    queue_items = []
                    queue_items.append({
                        "SpecificContent": row_data,
                        "Reference": row_data["invoiceNo"]
                    })    
                    add_queue_items_to_queue("Bogholderbakke_HåndterAfvist","HåndterAvistFaktura")
                    orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Fejler... nyt køelement er lavet "+str(globals.new_element_no))
                    globals.new_element_no += 1
            
        try:
            #time.sleep(1)
            #reset.kill_webview2(orchestrator_connection)
            #time.sleep(2)
            #reset.kill_edge(orchestrator_connection)
            time.sleep(1)
            obj_sess.findById("wnd[0]/mbar/menu[3]/menu[6]").select() #Opdater
            orchestrator_connection.log_trace(str(globals.item_count)+" Opdatering af side")
        except Exception as e:
            orchestrator_connection.log_error(f"An error occurred3: {e} - SAP er lukket ned!")
            raise e
    else:
        #FakturaKontrolCenter
        obj_sess = get_client_func.get_client()
        time.sleep(1)
        obj_sess.findById("wnd[0]").maximize()
        obj_sess.findById("wnd[0]/tbar[0]/okcd").text = "ZMIR6"
        obj_sess.findById("wnd[0]/tbar[0]/btn[0]").press()
        obj_sess.findById("wnd[0]/usr/txtS_BILAG-LOW").text = invoiceNo
        obj_sess.findById("wnd[0]/usr/txtS_BILAG-HIGH").text = ""
        obj_sess.findById("wnd[0]/usr/txtS_GJAHR-LOW").text = "2026"
        obj_sess.findById("wnd[0]/usr/ctxtS_BLART-LOW").text = "RE"
        obj_sess.findById("wnd[0]/usr/ctxtS_CPUDT-LOW").text = ""
        obj_sess.findById("wnd[0]/usr/ctxtS_CPUDT-LOW").setFocus
        obj_sess.findById("wnd[0]/usr/ctxtS_CPUDT-LOW").caretPosition = 0
        obj_sess.findById("wnd[0]/tbar[1]/btn[8]").press() #Søg
        #obj_sess.findById("wnd[0]/mbar/menu[0]/menu[6]").select()
        sbar = obj_sess.findById("wnd[0]/sbar")
        print("invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
        orchestrator_connection.log_trace(str(globals.item_count)+" invoiceNo: "+invoiceNo+" - TYPE: "+sbar.MessageType+" - "+sbar.Text)
        time.sleep(1)
        if sbar.Text.strip() == "Venligst kør program i baggrund, hvis start dato er ældre end 2 måneder":
            time.sleep(1)
            obj_sess.findById("wnd[0]").sendVKey(0)
            #pyautogui.press('enter')
            #print("Klikket enter")
            orchestrator_connection.log_trace("Venligst kør program i baggrund - der er sendt ENTER (sendVKey(0))")
        time.sleep(2)
        #obj_sess.findById("wnd[0]").resizeWorkingPane(139,26,False)
        obj_sess.findById("wnd[0]/usr/cntlCUSTOM_CONTROL/shellcont/shell").setCurrentCell(-1,"")
        obj_sess.findById("wnd[0]/usr/cntlCUSTOM_CONTROL/shellcont/shell").selectAll()
        obj_sess.findById("wnd[0]/usr/cntlCUSTOM_CONTROL/shellcont/shell").pressToolbarButton("EXECUTE") #Genstartet
        obj_sess.findById("wnd[1]/usr/btnBUTTON_1").press()
        time.sleep(2)
        obj_sess.findById("wnd[0]/usr/cntlCUSTOM_CONTROL/shellcont/shell").pressToolbarButton("REFRESH") #Opdateret
        time.sleep(2)
        obj_sess.findById("wnd[0]/tbar[0]/btn[12]").press()
        time.sleep(2)
        obj_sess.findById("wnd[0]/tbar[0]/btn[12]").press()
    
        orchestrator_connection.log_trace(str(globals.item_count)+" Workflow er genstartet og opdateret...")
        print("Workflow er genstartet og opdateret...")
        orchestrator_connection.set_queue_element_status(queue_element.id, QueueStatus.DONE, "Genstartet og opdateret")

    
    
    print("Running process - end")
    #orchestrator_connection.log_trace("Running process - end")
