import selenium
import pandas as pd
import os
import sys
import time
import tkinter as tk
import PySimpleGUI as sg
from tkinter import messagebox
from datetime import datetime
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver import EdgeOptions
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver import ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium import webdriver
from tkinter.filedialog import askopenfilename
from datetime import datetime
from selenium.webdriver.common.action_chains import ActionChains
from datetime import timedelta

def dateselected():
    sg.theme("DarkTeal")
    layout = [[sg.Text('Please Enter Date in DD/MM/YYYY format.', text_color='White')],
                [sg.Text('Date: ', text_color='White'), sg.InputText(key="date", size=(200,200))], 
                [sg.Button("OK"), sg.Button("Cancel")]]
    window = sg.Window('Select Date', layout, size=(300,100))

    while True:
        event, value = window.read()
        # if Cancel or Close is selected, the tool will stop/end
        if event == "Cancel" or event == sg.WIN_CLOSED:
            print("Cancel/Exit button was selected. Closing the tool ...")
            driver.close()
            exit()
        elif event == "OK":
            DateSel = value["date"]
            break 
    window.close()
    return DateSel

currentFileLocation = os.getcwd()

FilePath = currentFileLocation + "\\Temp\\" + "Temp.xlsx"
FilepathMacro = currentFileLocation + "\\Temp\\" + "\\ToBeProcess.xlsx"

chrome_service = ChromeService()
options = ChromeOptions()
options.add_argument("--window-position=-4000,-4000")
options.add_argument("--start-maximized")
driver = webdriver.Chrome(service = ChromeService(), options=options)

DATE_UP = []
CITATION = []

DateSel = dateselected()

driver.get("https://www.courts.ie/judgments")

SB = 200

#current_date = datetime.now().date().strftime("%d/%m/%Y")
Date_Upload = ""
Citation = ""
current_date = DateSel
driver.execute_script("window.scrollBy(0, 1400);")
driver.find_element(By.CSS_SELECTOR, "#popup-buttons > button.agree-button.eu-cookie-compliance-default-button").click()
time.sleep(3)
target_tr_tags = driver.find_elements(By.CSS_SELECTOR, ".alfresco-table tr td:nth-of-type(6)")
try:
    time.sleep(3)

    for element in target_tr_tags:
        print(element.text)
        if element.text == current_date:
            
            driver.execute_script(f"window.scrollBy(0, {SB})")  #  23/05/2024
            element.click()
            print("Clicked")
            
            time.sleep(3)
            driver.execute_script(f"window.scrollBy(0, 300);")
            time.sleep(1)
            Date_Upload = driver.find_element(By.CSS_SELECTOR, ".alfresco-properties.row > div:nth-of-type(7)")
            Citation = driver.find_element(By.CSS_SELECTOR, ".alfresco-properties.row > div:nth-of-type(5)")

            DATE_UP.append(Date_Upload.text)
            CITATION.append(Citation.text)
            driver.back()
            SB = SB + 50

        else:
            pass
        
    Data = {'COURT DATE':DATE_UP, 'CITATION': CITATION}
    DT = pd.DataFrame(Data)
    DF1 = DT.apply(lambda x: x.str.replace('DATE UPLOADED\n', '').str.replace('NEUTRAL CITATION\n', ''))
    
    DF1["COURT DATE"] = pd.to_datetime(DF1["COURT DATE"]).dt.strftime("%m/%d/%Y")
    DF2 = DF1.drop_duplicates()
    DF2 = DF1.reset_index(drop=True)

    if DF2.empty:
        sg.popup_notify("No New Citation.", title="!!!!")
    
    else:
        row_count = len(DF2.index)
        sg.popup_notify("Number of Citations found:", row_count)
        print(DF2)
        with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            DF2.to_excel(writer, sheet_name="Temp", index=False)

        with pd.ExcelWriter(FilepathMacro,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
            DF2.to_excel(writer, sheet_name="Temp", index=False)
        
        os.startfile(currentFileLocation + "\\Temp\\")

except Exception as e:
    sg.popup_error(e,title="Error Found!")
    
driver.close()