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


def LoginCred():
        sg.theme("DarkTeal")
        layout = [[sg.Text('Please Enter DEXTA and CAT Credentials.', text_color='White')],
                    [sg.Text('Legal ID:    ', text_color='White'), sg.InputText(key="userNameDexta", size=(200,200))], 
                    [sg.Text('Domain ID: ', text_color='White'), sg.InputText(key="userNameCat", size=(200,200))], 
                    [sg.Text('Password:  ', text_color='White'), sg.InputText(key="passWord", size=(200,200), password_char="*")],
                    [sg.Button("OK"), sg.Button("Cancel")]]
        window = sg.Window('LexisNexis DEXTA Credentials', layout, size=(400,155))

        while True:
            event, value = window.read()
            # if Cancel or Close is selected, the tool will stop/end
            if event == "Cancel" or event == sg.WIN_CLOSED:
                print("Cancel/Exit button was selected. Closing the tool ...")
                driver.close()
                exit()
            elif event == "OK":
                userDexta = value["userNameDexta"]
                userCat = value["userNameCat"]
                passwrd = value["passWord"]
                break 
        window.close()
        return userDexta, userCat, passwrd

def CaseAppScrape():
    DATE_CASESAPP = []
    DATE_UP = []
    CITATION = []
    DEX_STATUS = []
    CAT_STAT = []
    LINK_STAT = []
    driver.get("https://cases.api.lexisnexis.co.uk/#!/cases")
    
    time.sleep(40)

    DFCaseApp = pd.read_excel(FilepathMacro, sheet_name="Temp", usecols="A,B")

    for index, row in DFCaseApp.iterrows():
        citation_value = row["CITATION"]
        time.sleep(5)
        driver.find_element(By.CSS_SELECTOR, "input#ncnSearchTxtBox").send_keys(citation_value)
        driver.find_element(By.CSS_SELECTOR, ".col-md-5 > .input-group > .btn.btn-secondary.btn-sm").click()

        time.sleep(3)
        driver.execute_script(f"window.scrollBy(0, 600);")
        time.sleep(5)
        btnLink = driver.find_elements(By.CSS_SELECTOR, "div#Id-Listing-NCN > .ng-binding[href]")
        if btnLink:
            Link_STAT = "YES"
            btnLink[0].click()
            driver.switch_to.window(driver.window_handles[1])
            time.sleep(3)
            DextaLink = driver.find_elements(By.CSS_SELECTOR, "td#id-dexta-url > .ng-binding")  #  td#id-cat-response > .ng-binding[href]
            CATLink = driver.find_elements(By.CSS_SELECTOR, "td#id-cat-response > .ng-binding")
            time.sleep(3)
            if DextaLink:
                DEX_Status = "YES"
            else:
                DEX_Status = "NO"
            if CATLink:
                CAT_Status = "YES"
            else:
                CAT_Status = "NO"
            print("DEXTA:",DEX_Status,"CAT:",CAT_Status)
            time.sleep(3)
            driver.execute_script(f"window.scrollBy(0, 600);")
            CaseAppJudgementDate = driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(15) > .ng-binding")
            CaseAppJudgementDATE = pd.to_datetime(CaseAppJudgementDate.text, format='%H:%M:%S on %d/%m/%Y')
            CaseAppJudgementDATE = CaseAppJudgementDATE.strftime('%m/%d/%Y %H:%M')
            print(citation_value, CaseAppJudgementDATE)
            
            #  td#id-dexta-url > .ng-binding[href]
            
            time.sleep(3)
            driver.close()
            driver.switch_to.window(driver.window_handles[0])
            time.sleep(3)
            driver.execute_script(f"window.scrollBy(600, 0);")
            driver.find_element(By.CSS_SELECTOR, "input#ncnSearchTxtBox").send_keys(Keys.CONTROL + "a", Keys.DELETE)

                
        else:
            Link_STAT = "NO CASE LINK"
            DEX_Status = "NO"
            CAT_Status = "NO"
            CaseAppJudgementDATE = "NO DATE"
            time.sleep(3)
            driver.execute_script(f"window.scrollBy(600, 0);")
            driver.find_element(By.CSS_SELECTOR, "input#ncnSearchTxtBox").send_keys(Keys.CONTROL + "a", Keys.DELETE)
        #break
        DATE_UP.append(row["COURT DATE"])
        CITATION.append(row["CITATION"])
        LINK_STAT.append(Link_STAT)
        DATE_CASESAPP.append(CaseAppJudgementDATE)
        DEX_STATUS.append(DEX_Status)
        CAT_STAT.append(CAT_Status)
        
        
    DATE_CASESAPP_DF = {'COURT DATE': DATE_UP, 'CITATION': CITATION, 'LINK STATUS': LINK_STAT, 'CASEAPP DATE':DATE_CASESAPP, 'DEXTA STATUS': DEX_STATUS, 'CAT STATUS': CAT_STAT}
    DTF = pd.DataFrame(DATE_CASESAPP_DF)
    print(DTF)

    DTFF = DTF[['COURT DATE', 'CITATION', 'CASEAPP DATE']]
    print(DTFF)

    with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
        DTFF.to_excel(writer, sheet_name="Temp", index=False)

def DextaScrape(userDexta, passwrd):
    
    DATE_CASESAPP = []
    DATE_UP = []
    CITATION = []
    DEXTADATE = []
    DEXTA_AUTHOR = []
    
    credentials = f"{userDexta}:{passwrd}@"

    driver.get(f"http://{credentials}lngwokiisp018v/dexta")   #  http://Username:Password@dexta/dexta/compositehearing/view/407645
    
    time.sleep(10)

    DFCaseApp = pd.read_excel(FilePath, sheet_name="Temp", usecols="A,B,C")
    Dexta_Date = "NO DEXTA LINK"
    Dexta_Editor = "N/A"
    for index, row in DFCaseApp.iterrows():
        citation_value = row["CITATION"]
        time.sleep(3) #  tr:nth-of-type(3) > td:nth-of-type(2) > input    //span[text()='From']//following::input[1]   //input[@type='submit']  [href] span    
        driver.execute_script(f"window.scrollBy(0, 500)")
        driver.find_element(By.XPATH, "//span[text()='From']//following::input[1]").send_keys(Keys.CONTROL + 'a', Keys.DELETE)
        driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(3) > td:nth-of-type(2) > input").send_keys(Keys.CONTROL + 'a')
        driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(3) > td:nth-of-type(2) > input").send_keys(citation_value, Keys.ENTER)
        time.sleep(2)
        res_count = 0
        BtnDextaResultCites = driver.find_elements(By.CSS_SELECTOR, ".neutral-cite")  #//table[@class='dp-gridview']//a/span
        BtnDextaResultLinks = driver.find_elements(By.CSS_SELECTOR, ".span-list > a[href]")
        if BtnDextaResultCites:
            for BtnDextaResultCite in BtnDextaResultCites:

                if BtnDextaResultCite.text == citation_value:
                    #btnDextaLink = driver.find_elements(By.CSS_SELECTOR, "[href] span")
                    BtnDextaResultLinks[res_count].click()    
                    
                    time.sleep(3)
                    # driver.find_element(By.CSS_SELECTOR, "[href] span").click()
                    # time.sleep(3)
                    Dexta_Date = driver.find_element(By.CSS_SELECTOR, "div:nth-of-type(1) > .FormView.cfv  .nbspTable .md-updated > strong")
                    Dexta_Editor = driver.find_element(By.CSS_SELECTOR, "div:nth-of-type(1) > .FormView.cfv  .nbspTable > tbody > tr:nth-of-type(3) > td:nth-of-type(2) > a")
                    print(Dexta_Date.text, Dexta_Editor.text)
                    Dexta_Date = Dexta_Date.text
                    Dexta_Editor = Dexta_Editor.text

                    Dexta_Date = pd.to_datetime(Dexta_Date, format='%d %B %Y %H:%M')
                    Dexta_Date = Dexta_Date.strftime('%m/%d/%Y %H:%M')
                    time.sleep(2)
                    driver.find_element(By.CSS_SELECTOR, r"[href='\.\.\/\.\.\/Search\.aspx\?reset\=1']").click()
                
                else:
                    pass

                res_count = res_count + 1
        else:   
            Dexta_Date = "NO DEXTA LINK"
            Dexta_Editor = "NO AUTHOR"
            driver.back()

        
        print(Dexta_Date, Dexta_Editor)
        DATE_UP.append(row['COURT DATE'])
        CITATION.append(row['CITATION'])
        DATE_CASESAPP.append(row['CASEAPP DATE'])
        DEXTADATE.append(Dexta_Date)
        DEXTA_AUTHOR.append(Dexta_Editor)
        
        
    DATE_CASESAPP_DF = {'COURT DATE': DATE_UP, 'CITATION': CITATION, 'CASEAPP DATE':DATE_CASESAPP, 'DEXTA DATE': DEXTADATE, 'DEXTA AUTHOR':DEXTA_AUTHOR}
    DTF = pd.DataFrame(DATE_CASESAPP_DF)
    print(DTF)

    with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
        DTF.to_excel(writer, sheet_name="Temp", index=False)
    
        
    return userDexta, passwrd

def CatScrape(userCat, passwrd):

    def timestamp_to_minutes(timestamp):
        dt = datetime.strptime(timestamp, "%m/%d/%Y %H:%M")
        minutes = (dt - datetime(dt.year, dt.month, dt.day, 0, 0)).total_seconds() / 60
        return minutes

    
    
    DATE_CASESAPP = []
    DATE_UP = []
    CITATION = []
    DEXTADATE = []
    DEXTA_AUTHOR = []
    CAT_DATE = []
    CASEAPP_DEXTA = []
    CASEAPP_CAT = []
    DEXTA_REMARKS = []
    CAT_REMARKS = []

    driver.get("https://lexisnexis.appiancloud.com/suite/sites/current-awareness")  # #sitesBody [role] [role='presentation']:nth-of-type(3) .LinkedItem---richtext_link

    DFCaseApp = pd.read_excel(FilePath, sheet_name="Temp")

    time.sleep(5)
    driver.find_element(By.CSS_SELECTOR, "#i0116").send_keys(userCat)
    driver.find_element(By.CSS_SELECTOR, "#idSIButton9").click()

    time.sleep(4)
    driver.find_element(By.CSS_SELECTOR, "#i0118").send_keys(passwrd)
    driver.find_element(By.CSS_SELECTOR, "#idSIButton9").click()

    time.sleep(35)
    driver.find_element(By.CSS_SELECTOR, "#sitesBody [role] [role='presentation']:nth-of-type(3) .LinkedItem---richtext_link").click()
    # div:nth-of-type(2) > div[role='presentation'] .TextInput---align_start.TextInput---text
    SearchField = driver.find_element(By.CSS_SELECTOR, "div:nth-of-type(2) > div[role='presentation'] .TextInput---align_start.TextInput---text")

    for index, row in DFCaseApp.iterrows():
        citation_value = row["CITATION"]
        SearchField.send_keys(citation_value, Keys.ENTER)
        #  .Tooltip---tooltip-element-attached-center

        CAT_Date ="NO LINK"
        caseapptoCatF = "N/A"
        caseapptoDextaF = "N/A"

        DextaConText = row['DEXTA DATE']
        caseappText = row['CASEAPP DATE']
        
        caseapp_dt = datetime.strptime(caseappText, "%m/%d/%Y %H:%M")
        DextaCon_dt = datetime.strptime(DextaConText, "%m/%d/%Y %H:%M")

        # Calculate the difference in minutes
        time_difference = DextaCon_dt - caseapp_dt

        # Convert remarks to hours and minutes format
        hours = time_difference.days * 24 + time_difference.seconds // 3600
        minutes = (time_difference.seconds % 3600) // 60


        DextaRemarks = "PASS" if time_difference.total_seconds() < 24 * 3600 else "FAIL"

        caseapptoDextaF = "{:02}:{:02}".format(hours, minutes)
        
        driver.execute_script(f"window.scrollBy(0, 500);")  #  #sitesBody > div > div > div.MultiColumnLayout---column_layout.MultiColumnLayout---margin_above_none.MultiColumnLayout---stack_when_phone.appian-context-last-in-list > div > div.FieldLayout---field_layout.FieldLayout---margin_below_none.FieldLayout---margin_above_none.appian-context-last-in-list > div.FieldLayout---input_below > div > div > table > tbody > tr > td:nth-child(6) > div > a.TagItem---tag.appian-context-last-in-list.TagItem---linked.elements---global_a.Tooltip---tooltip-target.Tooltip---tooltip-out-of-bounds.Tooltip---tooltip-out-of-bounds-bottom.Tooltip---tooltip-element-attached-bottom.Tooltip---tooltip-target-attached-top.Tooltip---tooltip-element-attached-center.Tooltip---tooltip-target-attached-center
        time.sleep(10)
        
        btnLinkMiniSUm = driver.find_elements(By.XPATH, "//a/span[.='Mini Summary']") # //a/span[.='Mini Summary']  td:nth-of-type(3) > div [href]

        if btnLinkMiniSUm:
            btnLinkMiniSUm[0].click()

            time.sleep(8)
            driver.switch_to.window(driver.window_handles[1])
            time.sleep(4)
            driver.find_element(By.CSS_SELECTOR, "li:nth-of-type(2) > a[role='tab']  .TabButtonWidget---tab_label").click()
            #  tr:nth-of-type(2) > th
            time.sleep(8)
            driver.refresh()
            time.sleep(4)
            # Content_Pub = driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(2)") #tr:nth-of-type(3) > td:nth-of-type(1)   tr:nth-of-type(3) > td:nth-of-type(4)
            # Content_Pub_3 = driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(3)")
            # CAT_Date = driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(2) > td:nth-of-type(3)")
            # CAT_Date_3 = driver.find_element(By.CSS_SELECTOR, "tr:nth-of-type(3) > td:nth-of-type(3)")

            CatTimeColStats = driver.find_elements(By.CSS_SELECTOR, "[scope] [data-testid]")
            CatTimeColTime = driver.find_elements(By.CSS_SELECTOR, "tr > td:nth-of-type(3)")

            for index, CatTimeColStat in enumerate(CatTimeColStats):
                if CatTimeColStat.text == 'Content Published':
                    if index < len(CatTimeColTime):
                        CAT_DAte_Text = CatTimeColTime[index].text
                        CAT_DAte_Text = pd.to_datetime(CAT_DAte_Text, format='%d/%m/%Y %I:%M %p')
                        CAT_Date = CAT_DAte_Text.strftime('%m/%d/%Y %H:%M')
                        CatCon_dt = datetime.strptime(CAT_Date, "%m/%d/%Y %H:%M")
                        # Calculate the difference in minutes
                        time_difference = CatCon_dt - caseapp_dt

                        # Convert remarks to hours and minutes format
                        hours = time_difference.days * 24 + time_difference.seconds // 3600
                        minutes = (time_difference.seconds % 3600) // 60

                        CAT_remarks = "PASS" if time_difference.total_seconds() < 24 * 3600 else "FAIL"

                        caseapptoCatF = "{:02}:{:02}".format(hours, minutes)
                        break

            # if 'Content Published' in Content_Pub.text:
                    
            #     CAT_DAte_Text = pd.to_datetime(CAT_Date.text, format='%d/%m/%Y %I:%M %p')
            #     CAT_Date = CAT_DAte_Text.strftime('%m/%d/%Y %H:%M')
            #     # CAT_Date = pd.to_datetime(CAT_Date)

                
            #     CatCon_dt = datetime.strptime(CAT_Date, "%m/%d/%Y %H:%M")

            #     # Calculate the difference in minutes
            #     time_difference = CatCon_dt - caseapp_dt

            #     # Convert remarks to hours and minutes format
            #     hours = time_difference.days * 24 + time_difference.seconds // 3600
            #     minutes = (time_difference.seconds % 3600) // 60

            #     CAT_remarks = "PASS" if time_difference.total_seconds() < 24 * 3600 else "FAIL"

            #     caseapptoCatF = "{:02}:{:02}".format(hours, minutes)

            # elif 'Content Published' in Content_Pub_3.text:
            #     CAT_DAte_Text = pd.to_datetime(CAT_Date_3.text, format='%d/%m/%Y %I:%M %p')
            #     CAT_Date = CAT_DAte_Text.strftime('%m/%d/%Y %H:%M')
            #     CAT_Date = pd.to_datetime(CAT_Date)

            #     CAT_DAte_Text = pd.to_datetime(CAT_Date.text, format='%d/%m/%Y %I:%M %p')
            #     CAT_Date = CAT_DAte_Text.strftime('%m/%d/%Y %H:%M')
            #     # CAT_Date = pd.to_datetime(CAT_Date)

            #     caseapp_dt = datetime.strptime(caseappText, "%m/%d/%Y %H:%M")
            #     CatCon_dt = datetime.strptime(CAT_Date, "%m/%d/%Y %H:%M")

            #     # Calculate the difference in minutes
            #     time_difference = CatCon_dt - caseapp_dt

            #     # Convert remarks to hours and minutes format
            #     hours = time_difference.days * 24 + time_difference.seconds // 3600
            #     minutes = (time_difference.seconds % 3600) // 60

            #     CAT_remarks = "PASS" if time_difference.total_seconds() < 24 * 3600 else "FAIL"

            #     caseapptoCatF = "{:02}:{:02}".format(hours, minutes)

            # else:
            #     caseapptoCatF = "NONE"
            #     CAT_Date ="UNPUBLISHED"
            #     CAT_remarks = "FAIL"

            #print(Content_Pub.text, CAT_Date, caseapptoDextaF, caseapptoCatF)
            driver.close()
            driver.switch_to.window(driver.window_handles[0])
            time.sleep(3)
            SearchField.send_keys(Keys.CONTROL + 'a', Keys.DELETE)
        else:
        
            CAT_remarks = "FAIL"
            CAT_Date ="NO MS"
            print("NO MS")
            time.sleep(3)
            SearchField.send_keys(Keys.CONTROL + 'a', Keys.DELETE)

        DATE_UP.append(row['COURT DATE'])
        CITATION.append(row['CITATION'])
        DATE_CASESAPP.append(row['CASEAPP DATE'])
        DEXTADATE.append(row['DEXTA DATE'])
        DEXTA_AUTHOR.append(row['DEXTA AUTHOR'])
        CAT_DATE.append(CAT_Date)
        CASEAPP_DEXTA.append(caseapptoDextaF)
        CASEAPP_CAT.append(caseapptoCatF)
        DEXTA_REMARKS.append(DextaRemarks)
        CAT_REMARKS.append(CAT_remarks)

    DATE_CASESAPP_DF = {'COURT DATE': DATE_UP, 'CITATION': CITATION, 'CASEAPP DATE':DATE_CASESAPP, 'DEXTA DATE': DEXTADATE, 'DEXTA AUTHOR':DEXTA_AUTHOR, 'CAT DATE': CAT_DATE, 'CASEAPP to DEXTA':CASEAPP_DEXTA, 'CASEAPP to CAT':CASEAPP_CAT, 'DEXTA REMARKS': DEXTA_REMARKS, 'CAT REMARKS':CAT_REMARKS}
    DTF = pd.DataFrame(DATE_CASESAPP_DF)

    print(DTF)

    with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
        DTF.to_excel(writer, sheet_name="Temp", index=False)

    DailyTracker = pd.read_excel(FilePath, sheet_name="Daily_Tracker")
    DTFrame = [DailyTracker,DTF]
    DT = pd.concat(DTFrame)
    DT.drop_duplicates()

    DT['COURT DATE'] = pd.to_datetime(DT['COURT DATE'])
    DT['COURT DATE'] = DT['COURT DATE'].dt.strftime('%m/%d/%Y')
    print(DT)

    with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
        DT.to_excel(writer, sheet_name="Daily_Tracker", index=False)
    DailyTracker = pd.read_excel(FilePath, sheet_name="Daily_Tracker")

    with pd.ExcelWriter(FilePath_Daily_Tracker,engine="openpyxl",mode="a",if_sheet_exists="replace") as writer:
        DailyTracker.to_excel(writer, sheet_name="Daily_Tracker", index=False)
    sg.popup_notify("Openning folder....", title="Done!")
    os.startfile(currentFileLocation + "\\Daily_Tracker\\")

    

    return userCat, passwrd

#------------------------------------Code Starts Here------------------------------------------------------------------------------------------------------------

currentFileLocation = os.getcwd()

FilePath = currentFileLocation + "\\Temp\\" + "Temp.xlsx"
FilePath_Daily_Tracker = currentFileLocation + "\\Daily_Tracker\\" + "Daily_Tracker.xlsx"
FilepathMacro = currentFileLocation + "\\Temp\\" + "\\ToBeProcess.xlsx"

UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36'

chrome_service = ChromeService()
options = ChromeOptions()
options.add_argument("--start-maximized")
#options.add_argument("--window-position=-4000,-4000")
options.add_argument(f'--user-agent={UserAgent}')
#options.add_argument("--window-size=1650,1050")
options.add_argument("--start-maximized")
driver = webdriver.Chrome(options=options)


# try:
userDexta, userCat, passwrd = LoginCred()
sg.popup_notify("Processing... Please Wait...")
CaseAppScrape()
DextaScrape(userDexta,passwrd)
CatScrape(userCat,passwrd)
driver.close()

# DELCAMLC delcamlc@legal.regn.net  Content_04

        
    
