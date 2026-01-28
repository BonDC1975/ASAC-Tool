import pandas as pd
import os
import sys
import time
import PySimpleGUI as sg
import ctypes
import openpyxl
import getpass
import shutil
from selenium.webdriver.common.alert import Alert
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.by import By
from selenium import webdriver
from selenium.webdriver import ChromeOptions
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.support.wait import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from tkinter.filedialog import askopenfilename
from datetime import datetime, timedelta
from webdriver_manager.microsoft import EdgeChromiumDriverManager
from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options



def Crim_CaseVIC():
    DateCr = []
    CaseNumCr = []
    CaseTitleCr = []
    P1_arryCr = []
    P2_arryCr = []
    Date = []
    CaseNum = []
    CaseTitle = []
    def DateRange():
        sg.theme("DarkTeal")
        layout = [[sg.Text('Please Enter Date Range in DD/MM/YYYY format.', text_color='White')],
                    [sg.Text('Start Date: ', text_color='White'), sg.InputText(key="startDate", size=(300,200))], 
                    [sg.Text('End Date:  ', text_color='White'), sg.InputText(key="endDate", size=(300,200))],
                    [sg.Button("OK"), sg.Button("Cancel")]]
        window = sg.Window('Date Range', layout, size=(400,120))

        while True:
            event, value = window.read()
            # if Cancel or Close is selected, the tool will stop/end
            if event == "Cancel" or event == sg.WIN_CLOSED:
                print("Cancel/Exit button was selected. Closing the tool ...")
                exit()
            elif event == "OK":
                StartDate = value["startDate"]
                EndDate = value["endDate"]
                break 
        window.close()
        return StartDate, EndDate
    
    StartDate, EndDate = DateRange()

    # Parse input dates into datetime objects
    start_date = datetime.strptime(StartDate, "%d/%m/%Y")
    end_date = datetime.strptime(EndDate, "%d/%m/%Y")
    
    current_date = start_date
    while current_date <= end_date:
        # Format the date with '/' separator
        formatted_date = current_date.strftime("%d/%m/%Y")
        print(formatted_date)
        driver.get("https://www.supremecourt.vic.gov.au/daily-hearing-list")
        time.sleep(3)

        Datepicker = driver.find_element(By.CSS_SELECTOR,"input#ui-datepicker-input")
        Datepicker.send_keys(Keys.CONTROL + 'a', Keys.DELETE)
        Datepicker.send_keys(formatted_date, Keys.ENTER)
        
        time.sleep(3)
        CCHeads = driver.find_elements(By.CSS_SELECTOR, "div > h3")
        
        for index, CCHead in enumerate(CCHeads, start=1):
            driver.execute_script("window.scrollBy(0, 300);")
            # time.sleep(3)
            if 'CRIMINAL DIVISION - COURT OF APPEAL' in CCHead.text or 'CIVIL DIVISION - COURT OF APPEAL' in CCHead.text: 
                CurrDate = driver.find_element(By.CSS_SELECTOR, '.content h2')
                case_num_selector = f'div:nth-of-type({index}) > table > tbody > tr > .views-field.views-field-field-case-number'
                case_title_selector = f'div:nth-of-type({index}) > table .views-field.views-field-field-body-content-simple'

                CCTabsCaseNum = driver.find_elements(By.CSS_SELECTOR, case_num_selector)
                CCTabsCaseTitle = driver.find_elements(By.CSS_SELECTOR, case_title_selector)

                for elements in CCTabsCaseNum:
                    Date.append(CurrDate.text)
                    CaseNum.append(elements.text)

                for elements in CCTabsCaseTitle:
                    CaseTitle.append(elements.text)
            
        newDATA = {'DATE': Date, 'CASE NUMBER': CaseNum, 'CASE TITLE':CaseTitle}
        newDATADF  = pd.DataFrame(newDATA)
        newDATADF = newDATADF.drop_duplicates(subset=['CASE TITLE'], keep="first")
        print(newDATADF)

        num_rows = len(newDATADF)

        for index, row in newDATADF.iterrows():
                row_value =  row['CASE TITLE']
                if ' v. ' in row_value:
                    P1, P2 = row_value.split(' v. ', 1)  # Split into at most 2 parts
                else:
                    P1 = row_value
                    P2 = None

                print(P1 , P2)
                DateCr.append(row['DATE'])
                CaseNumCr.append(row['CASE NUMBER'])
                CaseTitleCr.append(row['CASE TITLE'])
                P1_arryCr.append(P1)
                P2_arryCr.append(P2)

        newFetchDATA = {'DATE': DateCr, 'CASE NUMBER': CaseNumCr, 'CASE TITLE':CaseTitleCr, 'P1': P1_arryCr, 'P2': P2_arryCr}
        #Write to Excel
        
        CurrData = pd.read_excel(FilePath, sheet_name="VIC_List_Cases")   
        DTConcat = pd.DataFrame.from_dict(newFetchDATA, orient='index')
        DTConcat = DTConcat.transpose()
        DTConcat = DTConcat.drop_duplicates(subset=['CASE TITLE'], keep="first")          
        DTFrame = [CurrData,DTConcat]
        DT = pd.concat(DTFrame)
        DT = DT.drop_duplicates(subset=['CASE TITLE'], keep="first")
        DT['DATE'] = pd.to_datetime(DT['DATE'])
        DT = DT.sort_values(by='DATE', ascending=False)
        DT['DATE'] = DT['DATE'].dt.strftime('%d %B %Y')
        print(DT)
        try:
            with pd.ExcelWriter(FilePath, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                DT.to_excel(writer, sheet_name="VIC_List_Cases", index=False)
        except Exception as e:
            print(f"An error occurred: {e}")
            
        current_date += timedelta(days=1)

    if num_rows > 0:
        sg.popup_notify("Case/s Found.",title="Done!")
    else:
        sg.popup_notify("No Case/s Found.",title="Done!")
    
    driver.close()
    
    #os.startfile(FilePathOpen)

def WestAU():
    Date_WA = []
    CaseNum_WA = []
    CaseTitle_WA = []
    driver.get("https://ecourts.justice.wa.gov.au/eCourtsPortal/CourtListings/TodaysCourtListings?AspxAutoDetectCookieSupport=1")
    time.sleep(20)
    #WebDriverWait(driver,  100).until(EC.presence_of_element_located(By.CSS_SELECTOR,'#chkRead'))
    btnChk = driver.find_elements(By.XPATH, "//*[@id='chkRead']")
    if btnChk:
        btnChk[0].click()
        time.sleep(5)
        #WebDriverWait(driver,  100).until(EC.presence_of_element_located(By.CSS_SELECTOR,'#btnAgreed'))
        btnAgree = driver.find_elements(By.XPATH, "//*[@id='btnAgreed']")        
        if btnAgree:
            btnAgree[0].click()
            time.sleep(5)
            HDName = driver.find_elements(By.XPATH, "//div[@id='allContent']/div[1]/div[1]")
            if HDName:
                if HDName[0].text == "Supreme Court":
                    print("ok") #div:nth-of-type(2) > .table-responsive > .civil-table.public-table.table.table-bordered > tbody > tr > td:nth-of-type(2)
                    CurrDate = driver.find_element(By.CSS_SELECTOR, 'div#content > div h4')
                    CurrDateStrip = CurrDate.text.strip("Court Listings for ")
                    CCTabsCaseNum = driver.find_elements(By.CSS_SELECTOR, 'div:nth-of-type(2) > .table-responsive > .civil-table.public-table.table.table-bordered > tbody > tr > td:nth-of-type(3)')
                    CCTabsCaseTitle = driver.find_elements(By.CSS_SELECTOR, 'div:nth-of-type(2) > .table-responsive > .civil-table.public-table.table.table-bordered > tbody > tr > td:nth-of-type(2)')
                    for elements in CCTabsCaseNum:
                        Date_WA.append(CurrDateStrip)
                        CaseNum_WA.append(elements.text)
                    for elements in CCTabsCaseTitle:
                        CaseTitle_WA.append(elements.text)

                    
                    #Write to Excel
                    if os.path.isfile(FilePath):
                        CurrData_WA = pd.read_excel(FilePath, sheet_name="West_AU")
                        newDATA_WA = {'DATE': Date_WA, 'CASE NUMBER': CaseNum_WA, 'CASE TITLE':CaseTitle_WA}
                        DTConcat_WA = pd.DataFrame(newDATA_WA)
                        DTFrame = [CurrData_WA,DTConcat_WA]
                        DT_WA = pd.concat(DTFrame)
                        DT2  = DT_WA.drop_duplicates(subset=['CASE NUMBER','CASE TITLE'], keep="first")

                        wb = openpyxl.load_workbook(FilePath, data_only=True, keep_vba=True)
                        with pd.ExcelWriter(FilePath, mode='a', if_sheet_exists='replace') as writer:
                            DT2.to_excel(writer, sheet_name="West_AU", index=False)
                        wb.save(FilePath)
                        wb.close() 

                        #os.startfile(FilePathOpen)
                else:
                    print("No Court of Appeal Cases.")    
            else:
                print("No Cases Found")    

        else:
            print("Can't connect to Website!")
            driver.quit()
    else:
        print("Unaccessible!")
        print("Can't connect to Website!")
        driver.quit()

def LoginCred():
    sg.theme("DarkTeal")
    layout = [[sg.Text('Please Enter LexisNexis Credentials.', text_color='White')],
                [sg.Text('Username: ', text_color='White'), sg.InputText(key="userName", size=(300,200))], 
                [sg.Text('Password: ', text_color='White'), sg.InputText(key="passWord", size=(300,200), password_char="*")],
                [sg.Button("OK"), sg.Button("Cancel")]]
    window = sg.Window('LexisNexis Credentials', layout, size=(400,125))

    while True:
        event, value = window.read()
        # if Cancel or Close is selected, the tool will stop/end
        if event == "Cancel" or event == sg.WIN_CLOSED:
            print("Cancel/Exit button was selected. Closing the tool ...")
            exit()
        elif event == "OK":
            user = value["userName"]
            passwrd = value["passWord"]
            break 
    window.close()
    return user, passwrd

def LoginCredCasebase():
    sg.theme("DarkTeal")
    layout = [[sg.Text('Please Enter CasebaseAU Credentials.', text_color='White')],
                [sg.Text('Username: ', text_color='White'), sg.InputText(key="userName", size=(300,200))], 
                [sg.Text('Password: ', text_color='White'), sg.InputText(key="passWord", size=(300,200), password_char="*")],
                [sg.Button("OK"), sg.Button("Cancel")]]
    window = sg.Window('LexisNexis Credentials', layout, size=(500,135))

    while True:
        event, value = window.read()
        # if Cancel or Close is selected, the tool will stop/end
        if event == "Cancel" or event == sg.WIN_CLOSED:
            print("Cancel/Exit button was selected. Closing the tool ...")
            exit()
        elif event == "OK":
            userCaseB = value["userName"]
            passwrdCaseB = value["passWord"]
            break 
    window.close()
    return userCaseB, passwrdCaseB

def InitializeLogin():
    driver.get("https://plus.lexis.com/apac/practice/?pdmfid=1539278&crid=7d66824b-6ee1-4f15-8675-ca05cfb5d1be&config=00JAA5MDBiNDE2ZS0xODk5LTRmZTctYTkyOC02MzM4ZTJlN2RjMzUKAFBvZENhdGFsb2doQhciGQmz55STKzzLu9lX&pdbcts=1721257883129&pdcontenttypeid=hlct:1:1&pdpsf=hlct:1:1&pdasfrequestedsource=homepage&pdqttype=or&ecomp=vt7hk&prid=3441247b-5cdc-4c06-92df-7ed397147bac&srid=08a48084-f827-44f5-83ad-c03e107b84f9")
    #driver.get("https://advance.lexis.com/search/?pdmfid=1201008&crid=a638f4d7-4ef2-45bb-ac29-c151da964e20&pdsearchterms=Goussis+v+R&pdicsfeatureid=1517127&pdstartin=hlct%3A1%3A1&pdcaseshlctselectedbyuser=false&pdtypeofsearch=searchboxclick&pdsearchtype=SearchBox&pdqttype=or&pdpsf=jur%3A1%3A9%7Chis%3A1%3A1&pdquerytemplateid=&ecomp=wxy_9kk&earg=pdpsf&prid=3b6c9370-7569-445b-ac60-cd1e58f3cef0")
    #WebDriverWait(driver, 80).until(EC.presence_of_element_located((By.CSS_SELECTOR, '#userid')))
    driver.implicitly_wait(40)
    driver.find_element(By.CSS_SELECTOR, '#userid').send_keys(user, Keys.ENTER)
    #WebDriverWait(driver, 80).until(EC.presence_of_element_located((By.CSS_SELECTOR, '#password')))
    driver.implicitly_wait(40)
    driver.find_element(By.CSS_SELECTOR, '#password').send_keys(passwrd, Keys.ENTER)

def FilterJurisVIC():
    driver.execute_script("window.scrollBy(0, 300);")
    #WebDriverWait(driver, 80).until(EC.element_to_be_clickable((By.CSS_SELECTOR, '.countSpace > .icon.la-TriangleDown')))
    time.sleep(12)
    btn_Juris= driver.find_elements(By.CSS_SELECTOR, 'defaultfilter:nth-of-type(1) > filterpod > div:nth-of-type(1) > .collapsed.filterpodheader.icon.la-TriangleDown') 
    if btn_Juris:
        btn_Juris[0].click()
        print("OK 1")
        
        #WebDriverWait(driver, 80).until(EC.element_to_be_clickable((By.CSS_SELECTOR, '.filterval.row > .ng-pristine.ng-touched.ng-valid')))
        time.sleep(12)
        driver.execute_script("window.scrollBy(0, 300);")
        driver.find_elements(By.CSS_SELECTOR, ".icon.la-ShowMore")[0].click()
        time.sleep(3)
        btn_Vic = driver.find_elements(By.CSS_SELECTOR, "label[title='Victoria'] > .filterval-text")  #  //button[@class='icon la-ShowMore']  #span[title='Victoria']  .icon.la-ShowMore
        if btn_Vic:
            btn_Vic[0].click()
            print("OK 2")
        else:
            print("WALA VIC COURT")  #  accordion:nth-of-type(2) > button > .icon.la-TriangleDown
    else:
        print("WALA JURIS TRIANGLE")
    #time.sleep(8)

def Vic_SearchCases():

    Flag_Search = []
    Flag_CaseNUm = []
    Flag_CaseName = []
    Flag_Juris = []

    SCNVals = pd.read_excel(FilePath, sheet_name="VIC_List_Cases", usecols="C,D,E")

    P1Val = SCNVals.iloc[0, 1]
    P2Val = SCNVals.iloc[0, 2]
    
    WebDriverWait(driver, 80).until(EC.presence_of_element_located((By.CSS_SELECTOR, 'expandingtextarea#searchTerms')))
    driver.find_element(By.CSS_SELECTOR, 'expandingtextarea#searchTerms').send_keys("Goussis v R" , Keys.ENTER)  #expandingtextarea#searchTerms

    FilterJurisVIC()

    driver.implicitly_wait(10)
    # btn_EditSearch = driver.find_element(By.XPATH, "//button[@class='icon la-Edit']")
    # btn_EditSearch.click()
    driver.execute_script("document.querySelector('button.icon.la-Edit').click();")
    element_TextBar = driver.find_element(By.CSS_SELECTOR, '.blurlock.editSubtitleText.expandingtextarea-internal-wrapper')  #  .blurlock.editSubtitleText.expandingtextarea-internal-wrapper.ng-dirty.ng-untouched.ng-valid.searchterm.skip-target
    element_TextBar.send_keys(Keys.BACKSPACE*50)
    element_TextBar.send_keys("Goussis v R", Keys.ENTER)
    time.sleep(8)

    #driver.execute_script("window.scrollBy(0, 600);")

    btn_filterVICCourt = driver.find_elements(By.CSS_SELECTOR, "defaultfilter:nth-of-type(2) > filterpod > div:nth-of-type(1) > .collapsed.filterpodheader.icon.la-TriangleDown")
    if btn_filterVICCourt:
        btn_filterVICCourt[0].click()
    else:
        print("WALAAAAA VIC COURT TRIANGLE")
    time.sleep(12)
    btn_filterVICSupCOurt = driver.find_elements(By.CSS_SELECTOR, "label[title='Victoria Supreme Court'] > .filterval-text")
    if btn_filterVICSupCOurt:
        btn_filterVICSupCOurt[0].click()
    else:
        print("WALAAAAA VIC SUP COURT")     

    time.sleep(12)
    driver.find_element(By.CSS_SELECTOR, "[data-id='sr0'] .titleLink[href]").send_keys(Keys.CONTROL + Keys.HOME)
    for index, row in SCNVals.iterrows(): #  for index, row in DataSheet_Macro.iterrows():
        final_document_title = "Not found"
        final_court = "Not Found"
        final_onecase = "No case Found"
        first_party = row['P1'] + ' v ' + row['P2']
        second_party = row['P2'] + ' v ' + row['P1']
        if row.isnull().all():
            print("End of Search!!!")
            driver.quit()
        else:
            driver.implicitly_wait(10)
            # btn_EditSearch = driver.find_element(By.XPATH, "//button[@class='icon la-Edit']")
            # btn_EditSearch.click()
            driver.execute_script("document.querySelector('button.icon.la-Edit').click();")

            driver.implicitly_wait(2)
            element_TextBar = driver.find_element(By.CSS_SELECTOR, '.blurlock.editSubtitleText.expandingtextarea-internal-wrapper')  #  .blurlock.editSubtitleText.expandingtextarea-internal-wrapper.ng-dirty.ng-untouched.ng-valid.searchterm.skip-target
            element_TextBar.send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
            element_TextBar.send_keys(row['P1'] + " v " +row['P2'], Keys.ENTER)
            time.sleep(12) #.icon.la-ShowMore

            #driver.refresh()

            document_titles = driver.find_elements(By.CSS_SELECTOR, '.titleLink')
            if document_titles:
                meta_data = driver.find_elements(By.CSS_SELECTOR, '.column.full')
                onecase = driver.find_elements(By.CSS_SELECTOR, 'onecase')  # driver.find_elements(By.CLASS_NAME, 'row oneCaseRow')
                court = driver.find_elements(By.CSS_SELECTOR, '.metaData > span:nth-of-type(1)')
                count_titles = 0

                for document_title in document_titles:

                    print("Searching:", first_party)
                    if  first_party in str(document_title.text) or second_party in str(document_title.text):
                        onecases = onecase[count_titles].text
                        courts = court[count_titles].text
                        for meta_text in meta_data[count_titles].text.split("\n"):
                            if 'VSC' in meta_text:
                                # for case number
                                for per_case in onecases.split("\n"):
                                    if " VSC " in per_case:
                                        final_onecase= per_case
                                        break
                                    else:
                                        final_onecase = " ".join(per_case.split("\n"))
                                # for court case
                                for per_court in courts.split("\n"):
                                    if "VIC" in per_court:
                                        final_court = per_court
                                        break
                                    else:
                                        final_court = " ".join(courts.split("\n"))
                                
                                final_document_title = document_title.text      
                                
                                print("Document Title", final_document_title)
                                print("Case Number", final_onecase.replace("[","").replace("]",""))
                                print("Court", final_court)
                                break
                            
                    count_titles = count_titles+1
                    Flag_Search.append(first_party)
                    Flag_CaseName.append(final_document_title.replace("[","").replace("]",""))
                    Flag_CaseNUm.append(final_onecase.replace("[","").replace("]",""))
                    Flag_Juris.append(final_court)

            else:
                Flag_Search.append(row['CASE TITLE'])
                Flag_CaseName.append(final_document_title)
                Flag_CaseNUm.append(final_onecase)
                Flag_Juris.append("Not Found")
                
            time.sleep(12)  
            
            
        
    print("END OF SEARCH!!!!")
    
    newDATA = {'SEARCH TITLE': Flag_Search,'CASE NUMBER': Flag_CaseNUm, 'CASE TITLE':Flag_CaseName, 'JURISDICTION':Flag_Juris}
    DTFlag = pd.DataFrame(newDATA)
    DTFlag  = DTFlag.drop_duplicates(subset=['CASE NUMBER'], keep="first")
    # DTFlag  = DTFlag.drop_duplicates()
    specific_value = 'No case Found'
    column_to_check = 'CASE NUMBER'
    df_filtered = DTFlag[DTFlag[column_to_check] != specific_value]
    DTFlag1  = df_filtered.drop_duplicates(subset=['CASE NUMBER'], keep="first")

    with pd.ExcelWriter(FilePath, engine="openpyxl" ,mode='a', if_sheet_exists='replace') as writer:
        DTFlag.to_excel(writer, sheet_name="VIC_Search_Result", index=False)

    with pd.ExcelWriter(FilePath, engine="openpyxl" ,mode='a', if_sheet_exists='replace') as writer:
        DTFlag1.to_excel(writer, sheet_name="VIC_CASES_DUP_FLAG", index=False)
    
    sg.popup_notify("End of search.", title="Done")

    driver.close()
 
def Vic_FlagCases():

    JURIS = []
    CASENAME = []
    CITATION = []
    CASEID = []
    FLAGGED_DATE = []
    STATUS = []
    DATE_REMOVAL = []
    USERid = []

    Vic_FlagCaseNum = pd.read_excel(FilePath, sheet_name="VIC_CASES_DUP_FLAG", usecols="A,B,D")
    #userCaseB, passwrdCaseB = LoginCredCasebase()
    #driver.get(f"http://{userCaseB}:{passwrdCaseB}@10.181.162.87/Casebaseau/Home/frmsearch")
    driver.get(f"http://10.181.162.87/Casebaseau/Home/frmsearch")
    # limitCounter = 5
    # loopCounter = 0
    driver.implicitly_wait(60)
    # while loopCounter < limitCounter:
    #     try:
    if driver.find_element(By.XPATH, '/html/body/form/table[3]').is_displayed() == True:
        time.sleep(3)    
        for index, row in Vic_FlagCaseNum.iterrows():
            user = getpass.getuser()
            if row.isnull().all():
                sg.popup_auto_close("Done!", title="Done")
                driver.quit()
            else:
                row_Value = row['CASE NUMBER']
                print(row_Value)
                caseYear, caseReporter, casePage = row_Value.split()
                
                driver.find_element(By.XPATH, "//input[@id='txtYear']").send_keys(caseYear)
                driver.find_element(By.XPATH, "//input[@id='txtReport']").send_keys(caseReporter)
                driver.find_element(By.XPATH, "//input[@id='txtPage']").send_keys(casePage)
                time.sleep(2)
                driver.find_element(By.XPATH, "//input[@name='search']").click()
                time.sleep(1)
                driver.find_element(By.XPATH, "//table[@id='tblSearchResult']/tbody/tr").click()

                WebDriverWait(driver, 40).until(EC.number_of_windows_to_be(2))
                windows = driver.window_handles
                driver.switch_to.window(windows[1])

                CaseId = driver.find_element(By.XPATH, "//input[@id='txtCaseId']").get_attribute('value')

                time.sleep(2)
                BtnCheckAppeals = driver.find_elements(By.XPATH, "//input[@id='chkAppeals']")
                if BtnCheckAppeals[0].is_selected():
                    Status = (row['SEARCH TITLE'], " already Flagged")
                    sg.popup_notify(Status, title="Done!")
                    driver.close()
                    driver.switch_to.window(windows[0])

                    driver.find_element(By.XPATH, "//input[@id='txtYear']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtReport']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtPage']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                else:
                    BtnCheckAppeals[0].click()
                    print("Flagged")
                    btn_OK_Flag = driver.find_elements(By.XPATH, "//input[@id='btnOk']")
                    if btn_OK_Flag:
                        Status = (row['SEARCH TITLE'], " done.")
                        sg.popup_notify(Status, title="Done!")
                        print("Done Flagged")
                        btn_OK_Flag[0].click()
                        time.sleep(1)
                        driver.switch_to.alert.accept()
                        time.sleep(1)
                        driver.switch_to.alert.accept()
                        
                    else:
                        print("No button OK")
                    time.sleep(4)    
                    driver.close()
                    driver.switch_to.window(windows[0])

                    driver.find_element(By.XPATH, "//input[@id='txtYear']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtReport']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtPage']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
            JURIS.append(row['JURISDICTION'])
            CASENAME.append(row['SEARCH TITLE'])
            CITATION.append(row['CASE NUMBER'])
            CASEID.append(CaseId)
            FLAGGED_DATE.append(today)
            STATUS.append("PENDING")
            USERid.append(user)
            DATE_REMOVAL.append("")

        # NEXT DATAFRAME to EXCEL
        newDATA = {'JURISDICTION': JURIS,'CASE NAME': CASENAME, 'CITATION':CITATION, 'CASEID':CASEID, 'FLAGGED DATE': FLAGGED_DATE, 'REMARKS': STATUS, 'USERID':USERid,'DATE REMOVAL':DATE_REMOVAL}
        DTFlag = pd.DataFrame(newDATA)
        CurrData_Flagged = pd.read_excel(FilePath, sheet_name="Flagged_Cases")
        DTFrame = [CurrData_Flagged,DTFlag]
        DT = pd.concat(DTFrame)
        DT = DT.drop_duplicates(subset=['CITATION'], keep="first")

        with pd.ExcelWriter(FilePath, engine="openpyxl", mode="a", if_sheet_exists = 'replace') as writer:
            DT.to_excel(writer, sheet_name="Flagged_Cases", index=False)
    else:
        pass
 
            
        # except Exception:
        #     print("user is still not logged in...")
        #     #User waiting time for log in
        #     time.sleep(10)
        #     loopCounter +=1

    
    # Updated_Vic_List = pd.read_excel(FilePath, sheet_name="VIC_List_Cases")
    # Updated_FLag_List = pd.read_excel(FilePath, sheet_name="Flagged_Cases")
    # DF1 = Updated_Vic_List[~Updated_Vic_List['CASE TITLE'].isin(Updated_FLag_List['CASE NAME'])]

    # with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a", if_sheet_exists = "replace") as writer:
    #     DF1.to_excel(writer, sheet_name="VIC_List_Cases", index=False)
    
    # FlaggedCases = pd.read_excel(FilePath, sheet_name="Flagged_Cases", usecols="B")

    # VIC_updated_list = pd.read_excel(FilePath, sheet_name="VIC_List_Cases")

    # case_names_to_match_set = set(FlaggedCases['CASE NAME'])

    # VIC_updated_list = VIC_updated_list[~VIC_updated_list['CASE TITLE'].apply(lambda x: x in case_names_to_match_set)]

    # with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a", if_sheet_exists = "replace") as writer:
    #     VIC_updated_list.to_excel(writer, sheet_name="VIC_List_Cases", index=False)
    sg.popup_notify("Flagged cases as Pending Appeal", title="Done!")
    driver.close()
    
def ACT_Collect():

    P1_arr = []
    P2_arr = []
    File_Number = []
    Case_Title = []

    data = askopenfilename()

    # Create a DataFrame from the data
    df = pd.read_excel(data, sheet_name="LexisNexis Pending Appeal Infor", skiprows=9)
    # Reset index
    df.reset_index(drop=True, inplace=True)
    mask = (df['File_number'] == 'File_number') | df['File_number'].str.contains('Subject_of_Appeal') | df['File_number'].str.contains('FOR OFFICIAL USE ONLY')
    # # Drop rows based on the mask
    df = df[~mask]

    for index, row in df.iterrows():
        if pd.isnull(row['Case_title']):
            # If the current row has null values, use the last non-null values
            if last_P1 is not None and last_P2 is not None:
                P1, P2 = last_P1, last_P2
                File_Number.append(row['File_number'])
                Case_Title.append(row['Case_title'])
                P1_arr.append(P1)
                P2_arr.append(P2)
            else:
                print("No previous valid values to use.")
        else:
            # Split the values if they are strings
            P1, P2 = row['Case_title'].split(' v ')
            last_P1, last_P2 = P1, P2
            File_Number.append(row['File_number'])
            Case_Title.append(row['Case_title'])
            P1_arr.append(P1)
            P2_arr.append(P2)

    Data = {'FILE NUMBER': File_Number, 'CASE TITLE': Case_Title, 'P1': P1_arr, 'P2': P2_arr}
    DTFlag = pd.DataFrame(Data)
    DTF  = DTFlag.drop_duplicates(subset=['FILE NUMBER','CASE TITLE'], keep="first")
    
    with pd.ExcelWriter(FilePath, engine="openpyxl", mode='a', if_sheet_exists='replace') as writer:
        DTF.to_excel(writer, sheet_name="ACT_List_Cases", index=False)


    sg.popup_notify("Selected attachement has been parsed.", title="Done!")
    #os.startfile(FilePathOpen)

def FilterJurisACT():
    driver.execute_script("window.scrollBy(0, 600);")
    driver.implicitly_wait(12)
    btn_Juris= driver.find_elements(By.CSS_SELECTOR, 'defaultfilter:nth-of-type(1) > filterpod > div:nth-of-type(1) > .collapsed.filterpodheader.icon.la-TriangleDown') 
    if btn_Juris:
        btn_Juris[0].click()
        time.sleep(12) 
        btn_ACT = driver.find_elements(By.CSS_SELECTOR, "label[title='Australian Capital Territory'] > .filterval-text")  #  //button[@class='icon la-ShowMore']  #span[title='Victoria']
        if btn_ACT:
            btn_ACT[0].click()
            print("OK")
        else:
            print("WALA COURT")  #  accordion:nth-of-type(2) > button > .icon.la-TriangleDown
    else:
        print("WALA JURIS TRIANGLE")
    #time.sleep(8)

def ACT_Search():

    Flag_Search = []
    Flag_CaseNUm = []
    Flag_CaseName = []
    Flag_Juris = []

    SCNVals = pd.read_excel(FilePath, sheet_name="ACT_List_Cases", usecols="B,C,D")
    
    WebDriverWait(driver, 80).until(EC.presence_of_element_located((By.CSS_SELECTOR, 'expandingtextarea#searchTerms')))
    driver.find_element(By.CSS_SELECTOR, 'expandingtextarea#searchTerms').send_keys("Tipping v Meas", Keys.ENTER)  #expandingtextarea#searchTerms

    FilterJurisACT()

    time.sleep(8)
    # btn_EditSearch = driver.find_element(By.XPATH, "//button[@class='icon la-Edit']")
    # btn_EditSearch.click()
    driver.execute_script("document.querySelector('button.icon.la-Edit').click();")

    element_TextBar = driver.find_element(By.CSS_SELECTOR, '.blurlock.editSubtitleText.expandingtextarea-internal-wrapper')  #  .blurlock.editSubtitleText.expandingtextarea-internal-wrapper.ng-dirty.ng-untouched.ng-valid.searchterm.skip-target
    element_TextBar.send_keys(Keys.BACKSPACE*50)
    element_TextBar.send_keys("Tipping v Meas", Keys.ENTER)
    time.sleep(12)

    btn_filterACTCCourt = driver.find_elements(By.CSS_SELECTOR, "defaultfilter:nth-of-type(2) > filterpod > div:nth-of-type(1) > .collapsed.filterpodheader.icon.la-TriangleDown")
    if btn_filterACTCCourt:
        btn_filterACTCCourt[0].click()
    else:
        print("WALAAAAA ACT COURT TRIANGLE")
    time.sleep(12)
    btn_filterACTSupCOurt = driver.find_elements(By.CSS_SELECTOR, "label[title='Australian Capital Territory Supreme Court'] > .filterval-text")
    if btn_filterACTSupCOurt:
        btn_filterACTSupCOurt[0].click()
    else:
        print("WALAAAAA ACT SUP COURT")     

    time.sleep(12)
    driver.find_element(By.CSS_SELECTOR, "[data-id='sr0'] .titleLink[href]").send_keys(Keys.CONTROL + Keys.HOME)
    for index, row in SCNVals.iterrows(): #  for index, row in DataSheet_Macro.iterrows():
        final_document_title = "Not found"
        final_court = "Not Found"
        final_onecase = "No case Found"
        first_party = row['P1'] + ' v ' + row['P2']
        second_party = row['P2'] + ' v ' + row['P1']
        if row.isnull().all():
            print("End of Search!!!")
            driver.quit()
        else:
            time.sleep(10)
            # btn_EditSearch = driver.find_element(By.XPATH, "//button[@class='icon la-Edit']")
            # btn_EditSearch.click()
            driver.execute_script("document.querySelector('button.icon.la-Edit').click();")

            time.sleep(2)
            element_TextBar = driver.find_element(By.CSS_SELECTOR, '.blurlock.editSubtitleText.expandingtextarea-internal-wrapper')  #  .blurlock.editSubtitleText.expandingtextarea-internal-wrapper.ng-dirty.ng-untouched.ng-valid.searchterm.skip-target
            element_TextBar.send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
            element_TextBar.send_keys(row['P1'] + " v " +row['P2'], Keys.ENTER)
            time.sleep(5)
            
            driver.refresh()

            document_titles = driver.find_elements(By.CSS_SELECTOR, '.titleLink')
            if document_titles:
                meta_data = driver.find_elements(By.CSS_SELECTOR, '.column.full')
                onecase = driver.find_elements(By.CSS_SELECTOR, 'onecase') #  .metaData
                court = driver.find_elements(By.CSS_SELECTOR, '.metaData > span:nth-of-type(1)')
                count_titles = 0

                for document_title in document_titles:

                    print("Searching:", first_party)
                    if first_party in str(document_title.text) or second_party in str(document_title.text):
                        onecases = onecase[count_titles].text
                        courts = court[count_titles].text
                        for meta_text in meta_data[count_titles].text.split("\n"):
                            if 'ACTSC' in meta_text:
                                # for case number
                                for per_case in onecases.split("\n"):
                                    if " ACTSC " in per_case:
                                        final_onecase= per_case
                                        break
                                    else:
                                        final_onecase = " ".join(per_case.split("\n"))
                                # for court case
                                for per_court in courts.split("\n"):
                                    if "ACT" in per_court:
                                        final_court = per_court
                                        break
                                    else:
                                        final_court = " ".join(courts.split("\n"))
                                
                                final_document_title = document_title.text      
                                
                                print("Document Title", final_document_title)
                                print("Case Number", final_onecase.replace("[","").replace("]",""))
                                print("Court", final_court)
                                break
                            
                    count_titles = count_titles+1
                    Flag_Search.append(first_party)
                    Flag_CaseName.append(final_document_title.replace("[","").replace("]",""))
                    Flag_CaseNUm.append(final_onecase.replace("[","").replace("]",""))
                    Flag_Juris.append(final_court)

            else:
                Flag_Search.append(row['CASE TITLE'])
                Flag_CaseName.append(final_document_title)
                Flag_CaseNUm.append(final_onecase)
                Flag_Juris.append("Not Found")
        
    print("END OF SEARCH!!!!")
    newDATA = {'SEARCH TITLE': Flag_Search,'CASE NUMBER': Flag_CaseNUm, 'CASE TITLE':Flag_CaseName, 'JURISDICTION':Flag_Juris}
    DTFlag = pd.DataFrame(newDATA)
    print(DTFlag)
    DTFlag  = DTFlag.drop_duplicates(subset=['CASE NUMBER'], keep="first")
    # DTFlag  = DTFlag.drop_duplicates()
    DTFlag1 = DTFlag
    specific_value = 'No case Found'
    column_to_check = 'CASE NUMBER'
    df_filtered = DTFlag1[DTFlag1[column_to_check] != specific_value]

    with pd.ExcelWriter(FilePath, engine="openpyxl" , mode='a', if_sheet_exists='replace') as writer:
        DTFlag.to_excel(writer, sheet_name="ACT_Search_Result", index=False)

    with pd.ExcelWriter(FilePath, engine="openpyxl" , mode='a', if_sheet_exists='replace') as writer:
        df_filtered.to_excel(writer, sheet_name="ACT_CASES_DUP_FLAG", index=False)

    driver.close()
    sg.popup_notify("Done.", title="Done!")           

def ACT_FlagCases():   
 
    JURIS = []
    CASENAME = []
    CITATION = []
    CASEID = []
    FLAGGED_DATE = []
    STATUS = []
    DATE_REMOVAL = []
    USERid = []

    Status = ""
    Vic_FlagCaseNum = pd.read_excel(FilePath, sheet_name="ACT_CASES_DUP_FLAG", usecols="A,B,D")

    
    #userCaseB, passwrdCaseB = LoginCredCasebase()
    #driver.get(f"http://{userCaseB}:{passwrdCaseB}@10.181.162.87/Casebaseau/Home/frmsearch")
    driver.get(f"http://10.181.162.87/Casebaseau/Home/frmsearch")
    # limitCounter = 5
    # loopCounter = 0
    driver.implicitly_wait(25)
    # while loopCounter < limitCounter:
    #     try:
    if driver.find_element(By.XPATH, '/html/body/form/table[3]').is_displayed() == True:
        time.sleep(3)    
        for index, row in Vic_FlagCaseNum.iterrows():
            user = getpass.getuser().upper()
            if row.isnull().all():
                sg.popup_auto_close("Done!", title="Done")
                driver.quit()
            else:
                row_Value = row['CASE NUMBER']
                caseYear, caseReporter, casePage = row_Value.split()
                
                driver.find_element(By.XPATH, "//input[@id='txtYear']").send_keys(caseYear)
                driver.find_element(By.XPATH, "//input[@id='txtReport']").send_keys(caseReporter)
                driver.find_element(By.XPATH, "//input[@id='txtPage']").send_keys(casePage)
                time.sleep(2)
                driver.find_element(By.XPATH, "//input[@name='search']").click()
                time.sleep(1)
                driver.find_element(By.XPATH, "//table[@id='tblSearchResult']/tbody/tr").click()

                WebDriverWait(driver, 10).until(EC.number_of_windows_to_be(2))
                windows = driver.window_handles
                driver.switch_to.window(windows[1])

                CaseId = driver.find_element(By.XPATH, "//input[@id='txtCaseId']").get_attribute('value')

                time.sleep(2)
                BtnCheckAppeals = driver.find_elements(By.XPATH, "//input[@id='chkAppeals']")
                if BtnCheckAppeals[0].is_selected():
                    Status = (row['SEARCH TITLE'], " already Flagged")
                    sg.popup_notify(Status, title="Done!")
                    driver.close()
                    driver.switch_to.window(windows[0])

                    driver.find_element(By.XPATH, "//input[@id='txtYear']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtReport']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtPage']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                else:
                    BtnCheckAppeals[0].click()
                    print("Flagged")
                    btn_OK_Flag = driver.find_elements(By.XPATH, "//input[@id='btnOk']")
                    if btn_OK_Flag:
                        Status = (row['SEARCH TITLE'], " done.")
                        sg.popup_notify(Status, title="Done!")
                        print("Done Flagged")
                        btn_OK_Flag[0].click()
                        time.sleep(1)
                        driver.switch_to.alert.accept()
                        time.sleep(1)
                        driver.switch_to.alert.accept()
                        
                    else:
                        print("No button OK")
                    time.sleep(4)    
                    driver.close()
                    driver.switch_to.window(windows[0])

                    driver.find_element(By.XPATH, "//input[@id='txtYear']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtReport']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
                    driver.find_element(By.XPATH, "//input[@id='txtPage']").send_keys(Keys.CONTROL, 'a', Keys.BACKSPACE)
            JURIS.append(row['JURISDICTION'])
            CASENAME.append(row['SEARCH TITLE'])
            CITATION.append(row['CASE NUMBER'])
            CASEID.append(CaseId)
            FLAGGED_DATE.append(today)
            STATUS.append("PENDING")
            USERid.append(user)
            DATE_REMOVAL.append("")

        # NEXT DATAFRAME to EXCEL
        newDATA = {'JURISDICTION': JURIS,'CASE NAME': CASENAME, 'CITATION':CITATION, 'CASEID':CASEID, 'FLAGGED DATE': FLAGGED_DATE, 'REMARKS': STATUS, 'USERID': USERid, 'DATE REMOVAL':DATE_REMOVAL}
        DTFlag = pd.DataFrame(newDATA)
        CurrData_Flagged = pd.read_excel(FilePath, sheet_name="Flagged_Cases")
        DTFrame = [CurrData_Flagged,DTFlag]
        DT = pd.concat(DTFrame)
        DT = DT.drop_duplicates(subset=['CITATION'], keep="first")

        with pd.ExcelWriter(FilePath, engine="openpyxl", mode="a", if_sheet_exists = 'replace') as writer:
            DT.to_excel(writer, sheet_name="Flagged_Cases", index=False)
        
        sg.popup_notify("Flagged cases as Pending Appeal", title="Done!")
    else:
        pass

 
            
        # except Exception:
        #     print("user is still not logged in...")
        #     #User waiting time for log in
        #     time.sleep(10)
        #     loopCounter +=1
    

    driver.close()
    return Status
    # FlaggedCases = pd.read_excel(FilePath, sheet_name="Flagged_Cases", usecols="B")

    # ACT_updated_list = pd.read_excel(FilePath, sheet_name="ACT_List_Cases")

    # case_names_to_match_set = set(FlaggedCases['CASE NAME'])

    # ACT_updated_list = ACT_updated_list[~ACT_updated_list['CASE TITLE'].apply(lambda x: x in case_names_to_match_set)]

    # with pd.ExcelWriter(FilePath,engine="openpyxl",mode="a", if_sheet_exists = "replace") as writer:
    #     ACT_updated_list.to_excel(writer, sheet_name="ACT_List_Cases", index=False)

# def move_file(filename, destination_folder):
#     # Define the path to the Downloads folder
#     downloads_folder = FilePathOpen #os.path.expanduser('~/Downloads')

#     # Define the full path to the source file
#     source_file = os.path.join(downloads_folder, filename)

#     # Define the full path to the destination file
#     destination_file = os.path.join(destination_folder, filename)

#     try:
#         # Check if the file exists in the destination folder and remove it
#         if os.path.exists(destination_file):
#             os.remove(destination_file)
        
#         # Move the file
#         shutil.copy(source_file, destination_file)
#         print(f"Successfully copied '{filename}' to '{destination_folder}'.")
#     except FileNotFoundError:
#         print(f"File '{filename}' not found in the source folder.")
#     except PermissionError:
#         print(f"Permission denied to move the file.")
#     except Exception as e:
#         print(f"An unexpected error occurred: {e}")

# def update_file(filename, destination_folder):
#     # Define the path to the Downloads folder
#     downloads_folder = FilePathOneDrive #os.path.expanduser('~/Downloads')

#     # Define the full path to the source file
#     source_file = os.path.join(downloads_folder, filename)

#     # Define the full path to the destination file
#     destination_file = os.path.join(destination_folder, filename)

#     try:
#         # Check if the file exists in the destination folder and remove it
#         if os.path.exists(destination_file):
#             os.remove(destination_file)
        
#         # Move the file
#         shutil.copy(source_file, destination_file)
#         print(f"Successfully copied '{filename}' to '{destination_folder}'.")
#     except FileNotFoundError:
#         print(f"File '{filename}' not found in the source folder.")
#     except PermissionError:
#         print(f"Permission denied to move the file.")
#     except Exception as e:
#         print(f"An unexpected error occurred: {e}")
    
    
#------------------------------------------------------------------------------------------------------------------------------------
ctypes.windll.kernel32.SetThreadExecutionState(0x80000002)
username = os.environ["USERNAME"]

currentFileLocation = os.getcwd()

UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36'

#FilePath = currentFileLocation + "\\output\\Temp\\" + "Temp.xlsx"  # "C:\Users\DELCAMLC\OneDrive - Reed Elsevier Group ICO Reed Elsevier Inc"
FilePath = fr"C:\Users\{username}\Reed Elsevier Group ICO Reed Elsevier Inc\OG-CaseBase shared folders - Allocation documents\ASAC\ASAC_V1\output\Temp\Temp.xlsx"
FilePathOpen = fr"C:\Users\{username}\Reed Elsevier Group ICO Reed Elsevier Inc\OG-CaseBase shared folders - Allocation documents\ASAC\ASAC_V1\output\Temp"
FilePathOneDrive = fr"C:\Users\{username}\Reed Elsevier Group ICO Reed Elsevier Inc\OG-CaseBase shared folders - Allocation documents\ASAC\ASAC_V1\output\Temp"
#FilePathOpen = currentFileLocation + "\\output\\Temp\\"


# chrome_service = ChromeService()
options = ChromeOptions()
#options = Options()
#service = Service(EdgeChromiumDriverManager().install())

options.add_argument("--start-maximized")
options.add_argument(f'--user-agent={UserAgent}')
options.add_argument('--force-device-scale-factor=0.7')
#options.add_argument("--headless")
#options.add_argument("--window-position=-4000,-4000")
#options.add_argument("--start-maximized")
# driver = webdriver.Chrome(service = ChromeService(), options=options)


today = datetime.today().strftime("%B %d, %Y")

# filename = 'Temp.xlsx'  
# destination_folder = FilePathOpen
# update_file(filename, destination_folder)
# sg.popup_notify("Updated Temp Folder.", title="Done!")


layout = [
    [sg.HSep()],
    [sg.Button('Collect VSC Cases', size=(17, 2)), sg.Button('VSC LX Search', size=(17, 2)), sg.Button('Flag VSC Cases', size=(17, 2))],
    [sg.HSep()],
    [sg.Button('Collect ACTSC Cases', size=(17, 2)), sg.Button('ACTSC LX Search', size=(17, 2)), sg.Button('Flag ACTSC Cases', size=(17, 2))],
    [sg.HSep()],
    [sg.Button('Collect WA Cases', size=(17, 2)), sg.Button('WASC LX Search', size=(17, 2)), sg.Button('Flag WASC Cases', size=(17, 2))],
    [sg.HSep()]
    # [sg.Button('Exit', size=(15, 2))]
]

window = sg.Window('Alert Status for Appeals Cases', layout)

event, values = window.read()

while True:   
    event, values = window.read()
    if event == sg.WIN_CLOSED or event == 'Exit':
        sys.exit()
        # window.close()
        
    elif event.startswith('Collect VSC Cases'):
        sg.popup_notify("Collecting cases. Please wait.", title="Processing...")
        options.add_argument("--window-position=4000,4000")
        #driver = webdriver.Edge(service=service, options=options)
        driver = webdriver.Chrome(options=options)
        Crim_CaseVIC()
        # filename = 'Temp.xlsx'  
        # destination_folder = FilePathOneDrive
        # move_file(filename, destination_folder)
        os.startfile(FilePathOpen)
        #sg.popup_notify("Done.", title="Done!")

    elif event.startswith('VSC LX Search'):
        try:
            options.add_argument("--window-position=4000,4000")
            #driver = webdriver.Edge(service=service, options=options)
            driver = webdriver.Chrome(options=options)
            user, passwrd = LoginCred()
            time.sleep(3)
            InitializeLogin()
            try:
                Vic_SearchCases()
                # filename = 'Temp.xlsx'  
                # destination_folder = FilePathOneDrive
                # move_file(filename, destination_folder)
                os.startfile(FilePathOpen)

                #sg.popup_notify("Done.", title="Done!")
            except Exception as L:
                # sg.popup_notify(L, title="Error!")
                print(L)
            
        except Exception as L:
            sg.popup_notify(L, title="Error!(Search VSC)")
            driver.quit()

    elif event.startswith('Flag VSC Cases'):
        options.add_argument("--window-position=0,0")
        #driver = webdriver.Edge(service=service, options=options)
        driver = webdriver.Chrome(options=options)
        try:
            Vic_FlagCases()
            # filename = 'Temp.xlsx'  
            # destination_folder = FilePathOneDrive
            # move_file(filename, destination_folder)
            os.startfile(FilePathOpen)
            
        except Exception as L:
            #sg.popup_notify(L, title="Error Credentials!")
            sg.popup_notify(L, title="Error!")
            driver.quit()

    elif event.startswith('Collect ACTSC Cases'):
        sg.popup_notify("Collecting cases. Please wait.", title="Processing...")
        ACT_Collect()
    
    elif event.startswith('ACTSC LX Search'):
        try:
            options.add_argument("--window-position=4000,4000")
            #driver = webdriver.Edge(service=service, options=options)
            driver = webdriver.Chrome(options=options)
            user, passwrd = LoginCred()
            time.sleep(3)
            InitializeLogin()
            sg.popup_notify("This may take a couple of minutes.", title="Searching...")
            ACT_Search()
            # filename = 'Temp.xlsx'  
            # destination_folder = FilePathOneDrive
            # move_file(filename, destination_folder)
            os.startfile(FilePathOpen)
            #sg.popup_notify("Done.", title="Done!")
        except Exception as L:
            #sg.popup_notify("Invalid Username or Password.", title="Error Credentials!")
            sg.popup_notify(L, title="Error!(Search ACT)")
            driver.quit()

    elif event.startswith('Flag ACTSC Cases'):
        options.add_argument("--window-position=0,0")
        #driver = webdriver.Edge(service=service, options=options)
        driver = webdriver.Chrome(options=options)
        try:
            Status = ACT_FlagCases()
            # filename = 'Temp.xlsx'  
            # destination_folder = FilePathOneDrive
            # move_file(filename, destination_folder)
            os.startfile(FilePathOpen)
            
        except Exception as L:
            sg.popup_notify(L, title="Error!")
            driver.quit()
    try:
        driver.quit()
    except:
        pass

