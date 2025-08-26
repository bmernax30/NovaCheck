import tkinter as tk
import os
import openpyxl
import novaEntry
import tournamentEntry
from datetime import date
from datetime import datetime

class WindowGui:
    def __init__(self):
        APPLICATION_NAME = "NOVA CHECK"
        APPLICATION_BG_COLOR = "skyblue"
        APPLICATION_WIDTH = 400
        APPLICATION_HEIGHT = 400 
        APPLICATION_ICON_LOCATION = "icon.ico"
        #Window 
        self.app = tk.Tk()
        self.app.title(APPLICATION_NAME)
        self.app.config(
            bg = APPLICATION_BG_COLOR,
            width = APPLICATION_WIDTH,
            height = APPLICATION_HEIGHT)
        self.app.iconbitmap(APPLICATION_ICON_LOCATION)

        #Search Frame
        SEARCH_WIDTH = 400
        SEARCH_HEIGHT = 200
        frameSearch = tk.Frame(
            master = self.app,
            width = SEARCH_WIDTH,
            height = SEARCH_HEIGHT
        )
        frameSearch.grid(row=0,column=0,padx=10,pady=10)
        
        #Frame Search
        SEARCH_FRAME_TITLE = "Search player to return NOVA status."
        labelBulkFrameTitle = tk.Label(frameSearch,text=SEARCH_FRAME_TITLE)
        labelBulkFrameTitle.grid(row=0,column=0,columnspan=3)

        # Name Title
        labelNameTitle = tk.Label(frameSearch,text="Enter Name:")
        labelNameTitle.grid(row=1,column=0,padx=5,pady=5)
        # Name Input/Dropdown
        self.entryName = tk.Entry(frameSearch,width=30)
        self.entryName.grid(row=2,column=0,padx=5,pady=5)
        self.entryName.bind("<KeyRelease>",self.onType_searchNovaPlayers)
        # Last Reg Title
        labelRegTitle = tk.Label(frameSearch,text="Last Registration")
        labelRegTitle.grid(row=1,column=1,padx=5,pady=5)
        # Last Reg Date
        self.labelRegDate = tk.Label(frameSearch,text="01/01/2025")
        self.labelRegDate.grid(row=2,column=1,padx=5,pady=5)
        # Registration Status
        self.labelRegStatus = tk.Label(frameSearch,text="UP TO DATE")
        self.labelRegStatus.grid(row=2,column=2,padx=5,pady=5)
        #List Box
        self.listboxSearch = tk.Listbox(frameSearch, width=60)
        self.listboxSearch.grid(row=3, column=0, columnspan=3)
        self.listboxSearch.bind("<<ListboxSelect>>",self.onClick_playerSelect)
        #Current Date Label
        self.labelDateTitle = tk.Label(frameSearch,text="Current Date:")
        self.labelDateTitle.grid(row=4,column=0)
        #Current Date
        self.labelDate = tk.Label(frameSearch)
        self.labelDate.grid(row=4,column=1,columnspan=2)
        #Bulk Frame
        BULK_WIDTH = 400
        BULK_HEIGHT = 200
        frameBulk = tk.Frame(
            master = self.app,
            width = BULK_WIDTH,
            height = BULK_HEIGHT
        )
        frameBulk.grid(row=1,column=0,padx=10,pady=10)

        #Bulk Frame Title
        BULK_FRAME_TITLE = "Select different default file names for bulk nova check. (Default:nova,roster,ouput)"
        labelBulkFrameTitle = tk.Label(frameBulk,text=BULK_FRAME_TITLE)
        labelBulkFrameTitle.grid(row=0,column=0)
        # Nova File Title
        labelNovaFileTitle = tk.Label(frameBulk,text="Nova File:")
        labelNovaFileTitle.grid(row=1,column=0)
        # Nova File Input
        self.entryNovaFile = tk.Entry(frameBulk,width=50)
        self.entryNovaFile.grid(row=2,column=0)
        self.entryNovaFile.insert(0,"nova.xlsx")
        # Roster File Title
        labelRosterFileTitle = tk.Label(frameBulk,text="Roster File:")
        labelRosterFileTitle.grid(row=3,column=0)
        # Roster File Input
        self.entryRosterFile = tk.Entry(frameBulk,width=50)
        self.entryRosterFile.grid(row=4,column=0)
        self.entryRosterFile.insert(0,"roster.xlsx")
        # Output File Title
        labelOutputFileTitle = tk.Label(frameBulk,text="Output File:")
        labelOutputFileTitle.grid(row=5,column=0)
        # Output Fill Input
        self.entryOutputFile = tk.Entry(frameBulk,width=50)
        self.entryOutputFile.grid(row=6,column=0)
        self.entryOutputFile.insert(0,"output.xlsx")
        # Check Button
        self.buttonCheck = tk.Button(frameBulk,text="CHECK",height=3,width=20,command=self.onClick_Check)
        self.buttonCheck.grid(row=7,column=0,pady=5)
        
        # LoadData
        self.loadData()
        # Create a list of names for search box
        self.createNovaSearchList()
        self.updateNovaListBox(self.novaNameSearchList)
        # Start Loop
        self.app.mainloop()
    
    def createNovaSearchList(self):
        self.novaNameSearchList = []
        for player in self.novaList:
            self.novaNameSearchList.append(player.getName())
        print("Size of List: {}".format(len(self.novaNameSearchList)))
    
    def loadData(self):
        # Initialize Date
        self.setDate()

        self.filePathCurrent = os.getcwd() + "\\res"
        
        if self.entryNovaFile.get() == "":
            self.filePathNova = self.filePathCurrent + "\\nova.xlsx"
        else:
            self.filePathNova = self.filePathCurrent + "\\" + self.entryNovaFile.get()
        
        if self.entryRosterFile.get() == "":
            self.filePathRoster = self.filePathCurrent + "\\roster.xlsx"
        else:
            self.filePathRoster = self.filePathCurrent + "\\" + self.entryRosterFile.get()
        
        if self.entryOutputFile.get() == "":
            self.filePathOutput = self.filePathCurrent + "\\output.xlsx"
        else:
            self.filePathOutput = self.filePathCurrent + "\\" + self.entryOutputFile.get()
        
        wbNova = openpyxl.load_workbook(self.filePathNova, data_only=True)
        wbRoster = openpyxl.load_workbook(self.filePathRoster, data_only=True)
        wbOutput = openpyxl.load_workbook(self.filePathOutput, data_only=True)
        
        sheetNova = wbNova.active
        sheetRoster = wbRoster.active
        sheetOutput = wbOutput.active
        
        #Find Nova Entry Start
        NOVA_TEST_COL = 1
        NOVA_TEST_VALUE = "firstname"
        count = 0
        for row in range(1, sheetNova.max_row + 1):
            count+=1
            check = sheetNova.cell(row=row, column=NOVA_TEST_COL).value
            if  check == NOVA_TEST_VALUE:
                break
        # List of Nova Entries
        # {ID, NAME, FIRST NAME, LAST NAME, REG DATE}
        #NOVA_ID_COL = 1
        #NOVA_NAME_COL = 10
        NOVA_FIRSTNAME_COL = 1
        NOVA_LASTNAME_COL = 2
        NOVA_PHONE_COL = 3
        NOVA_REGDATE_COL =4 
        self.novaList = []
        id = 0
        for row in range(count+1, sheetNova.max_row + 1):
            #id = sheetNova.cell(row=row, column=NOVA_ID_COL).value
            id += 1
            firstname = sheetNova.cell(row=row, column=NOVA_FIRSTNAME_COL).value
            lastname = sheetNova.cell(row=row, column=NOVA_LASTNAME_COL).value
            name = None
            phone = sheetNova.cell(row=row, column=NOVA_PHONE_COL).value
            regdate = sheetNova.cell(row=row, column=NOVA_REGDATE_COL).value
            entry = novaEntry.NovaEntry(id,name,firstname,lastname,regdate)
            self.novaList.append(entry)
            
        #Find Roster Entry Start
        ROSTER_TEST_COL = 1
        ROSTER_TEST_VALUE = "Ticket Name"
        count = 0
        for row in range(1, sheetRoster.max_column + 1):
            count+=1
            check = sheetRoster.cell(row=row, column=NOVA_TEST_COL).value
            if check == ROSTER_TEST_VALUE:
                break
            
        # List of Roster Entries
        # {ID, FIRST_NAME, LAST_NAME, DIVISION}
        
        ROSTER_NAME_COL = 2
        ROSTER_PARTNER_COL = 3
        ROSTER_DIVISION_COL = 1
        
        self.tournamentList = []
        for row in range(count+1, sheetRoster.max_row + 1):
            name = sheetRoster.cell(row=row, column=ROSTER_NAME_COL).value
            partner = sheetRoster.cell(row=row, column=ROSTER_PARTNER_COL).value
            division= sheetRoster.cell(row=row, column=ROSTER_DIVISION_COL).value
            
            #Skip Blanks
            if name != None:
                #CheckNova
                nova = self.checkNova(name)
                player = tournamentEntry.TournamentEntry(name,None,None,division,nova)
                self.tournamentList.append(player)
                nova = self.checkNova(partner)
                partner = tournamentEntry.TournamentEntry(partner,None,None,division,nova)
                self.tournamentList.append(partner)
                
        #Print Tournament List to Output
        #Write Header
        sheetOutput.cell(row=1, column=1, value="ID")
        sheetOutput.cell(row=1, column=2, value="NAME")
        sheetOutput.cell(row=1, column=3, value="DIVISION")
        sheetOutput.cell(row=1, column=4, value="NOVA")
        id = 0
        for player in self.tournamentList:
            id += 1
            name = player.getName()
            division = player.getDivision()
            nova = player.getNova()
            sheetOutput.cell(row=id+1, column=1, value=id)
            sheetOutput.cell(row=id+1, column=2, value=name)
            sheetOutput.cell(row=id+1, column=3, value=division)
            sheetOutput.cell(row=id+1, column=4, value=nova)
        wbOutput.save(self.filePathOutput)
                
    def checkNova(self,name):
        player_list = []
        playerNotFound = True
        # Search for instances of name in Nova List (Could be multiple)
        for player in self.novaList:
            if player.getName() == name:
                playerNotFound = False
                id = player.getId()
                name = player.getName()
                firstname = player.getFirstName()
                lastname = player.getLastName()
                regdate = player.getRegDate()
                entry = novaEntry.NovaEntry(id,name,firstname,lastname,regdate)
                player_list.append(entry)
        
        #If player not found?
        if playerNotFound == True:
            return "NEW"
        
        #From the list of player entries, find the most recent one
        saved_date = datetime(1950, 9, 9) #super old date
        format_string = "%m/%d/%Y"

        for player in player_list:
            regdatestr = player.getRegDate()
            regdate = datetime.strptime(regdatestr, format_string)
            if regdate > saved_date:
                saved_date = regdate

        #Is Date over a year ago?
        time_diff = self.todayDatetime - saved_date
        days_diff = time_diff.days
        if days_diff >= 365:
            return "RENEW"
        else:
            return "UPTODATE"
    
    def checkNovaDate(self,name):
        player_list = []
        playerNotFound = True
        # Search for instances of name in Nova List (Could be multiple)
        for player in self.novaList:
            if player.getName() == name:
                playerNotFound = False
                id = player.getId()
                name = player.getName()
                firstname = player.getFirstName()
                lastname = player.getLastName()
                regdate = player.getRegDate()
                entry = novaEntry.NovaEntry(id,name,firstname,lastname,regdate)
                player_list.append(entry)
        
        #If player not found?
        if playerNotFound == True:
            return ""
        
        #From the list of player entries, find the most recent one
        saved_date = datetime(1950, 9, 9) #super old date
        format_string = "%m/%d/%Y"
        for player in player_list:
            regdatestr = player.getRegDate()
            regdate = datetime.strptime(regdatestr, format_string)
            regdatetime = datetime(regdate.year, regdate.month, regdate.day)
            if regdatetime > saved_date:
                saved_date = regdatetime
        date_string = saved_date.strftime("%m/%d/%Y")
        return date_string

    def setDate(self):
        #Get Todays Date
        global date
        todayDate = date.today()
        self.todayDatetime = datetime(todayDate.year,todayDate.month,todayDate.day)
        txtDate = str(todayDate.month) + "/" + str(todayDate.day) + "/" + str(todayDate.year)
        self.labelDate.config(text=txtDate)
    def onClick_Check(self):
        self.loadData()
        self.createNovaSearchList()
        self.updateNovaListBox(self.novaNameSearchList)
    
    def onClick_playerSelect(self,e):
        # Update player entry with player selection
        newPlayer = self.entryName.get()
        player = self.listboxSearch.get(tk.ACTIVE)
        if player == "New Player...":
            self.playerUpdate(newPlayer)
        else:
            self.entryName.delete(0, tk.END)
            self.entryName.insert(0,player)
            self.playerUpdate(player)
    
    def playerUpdate(self,name):
        # Check their Nova status and update accordingly
        status = self.checkNova(name)
        date = self.checkNovaDate(name)
        self.labelRegStatus.configure(text=status)
        if status == "NEW":
            self.labelRegStatus.configure(bg="red")
        elif status == "RENEW":
            self.labelRegStatus.configure(bg="yellow")
        else:
            self.labelRegStatus.configure(bg="green")
        self.labelRegDate.configure(text=date)
        
    def onType_searchNovaPlayers(self,e):
        #Updating Listbox with search
        typedPlayer = self.entryName.get()
        if typedPlayer == '':
            listData = self.novaNameSearchList
        else:
            listData = ["New Player..."]
            for player in self.novaNameSearchList:
                if typedPlayer.lower() in player.lower():
                    listData.append(player)
        self.updateNovaListBox(listData)    
    
    def updateNovaListBox(self,list):
        self.listboxSearch.delete(0,tk.END)
        for item in list:
            self.listboxSearch.insert(tk.END,item)
    