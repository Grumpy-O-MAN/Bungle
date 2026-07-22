import time
#import wmi
from datetime import datetime,date,timedelta
import os
from pypdf import PdfReader
import win32com 
import win32com.client
#from openpyxl import load_workbook, Workbook


#dummy = input()
if 'Gen Variable Def':
    output_path = r"C:\Users\COH\Desktop\Outputs\Attachments"
    today = date.today()

    
def Get_File_list(directory_path):
    File_List = []
    try:
        # Get all entries (files and directories) in the specified path
        all_entries = os.listdir(directory_path)

        for entry in all_entries:
            full_path = os.path.join(directory_path, entry)
            # Check if the entry is a file
            if os.path.isfile(full_path):
                File_List.append(entry)
    except FileNotFoundError:
        print(f"Error: Directory '{directory_path}' not found.")
    except NotADirectoryError:
        print(f"Error: '{directory_path}' is not a directory.")
    except PermissionError:
        print(f"Error: Permission denied to access '{directory_path}'.")
    return File_List




# clear out old pdfs in file
# get a list of 30 attachments in list form
# optional: a subject headder
#optional : oldest email to search
# search outllok for all attachements, filtering for subject and date
# save matching attachements to file 
# print file

sub = "RECEIVING CLOSED ORDERS"

#if "" in sub:
#    print("yep")
#exit()

print("""
__________________  
| ___ \  _  \  ___| 
| |_/ / | | | |_    
|  __/| | | |  _|   
| |   | |/ /| |     
\_|   |___/ \_|    
______  ___   _     
| ___ \/ _ \ | |    
| |_/ / /_\ \| |    
|  __/|  _  || |    
| |   | | | || |____
\_|   \_| |_/\_____/
                    
                    
             11.20.2025       
                    """)

while True: 
    if "user_input":
        # get a list of 30 attachments in list form
        print("please input the rq list and hit enter when done")
        req_list = []
        more_items = True
        while more_items:
            line = input()
            if len(line)>2:
                req_list.append(line)
            else:
                more_items = False

    # clear out old pdfs in file
    if "clear used files":
        for old_attach in Get_File_list(output_path):
                os.remove(os.path.join(output_path, old_attach))
                print("removed "+ old_attach)

        print("attachment file cleared")
    
    if not "optional  user input":
        # optional: a subject headder
        print("optional subject headder filter? (for no leave blank)")
        subFilt  = input()

        if len(subFilt)<2:
            subFilt = ""

        #print(len(req_list))
        #optional : oldest email to search
        print('how many days back [ optional, if you dont want to use, leave blank]')
        time_range = input()
        try:
            time_range = int(time_range)
            print("time range converted form str to int")
        except:
            time_range = 45

        Start_Time_Range =today- timedelta(days=(time_range))

        print("optional sub folder filter? (for no leave blank)")

        sub_folder_filt = input()
        if len(sub_folder_filt)<1:
            sub_folder_filt = ''

    if "dev input":
        #req_list = ['L07081','L07040']
        subFilt = 'RECEIVING CLOSED O'
        time_range = 25
        Start_Time_Range =today- timedelta(days=(time_range))
        sub_folder_filt = "KA"

    # search outllok for all attachements, filtering for subject and date

    # Initialize Outlook application
    outlook = win32com.client.Dispatch("Outlook.Application")
    mapi = outlook.GetNamespace("MAPI")

   
    # Get default account's root folder
    account = mapi.Folders.Item(2)  # 1 = first account in Outlook


    #for fi in range(1,10):
    #    f = mapi.Folders.Item(fi)
    #    print(fi,end=": ")
    #    print(f)
    #exit()
    #for f in account.Folders:
    #    print(f)

    
    folder = account.Folders['Inbox'].Folders['Sorted']

    # Access the inbox folder
    #for i in range (1,100):
    #    
    #    try:    
    #        x = (outlook.GetDefaultFolder(i))
    #        print(i)
    #        print(x)
    #    except:
    #        pass #print("no inbox found")

    #for a in folder.Folders:
    #    print(a)
    #exit()


    More_To_Find = True
    Found = 0
    list_lenght = len(req_list)

    # Navigate through the folder path
    for Sub_Sub_Folder in folder.Folders:
        #print(Sub_Sub_Folder)
        if sub_folder_filt in str(Sub_Sub_Folder):
            print(sub_folder_filt)
            #input(f"Reading emails from: {Sub_Sub_Folder}")
            
            messages_list = []
            for message in Sub_Sub_Folder.Items:
                messages_list.append(message)
            messages_list = list(reversed(messages_list))
            messages_list = messages_list[0:500]
            print('made a list')
            
            # Iterate through messages

            
            for message in messages_list:
                if More_To_Find:
                    #input(message.ReceivedTime)
                    try:
                        # Ensure it's a MailItem
                        mail_item = message.Class == 43
                        Subject_filter = subFilt in message.Subject
                        subj = message.Subject
                        Rec_Time = datetime.fromisoformat(str(message.ReceivedTime)).date()
                        Date_Filter = Rec_Time > Start_Time_Range

                        if mail_item*Subject_filter*Date_Filter:  # 43 = olMailItem
                            #print("-" * 50)
                            #print("Subject:", subj)
                            #print("Received:", str(Rec_Time))
                            #p=rint(type(Rec_Time))
                            #print((str(Rec_Time)) + "    "  + str(Start_Time_Range))
                            

                            for attachment in message.Attachments:
                                #print (attachment.FileName)
                                AtachFileName = attachment.FileName
                                AtachFileName = AtachFileName.upper()
                                dotloc = AtachFileName.find(".")
                                if dotloc != -1:
                                    AtachFileName = AtachFileName[:dotloc]
                                if  AtachFileName in req_list:
                                    print (AtachFileName)
                                    attachment.SaveAsFile(os.path.join(output_path, attachment.FileName))
                                    Found = Found + 1
                            #exit()
                            #print () 

                            
                    except Exception as e:
                        print("Error reading message:", e)
                        print("email: ", subj)
                    
                    if list_lenght == Found:
                        More_To_Find = False

    print("found "+str(Found)+"/"+str(list_lenght))



        #for attachment in message.Attachments:
            #attachment.SaveAsFile(os.path.join(output_path, attachment.FileName))

    # save matching attachements to file 
    # print file


    