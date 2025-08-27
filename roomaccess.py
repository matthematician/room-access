import pandas as pd
import re
import time
import tkinter as tk
from tkinter import filedialog

root = tk.Tk()
root.withdraw()

print("Please select the Excel file that matches CRNs to rooms...")
crn_path = filedialog.askopenfilename()

print("Please select the Excel file that matches students to CRNs...")
argos_path = filedialog.askopenfilename()

#rooms = pd.ExcelFile("crn-comp-xlsx.xlsx")
rooms = pd.ExcelFile(crn_path)
data = rooms.parse(rooms.sheet_names[0])
roomdict = data.to_dict()

#students = pd.ExcelFile("argos-comp-xlsx.xlsx")
students = pd.ExcelFile(argos_path)
sdata = students.parse(students.sheet_names[0])
studentdict = sdata.to_dict()

crnRooms = {}
for i in roomdict['CRN #'].keys():
    rms = re.findall(r'[0-9]{3}', roomdict['Classroom/Lab #'][i])
    crnRooms[roomdict['CRN #'][i]] = {'rooms': rms, 'access': roomdict['24/7 Access or Building Hours'][i]}

#print(crnRooms)

studentRooms = {}
for i in studentdict['ID_CSV'].keys():
    theirAllDay = []
    if studentdict['ID_CSV'][i] in studentRooms.keys():
        theirRooms = studentRooms[ studentdict['ID_CSV'][i] ]['rooms'] + list( set(crnRooms[studentdict['CRN'][i]]['rooms']) - set(studentRooms[ studentdict['ID_CSV'][i]]['rooms']) )
        if re.search(r"24",crnRooms[studentdict['CRN'][i]]['access']):
            theirAllDay = studentRooms[ studentdict['ID_CSV'][i] ]['allday'] + list( set(crnRooms[studentdict['CRN'][i]]['rooms']) - set(studentRooms[ studentdict['ID_CSV'][i]]['allday']) )
    else:
        theirRooms = crnRooms[studentdict['CRN'][i]]['rooms']
        if re.search(r"24",crnRooms[studentdict['CRN'][i]]['access']):
            theirAllDay = crnRooms[studentdict['CRN'][i]]['rooms']
    
    
    studentRooms[ studentdict['ID_CSV'][i] ] = { 'fname': studentdict['FIRST_NAME'][i], 'lname': studentdict['LAST_NAME'][i], 'rooms': theirRooms, 'allday': theirAllDay }
    
#print(studentCrns)

outputdict = []
for bid in studentRooms.keys():
    for rm in studentRooms[bid]['rooms']:
        outputdict.append({
                'LAST NAME': studentRooms[bid]['lname'],
                'FIRST NAME': studentRooms[bid]['fname'],
                'BANNER': f'{bid:08}',
                'ROOM': 'DMF'+rm,
                'ACCESS': '24/7 Access' if rm in studentRooms[bid]['allday'] else 'Building Hours',
                'ACTIVATION': '',
                'EXPIRATION': ''
        })

df = pd.DataFrame(data=outputdict)
df.to_excel("output-"+str(round(time.time(),0))+".xlsx", index=False)

