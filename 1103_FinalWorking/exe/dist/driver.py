# -*- coding: utf-8 -*-
#!/bin/env/python
#!/bin/bash



import sys 
import time
import openpyxl 
from tkinter import *
from tkinter import ttk
import pynput
from pynput.keyboard import Key,Controller
from tkinter import messagebox  
import os
import sys
import time
import numpy as np
import string as str
from tkinter import scrolledtext 
import getpass
import tkinter 
import keyboard as keyboard1
import bar
import xlsxwriter
from tkcalendar import Calendar,DateEntry
import tkinter as tk
from tkinter.messagebox import *
import shutil
import xlwings as xw
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from PIL import Image, ImageTk
import pandas as pd
import fitz
import win32com.client as win32
import subprocess

    


#Keyborad instance for input trigger
keyboard = Controller()
#Tkniter object
Window_obj = Tk()
#****************** Global Variables here **********************
customer_name_string = ''
Project_value_string=''
customer_name_list=list()
ProjectValue_list=[]
fullname=''
Date_Picked=''
Transaction_Value=''
Transaction_method_variable=''
transaction_type_variable=''
date=''

#whole data to append in this tuple
my_global_list=[]
Transaction_entry_data=[]
#Data Fixed and Required
# Data requirement
Transaction_RecievedSPent_Selection_list=["Recieved","Spent"]
Upi_Cash_List=['Cash',"UPI"]
Transaction_RecievedSPent_Selection=tkinter.StringVar(Window_obj)
Upi_Cash_selection=tkinter.StringVar(Window_obj)


# functions defined to be used down
def Close_all():
    Window_obj.destroy()
    #Window_obj.mainloop()
    os.system("exit")
    
def Refresh():
    Window_obj.destroy()
    os.system("exit")
    current_directory = os.getcwd()
    # Run a new command prompt in the current working directory and execute Mahesh.py
    subprocess.Popen(["cmd", "/K", f"cd {current_directory} && python driver.py"])
       
def Generate_Report():

    app = xw.App(visible=False)
    try:
        # Open the Excel workbook
        wb = app.books.open(fullname + '.xlsx')
        
        # Convert the Excel file to PDF
        wb.to_pdf(fullname + '.pdf')
        #print(f"Excel file converted to PDF and saved as: {fullname + '.pdf'}")
       
        # taking excel wb to pandas df 
        
        workbook = xw.Book(fullname + '.xlsx')
        sheet1 = workbook.sheets['CustomerData'].used_range.value
        df = pd.DataFrame(sheet1)
        df = df.fillna('')
        #print(df)
        tree = ttk.Treeview(frame1, columns=list(df.columns), show="headings")
        
        # Define a style for the Treeview
        style = ttk.Style()
        style.configure("Treeview", background="white", foreground="black", fieldbackground="white")
        style.configure("Treeview.Heading", font=("Arial", 10, "bold"), background="lightgray")

        # Enable gridlines for Treeview
        style.configure("Treeview", rowheight=25)
        style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        
        
        for col in df.columns:
            tree.heading(col, text=col)
        for index, row in df.iterrows():
            tree.insert("", "end", values=list(row))
        # Create a vertical scrollbar for the Treeview
        vsb = ttk.Scrollbar(frame1, orient="vertical", command=tree.yview)
        vsb.pack(side="right", fill="y")
        vsb.place(x=1050,y=140,width=10,height=795)
        
        # Create a horizontal scrollbar for the Treeview
        hsb = ttk.Scrollbar(frame1, orient="horizontal", command=tree.xview)
        hsb.pack(side="bottom", fill="x")
        hsb.place(x=1070,y=140,width=750,height=10)
        
        #tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.pack(fill="both", expand=True)
        tree.place(x=1070,y=160,height=780,width=750)
        
    finally:
        # Ensure the app is closed
        wb.close()
        app.quit()
        
   

def Generate_stats():
    #wb = openpyxl.load_workbook(fullname +'.xlsx',data_only=True)
    #sheet = wb.active
    
    # Open the Excel workbook and close again just to update formulae
    app = xw.App(visible=False)
    global wb
    #wb = app.books.open(fullname +'.xlsx')
    try:
        #print("In try")
        # Open the workbook
        wb = app.books.open(fullname +'.xlsx')
        # Get the value of cell D4, E4, and F4 from the 'CustomerData' sheet
        spent_value = wb.sheets['CustomerData'].range('D4').value
        pending_amt = wb.sheets['CustomerData'].range('F4').value
        Recieved1_value1_ = wb.sheets['CustomerData'].range('E4').value
        # Print the values (optional, for demonstration)
        #print(f"Spent Value: {spent_value}")
        #print(f"Pending Amount: {pending_amt}")
        #print(f"Received Value: {Recieved1_value1_}")
        #print("exiting try")
    finally:
        #print("In finally")
        if wb:
            wb.close()  # Close the workbook
            #print("wb closed in finally")
        if app:
            app.quit()  # Quit the Excel application  
            #print("app closed in finally")

    
    #Budget Value
    Budget_Value = my_global_list[1]
    Label(Window_obj, text =Budget_Value,width=18,height=1).place(x=30, y=510)
    

    #Recieved Amount
    Label(Window_obj, text =Recieved1_value1_,width=16,height=1,bg='lightgreen').place(x=300, y=510)

    
    #Pending Amount
    Label(Window_obj, text =pending_amt,width=16,height=1,bg='lightcoral').place(x=550, y=510)
    
    #Total Spent
    Label(Window_obj, text =spent_value,width=16,height=1,bg='#FFCC99').place(x=780, y=510)
    
    
    #data plots
    
    #plot1 : Recieved VS Spend
    sizes=[spent_value,Recieved1_value1_]
    labels=['Spent','Recieved']
    label_colors = ['#FFCC99', 'lightgreen']
    fig, ax = plt.subplots(figsize=(4,3)) 
    # Create the pie chart
    ax.pie(sizes, labels=labels, autopct='%1.1f%%', startangle=90,colors=label_colors)
    ax.axis('equal')  # Equal aspect ratio ensures that pie chart is a circle.
    # Create a canvas to display the pie chart on Tkinter UI
    canvas = FigureCanvasTkAgg(fig, master=frame1)  # frame is the parent widget
    canvas.draw()  # Render the pie chart
    canvas.get_tk_widget().place(x=30,y=650)  # Place the pie chart on the Tkinter window
    
    
    #Plot2 : Recieved Vs Pending
    sizes_1=[pending_amt,Recieved1_value1_]
    labels_1=['Pending','Recieved']
    lab_color = ['lightcoral','lightgreen']
    fig, ax = plt.subplots(figsize=(4,3)) 
    # Create the pie chart
    ax.pie(sizes_1, labels=labels_1, autopct='%1.1f%%', startangle=90,colors=lab_color)
    ax.axis('equal')  # Equal aspect ratio ensures that pie chart is a circle.
    # Create a canvas to display the pie chart on Tkinter UI
    canvas = FigureCanvasTkAgg(fig, master=frame1)  # frame is the parent widget
    canvas.draw()  # Render the pie chart
    canvas.get_tk_widget().place(x=510,y=650)  # Place the pie chart on the Tkinter window
    
    
    
    
def xls_operation():
    wb = openpyxl.load_workbook(fullname +'.xlsx')
    ws = wb.active
    excl_cname = ws.cell(row = 1, column = 2) 
    excl_cname.value =fullname
    excl_cname1 = ws.cell(row =2, column = 2)
    excl_cname1.value =Project_value_string
    No_of_rows_in_sheet = int(ws.max_row)
    No_of_cols_in_sheet = int(ws.max_column)
    #print("Transaction list in XLSoperation",Transaction_entry_data)
    
    # Function to find the first blank cell in a column (e.g., column A)
    def find_first_blank_cell(column):
        for row in range(1, ws.max_row + 1):  # Iterate over all rows in the column
            cell = ws[f'{column}{row}']
            if cell.value is None:  # Check if the cell is blank
                return cell  # Return the first blank cell
        return None  
    
    # Find the first blank cell in column A
    blank_cell = find_first_blank_cell('A')
    if blank_cell:
        #print(f"First blank cell is: {blank_cell.coordinate}")
        pass
    else:
        pass
        #print("No blank cells found.")
        
     
    #blankCell_list = list(blank_cell.coordinate)
    #print(blankCell_list)    
    numbers = ''.join([char for char in blank_cell.coordinate if char.isdigit()])
    #print("BlankCellis :",numbers)
    if Transaction_entry_data[1] == Transaction_RecievedSPent_Selection_list[1]:
       #[datetime.date(2025, 3, 18), 'Spent', 'UPI', 1000.0]
       #Transaction_entry_data.insert(3,'')
       pass
    else :
        Transaction_entry_data[1] == Transaction_RecievedSPent_Selection_list[0]
        Transaction_entry_data.insert(3,'')
        #Transaction_entry_data.insert(4,'')
        
        
    row =int(numbers)
    for col_idx, value in enumerate(Transaction_entry_data, start=1):  # start=1 because Excel columns start at 1 (A, B, C, etc.)
        ws.cell(row=row, column=col_idx, value=value)
        

    wb.save(fullname +'.xlsx')
    wb.close()
    wb.close()
    
    
def myDateUpdater(e):  # triggered on select event
    global Date_Picked
    label_text_xx = StringVar()
    lxx = Label(Window_obj,text=cal.get_date() ,height=1,width=18) 
    lxx.place(x=30, y=300)
    Date_Picked=cal.get_date()
    Transaction_entry_data.append(Date_Picked)
    #print("Transasction entry data in MydateUpdater fun()",Transaction_entry_data)

def transaction_method(event):
    global Transaction_method_variable
    Transaction_method_variable = box2.get()
    #print("Transaction Method selected is ",Transaction_method_variable)
    Transaction_entry_data.append(Transaction_method_variable)
    #print("list in transaction_method()",Transaction_entry_data)
 
def Transasction_type(event):
    global transaction_type_variable
    transaction_type_variable=box3.get()
    #print("Transaction type selected is ",transaction_type_variable)
    Transaction_entry_data.append(transaction_type_variable)
    #print("Transaction typefunction() ",Transaction_entry_data)
    
# All Transaction entries Managed in this function
def SubmitTransaction():
    global Transaction_Value
    global Write_to_excel_value_list
    #global Transaction_method
    #global Transaction_type
    
    #Transaction_Value
    Transaction_Value = e33.get()
    if Transaction_Value=='' or Transaction_Value==0 or len(Transaction_Value)==0:
        Transaction_Value=0
        pass 
    else:
         Transaction_Value = int(Transaction_Value)
        
    
    Transaction_entry_data.append(Transaction_Value)
    #print("Transaction list in Submit_transaction",Transaction_entry_data)
    
    #perform excel operation
    xls_operation()

def PopUPFunct(message):
    print(askokcancel("Customer Already Present", "Duplicate Customer Name , Please rerun the code"))


def create_xls():
    workbookname=fullname
    src=os.getcwd()
    src1 = os.path.join(src , "Sample.xlsx")
    dst = fullname + ".xlsx"
    shutil.copyfile(src1, dst)    
    
    
def Customer_name_fun():
    global customer_name_string
    customer_name_string = e1.get()
    customer_name_list.append(customer_name_string)
    my_global_list.append(customer_name_string)

def Project_budget_value(Value_):
    global Project_value_string
    Project_value_string=e2.get()
    if Value_==1:
       file1= open(customer_name_string+'.txt', "r+")
       read1_var = file1.read()
       Project_value_string=read1_var
       file1.close()
       Label(Window_obj, text =Project_value_string,width=18,height=1).place(x=220, y=180)
       my_global_list.append(Project_value_string) 
     
    if Value_==0:
        file2= open(customer_name_string+'.txt', "w+")
        read2_var = file2.write(Project_value_string)
        file2.close()
        my_global_list.append(Project_value_string)
    
        
       
def store_all():
    global fullname
    global loop_value
    Customer_name_fun()
    customer_name_list.append(fullname)
    
    #print("customer name in store all function :",my_global_list)  
    #print("Inside Store all",Write_to_excel_value_list)
    csname = customer_name_string.split(' ')
    for i in range(len(csname)):
        fullname = fullname + csname[i]
    #Write_to_excel_value_list.append(fullname)   # Writing list to be written in xls
    #AllDataDictionary[fullname] = Project_value_string 
    #popup code
    if os.path.exists(fullname+'.xlsx'):
        #open xls in write Mode
        #print('Customer already present')
        loop_value = 1
        Project_budget_value(loop_value)
        #xls_operation()
    
    else :
        #print('Customer is new and creating xls')
        loop_value=0
        Project_budget_value(loop_value)
        create_xls()   


    
    


#***************************** MAIN Driver ********************************************
if __name__ == "__main__": 
    #Heading and Title
    Window_obj.title('STHAPATYAVED FINANCE MANAGEMENT TOOL')
    frame1 = Frame(Window_obj, highlightbackground="green", highlightcolor="black", highlightthickness=8, width=1920, height=1030, bd=2 )
    lbl=Label(Window_obj, text="Customer Management Tool", fg='black', font=("Helvetica",30,'bold'))
    lbl.place(x=700, y=20)
    #lbl.pack()
    Window_obj.geometry("1900x1030")
    Window_obj.resizable(15,15)
    

    
    #Background Image 
    #bg = PhotoImage(file = "LOGO.png")
    #label0 = Label(Window_obj, image = bg)
    #label0.place(x =22, y =80)
    
    '''  All Buttons code ''' 
    #1.Customer Name
    label_text = StringVar()
    Label(Window_obj, text = "Customer Name : ",width=15,height=1).place(x=30, y=130) 
    
    
    entry_text = StringVar()
    e1=Entry(Window_obj,textvariable=entry_text,text="Name")
    e1.place(x=220, y=130) 
    #e1.pack()
    
    #1.2 Project Value 
    label_text21 = StringVar()
    Label(Window_obj, text = "Project Cost: ",width=15,height=1).place(x=30, y=180)
    
    entry_text_1 = StringVar()
    e2=Entry(Window_obj,textvariable=entry_text_1)
    e2.place(x=220, y=180) 

    #save button 
    #Submit_button= Button(Window_obj, text="Save", command=store_all).place(x=470, y=140) 
    Submit_button = Button(Window_obj,text = "SAVE",height =1,activebackground="blue",activeforeground="white",anchor="center",bd=3,
                     width =5,command=store_all , bg="lightgray",cursor="hand2" ,disabledforeground="gray",fg="black",highlightbackground="black",
                     highlightcolor="green",justify="center",highlightthickness=2)
    Submit_button.place(x=470, y=140)
    
    #3. Transaction entry
    label_text1 = StringVar()
    l3 = Label(Window_obj, text = "Add Transaction Entry",fg='black', font=("Helvetica",20,'bold')) 
    l3.place(x=30, y=230)
    
    #3.1 Date 
    # calendar Text : 
    label_text31 = StringVar()
    l31 = Label(Window_obj, text = "Select Date(MM/DD/YY)",height=1) 
    l31.place(x=30, y=300)
    
    #3.2 calendar code
    cal = DateEntry(Window_obj,width=18,bg="darkblue",fg="white",year=2025,height=50,)
    #cal.grid()
    cal.place(x=30, y=345)
    cal.bind('<<DateEntrySelected>>', myDateUpdater)
    
    
    #3.3  Transasction Value
    label_text33 = StringVar()
    l33 = Label(Window_obj, text = "Transaction Value",width=16) 
    l33.place(x=300, y=300)
    
    entry_text33 = StringVar()  
    e33 = Entry(Window_obj,textvariable=entry_text33,width=18)
    e33.place(x=300, y=345)
   
    # 3.4 Transaction/ Recieved or Spent 
    TransactionMethod34=Label(Window_obj,text="Transaction Method",width=16)
    TransactionMethod34.place(x=550, y=300)
    box2 = ttk.Combobox(Window_obj,values=Transaction_RecievedSPent_Selection_list,width=16,textvariable=Transaction_RecievedSPent_Selection)
    box2.place(x=550, y=345)
    box2.current()
    box2.bind("<<ComboboxSelected>>",transaction_method)
    
    
    #3.5 Transaction is via cash or UPI 
    upi_CASH35=Label(Window_obj,text="Transaction Type",width=16)
    upi_CASH35.place(x=780, y=300)
    box3 = ttk.Combobox(Window_obj,values=Upi_Cash_List,width=16,textvariable=Upi_Cash_selection)
    box3.place(x=780, y=345)
    box3.current()    
    box3.bind("<<ComboboxSelected>>",Transasction_type)
    
    #3.6 Submit 1 
    #submit1 = entry3_text.get()
    submit1 = Button(Window_obj,text = "SUBMIT",height =1,activebackground="blue",activeforeground="white",anchor="center",bd=3,
                     width =17,command=SubmitTransaction , bg="lightgray",cursor="hand2" ,disabledforeground="gray",fg="black",highlightbackground="black",
                     highlightcolor="green",justify="center",highlightthickness=2)
    submit1.place(x=400, y=400)
    
    
    #4 Stats details
    #4.1.Totoal Amount
    label_text41 = StringVar()
    Label(Window_obj, text = "Total Amount",width=18,height=1).place(x=30, y=470) 
    
    
    entry_text41 = StringVar()
    e41=Entry(Window_obj,textvariable=entry_text41,text="Total Amount")
    e41.place(x=30, y=510) 
    
    #4.2.Recieved Amount
    label_text42 = StringVar()
    Label(Window_obj, text = "Recieved",width=16,height=1,bg="lightgreen").place(x=300, y=470) 
    
    
    entry_text42 = StringVar()
    e42=Entry(Window_obj,textvariable=entry_text42,text="Recieved",width=18,bg="lightgreen")
    e42.place(x=300, y=510) 
    
    #4.3 Pending Amount
    label_text43 = StringVar()
    Label(Window_obj, text = "Pending",width=16,height=1,bg="lightcoral").place(x=550, y=470) 
    
    
    entry_text43 = StringVar()
    e43=Entry(Window_obj,textvariable=entry_text43,text="Pending",width=18,bg="lightcoral")
    e43.place(x=550, y=510)
    
    #4.4 Total Spend Amount
    label_text44 = StringVar()
    Label(Window_obj, text = "Total Spent",width=16,height=1,bg='#FFCC99').place(x=780, y=470) 
    
    
    entry_text44 = StringVar()
    e43=Entry(Window_obj,textvariable=entry_text44,text="TotalSpent",width=18,bg='#FFCC99')
    e43.place(x=780, y=510)     
    
    #4.5 Submit 2 
    #submit1 = entry3_text.get()
    submit1 = Button(Window_obj,text = "GENERATE",height =1,activebackground="blue",activeforeground="white",anchor="center",bd=3,
                     width =17,command=Generate_stats , bg="lightgray",cursor="hand2" ,disabledforeground="gray",fg="black",highlightbackground="black",
                     highlightcolor="green",justify="center",highlightthickness=2)
    submit1.place(x=400, y=560)
    

    #5.1 Submit 3
    #submit1 = entry3_text.get()
    submit3 = Button(Window_obj,text = "SHOW REPORT",height =1,activebackground="blue",activeforeground="white",anchor="center",bd=3,
                     width =17,command=Generate_Report , bg="lightgray",cursor="hand2" ,disabledforeground="gray",fg="black",highlightbackground="black",
                     highlightcolor="green",justify="center",highlightthickness=2)
    submit3.place(x=810, y=130)
   
    #5.2 Submit 4
    #submit1 = entry3_text.get()
    submit4 = Button(Window_obj,text = "REFRESH",height =1,activebackground="blue",activeforeground="white",anchor="center",bd=3,
                     width =10,command=Refresh , bg="lightgray",cursor="hand2" ,disabledforeground="gray",fg="black",highlightbackground="black",
                     highlightcolor="green",justify="center",highlightthickness=2)
    submit4.place(x=30, y=50)
   
    #5.3 Submit 5
    #submit1 = entry3_text.get()
    submit5 = Button(Window_obj,text = "CLOSE ALL",height =1,activebackground="blue",activeforeground="white",anchor="center",bd=3,
                     width =10,command=Close_all , bg="lightgray",cursor="hand2" ,disabledforeground="gray",fg="black",highlightbackground="black",
                     highlightcolor="green",justify="center",highlightthickness=2)
    submit5.place(x=300, y=50)
   
    
    frame1.pack()
    frame1.pack_propagate(False) 
    # This object loop needs to call to show UI
    Window_obj.mainloop()
    