# -*- coding: utf-8 -*-
#!/bin/env/python
#!/bin/bash
'''
try:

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
    import meson
except:
    os.system("start cmd /k pip install scipy")

'''

import os
import subprocess
import urllib.request

# URL for Python installer
url = "https://www.python.org/ftp/python/3.10.4/python-3.10.4-amd64.exe"
installer_path = "python_installer.exe"

# Download Python installer
urllib.request.urlretrieve(url, installer_path)

# Run the installer silently (no admin prompt)
subprocess.run([installer_path, "/quiet", "InstallAllUsers=1", "PrependPath=1", "TargetDir=C:\\Python3"])

# Optionally, clean up by removing the installer file
os.remove(installer_path)

print("Python installation initiated.")