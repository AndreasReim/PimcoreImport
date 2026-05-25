# Conversion script for DAV Pimcore
# 2025/11 Andreas Reim

########################
#### package import ####
########################

# python -m pip install datetime
# python -m pip install python-dateutil
# python -m pip install openpyxl

import subprocess
from datetime import *
from dateutil import parser
from openpyxl import Workbook, load_workbook
import traceback
import os
import re
import glob
import pathlib

#################################
#### definition of constants ####
#################################

SAFE_EXEC = 1
SEPARATE_WORKBOOKS = 0
FILENAME_DATATYPES = "Lexikon.xlsx"

CONV = [
  {
    'DIR_IN': os.path.join('.', 'in', 'Kurse'),
    'DIR_OUT': os.path.join('.', 'out', 'Kurse'),
    'DIR_ARCHIVE': os.path.join('.', 'done', 'Kurse'),
    'WS_OUT': 'Kurse',
    'FILENAME_RULES': 'Konvertierungsregeln Kurse.xlsx'
  },
  {
    'DIR_IN': os.path.join('.', 'in', 'Touren'),
    'DIR_OUT': os.path.join('.', 'out', 'Touren'),
    'DIR_ARCHIVE': os.path.join('.', 'done', 'Touren'),
    'WS_OUT': 'Touren',
    'FILENAME_RULES': 'Konvertierungsregeln Touren.xlsx'
  },
  {
    'DIR_IN': os.path.join('.', 'in', 'Veranstaltungen'),
    'DIR_OUT': os.path.join('.', 'out', 'Veranstaltungen'),
    'DIR_ARCHIVE': os.path.join('.', 'done', 'Veranstaltungen'),
    'WS_OUT': 'Veranstaltungen',
    'FILENAME_RULES': 'Konvertierungsregeln Veranstaltungen.xlsx'
  }
]

#################################
#### definition of functions ####
#################################

def get_key(str_in_dates, str_in_title):
    
    if not isinstance(str_in_dates, str):
        str_in_dates = ''

    if not isinstance(str_in_title, str):
        str_in_title = ''

    datelines = str_in_dates.splitlines()
    dates = datelines[0].split('-')
    singleDate = parser.parse(dates[0], dayfirst=True)
    singleDate = singleDate.strftime('%Y-%m-%d')
    
    title = str_in_title.lower()
    title = title.replace(' ', '-')
    title = title.replace('/', '-')
    title = title.replace('\\', '-')
    
    str_out = f"{singleDate}_{title}"
        
    #print(str_out)
    return str_out

def get_date_str(date_in):
    
    if not isinstance(date_in, date):
        str_out = ''
    else:
        str_out = date_in.strftime('%Y-%m-%d')

    #print(str_out)
    return str_out

def get_dates_str(str_in):
    
    if not isinstance(str_in, str):
        str_in = ''

    datelines = str_in.splitlines()

    for i in range(len(datelines)):
        start_end = datelines[i].split('-')
        
        if len(start_end) > 2 or len(start_end) < 1:
            raise Exception("Termin falsch angegeben: {datelines[i]}")
        elif len(start_end) == 1:
            # only start given
            start = start_end[0]
            end = None
        elif len(start_end) == 2:
            # both start and end given
            start = start_end[0]
            if re.search(r"\.", start_end[1]):
                # end given with a date
                end = start_end[1]
            else:
                # end given without a date => repeat date
                startdate = start.split(' ')
                end = f"{startdate[0]} {start_end[1]}"
        
        # parse start to date object and format back to string
        start = parser.parse(start, dayfirst=True)
        if start.strftime('%H:%M') == '00:00':
            start = start.strftime('%Y-%m-%d')
        else:
            start = start.strftime('%Y-%m-%d %H:%M:00')
            
        # parse start to date object and format back to string
        if end is not None:
            end = parser.parse(end, dayfirst=True)
            if end.strftime('%H:%M') == '00:00':
                end = end.strftime('%Y-%m-%d')
            else:
                end = end.strftime('%Y-%m-%d %H:%M:00')
        
        if end is not None:
            datelines[i] = f"{start} bis {end}"
        else:
            datelines[i] = start
        
    str_out = "[dates]" + ';'.join(datelines)
        
    #print(str_out)
    return str_out

def get_html(str_in):
    
    if not isinstance(str_in, str):
        str_in = ''

    str_in = re.sub(r'[\n]{2,}','\n', str_in)
    paragraphs = str_in.splitlines()
    str_out = "\n".join(map(lambda p: f"<p>{p}</p>", paragraphs))
    
    #print(str_out)
    return str_out

def get_objects(str_in, dicts, dictName):
    
    if not isinstance(str_in, str):
        str_in = ''

    if re.search(';', str_in):
        keys = str_in.strip(';').split(';')
    else:
        keys = str_in.splitlines()
    
    keys = [key.strip(' ') for key in keys]
    objects = [dicts[dictName][key] for key in keys]
    str_out = ",".join(objects)
    
    #print(str_out)
    return str_out

########################
#### initialization ####
########################

GUI_MODE = os.environ.get('PIMCORE_GUI', '').lower() in ('1', 'true', 'yes')

# clear screen (nur bei Konsolenstart, nicht aus der GUI)
if not GUI_MODE:
    os.system('cls' if os.name == 'nt' else 'clear')

# current timestamp
str_now = datetime.now().strftime('%Y%m%d-%H%M%S')

###########################
#### read dictionaries ####
###########################

# load dictionaries workbook
wb_cnv = load_workbook(FILENAME_DATATYPES, data_only=True)

# get worksheets
worksheets = wb_cnv.worksheets
#print(worksheets)

# loop over worksheets containing dictionaries
dicts = {}
for ws_dataType in worksheets:
    dataTypeName = ws_dataType.title
    #print(dataTypeName)
    dicts[dataTypeName] = {}
    for currentCell in ws_dataType['A']:
        #print(currentCell.row)
        dicts[dataTypeName][currentCell.value] = ws_dataType.cell(row=currentCell.row, column=2).value

# add 'None' and empty key to dictionaries
for dictName in dicts:
    dicts[dictName][None] = ''
    dicts[dictName][''] = ''
    
#print(dicts)

####################
#### conversion ####
####################

# loop over all conversion rule sets
for DCONV in CONV:
    
    # create directories
    if not os.path.exists(DCONV['DIR_IN']):
        os.makedirs(DCONV['DIR_IN'])
    if not os.path.exists(DCONV['DIR_OUT']):
        os.makedirs(DCONV['DIR_OUT'])
    if not os.path.exists(DCONV['DIR_ARCHIVE']):
        os.makedirs(DCONV['DIR_ARCHIVE'])

    # load conversion rules workbook 
    wb_cnv = load_workbook(DCONV['FILENAME_RULES'], data_only=True)

    # get conversion rules worksheet
    ws_cnv = wb_cnv.active

    # read conversion rules column heads, store in list
    # read corresponding conversion codes, store in dictionary
    columnHeads = []
    conversionCodes = {}
    for currentCell in ws_cnv[1]:
        columnHead = currentCell.value
        conversionCode = ws_cnv.cell(row=2, column=currentCell.column).value
        columnHeads.append(columnHead)
        conversionCodes[currentCell.value] = conversionCode
    #print(columnHeads)
    #print(conversionCodes)
        
    # get all input files in input folder
    fileNames_in = []
    for fileName_in in glob.glob(os.path.join(DCONV['DIR_IN'], '*.xlsx')):
        fileNames_in.append(os.path.basename(fileName_in))
    #print(fileNames)

    # loop over input files
    for fileName_in in fileNames_in:
        # error memory
        error_occurred = 0
        
        # define full input filename
        fullFileName_in = os.path.join(DCONV['DIR_IN'], fileName_in)
        
        # load input workbook
        wb_in = load_workbook(fullFileName_in, data_only=True)

        # get active input worksheet
        ws_in = wb_in.active
        
        # initialize workbook
        wb_out = None
        
        # loop over rows of input worksheet
        for idx_row in range(2, ws_in.max_row+1):
            # debug info
            print(f"\n{'#'*93}\nVerarbeite {fileName_in}, Zeile {idx_row-1}\n{'#'*93}")
        
            if SEPARATE_WORKBOOKS:
                # generate new output workbook object
                wb_out = Workbook()

                # create output worksheet
                ws_out = wb_out.active
                ws_out.title = DCONV['WS_OUT']
                
                # define full output filename
                fullFileName_out = os.path.join(DCONV['DIR_OUT'], f"{str_now} --- {idx_row-1} --- {fileName_in}")
            elif wb_out is None:
                # generate new output workbook object
                wb_out = Workbook()

                # create output worksheet
                ws_out = wb_out.active
                ws_out.title = DCONV['WS_OUT']
                
                # define full output filename
                fullFileName_out = os.path.join(DCONV['DIR_OUT'], f"{str_now} {fileName_in}")
                
            # generate 'cells' dictionary from current worksheet row
            cells = {}
            for currentCell in ws_in[1]:
                columnHead = currentCell.value
                columnHead = columnHead.splitlines()
                columnHead = columnHead[0].strip()
                cells[columnHead] = ws_in.cell(row=idx_row, column=currentCell.column).value
            #print(cells)

            # iterate over column heads of conversion rules worksheet
            idx_col = 0
            for columnHead in columnHeads:
                result = None
                idx_col += 1
                ws_out.cell(row=1, column=idx_col).value = columnHead
                code = conversionCodes[columnHead]
                #print(code)
                if code is not None:
                    # try to execute code
                    # variable 'result' must be written in code
                    try:
                        if SAFE_EXEC:
                            # note: currentData.strftime('%Y-%m-%d 00:00:00') is not working
                            dict_locals = {}
                            dict_globals = {"__builtins__": {"__import__": lambda m, *args: print("importing", m)}, "cells": cells, "dicts": dicts, "print": print, "re": re, "map": map, "int": int, "get_key": get_key, "get_dates_str": get_dates_str, "get_date_str": get_date_str, "get_html": get_html, "get_objects": get_objects}
                            dict_globals["__builtins__"] = {} # comment line for debugging
                            exec(code, dict_globals, dict_locals)
                            result = dict_locals['result']
                        else:
                            exec(code)
                    except Exception as e:
                        print(f"\n{'='*100}")
                        print(f"\nFehler bei Ausführung der folgenden Codezeilen (Spalte '{columnHead}'):\n{'-'*100}\n{code}\n{'-'*100}")
                        #print(f"\nFehlerbeschreibung des Python-Interpreters:\n{e}")
                        print(f"\nFehlerbeschreibung des Python-Interpreters:\n{'-'*100}\n{traceback.format_exc()}{'-'*100}")
                        
                        error_occurred = 1
                
                if SEPARATE_WORKBOOKS:
                    ws_out.cell(row=2, column=idx_col).value = result
                else:
                    ws_out.cell(row=idx_row, column=idx_col).value = result
            
            # save output worksheet
            wb_out.save(fullFileName_out)
            
        # close input workbook
        wb_in.close()
        
        # move input workbook if no error occurred
        if not error_occurred:
            try:
                # move input workbook to archive folder
                os.rename(os.path.join(DCONV['DIR_IN'], fileName_in), os.path.join(DCONV['DIR_ARCHIVE'], f"{str_now} {fileName_in}"))
            except:
                pass
                
print(f"\nKonvertierung abgeschlossen.")
if not GUI_MODE:
    os.system('pause' if os.name == 'nt' else "/bin/bash -c 'read -s -n 1 -p \"Press any key to continue...\"'")
