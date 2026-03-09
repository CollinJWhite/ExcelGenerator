import os
import csv
import logging
import sys
from openpyxl import Workbook
import xml.etree.ElementTree as ET
import pandas as pd
logging.basicConfig(filename='myProgramLog.txt', filemode='w', level=logging.DEBUG, format=' %(asctime)s - %(levelname)s- %(message)s')

#gets a valid KML file from the user, quitting if they choose
def get_input_file():
    validFile = False
    validExtensions = ['.csv', '.txt', '.json']
    directory=''
    while(not validFile):
        directory = input(f'Please enter a file (.txt, .json or .csv) to scan for coordinates (press q to quit)\nNote a txt file must be in a table format with commas as separators: ')
        if(directory.lower().strip() == "q"):
            logging.debug('Quitting due to user input...')
            sys.exit()
        logging.debug(f'Validating path %s', directory)
        directoryStrLength = len(directory)
        if(os.path.isfile(directory)):
            if(os.path.splitext(directory)[1].lower() in validExtensions):
                validFile = True
            else:
                basename = os.path.basename(directory)
                logging.warning('User tried using this file: %s. Prompting Again.', basename)
                print(f'{basename} is not a valid file type. Try Again.')
        else:
            logging.warning('User gave an invalid file path: %s. Prompting Again.', directory)
            print('Invalid file path. Try Again.')
    return directory

def getDataFrame(directory, extension):
    if extension == '.csv':
        return pd.read_csv(directory)
    elif extension == '.txt':
        return pd.read_csv(directory)
    elif extension == '.xlsx':
        return pd.read_excel(directory)
    
def populateData(ws, df):
    fort = 'w'

#--------------------------------Start of main program----------------------------------
#take data from the file and use pandas to summarize

logging.info('Start of Program')

directory = get_input_file()
extension = os.path.splitext(directory)[1].lower()



#get data into a dataframe based on extension type
df = getDataFrame(directory, extension)
logging.info('Dataframe created successfully.')
logging.debug(f'Dataframe created: {df}')

TXTName = input('Please enter the name of the Excel workbook to be generated: ')

tree = ET.parse(directory)

#create workbook to store information
wb = Workbook()

ws = wb.active
ws.title = 'Data Table'

populateData(ws, df)