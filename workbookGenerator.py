import os
import csv
import logging
import sys
from openpyxl import Workbook
from openpyxl.chart import LineChart, BarChart, ScatterChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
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
    elif extension == '.json':
        return pd.read_json(directory)
    
def populateData(ws, df):
    logging.info('Populating workbook with data...')
    for row in dataframe_to_rows(df, index=False, header=True):
        ws.append(row)

def summarizeData(ws, df, columnsToSummarize):
    logging.info(f'Summarizing data into worksheet {ws.title}')
    rowIndex = 1
    for header in columnsToSummarize:
        #populate header for sumamry
        ws.cell(row=rowIndex, column = 1, value = header)
        #calculate corresponding average
        ws.cell(row=rowIndex, column = 2, value = df[header].mean())
        rowIndex = rowIndex + 1

def createGraph(df, ws, xAxis, yAxis):
    logging.info('Creating graph...')
    #code to create graph using matplotlib or openpyxl
    xAxisData = df[xAxis]
    yAxisData = df[yAxis]

    graphType = input('What type of graph would you like to create? (line, bar, scatter): ').lower().strip()
    logging.info(f'User chose to create a {graphType} graph.')

    for xData, yData in zip(xAxisData, yAxisData):
        logging.debug(f'xData: {xData}, yData: {yData}')
        ws.append([xData, yData])

    data = Reference(ws, min_col=2, min_row=1, max_row=len(xAxisData)+1)
    cats = Reference(ws, min_col=1, min_row=1, max_row=len(xAxisData)+1)


    match graphType:
        case 'line':
            #code for line graph
            chart = LineChart()
        case 'bar':
            #code for bar graph
            chart = BarChart()
        case 'scatter':
            #code for scatter plot
            chart = ScatterChart()
        case _:
            logging.warning(f'User input for graph type was not recognized: {graphType}. Defaulting to line graph.')
            #code for line graph again
            chart = LineChart()

    #set title, add data and categories to graph
    chart.title = f'{xAxis} vs {yAxis}'
    chart.add_data(data, titles_from_data=False)
    chart.set_categories(cats)

    #add graph to worksheet
    ws.add_chart(chart, "E5")

#--------------------------------Start of main program----------------------------------
#take data from the file and use pandas to summarize

logging.info('Start of Program')

directory = get_input_file()
extension = os.path.splitext(directory)[1].lower()

#get data into a dataframe based on extension type
df = getDataFrame(directory, extension)
logging.info('Dataframe created successfully.')
logging.debug(f'Dataframe created: {df}')

XLSXName = input('Please enter the name of the Excel workbook to be generated: ')

#create workbook to store information
wb = Workbook()
logging.info('Workbook created')

#craete and populate data to table in first worksheet
ws = wb.active
ws.title = 'Data Table'
logging.info(f'Worksheet {ws.title} created and set to active.')
populateData(ws, df)

#print out column names to user so they know what they can summarize
print('The following columns are available to summarize:')
for col in df.columns:
    print(f'{col}, ')
print('')
#ask user which columns they want to summarize and put in a new worksheet
columnsToSummarize = input('Please enter the column names you want to summarize, separated by commas (type in -1 to opt out): ').split(',')
#remove whitespace from user input
for column in columnsToSummarize:
    column = column.strip()
if(columnsToSummarize[0] != '-1'):
    summaryWs = wb.create_sheet('Data Summary')
    logging.debug(f'Worksheet created: {summaryWs.title}')
    summaryData = df[columnsToSummarize]
    logging.debug(f'Subset of parent dataframe created from user input\nInput: {columnsToSummarize}\nSub dataframe: {summaryData}')
    summarizeData(summaryWs, summaryData, columnsToSummarize)
else:
    logging.info(f'Summary skipped due to user input {columnsToSummarize}')

toGraph = input('Would you like to graph any of the data? (y/n): ')
if toGraph.lower().strip() == 'y':
    logging.info('User chose to graph data.')
    xAxis = input('Please enter the column name to be used for the x-axis: ').strip()
    yAxis = input('Please enter the column name to be used for the y-axis: ').strip()
    graphWs = wb.create_sheet('Graph')
    logging.info(f'Worksheet created: {graphWs.title}, xAxis will be {xAxis} and yAxis will be {yAxis}')
    createGraph(df, graphWs, xAxis, yAxis)

logging.info(f'Saving workbook as {XLSXName}.xlsx')
wb.save(f'{XLSXName}.xlsx')