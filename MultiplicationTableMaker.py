#Multiplication Table Maker

import openpyxl, sys
from openpyxl.styles import Font

#Check if we have more than 1 arguments
if len(sys.argv) <= 1:
    raise Exception("Too few arguments")

#Get a new excel document
wb = openpyxl.Workbook()

sheet = wb.active

sheet.title = 'Multiplication Table'

#Save font for later
boldFont = Font(bold = True)

#Save the maximum number to multiply
max_num = int(sys.argv[1]) + 1

for ro in range(1,max_num):
    for col in range(1,max_num):
        if ro == 1:
            #For the first row put the labels of each column
            sheet.cell(row = ro, column = col + 1).value = col
            sheet.cell(row = ro, column = col + 1).font = boldFont
            #Put the label for the row
            sheet.cell(row = ro + 1, column = 1).value = ro
            sheet.cell(row = ro + 1, column = 1).font = boldFont
            #Calculate the multiplication and put it on the next row
            sheet.cell(row = ro + 1, column = col + 1).value = ro * col
        else:
            #Put the label for the row
            sheet.cell(row = ro + 1, column = 1).value = ro
            sheet.cell(row = ro + 1, column = 1).font = boldFont
            #Calculate the multiplication and put it on the next row
            sheet.cell(row = ro + 1, column = col + 1).value = ro * col

wb.save('Multiplication of ' + sys.argv[1] + '.xlsx')
