#!/usr/bin/env python
# coding: utf-8
import os
import numpy as np
import pandas as pd
import openpyxl
import glob
import tkinter as tk
import tkinter.ttk as ttk
from tkinter import filedialog

tk.Tk().withdraw()

studyfolder = filedialog.askdirectory(title='Open a foler of _coverageAnalysisReport')

Cmax = 32

df1 = pd.DataFrame(index=[])
df2 = pd.DataFrame(index=[])

for i in range(Cmax):
    folder1 = '/IonCode_01' + str(i+1).zfill(2) +'/'
    fname = glob.glob(studyfolder + folder1 + '*.amplicon.cov.xls')
    if len(fname) == 0:
        continue
    
    wb1 = pd.read_table(fname[0])
    
    N = wb1.shape[0]

    wb1 = wb1.sort_values(by='region_id')
    
    rname = 'IonCode_01' + str(i+1).zfill(2)
    
    # averaging in each pool
    w1 = wb1['attributes'].str.extract(r'G*Pool=(.+)$', expand=False).values.astype(int) * -1 + 2
    w2 = wb1['attributes'].str.extract(r'G*Pool=(.+)$', expand=False).values.astype(int) -1
    tmp1 = np.average(wb1['total_reads'].values, weights=w1)
    tmp2 = np.average(wb1['total_reads'].values, weights=w2)
    tmp = np.zeros([N])
    tmp[np.argwhere(w1==1).tolist()] = tmp1
    tmp[np.argwhere(w2==1).tolist()] = tmp2
    
    # tmp = wb1['total_reads'].mean()
    
    df1[rname] = wb1['total_reads'].values
    df2[rname] = wb1['total_reads'].values / tmp

C = df2.shape[1]
aveseries = df2.mean(axis=1)

df2 = df2 / aveseries.values.reshape(-1,1)

df2.insert(0,'average_relative_length',aveseries.values)
df2.insert(0,'pool', wb1['attributes'].str.extract(r'G*Pool=(.+)$', expand=False).values)
df2.insert(0,'gene', wb1['attributes'].str.extract(r'^GENE_ID=(.+);Pool*', expand=False).values)
df2.insert(0,'contig_end', wb1['contig_end'].values)
df2.insert(0,'contig_srt', wb1['contig_srt'].values)
df2.insert(0,'contig_id', wb1['contig_id'].values)
df2.insert(0,'region_id', wb1['region_id'].values)
df2 = df2.set_index('region_id')

# Gene selection
gene = ''

genelist = ['ALL'] + np.unique(df2['gene'].values).tolist()

def run_select():
    global gene
    gene = combo.get()
    root.quit()
    root.destroy()
    
root = tk.Tk()
root.geometry("300x100")
root.title("Select a gene")

lbl1 = tk.Label(root, text="Gene", font=("Arial", "12", "bold"))
lbl1.pack(side=tk.TOP)

combo = ttk.Combobox(root, state='readonly')
combo["values"] = genelist # shows the list of genes
combo.current(0)
combo.pack(side=tk.TOP)

button = tk.Button(root,text='Run',width=10,command=run_select)
button.pack(side=tk.BOTTOM)

root.mainloop()

if gene == 'ALL':
    df3 = df2.iloc[0:0]
    
    for i in range(len(genelist)-1):
        df3 = pd.concat([df3, df2[df2['gene'] == genelist[i+1]].sort_values(['contig_id', 'contig_srt'])])
else:
    df3 = df2[df2['gene'] == gene].sort_values(['contig_id', 'contig_srt'])
    #df3 = df3.sort_values('contig_id')
    
N = df3.shape[0]

# Save the result
xlsxname = studyfolder + '/result.xlsx'
df3.to_excel(xlsxname)

wb = openpyxl.load_workbook(filename=xlsxname)
ws = wb['Sheet1']
ws.title = gene

for col in range(C):
    for row in range(N):
        val = ws.cell(row=row+2,column=col+8).value
        
        if val is None:
            val = 0
            
        if (val > 0.3) & (val < 0.7):
            ws.cell(row=row+2,column=col+8).fill = openpyxl.styles.PatternFill(patternType='solid',fgColor='ee7800', bgColor='ee7800')

        if val > 1.3:
            ws.cell(row=row+2,column=col+8).fill = openpyxl.styles.PatternFill(patternType='solid',fgColor='ff0000', bgColor='ff0000')

for row in range(N):
    if ws.cell(row=row+2,column=7).value < 0.3:
        for i in range(ws.max_column):
            ws.cell(row=row+2,column=i+1).fill = openpyxl.styles.PatternFill(patternType='solid',fgColor='cccccc', bgColor='cccccc')
            ws.cell(row=row+2,column=i+1).font = openpyxl.styles.fonts.Font(color='999999')

sumname = glob.glob(studyfolder + '/*.bc_summary.xls')
wbsum = pd.read_table(sumname[0])

samID = wbsum['Sample Name'].values

ws.insert_rows(2)

cnt = 0
for i in range(Cmax):
    folder1 = '/IonCode_01' + str(i+1).zfill(2) +'/'
    fname = glob.glob(studyfolder + folder1 + '*.amplicon.cov.xls')
    if len(fname) == 0:
        continue

    ws.cell(row=2,column=cnt+8).value = samID[i]
    cnt = cnt + 1

ws.column_dimensions['A'].width = 16
ws.column_dimensions['C'].width = 12
ws.column_dimensions['D'].width = 12
ws.column_dimensions['G'].width = 20

if gene == 'ALL':
    for l in range(len(genelist)-1):
        df4 = df2[df2['gene'] == genelist[l+1]].sort_values(['contig_id', 'contig_srt'])
        
        N = df4.shape[0]
        
        xlsxname = studyfolder + '/result.xlsx'
        df4.to_excel(xlsxname)
        
        book = openpyxl.load_workbook(filename=xlsxname)
        sheet = book['Sheet1']
        
        ws = wb.create_sheet(index=l+1, title=genelist[l+1])
        #ws.title = genelist[l+1]
        
        for row in sheet:
            for cell in row:
                ws[cell.coordinate].value = cell.value
        
        for col in range(C):
            for row in range(N):
                val = ws.cell(row=row+2,column=col+8).value

                if val is None:
                    val = 0

                if (val > 0.3) & (val < 0.7):
                    ws.cell(row=row+2,column=col+8).fill = openpyxl.styles.PatternFill(patternType='solid',fgColor='ee7800', bgColor='ee7800')

                if val > 1.3:
                    ws.cell(row=row+2,column=col+8).fill = openpyxl.styles.PatternFill(patternType='solid',fgColor='ff0000', bgColor='ff0000')

        for row in range(N):
            if ws.cell(row=row+2,column=7).value < 0.3:
                for i in range(ws.max_column):
                    ws.cell(row=row+2,column=i+1).fill = openpyxl.styles.PatternFill(patternType='solid',fgColor='cccccc', bgColor='cccccc')
                    ws.cell(row=row+2,column=i+1).font = openpyxl.styles.fonts.Font(color='999999')

        sumname = glob.glob(studyfolder + '/*.bc_summary.xls')
        wbsum = pd.read_table(sumname[0])

        samID = wbsum['Sample Name'].values

        ws.insert_rows(2)

        cnt = 0
        for i in range(Cmax):
            folder1 = '/IonCode_01' + str(i+1).zfill(2) +'/'
            fname = glob.glob(studyfolder + folder1 + '*.amplicon.cov.xls')
            if len(fname) == 0:
                continue

            ws.cell(row=2,column=cnt+8).value = samID[i]
            cnt = cnt + 1

        ws.column_dimensions['A'].width = 16
        ws.column_dimensions['C'].width = 12
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['G'].width = 20

# Save the results with highlights
xlsxname2 = studyfolder + '/resultHighlighted_' + gene + '.xlsx'
wb.save(xlsxname2)
