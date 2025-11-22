import pandas as pd
import numpy as np
from datetime import datetime
import difflib
import os
import sys
import warnings
warnings.filterwarnings('ignore', category=UserWarning)

def wait_for_enter():
    input()
    python = sys.executable
    os.execl(python,python,*sys.argv)
    
#concatenate admin resource allocation and PTO holiday allocation into one frame
name_list = ['Eric Kaplan', 'Ping Zhang', 'Xiaofei Yang','Jaded Huang','Mingfei Fan', 'Chang Liu', 'Agnes Wang', 'Becky Cao', 'Caroline Wang', 'Eddie Zhu', 'Joey Yao', 'Joey Zhou', 'Mia Wang', 'Shink Jin', 'Terry Peng', 'Zeo Li', 'Vincent Li', 'Jimena Massud','Jane Campbell','Kavita Sarawagi',\
'Florencia Demonte', 'Lynne Jiang', 'Samantha Ziolkowski', 'Rachel McCarthy', 'Geng Li', 'Katherine Zhang','Wesley Lin']
df_admin = pd.read_excel('Admin_Operations Resource Allocation.xlsx')
df_op = pd.read_excel('PTO_Holiday Resource Allocation.xlsx')

#transfer float into percentage format
df_admin['FTE Allocation'] = df_admin['FTE Allocation'].apply(lambda x: "%.0f%%" % (x * 100))
df_op['FTE Allocation'] = df_op['FTE Allocation'].apply(lambda x: "%.0f%%" % (x * 100))
df_admin['Phase'] = df_admin['Phase'].apply(lambda x:'N/A' if str(x) == 'nan' else x)
df_op['Phase'] = df_op['Phase'].apply(lambda x:'N/A' if str(x) == 'nan' else x)
df_col = df_admin.columns

df_common = pd.read_excel('Common Project Resource Allocation.xlsx')
df_common['Project Phase'] = 'N/A'
df_common2 = pd.DataFrame()

for i in range(len(df_common)):
    project_lead=df_common.loc[i,'Assigned To'].split(',')
    leader_list = df_common.loc[i,'FTE%'].split('\n') if type(df_common.loc[i,'FTE%'])!=float else [df_common.loc[i,'FTE%']]
    new_row = pd.DataFrame(df_common.loc[[i]].values, columns = df_common.columns)
    if type(df_common.loc[i,'FTE%'])==float:
        for j in range(len(project_lead)):
            new_row['Assigned To']=project_lead[j].strip(' ')
            new_row['FTE%'] = "%.0f%%" % (df_common.loc[i, 'FTE%'] * 100)
            df_common2 = pd.concat([df_common2, new_row], ignore_index = True) 
    else:
        for j in range(len(leader_list)):
            new_row['Assigned To'] = difflib.get_close_matches(leader_list[j].split('-')[0], name_list, 2, cutoff = 0.2)[0]
            new_row['FTE%'] = leader_list[j].split('-')[-1].strip(' ') if leader_list[j].split('-')[-1] != '' else '0%'
            df_common2 = pd.concat([df_common2, new_row], ignore_index = True) 

#process with the complex resource allocation board
df = pd.read_excel('Complex Project Resource Allocation.xlsx')
del df['Assigned To']

df.insert(loc = 5, column = 'Project_phase', value = df['Project'])
df['Start Date'] = pd.to_datetime(df['Start Date']).dt.date
df['End Date'] = pd.to_datetime(df['End Date']).dt.date

df2 = pd.DataFrame()
for i in range(len(df)-1):
    if df.loc[i+1]['Sheet Name'] != df.loc[i]['Sheet Name'] and df.loc[i+1]['Type'] != 'Complex Project / CR':
        print(f'please check if project %s should be closed! enter to restart' % df.loc[i+1]['Sheet Name'].split('-')[-1])
        wait_for_enter()
del df['Sheet Name']
for i in range(len(df)):
    if df.loc[i]['Type'] == 'Complex Project / CR':
        project_name = df.loc[i]['Project']
        if str(df.loc[i]['FTE %']) == 'nan':
            continue
    if str(df.loc[i,'FTE %']) == 'nan' or df.loc[i]['Type'] == 'Workstream': #skip blank rows
        continue
    #print(df.loc[i, 'FTE %'])
    leader_list = df.loc[i,'FTE %'].split('\n')
    if len(leader_list) == 1:
        new_row = pd.DataFrame(df.loc[[i]].values,columns = df.columns)
        new_row['Project'] = project_name 
        new_row['HRIS Project Lead'] =  difflib.get_close_matches(leader_list[0].split('-')[0], name_list, 2, cutoff = 0.2)[0]
        new_row['FTE %'] = leader_list[0].split('-')[-1].strip(' ') if leader_list[0].split('-')[-1] != '' else '0%' #if FTE is null then fill it with 0
        df2 = pd.concat([df2, new_row], ignore_index = True) 
    else:
        for j in range(len(leader_list)):
            new_row = pd.DataFrame(df.loc[[i]].values,columns = df.columns)
            new_row['Project'] = project_name 
            new_row['HRIS Project Lead'] = difflib.get_close_matches(leader_list[j].split('-')[0], name_list, 2, cutoff = 0.2)[0]
            new_row['FTE %'] = leader_list[j].split('-')[-1].strip(' ') if leader_list[j].split('-')[-1] != '' else '0%'
            df2 = pd.concat([df2, new_row], ignore_index = True)
df2['Type'] = 'Complex Project'

#process the forecasted complex project resource allocation file
import datetime
today_date = datetime.datetime.strftime(datetime.date.today(), '%m_%d_%Y')
df_forecast2 = pd.DataFrame()

try:
    df_forecast = pd.read_excel('Forecasted Complex Project Resource Allocation.xlsx')
except:
    df_forecast = pd.DataFrame(columns = df_admin.columns)
else:
    del df_forecast['Project Created?']
    df_forecast.columns = df_col
    if len(df_forecast) > 0:
        for i in range(len(df_forecast)):
            if type(df_forecast.loc[i, 'FTE Allocation']) == float or type(df_forecast.loc[i, 'FTE Allocation']) == int:
                df_forecast.loc[i, 'FTE Allocation'] = "%.0f%%" % (df_forecast.loc[i, 'FTE Allocation'] * 100)
                new_row = pd.DataFrame(df_forecast.loc[[i]].values, columns = df_forecast.columns)
                df_forecast2 = pd.concat([df_forecast2, new_row], ignore_index = True) 
            else:
                leader_list = df_forecast.loc[i, 'FTE Allocation'].split('\n')
                for j in range(len(leader_list)):
                    new_row = pd.DataFrame(df_forecast.loc[[i]].values, columns = df_forecast.columns)
                    new_row['Resource/Worker'] = difflib.get_close_matches(leader_list[j].split('-')[0], name_list, 2, cutoff = 0.2)[0]
                    new_row['FTE Allocation'] = leader_list[j].split('-')[-1].strip(' ') if leader_list[j].split('-')[-1] != '' else '0%'
                    df_forecast2 = pd.concat([df_forecast2, new_row], ignore_index = True)
        df_forecast2['Status'] = 'Forecasted'
        df_forecast2['Phase'] = 'N/A'
        df_forecast2['Type'] = difflib.get_close_matches(df_forecast2.loc[i, 'Type'], ['Complex Project', 'Common Project'], 1, cutoff = 0.2)[0]
df_common2.columns = df_col
df_common2['Status'] = 'Planned'
df2['Status'] = 'Planned'
df2.columns = df_col
df_merge = pd.concat([df_admin, df_op, df_common2, df2,df_forecast2], ignore_index = True)
df_merge['Start'] = pd.to_datetime(df_merge['Start']).dt.date
df_merge['End'] = pd.to_datetime(df_merge['End']).dt.date

if len(df_merge[df_merge.isnull().any(axis=1)])>0:
    print('please fill the blank values in these rows! enter to restart',df_merge[df_merge.isnull().any(axis=1)])
    wait_for_enter()
    
df_merge = df_merge[df_merge['Resource/Worker'].str.contains('Magic Li') == False]
df_merge.to_excel('HRIS Resource Allocation %s.xlsx'%today_date, sheet_name = 'Resource Allocation', index = False)
sys.exit()