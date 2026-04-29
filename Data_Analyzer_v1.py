
#         Imports            #

import os               # Import os library for file directory searching
import datetime         # Import datetime library for formating the date and time
import sys              # Import system library to control program
import pandas as pd     # Import pandas library to write to excel
import operator         # Import operator library to sort list
import tkinter as tk    # Import tkinter library to create input windows 
import re               # Import re library to do multiple splits on one string
import time             # Import time library to control program run clock
import openpyxl         # Import openpyxl to write to existing excel file


#############################################################################################################################################################################
#                 Function                      #

def Get_PLC_Files(start_date, start_time, end_date, end_time, header,PLC_address):
    # Runs through the PLC folder and finds all the PLC csv files
    
    # Empty list to store all csv files in directory
    PLC_files = []
    # Directory where the csv files are located
    #directory_PLC = '//Cy-5dp9hx2//c//Data'
    directory_PLC = PLC_address
    
    # For loop to go through all files and find only the .csv files and add them to PLC_files list
    for filename_PLC in os.listdir(directory_PLC):
        if filename_PLC.startswith('RabbitKiller') or filename_PLC.startswith('PLC_Condensed'):     # Checks is file is the condense PLC file and skips it
            continue
        if filename_PLC.endswith('.csv'):                                                           # PLC outputs csv files with data, collect filenames and paths and add them to a list
            PLC_files.append(os.path.join(directory_PLC, filename_PLC))
        else:
            continue
        
    # Puts the start time and date into a the date time format and creates range for human error of plus and minus 2 minutes
    date_start = start_date.split('/')      # Splits the date into MM, DD, YYYY
    time_start = start_time.split(':')      # Splits the time into HH, MM  
    start_datetime_format = datetime.datetime(int(date_start[2]),int(date_start[0]),int(date_start[1]),int(time_start[0]),int(time_start[1]))
    
    # Same as start time and date but for end time and date
    date_end = end_date.split('/')
    time_end = end_time.split(':')
    end_datetime_format = datetime.datetime(int(date_end[2]),int(date_end[0]),int(date_end[1]),int(time_end[0]),int(time_end[1]))
    
    # If information is put in badly so the end date time is before the start date time returns an error
    if end_datetime_format < start_datetime_format:
        print('Error, Please check inputed information')
        return    
    
    # Searches through the PLC files
    PLC_data = []   # Empty list to store the wanted files
    
    # For loop to go through the .csv files
    for file in PLC_files:
        file_data = open(file, 'r')
        for line in file_data:  # For loop to read each line in the file
            line_data=line.upper().split(',')   # Splits the line read by ',' to create a list of the line data
            if line_data[0] in header:  # Use 'Date' as determinent if the line read is a header line and does not contain actual recored data
                continue                # Moves to next line
            if len(line_data) <= 1:     # Check if there is any data in the line
                continue
            line_date = line_data[0].split('/')     # The first element in the line is date and splits it from MM/DD/YYY to [MM,DD,YYYY]
            line_time = line_data[1].split(' ')     # The second element in the line is time and splits it to isolate "AM" or "PM"
            H_M_S_line_time = line_time[0].split(':')   # Further splits the time data from HH:MM:SS to [HH,MM,SS]
            # Check if there is a problem in the line information
            if len(line_time) <= 1:     # Check size problem
                print('Error in time data format in: ' + file)
                continue
            if len(line_date) < 3:      # Check size problem
                print('Error in date data format in: ' + file)
                continue
            if len(line_time) == 1:     # Check is time as an assoicated AM and PM with it
                H_M_S_line_time = H_M_S_line_time
            else:
                # Check if necessary to change into 24 hour time
                if line_time[1] == 'PM' and int(H_M_S_line_time[0]) != 12:      # checks for PM to know to change to correct 24H time scale
                    H_M_S_line_time[0] = int(H_M_S_line_time[0]) + 12           # Adds coresponding amount so it is in 24H time format
            line_datetime_format = datetime.datetime(int(line_date[2]),int(line_date[0]),int(line_date[1]),int(H_M_S_line_time[0]),int(H_M_S_line_time[1])) # Places line data into datetime formate
            if line_datetime_format >= start_datetime_format and line_datetime_format <= end_datetime_format:   # Checks is date time from the line is in range
                if file not in PLC_data:    # If the file is not already added adds the file path if the file contains the requested end date time
                    PLC_data.append(file)   # Append to list of files that have data within the time range
    
    return PLC_data
    
###########################################################################################################################################################################  
#                 Function                      #    
    
def Get_GC_File(channel,GC_address):   # Runs through the GC folder and finds all the GC LOG files
    
    GC_files = []    
    # Directory where the LOG files are located
    directory_GC = GC_address
    # For loop to go through all files and find only the .LOG files
    for filename_GC in os.listdir(directory_GC):
        if filename_GC.endswith('.LOG'):            # GC outputs channel files as LOG files
            GC_files.append(os.path.join(directory_GC, filename_GC)) #Adds all LOG files to a list
        else:
            continue
    
    # Searches through the GC LOG files    
    for file in GC_files:
        if file == GC_address + '\\'  + channel + '.LOG':   # Checks if the LOG file is the LOG file for the channel requested
            return [file]     # Returns the file path of the LOG file for the channel requested
        else:
            continue        
    return


###########################################################################################################################################################################  
#                 Function                      #    
    
def Get_All_GC_Files(channel,GC_address,start_date, start_time, end_date, end_time):
    # Runs through the GC folder and finds all the GC LOG files Use for when multiple channels or different named LOG files
    
    GC_files = []    
    # Directory where the LOG files are located
    directory_GC = GC_address
    # For loop to go through all files and find only the .LOG files
    for filename_GC in os.listdir(directory_GC):
        if filename_GC.endswith('.LOG'):
            GC_files.append(os.path.join(directory_GC, filename_GC))
        else:
            continue
    
    # Puts the start time and date into a the date time format and creates range for human error of plus and minus 2 minutes
    date_start = start_date.split('/')      # Splits the date into MM, DD, YYYY
    time_start = start_time.split(':')      # Splits the time into HH, MM  
    start_datetime_format = datetime.datetime(int(date_start[2]),int(date_start[0]),int(date_start[1]),int(time_start[0]),int(time_start[1]))
    
    # Same as start time and date but for end time and date
    date_end = end_date.split('/')
    time_end = end_time.split(':')
    end_datetime_format = datetime.datetime(int(date_end[2]),int(date_end[0]),int(date_end[1]),int(time_end[0]),int(time_end[1]))
    
    GC_data = []    # Emplty list for GC files wanted
    
    # Searches through the GC LOG files    
    for GC_File in GC_Files:
        file_data = open(GC_File, 'r')   # Opens the LOG file and reads it
        for line in file_data:           # For loop to read each line in the file
            line_data=line.upper().split('\t')   # Splits the line read by ',' to create a list of the line data
            if line_data[0] == '\n':     # Checks if line contains data
                continue        
            line_data[len(line_data)-1] = line_data[len(line_data)-1][:-1]      # Removes the \n that the .txt adds to the end of a line
            line_date = line_data[1].split('/')     # The first element in the line is date and splits it from MM/DD/YYY to [MM,DD,YYYY]
            line_time = line_data[2].split(':')     # The second element in the line is time
            line_datetime_format = datetime.datetime(int(line_date[2]),int(line_date[0]),int(line_date[1]),int(line_time[0]),int(line_time[1])) # Places line data into datetime formate
            if line_datetime_format >= start_datetime_format and line_datetime_format <= end_datetime_format:
                if GC_File not in GC_data:    # If the file is not already added adds the file path if the file contains the requested end date time
                    GC_data.append(GC_File)
                        
    return GC_data



###########################################################################################################################################################################  
#                 Function                      #    
    
def Collect_PLC_Data(PLC_Files, PLC_Info_Requested, start_date, start_time, end_date, end_time, split_date_time):   # Runs through the PLC files collected and finds the requested PLC data   
    
    # Puts the start time and date into a the date time format and creates range for human error of plus and minus 2 minutes
    date_start = start_date.split('/')      # Splits the date into MM, DD, YYYY
    time_start = start_time.split(':')      # Splits the time into HH, MM
    start_datetime_format = datetime.datetime(int(date_start[2]),int(date_start[0]),int(date_start[1]),int(time_start[0]),int(time_start[1]))
    
    # Same as start time and date but for end time and date
    date_end = end_date.split('/')
    time_end = end_time.split(':')    
    end_datetime_format = datetime.datetime(int(date_end[2]),int(date_end[0]),int(date_end[1]),int(time_end[0]),int(time_end[1]))
    
    # Empty dictonary and counter to go through the splits
    datetime_splits = {}
    counter = 0
    if not split_date_time:     # If there is no request time splits skip over function
        datetime_splits = {}
    else:
        # Set up formating for the split time data
        for key in split_date_time:
            if not split_date_time[key][0] or not split_date_time[key][1] or not split_date_time[key][2] or not split_date_time[key][3]:  # If problem with no split continue on
                continue
            split_datetime = []     # Emplty list to hold split date time info formatted
            date_format = split_date_time[key][0].split('/')        # Splits start split date
            time_format = split_date_time[key][1].split(':')        # Splits start split time
            datetime_format = datetime.datetime(int(date_format[2]),int(date_format[0]),int(date_format[1]),int(time_format[0]),int(time_format[1]))    # Formats start split date time
            split_datetime.append(datetime_format)  # Adds to list to create full split
            date_format = split_date_time[key][2].split('/')        # Splits end split date
            time_format = split_date_time[key][3].split(':')        # Splits end split time
            datetime_format = datetime.datetime(int(date_format[2]),int(date_format[0]),int(date_format[1]),int(time_format[0]),int(time_format[1]))    # Formats end split date time
            split_datetime.append(datetime_format)  # Adds to list to create full split
            datetime_splits[counter] = split_datetime   # Use list to create dictonary entry of split
            counter += 1    # Counters to incement dictonary to seperate time splits
            
    requested_data = {}                 # Creates dictonary for the requested data
    for request in PLC_Info_Requested:      # Creates key for info
        requested_data[request] = []
    
    for file in PLC_Files:      # For loop to go through the files
        requested_data_index = {}
        file_data = open(file, 'r')     # Reads through PLC files
        for line in file_data:  # For loop to read each line in the file
            line_data=line.upper().split(',')   # Splits the line read by ',' to create a list of the line data
            line_data[len(line_data)-1] = line_data[len(line_data)-1][:-1]      # Removes the \n that the PLC adds to the end of a line
            if line_data[0] in PLC_Info_Requested:  # Use requested info as determinent if the line read is a header line and does not contain actual recored data
                for request in requested_data:  # Creates dictionary to store the index of the requested data
                    request_not_in_line = request not in line_data  # Sees if the request is in the line
                    if request_not_in_line is True:                 # Skips line and does not record an index if request does not exist
                        continue
                    requested_data_index[request] = line_data.index(request)    # If in line marks index where header occurs for placement later
                continue                # Moves to next line
            # create format for the line reading line date and time
            line_date = line_data[0].split('/')
            line_time = line_data[1].split(' ')
            H_M_line_time = line_time[0].split(':')
            if len(line_time) == 1: # See if it is necessary to look for AM or PM
                H_M_line_time = H_M_line_time
            else:
                if line_time[1] == 'PM' and int(H_M_line_time[0]) != 12:  # Check if necessary to change into 24 hour time
                    H_M_line_time[0] = int(H_M_line_time[0]) + 12
            line_datetime_format = datetime.datetime(int(line_date[2]),int(line_date[0]),int(line_date[1]),int(H_M_line_time[0]),int(H_M_line_time[1])) # Places line data into datetime formate
            if line_datetime_format < start_datetime_format or line_datetime_format > end_datetime_format: # Checks if line date time is the requested start date time
                continue
            if not datetime_splits: # Moves on if no requested time splits
                datetime_splits = {}
            else:
                skip_time_split = 0
                for key in datetime_splits:
                    # Check if line is within the desired skip region
                    if line_datetime_format > datetime_splits[key][0] and line_datetime_format < datetime_splits[key][1]:
                        skip_time_split = 1
                if skip_time_split == 1:    # Skips line if with desired time skip region
                    continue
            for request in requested_data:      # Stores values into the dictionary for the requested data
                request_not_in_index = request not in requested_data_index  # Sees if the request is in the line
                if request_not_in_index is True:                            # Skips line and does not record info if request does not exist
                    # Creates null entry is no data for the requested header is detected
                    info_data = requested_data.get(request)
                    info_data.append('')
                    requested_data[request] = info_data                    
                    continue
                # Assign values to the coresponding requested keys
                info_data = requested_data.get(request)
                info_data.append(line_data[requested_data_index[request]])
                requested_data[request] = info_data
    return requested_data

###########################################################################################################################################################################  
#                 Function                      #    
    
def Collect_GC_Data(GC_Files, GC_Info_Requested):   # Runs through the GC file collected and finds the requested GC data   
    
    # Initialize dictonary for GC data
    requested_data = {'Date': [], 'Time': []}                 # Creates dictonary for the requested data
    request_data_elements = {'Date': [], 'Time': []}
    for request in GC_Info_Requested:      # Creates key for info
        request_data_elements[request] = []
        requested_data[request+' R.T'] = []
        requested_data[request+' Area Counts'] = []   
    
    for GC_File in GC_Files:
        file_data = open(GC_File, 'r')
        for line in file_data:  # For loop to read each line in the file
            requested_data_index = {'Date': 1, 'Time': 2}
            line_data=line.upper().split('\t')   # Splits the line read by ',' to create a list of the line data
            if line_data[0] == '\n'.upper():
                continue        
            line_data[len(line_data)-1] = line_data[len(line_data)-1][:-1]      # Removes the \n that the .txt adds to the end of a line
            for request in request_data_elements:  # Creates dictionary to store the index of the requested data
                request_string = '"'+request+'"'
                request_not_in_line = request_string not in line_data  # Sees if the request is in the line
                if request_not_in_line is True or not request:                 # Skips line and does not record an index if request does not exist
                    if request != 'Date' and request != 'Time':
                        requested_data_index[request] = ['skipped']
                    continue
                indices = [i for i, x in enumerate(line_data) if x == request_string]   # Find indices of request information
                requested_data_index[request] = indices
            for request in request_data_elements:      # Stores values into the dictionary for the requested data
                request_not_in_index = request not in requested_data_index  # Sees if the request is in the line
                if request_not_in_index is True:                            # Skips line and does not record info if request does not exist
                    continue
                if request == 'Date' or request == 'Time':              # As Date and Time are not define in index as they are not headers pre define and find values
                    info_data = requested_data.get(request)
                    info_data.append(line_data[requested_data_index[request]])
                    requested_data[request] = info_data
                    continue
                RTs = []        # Initialize blank lists
                counts = []
                counter = 0
                for index in requested_data_index[request]:             # Use header index to find the values of R.T and Counts for the element
                    size_index = len(requested_data_index[request])
                    # If there is no GC data for the request create null space for that instance
                    if index == 'skipped':
                        info_data_RT = requested_data.get(request+' R.T')
                        info_data_counts = requested_data.get(request+' Area Counts')
                        info_data_RT.append('')
                        info_data_counts.append('')
                        requested_data[request+' R.T'] = info_data_RT
                        requested_data[request+' Area Counts'] = info_data_counts
                    else:
                        # Accounts for multiple of the same component by adding the R.T and Counts
                        RTs.append(float(line_data[index+1]))
                        counts.append(float(line_data[index+2]))
                        counter = counter+1
                    if counter == size_index:
                        # sums the multiple components and add them to the dictonary
                        info_data_RT = requested_data.get(request+' R.T')
                        info_data_counts = requested_data.get(request+' Area Counts')
                        info_data_RT.append(str(round(sum(RTs),2)))
                        info_data_counts.append(str(round(sum(counts),2)))
                        requested_data[request+' R.T'] = info_data_RT
                        requested_data[request+' Area Counts'] = info_data_counts
                        counter = 1
    return requested_data


###########################################################################################################################################################################  
#                 Function                      #    
    
def Combine_Data(PLC_Data, GC_Data):   # combines the PLC and GC data into one
    
    # create counters and flags
    counter = 0
    counter2 = 0
    Data = {}
    date_flag = 0
    time_flag = 0
    empty_flag = 0
    
    for key in PLC_Data:    # Finds how many values are assign to the key to know how many PLC and GC values need to be match
        size_PLC_Data = len(PLC_Data[key])
    
    while True: # Run until all data has a match
    
        for key in PLC_Data:
            if not PLC_Data[key]:
                empty_flag = 1
                continue
            # Determine index and values for start and end time date
            value = PLC_Data[key][counter]
            if len(value.split('/')) == 3:  # Confirms if looking at value is a date
                date = value.split('/')
                date_flag = 1
            if len(value.split(':')) == 3:  # Confirms if looking at value is a time
                time = value.split(':')
                time_flag = 1
                if len(time[2]) <= 2:
                    time[0] = time[0]
                else:
                    # Convert to 24 hour clock if necessary
                    if time[2][-2:] == 'PM':
                        if int(time[0]) < 12:
                            time[0] = int(time[0]) + 12
            if date_flag == 1 and time_flag == 1:   # Indicate have both time and date from PLC line
                # Create time buffer region for PLC to GC time readings
                if int(time[1])+1 > 59:
                    overhourtime = (int(time[1])+1) % 59
                    PLC_date_time_format = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1]))
                    PLC_date_time_format_plusone = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0])+1,overhourtime) 
                    PLC_date_time_format_plustwo = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0])+1,overhourtime+1) 
                elif int(time[1])+2 > 59:
                    overhourtime = (int(time[1])+2) % 59
                    PLC_date_time_format = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1]))
                    PLC_date_time_format_plusone = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1])+1) 
                    PLC_date_time_format_plustwo = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0])+1,overhourtime)                    
                    
                else:
                    PLC_date_time_format = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1]))
                    PLC_date_time_format_plusone = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1])+1) 
                    PLC_date_time_format_plustwo = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1])+2)  
                break
        # Reset flags and counters
        date_flag = 0   
        time_flag = 0
        counter2 = 0
        # Create date time format for GC data
        for GC_date in GC_Data['Date']:
            if empty_flag == 1:
                continue
            date = GC_date.split('/')
            time = GC_Data['Time'][counter2].split(':')
            GC_date_time_format = datetime.datetime(int(date[2]),int(date[0]),int(date[1]),int(time[0]),int(time[1]))
            # Performs check if GC line data is match for PLC line and creats connection and adds to dictonary is match is aquired
            if PLC_date_time_format == GC_date_time_format or PLC_date_time_format_plusone == GC_date_time_format or PLC_date_time_format_plustwo == GC_date_time_format:
                data = []
                for key in PLC_Data:
                    data.append(PLC_Data[key][counter])
                for key in GC_Data:
                    if key == 'Date' or key == 'Time':
                        continue
                    else:
                        data.append(GC_Data[key][counter2])
                Data[counter] = data
                break
            else:
                counter2 = counter2+1   # Goes not next value in key
        if counter == size_PLC_Data-1 or empty_flag == 1:   # leave loop once all data in PLC has a match
            return Data
        else:
            counter = counter+1         # Goes to next value in PLC key
                

###########################################################################################################################################################################  
#                 Function                      #    
    
def Combine_Data_Table(Data):
    # Changes dictonary to list of lists
    
    Data_Table = []
    
    for key in Data:
        Data_Table.append(Data[key])
    
    return Data_Table


###########################################################################################################################################################################  
#                 Function                      #    
    
def Sort_Key_Index(Sort_Key, header):
    # Finds index of date and time to sort the data
    
    sort_by_index = []
    
    if 'DATE' in Sort_Key or 'TIME' in Sort_Key:
        sort_by_index = [header.index('DATE'), header.index('TIME')]          
    for key in Sort_Key:
        if key == 'DATE' or key == 'TIME':
            continue
        else:
            sort_by_index.append(header.index(key))
    
    return sort_by_index
    

###########################################################################################################################################################################  
#                 Function                      #    
    
def Sort_Data_Table(Data_Table, *Sort_Keys):
    # using the index for date and time sorts the data in order
    
    Data_Table.sort(key=operator.itemgetter(*Sort_Keys))
    
    return Data_Table


###########################################################################################################################################################################  
#                 Function                      # 

def Get_User_Input():
    # Takes the values inputted into the user input window and creates a list of values corresponding for each input entry
    global User_Input
    User_Input = []
    for ent in entries:     # Goes through each user input entry
        User_Input.append(ent.get())
    window.destroy()        # Closes user input window
   
        
###########################################################################################################################################################################  
#                 Function                      # 

def Recall_User_Input():
    # Gets the previous input for the PLC and GC headers and address to puts them into the user input window
    
    recall_location = os.getcwd()   # Get script location
    recall_files = []
    
    # Searches all text files in script file location
    for filename in os.listdir(recall_location):
        if filename.endswith('.txt'):
            recall_files.append(os.path.join(recall_location, filename))
        else:
            continue
    
    # Checks if file is already there and if not skips over it    
    if os.path.join(recall_location, 'Previous_User_Input.txt') in recall_files:    
        f = open(os.path.join(recall_location, 'Previous_User_Input.txt'),'r')
        lines = f.readlines()
        counter = 0
        counter2 = 0
        
        for i in range(12,12+len(lines)):   # Entry 12 is PLC headers so start from there to end of entries
            if i > len(entries)-1:          # If more lines in recall file then entries end loop at last entry
                break            
            entries[i].delete(0,tk.END)     # Clear entry line
            entries[i].insert(0,lines[counter2].strip('\n'))        # Insert line from text file into entry
            counter2 += 1
            
    else:
        return
        
        
###########################################################################################################################################################################  
#                 Function                      # 

def Recall_Error_Input():
    # Gets previous input from last time submit was pressed even if it fails 
    
    recall_location = os.getcwd()   # Script file location
    recall_files = []
    
    # Creates list of text file in location
    for filename in os.listdir(recall_location):
        if filename.endswith('.txt'):
            recall_files.append(os.path.join(recall_location, filename))
        else:
            continue    
    
    # finds text file or skips
    if os.path.join(recall_location, 'Previous_Error_Input.txt') in recall_files:        
        f = open(os.path.join(recall_location, 'Previous_Error_Input.txt'),'r')
        lines = f.readlines()
        counter2 = 0
        for ent in entries:     # Clears all entries
            ent.delete(0,tk.END)
        
        for line in lines:
            if counter2 > len(entries)-1:     # Ends loop if more lines in text file then entries
                break
            entries[counter2].insert(0,line.strip('\n'))    # insert line for text file to enrty
            counter2 += 1
            
    else:
        return
        
###########################################################################################################################################################################  
#                 Function                      # 

def Recall_Complete_Input():
    # Recalls inputs from last compeleted run of the script
    
    recall_location = os.getcwd()   # Script location
    recall_files = []    
    
    # all text files in loaction
    for filename in os.listdir(recall_location):
        if filename.endswith('.txt'):
            recall_files.append(os.path.join(recall_location, filename))
        else:
            continue    
    
    # Check for text file
    if os.path.join(recall_location, 'Previous_Complete_Input.txt') in recall_files:            
        f = open(os.path.join(recall_location, 'Previous_Complete_Input.txt'),'r')
        lines = f.readlines()
        counter2 = 0
        
        for ent in entries:         # Clear all entires
            ent.delete(0,tk.END)
        
        for line in lines:
            if counter2 > len(entries)-1:     # Ends loop if more lines in text file then entries
                break            
            entries[counter2].insert(0,line.strip('\n'))    # Insert info from text line to entry
            counter2 += 1
            
    else:
        return
        

###########################################################################################################################################################################  
#                 Function                      # 

def Clear_Input():
    # Clears user input window
    for ent in entries:
        ent.delete(0,tk.END)


###########################################################################################################################################################################  
#                 Function                      # 

def Quit_Window():
    # Cleanly closes User input window
    global User_Input
    User_Input = []    
    window.destroy() 
    
        
###########################################################################################################################################################################  
#                 Function                      # 

def Quit_Window2():
    # Close window2 which is the error pop window
    window2.destroy()        
            
            
###########################################################################################################################################################################  
#                 Function                      # 

def User_Input_Window():
    # Creates the user input window
    # Global variables to use in other functions
    global window
    global entries
    global labels
    global Error_Flag
    global User_Input
    User_Input = []       
    # Create a new window with the title "Address Entry Form"
    window = tk.Tk()
    window.title("User Input Form")
    
    # Create a new frame `frm_form` to contain the Label
    # and Entry widgets for entering address information.
    frm_form = tk.Frame(relief=tk.SUNKEN, borderwidth=3)
    # Pack the frame into the window
    frm_form.pack()
    
    # List of field labels
    labels = [
        'Start Date (MM/DD/YYYY):',
        'Start Time (HH:MM):',
        'Start Time AM or PM:',
        'End Date (MM/DD/YYYY):',
        'End Time (HH:MM):',
        'End Time AM or PM:',
        'Start Date Split (MM/DD/YYYY,MM/DD/YYYY,...):',
        'Start Time Split (HH:MM,HH:MM,...):',
        'Start Time Split AM or PM (AM/PM,AM/PM,...):',
        'End Date Split (MM/DD/YYYY,MM/DD/YYYY,...)):',
        'End Time Split (HH:MM,HH:MM,...):',
        'End Time Split AM or PM (AM/PM,AM/PM,...):',
        'PLC Headers (header1,header2,...):',
        'GC Components (COMP1,COMP2,...):',
        'PLC Folder Location:',
        'GC Folder Location:',
        'GC File/Channel Name:',
        'Search All LOG GC Files? (Y/N):',
        'Output Location:',
    ]
    
    # Loop over the list of field labels
    entries = []
    for idx, text in enumerate(labels):
        # Create a Label widget with the text from the labels list
        label = tk.Label(master=frm_form, text=text)
        # Create an Entry widget
        entry = tk.Entry(master=frm_form, width=100)
        # Use the grid geometry manager to place the Label and
        # Entry widgets in the row whose index is idx
        entries.append(entry)
        label.grid(row=idx, column=0, sticky="e")
        entry.grid(row=idx, column=1)   
    
    if Error_Flag is False:
        Recall_User_Input()
    else:
        Recall_Error_Input()
    Error_Flag = False
    # Create the "Submit" button and pack it to the
    # right side of `frm_buttons` 
    btn_submit = tk.Button(window, text='Submit', command=Get_User_Input)
    btn_submit.pack(side=tk.RIGHT, padx=10, ipadx=10) 
    btn_comp = tk.Button(window, text='Complete Previous Recall', command=Recall_Complete_Input)
    btn_comp.pack(side=tk.RIGHT, padx=30, ipadx=10)    
    btn_recall = tk.Button(window, text='Recall PLC & GC', command=Recall_User_Input)
    btn_recall.pack(side=tk.RIGHT, padx=30, ipadx=10)
    btn_error = tk.Button(window, text='Recall Error Input', command=Recall_Error_Input)
    btn_error.pack(side=tk.RIGHT, padx=30, ipadx=10)
    btn_clear = tk.Button(window, text='Clear', command=Clear_Input)
    btn_clear.pack(side=tk.RIGHT, padx=30, ipadx=10)      
    btn_quit = tk.Button(window, text='Quit', command=Quit_Window)
    btn_quit.pack(side=tk.LEFT, padx=10, ipadx=10)  
    
    # Start the application
    window.mainloop()
       
       
###########################################################################################################################################################################  
#                 Function                      # 

def Error_File():
    # Creats file for last input after pressing submit even if there is an error
    # Creats string variable to record inputs
    Previous_Error_Input = ''
    # Loop through User Inputs
    for I in User_Input:
        if isinstance(I, str) is False: # checks if line is single entry or multiple
            # if list of values in input creates the string line so all varaible in on text line
            for value in I:
                Previous_Error_Input = Previous_Error_Input + value + ','
            Previous_Error_Input = Previous_Error_Input[:-1] + '\n' 
        else:   # if plain string add to next line
            Previous_Error_Input = Previous_Error_Input+I+'\n'         
    
    recall_location = os.getcwd()     # place in script file location   
    f = open(os.path.join(recall_location,'Previous_Error_Input.txt'),'w')
    f.write(Previous_Error_Input)
    f.close() 
    
    
###########################################################################################################################################################################  
#                 Function                      # 

def Recall_Files(): 
    # Create recall files for complete recall and just PLC and GC recall
    Previous_User_Input = ''
    for key in User_Input_Info:
        if key == 'STime_24h' or key == 'ETime_24h' or key == 'SPTime_24h' or key == 'EPTime_24h':
            # Skip change to 24H time to keep everything consistent in 12h
            continue
        if isinstance(User_Input_Info[key], str) is False:  # Check if string or list
            for value in User_Input_Info[key]:
                Previous_User_Input = Previous_User_Input + value + ','
            Previous_User_Input = Previous_User_Input[:-1] + '\n' 
        else:
            Previous_User_Input = Previous_User_Input+User_Input_Info[key]+'\n'       
    
    recall_location = os.getcwd()        
    f = open(os.path.join(recall_location,'Previous_Complete_Input.txt'),'w')    
    f.write(Previous_User_Input)
    f.close()      
    
    # creats just PLC and GC recall that is auto call at the beinging
    Previous_User_Input = ''
    for value in User_Input_Info['PLC']:
        Previous_User_Input = Previous_User_Input + value + ','
    Previous_User_Input = Previous_User_Input[:-1] + '\n'
    for value in User_Input_Info['GC']:
        Previous_User_Input = Previous_User_Input + value + ','
    Previous_User_Input = Previous_User_Input[:-1] + '\n'   
    Previous_User_Input = Previous_User_Input + User_Input_Info['PLC Address'] + '\n'
    Previous_User_Input = Previous_User_Input + User_Input_Info['GC Address'] + '\n'
    Previous_User_Input = Previous_User_Input + User_Input_Info['GC Channel'] + '\n'
    Previous_User_Input = Previous_User_Input + User_Input_Info['GC AllFiles'] + '\n'
    Previous_User_Input = Previous_User_Input + User_Input_Info['Out Address'] + '\n'
    Previous_User_Input = Previous_User_Input[:-1]       
           
    f = open(os.path.join(recall_location,'Previous_User_Input.txt'),'w')    
    f.write(Previous_User_Input)
    f.close()
    
    
###########################################################################################################################################################################  
#                 Function                      # 

def User_Input_Data(): 
    # Create dictonary to hold all user input
    global User_Input_Info
    User_Input_Info = {}
    User_Input_Info['SDate'] = User_Input[0]
    User_Input_Info['STime'] = User_Input[1]
    User_Input_Info['STime_AM/PM'] = User_Input[2]
    User_Input_Info['EDate'] = User_Input[3]
    User_Input_Info['ETime'] = User_Input[4]
    User_Input_Info['ETime_AM/PM'] = User_Input[5]
    User_Input_Info['SPDate'] = User_Input[6].split(',')
    User_Input_Info['SPTime'] = User_Input[7].split(',')
    User_Input_Info['SPTime_AM/PM'] = User_Input[8].split(',')
    User_Input_Info['EPDate'] = User_Input[9].split(',')
    User_Input_Info['EPTime'] = User_Input[10].split(',')
    User_Input_Info['EPTime_AM/PM'] = User_Input[11].split(',')
    User_Input_Info['PLC'] = User_Input[12].split(',')
    User_Input_Info['GC'] = User_Input[13].split(',')
    User_Input_Info['PLC Address'] = User_Input[14]
    User_Input_Info['GC Address'] = User_Input[15]
    User_Input_Info['GC Channel'] = User_Input[16]
    User_Input_Info['GC AllFiles'] = User_Input[17]
    User_Input_Info['Out Address'] = User_Input[18]
    User_Input_Info['STime_24h'] = User_Input[1]
    User_Input_Info['ETime_24h'] = User_Input[3]
    User_Input_Info['SPTime_24h'] = User_Input[7].split(',')
    User_Input_Info['EPTime_24h'] = User_Input[10].split(',')
    
    # strip away blank spaces in input
    for key in User_Input_Info:
        if isinstance(User_Input_Info[key], str) is False:
            hold = []
            for value in User_Input_Info[key]:
                hold.append(value.strip())
            User_Input_Info[key] = hold
        else:
            User_Input_Info[key] = User_Input_Info[key].strip()
    
    # Creates entries for time in 24H time format for correct usage in date time function
    for key in User_Input_Info:       
        if key == 'STime':
            User_Input_Info[key] = User_Input_Info[key].split(':')
            if User_Input_Info['STime_AM/PM'].upper() == 'PM' and int(User_Input_Info[key][0]) < 12:
                User_Input_Info['STime_24h'] = str(int(User_Input_Info[key][0])+12)+':'+User_Input_Info[key][1]
            else:
                User_Input_Info['STime_24h'] = User_Input_Info[key][0]+':'+User_Input_Info[key][1]
            User_Input_Info[key] = User_Input_Info[key][0]+':'+User_Input_Info[key][1]
        elif key == 'ETime':
            User_Input_Info[key] = User_Input_Info[key].split(':')
            if User_Input_Info['ETime_AM/PM'].upper() == 'PM' and int(User_Input_Info[key][0]) < 12:
                User_Input_Info['ETime_24h'] = str(int(User_Input_Info[key][0])+12)+':'+User_Input_Info[key][1]
            else:
                User_Input_Info['ETime_24h'] = User_Input_Info[key][0]+':'+User_Input_Info[key][1]
            User_Input_Info[key] = User_Input_Info[key][0]+':'+User_Input_Info[key][1]
        elif key == 'SPTime':
            counter_AM_PM = 0
            for value in User_Input_Info[key]:
                value = value.split(':')
                if counter_AM_PM >= len(User_Input_Info['EPTime_AM/PM']):
                    continue
                if not User_Input_Info['EPTime_AM/PM'][counter_AM_PM]:
                    continue                  
                if User_Input_Info['SPTime_AM/PM'][counter_AM_PM].upper() == 'PM' and int(value[0]) < 12:
                    User_Input_Info['SPTime_24h'][counter_AM_PM] = str(int(value[0])+12)+':'+value[1]
                else:
                    User_Input_Info['SPTime_24h'][counter_AM_PM] = value[0]+':'+value[1]
                User_Input_Info[key][counter_AM_PM] = value[0]+':'+value[1]
                counter_AM_PM += 1
        elif key == 'EPTime':           
            counter_AM_PM = 0
            for value in User_Input_Info[key]:
                value = value.split(':')
                if counter_AM_PM >= len(User_Input_Info['EPTime_AM/PM']):
                    continue
                if not User_Input_Info['EPTime_AM/PM'][counter_AM_PM]:
                    continue                
                if User_Input_Info['EPTime_AM/PM'][counter_AM_PM].upper() == 'PM' and int(value[0]) < 12:
                    User_Input_Info['EPTime_24h'][counter_AM_PM] = str(int(value[0])+12)+':'+value[1]
                else:
                    User_Input_Info['EPTime_24h'][counter_AM_PM] = value[0]+':'+value[1]
                User_Input_Info[key][counter_AM_PM] = value[0]+':'+value[1]
                counter_AM_PM += 1 
                
                
###########################################################################################################################################################################  
#                 Function                      # 

def Split_Time_Input_Data():
    # creates list to seperate time splits if multiple into individual time split checks with start and end time date
    global split_time_slots
    split_time_slots = {}
    split_flags = [0,0,0,0]
    split_frame = [0,0,0,0]
    for counter_split in range(len(User_Input_Info['SPDate'])):
        split_frame = [0,0,0,0]
        for key in User_Input_Info:
            if key == 'SPDate':
                split_flags[0] = 1
                split_frame[0] = User_Input_Info[key][counter_split]
            elif key == 'SPTime_24h':
                split_flags[1] = 1
                split_frame[1] = User_Input_Info[key][counter_split]
            elif key == 'EPDate':
                split_flags[2] = 1
                split_frame[2] = User_Input_Info[key][counter_split]
            elif key == 'EPTime_24h':
                split_flags[3] = 1
                split_frame[3] = User_Input_Info[key][counter_split]
            if split_flags == [1,1,1,1]:
                split_flags = [0,0,0,0]
                split_time_slots[counter_split] = split_frame
                
                
###########################################################################################################################################################################  
#                 Function                      # 

def Error_Window(indx):
    # Creates pop up error window displaying where an error was detected in the user input
    global Error_Flag
    global window2
    window2 = tk.Tk()
    window2.title("Error in Input Form")
    error_msg = tk.Label(text='Error in:')
    error_msg.pack()                    
    error_msg = tk.Label(text=labels[indx])
    error_msg.pack()
    btn_error = tk.Button(window2, text='Return', command=Quit_Window2)
    btn_error.pack()                        
    window2.mainloop()
    flag_error = True
    Error_Flag = True
    Error_File()
    User_Input_Window() # runs user input window again
    Possible_Errors()   # Rechecks for errors
            
            
###########################################################################################################################################################################  
#                 Function                      # 

def Possible_Errors():
    # Searchs User Input for possible errors and tells user to fix them
    global Error_Detected
    flag_error = False      # Error detection flag to indicate error found and and continue
    
    Cleanup_User_Input()    # Cleans up input and remove unwanted characters
    
    for i in range(5):
        # check for info in main entries to determine date time to look
        if (not User_Input[i] or len(re.split(',|\s|',User_Input[i].strip())) != 1) and flag_error is False:
            flag_error = True
            Error_Window(i)
            
    for i in [6,7,9,10]:
        # Checks if split time entires all have same ammount of input
        if (len(User_Input[i].split(',')) < len(User_Input[6].split(',')) or len(User_Input[i].split(',')) < len(User_Input[7].split(',')) or len(User_Input[i].split(',')) < len(User_Input[9].split(',')) or len(User_Input[i].split(',')) < len(User_Input[10].split(','))) and flag_error is False:
            flag_error = True
            Error_Window(i)
        if len(User_Input[i].split(',')) > 1:
            for value in User_Input[i].split(','):
                if not value and flag_error is False:
                    flag_error = True
                    Error_Window(i)                    
            
    
    for i in range(11):
        if i in [0,3]:
            # checks date if there is input and is within expectable range
            hold_user_input = User_Input[i].split('/')
            if len(hold_user_input) != 3 and flag_error is False:
                flag_error = True
                Error_Window(i)
            if (not hold_user_input[0] or not hold_user_input[1] or not hold_user_input[2]) and flag_error is False:
                flag_error = True
                Error_Window(i)
            if (hold_user_input[0] != '' or hold_user_input[1] != '' or hold_user_input[2] != '') and flag_error is False:
                # Check if too many values in date
                if (len(hold_user_input[0]) > 2 or len(hold_user_input[1]) > 2 or len(hold_user_input[2]) != 4) and flag_error is False:
                    flag_error = True
                    Error_Window(i)
                # Check for no exisitent date
                if (int(hold_user_input[0]) > 12 or int(hold_user_input[1]) > 31) and flag_error is False:
                    flag_error = True
                    Error_Window(i)                    
        if i in [1,4]:
            # Checks time if there is input and within acceptable range
            hold_user_input = User_Input[i].split(':')
            if len(hold_user_input) < 2 and flag_error is False:
                flag_error = True
                Error_Window(i)                 
            for value in hold_user_input:
                if len(value) > 2 and flag_error is False:
                    flag_error = True
                    Error_Window(i)
                if not value and flag_error is False:
                    flag_error = True
                    Error_Window(i)
            if (hold_user_input[0] != '' or hold_user_input[1] != '') and flag_error is False:
                # Checks for non realistic time
                if (int(hold_user_input[0]) >= 24 or int(hold_user_input[1]) >= 60) and flag_error is False:
                    flag_error = True
                    Error_Window(i)                
        if i in [2,5]:
            # Check if there is an am or pm input
            if len(User_Input[i]) != 2 and flag_error is False:
                flag_error = True
                Error_Window(i)                        
        if i in [6,9]:
            # cycle through split input for date if format correct and realistic
            hold_user_input = User_Input[i].split(',')
            if not hold_user_input:
                continue
            for value in hold_user_input:
                if not value:
                    continue
                value = value.split('/')
                if len(value) != 3 and flag_error is False:
                    flag_error = True
                    Error_Window(i)
                if (not value[0] or not value[1] or not value[2]) and flag_error is False:
                    flag_error = True
                    Error_Window(i)
                if (value[0] != '' or value[1] != '' or value[2] != '') and flag_error is False:
                    if (len(value[0]) > 2 or len(value[1]) > 2 or len(value[2]) != 4) and flag_error is False:
                        flag_error = True
                        Error_Window(i)
                    if (int(value[0]) > 12 or int(value[1]) > 31) and flag_error is False:
                        flag_error = True
                        Error_Window(i)                     
        if i in [7,10]:
            # cycle through split times for format and realistic times
            hold_user_input = User_Input[i].split(',')
            if not hold_user_input:
                continue
            for value in hold_user_input:
                if not value:
                    continue                
                value = value.split(':')
                if len(value) < 2 and flag_error is False:
                    flag_error = True
                    Error_Window(i)                    
                for v in value:
                    if len(v) > 2 and flag_error is False:
                        flag_error = True
                        Error_Window(i) 
                    if not v and flag_error is False:
                        flag_error = True
                        Error_Window(i)
                if (value[0] != '' or value[1] != '') and flag_error is False:
                    if (int(value[0]) >= 24 or int(value[1]) >= 60) and flag_error is False:
                        flag_error = True
                        Error_Window(i)                        
        if i in [8,11]:
            # cycles through am pm check
            hold_user_input = User_Input[i].split(',')
            if not hold_user_input:
                continue
            for value in hold_user_input:
                if not value:
                    continue                
                if len(v) != 2 and flag_error is False:
                    flag_error = True
                    Error_Window(i)                         
            
    for i in [8,11]:
        # make sure correct number of split inputs as rest of split entry 
        if not User_Input[i] and not User_Input[i-1]:
            continue
        holder_User_Input = [0,0]
        holder_User_Input[0] = User_Input[i].split(',')
        holder_User_Input[1] = User_Input[i-1].split(',')
        for value in holder_User_Input[1]:
            value = value.split(':')
            # Check correct sizeing
            if len(value) < 2:
                flag_error = True
                Error_Window(i-1)                
            if len(holder_User_Input[0]) < len(holder_User_Input[1]) and flag_error is False:
                flag_error = True
                Error_Window(i)
            if len(holder_User_Input[1]) < len(holder_User_Input[0]) and flag_error is False:
                flag_error = True
                Error_Window(i-1)        
        for value in holder_User_Input[0]:
            # Make sure input is am or pm and not something unwanted
            if value.upper() != 'PM' and value.upper() != 'AM' and flag_error is False:
                flag_error = True
                Error_Window(i)
                
                
    if User_Input[17].upper() != 'Y' and User_Input[17].upper() != 'N' and flag_error is False:
        # Make sure input is simple Y/N
        flag_error = True
        Error_Window(17)       
        
    # Puts the start time and date into a the date time format and creates range for human error of plus and minus 2 minutes
    hold_date_start = User_Input[0].split('/')      # Splits the date into MM, DD, YYYY
    hold_time_start = User_Input[1].split(':')      # Splits the time into HH, MM  
    hold_start_datetime_format = datetime.datetime(int(hold_date_start[2]),int(hold_date_start[0]),int(hold_date_start[1]),int(hold_time_start[0]),int(hold_time_start[1]))
    
    # Same as start time and date but for end time and date
    hold_date_end = User_Input[3].split('/')
    hold_time_end = User_Input[4].split(':')
    hold_end_datetime_format = datetime.datetime(int(hold_date_end[2]),int(hold_date_end[0]),int(hold_date_end[1]),int(hold_time_end[0]),int(hold_time_end[1]))
    
    if hold_end_datetime_format < hold_start_datetime_format and flag_error is False:
        # Checks to make sure end date time does not come before start date time
        flag_error = True
        Error_Window(0)
    
                
    if flag_error is False:
        # no errors detected continue on
        Error_Detected = False
        
        
###########################################################################################################################################################################  
#                 Function                      # 

def Cleanup_User_Input():  
    # Cleans up user input entries to not contain unwanted characters
    cleanup_dates = ['a','b','c','d','e','f','g','h','i','j','k','l','m','n','o','p','q','r','s','t','u','v','w','x','y','z',',','.',':',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','\\',' ','<','>']
    cleanup_times = ['a','b','c','d','e','f','g','h','i','j','k','l','m','n','o','p','q','r','s','t','u','v','w','x','y','z',',','.','/',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','\\',' ','<','>']
    cleanup_AMPM = ['b','c','d','e','f','g','h','i','j','k','l','n','o','q','r','s','t','u','v','w','x','y','z',',','.',':',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','/','\\',' ','1','2','3','4','5','6','7','8','9','0','<','>']
    cleanup_splitdates = ['a','b','c','d','e','f','g','h','i','j','k','l','m','n','o','p','q','r','s','t','u','v','w','x','y','z','.',':',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','\\',' ','<','>']
    cleanup_splittimes = ['a','b','c','d','e','f','g','h','i','j','k','l','m','n','o','p','q','r','s','t','u','v','w','x','y','z','.','/',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','\\',' ','<','>']
    cleanup_splitAMPM = ['b','c','d','e','f','g','h','i','j','k','l','n','o','q','r','s','t','u','v','w','x','y','z','.',':',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','/','\\',' ','<','>']
    cleanup_YN = ['a','b','c','d','e','f','g','h','i','j','k','l','m','o','p','q','r','s','t','u','v','w','x','z',',','.',':',';','[',']','{','}','!','@','#','$','%','^','&','*','(',')','_','-','=','+','|','?','\\',' ','/','1','2','3','4','5','6','7','8','9','0','<','>']
    
    for i in range(12):
        if i in [0,3]:
            # cleans up date entires
            User_Input[i] = User_Input[i].strip()
            for r in cleanup_dates:
                User_Input[i] = User_Input[i].replace(r,'')
                User_Input[i] = User_Input[i].replace(r.upper(),'')
        if i in [1,4]:
            # clean up time entries
            User_Input[i] = User_Input[i].strip()
            for r in cleanup_times:
                User_Input[i] = User_Input[i].replace(r,'')
                User_Input[i] = User_Input[i].replace(r.upper(),'')
        if i in [2,5]:
            # clean up am/pm entries
            User_Input[i] = User_Input[i].strip()
            for r in cleanup_AMPM:
                User_Input[i] = User_Input[i].replace(r,'') 
                User_Input[i] = User_Input[i].replace(r.upper(),'')
        if i in [6,9]:
            # clean up split date entries
            User_Input[i] = User_Input[i].strip()
            for r in cleanup_splitdates:
                User_Input[i] = User_Input[i].replace(r,'')
                User_Input[i] = User_Input[i].replace(r.upper(),'')
        if i in [7,10]:
            # clean up split time entries
            User_Input[i] = User_Input[i].strip()
            for r in cleanup_splittimes:
                User_Input[i] = User_Input[i].replace(r,'') 
                User_Input[i] = User_Input[i].replace(r.upper(),'')
        if i in [8,11]:
            # clean up split am/pm entries
            User_Input[i] = User_Input[i].strip()
            for r in cleanup_splitAMPM:
                User_Input[i] = User_Input[i].replace(r,'')
                User_Input[i] = User_Input[i].replace(r.upper(),'')
                
    User_Input[17] = User_Input[17].upper().strip()
    for r in cleanup_YN:
        # clean up y/n entries
        User_Input[17] = User_Input[17].replace(r,'')
        User_Input[17] = User_Input[17].replace(r.upper(),'')
        
    User_Input[12] = User_Input[12].upper()
    User_Input[13] = User_Input[13].upper()
                
                
###########################################################################################################################################################################  
#                 Function                      # 

def Column_Headers():
    # Create column headers for excel file of comboned PLC and GC
    global column_headers
    column_headers = []
    for value in User_Input_Info['PLC']:
        column_headers.append(value)
    for value in User_Input_Info['GC']:
        column_headers.append(value+' R.T')
        column_headers.append(value+' Area Counts')
        
        
###########################################################################################################################################################################  
#                 Function                      # 

def Create_Output_File(data_table, column_headers, out_address, start_date, end_date):
    # Create excel file and place in desired location
    
    # split dates to create string values to make file name
    Output_Address_StartDate = start_date.split('/')
    Output_Address_EndDate = end_date.split('/')
    
    # create string for file name
    out_filename = out_address + '\\' + 'PLC_GC_' + Output_Address_StartDate[0] + Output_Address_StartDate[1] + Output_Address_StartDate[2] \
                + '_' + Output_Address_EndDate[0] + Output_Address_EndDate[1] + Output_Address_EndDate[2] + '.xlsx'    
    
    #os.system('TASKKILL /F /IM Excel.exe')                                  # close excel    
    writer = pd.ExcelWriter(out_filename, engine='xlsxwriter')              # create excel file
    df = pd.DataFrame(data_table, columns=column_headers)                   # create dataframe for data collected
    df.to_excel(writer, sheet_name='Sheet1', header=False, index=False)     # add dataframe to excel file
    workbook = writer.book                                                  # variable for workbook file
    worksheet = writer.sheets['Sheet1']                                     # variabel for active sheet
    worksheet.write_row('A1',column_headers)                                # write headers to first row
    writer.save()                                                           # save and close in python
    os.startfile(out_filename)                                              # open excel file as excel window
        
    
#####################################################################################################################################################################

#            MAIN             # 

# Initialized with no error, will be change when performing error check
Error_Flag = False
        
# create user input window and waits for user to put in input        
User_Input_Window()

# if no input was inputed when sumbitted or window closed or quit end script
if not User_Input:
    sys.exit()
        
# clean up input entries of unwanted characters        
Cleanup_User_Input()
        
# create recall file for first call
Error_File()
        
Error_Detected = True        
while Error_Detected is True:
    # Continue to check for errors until none are detected
    Possible_Errors()
        
# create user input dictonary
User_Input_Data()

# get all plc files in time range
PLC_Files = Get_PLC_Files(User_Input_Info['SDate'],User_Input_Info['STime_24h'],User_Input_Info['EDate'],User_Input_Info['ETime_24h'],User_Input_Info['PLC'],User_Input_Info['PLC Address'])

# Based upon user desired only look through on channel log file or all log files in location
if User_Input_Info['GC AllFiles'] == 'N':
    GC_File = Get_GC_File(User_Input_Info['GC Channel'],User_Input_Info['GC Address'])
elif User_Input_Info['GC AllFiles'] == 'Y':
    GC_File = Get_All_GC_Files(User_Input_Info['GC Channel'],User_Input_Info['GC Address'],User_Input_Info['SDate'],User_Input_Info['STime_24h'],User_Input_Info['EDate'],User_Input_Info['ETime_24h'])

# creates dictonary list of time splits for checks in plc data collection
Split_Time_Input_Data()

# Get desired data from plc files within the time range wanted
PLC_Data = Collect_PLC_Data(PLC_Files, User_Input_Info['PLC'],User_Input_Info['SDate'],User_Input_Info['STime_24h'],User_Input_Info['EDate'],User_Input_Info['ETime_24h'],split_time_slots)

# get gc data from gc fils within time range
GC_Data = Collect_GC_Data(GC_File, User_Input_Info['GC'])

# combine the PLC and GC data together
Data = Combine_Data(PLC_Data,GC_Data)
    
# change dictonary data to data table list
Data_Table = Combine_Data_Table(Data)

# Sort the data table by date and time
Sort_Key = ['TIME']
Sort_Keys_Index = Sort_Key_Index(Sort_Key, User_Input_Info['PLC'])
Data_Table = Sort_Data_Table(Data_Table, *Sort_Keys_Index)

# Create column header of requested PLC and GC data
Column_Headers()

# Create excel file
Create_Output_File(Data_Table, column_headers, User_Input_Info['Out Address'], User_Input_Info['SDate'], User_Input_Info['EDate'])

# Create recall files for next use
Recall_Files()

# Indicate when program is done running before closing
print('\nComplete')
time.sleep(2)