#THE ACTUAL PROGRAM
#import sys
#print("PYTHON PATH:", sys.executable)

#import path
from pathlib import Path
#Import fitz to enable us access the contents of the pdf
import fitz
import pymupdf
#To access the contents and deal with exel 
import openpyxl
#To decrypt the excel file using th password of the file from the terminal here
import msoffcrypto


#FUNCTIONS

#Function to find the header row especially in excel as the appenix is taken as header row

def find_header_row(rows,max_scan = 15):

    #The header keywords
    header_keywords = {"s/n","sn","description","item","qty","quantity","unit","units","price","amount","rate","total"}

    #The score and the ranking on the rows



    best_row_index = 0
    #The variable for storing how many keywords that row has
    best_score = -1

    #Next we scan through all the  rows and assign them an index for easy retrieval
    for i,row in enumerate(rows[:max_scan]):

        #Check for empty rows and skip them 
        if not row:
            continue

        #Create  a  list where the rows are stored tht is the oes that are non empty and void of white space 

        #Its in lowercase to enable us easily identify it by the keywords

        #local variable deefined inside this funcion

        cleaned_cells  = [str(cell).strip().lower() for cell in row if cell is not None and str(cell).strip() != ""]

        #Checks all the rows and skips the one that has either one or zero occupied cell cus its probably a header row


        if len(cleaned_cells) < 2:
            continue


        #Next we calculate how many points each row should have based on how many cells contain keywords

        keywords_identifier = sum(

            #Scans through every cell in iist
            1 for text in cleaned_cells

            #To check the keywords per cell

            if any (kw in text for kw in header_keywords)
        )


        #Now its time tofigure out te score for each row 

        # The keyword identifier metric is the most important to avoid the wrong row winning based on number of cleaned rows and being named th eheader row wrongly 

        score = (keywords_identifier * 10) + len(cleaned_cells)

        #Now that thye have all gottentheir scores for each of the rows we need to assign the best score index accordingly

        if score > best_score:
            
            #Assign the score to  best score

            best_score = score

            #Assign the best index to the index of the row of the best score which would be i

            best_row_index = i

         #We return the index of the higheest scoring row 

        return best_row_index



#Now we create another function to take care of empty cells in header rows and also the cells and  clear the /n and tab spaces in it

def clean_header_rows(header_row):
    #Checks through each cell ensuring  the empty cells  with data under them in the excel sheet
    #local variable deefined inside this funcion

    cleaned_cells = []

    #loops through every cell in the header row 

    for col in header_row:
        #This  is done so the empty cells are not left out

        if col is None:
            cleaned_cells.append(None)
        
        else:
            #How it handles the non - empty cells
            
             
            #This one here cleans up all the spaces after converting the col to a string it then it strips all the tabe and ew line spaces but adds back the words back
            cleaned_cells.append(" ".join(str(col).split()))

    return cleaned_cells

        

    















#The almighty dictionary that contains everything (tables) identified by the filename(key) and where the tables inside are list of rows(dictionaries)

almighty_dictionary = {}

#Step 1 : Accept input of the file directory
print("This aplication helps you to copy data from pdf into excel files")
#Enter the folder location
folder_location = input("Enter the folder location")
#strip of quotation marks in case gotten by copy as path 
folder_location = folder_location.strip('"')
#assingns the file in the path to an object
folder = Path(folder_location)

#Go through every pdf file in the doument,only pdf files
#In order to go throught the files an figure out te pdf we'l use .suffix (pathlib for gettg the file extensions)

#OPENING AND ACCESSING THE MASTER EXCEL FILE
#Getting input of the excel file path 


excel_file_path = input("Enter the path of the excel file")


#sometimes windows adds quotation marks to the  copied path so we ned to strip it in this case
excel_file_path = excel_file_path.strip('"')

#to make excel file object

excel_filepath_object = Path(excel_file_path)

#We have to declare or rater iitialise vendor workbook variable as none in the begining cus it is created in a nested condition and is called outside that condition , so to avoid error if the codition isn'nt fuffilled for it tobe caled so as to avoid error 

vendor_wrkbook = None 



#the condition loop to determine if the path and file really exists

#The list of dictionaries(rows) that will contain all the rows therefor becoming a table  will contain for oth pdf and excel files
structured_table = []


if excel_filepath_object.exists():
    #make the excel workbook
    excel_workbook = openpyxl.load_workbook(excel_filepath_object)

    #Print activated
    print("The file exists and has been activated")
else:
    print("File does not exists")








#Conditiona loop to determine if the workbok is a one sheet workbook or more than one sheet
#gets sheet names
sheet_names = excel_workbook.sheetnames

#if loop if the number of sheets is one

if len(sheet_names) == 1:
    #make the one and only worksheet active
    worksheet = excel_workbook.active
    print("Only one sheet found")
else:
    #Specifies the exact sheet you want to access
    target_sheet = input("Enter the exact name of the sheet you want to deal with right now")
    #Assign it to the worksheet 
    if target_sheet in sheet_names:
        #it will make the entered sheet the target sheet
        print("recognised the sheet in the excel workbook")
        
        worksheet = excel_workbook[target_sheet]
    else:
        # I foresee the major error will be spelling
        print("Check the spelling ensure its 100 percent  accurate")
        #Ensures a sheet beomes active like a fallback plan 
        worksheet = excel_workbook.active



#FOR THE EXCEL VERSIONS OF FILES
print("We are handling the excel files now")
for file in folder.iterdir():
    #we create a new file list so that for every file will have a bran dnew list assigned to them

    file_list = []

    #We will put the exce files in an array so they are accessed one after the other than using 'or'
    if file.suffix.lower() in [".xlsx",".xls",".xlsb"]:


    #".xlsx" or ".xls" or ".xlsb": We cant ue this as python regards every non-empty string as True so thatwas why it read word files and all other kind of files too
        
        #these above are excel file extensions since 2010
        #gives filename without extension
        filename = file.stem
        #splits the name of the file using underscore
        

        vendor_name = filename.split("_")[0] if "_" in filename else filename
        #the if was done so that incase the file doesnt have an undercore

        #Make import msoffcryptoimport msoffcrypto
        #We would use try and exept in case the fie st accessible so we can continue the process
        try:
            
            #decrpyt the file if passwrded
            #For excel files we need to open n binary read mode

            #fp is here is file pointer and name givn to file binary mode , the file is essential stred as object fp for manipuation

            with open(file,"rb") as fp:#'rb is binary read mode
                msf = msoffcrypto.OfficeFile(fp)
                #msf is microsof file

                #To check if file is passwrded/encrypted still under the open excl file
                if msf.is_encrypted():
                    print("File is passworded")

                    #Enter the password and ore it as excel password
                    print(vendor_name)
                    excel_password = input("Enter the password for the file")

                    #Uses the pssword given to generate the decryption key 
                    try:

                        msf.load_key(password=excel_password)

                        #We have to create a temporary file that we can work with because we can't directly access the encryted file

                        import tempfile

                        with tempfile.NamedTemporaryFile(delete=False,suffix=".xlsx")as tmp:
                            #delete =false he file should'nt be deleted 
                            #The temp file is assigned a new name
                            temp_filename = tmp.name

                            #Opens the excel file in write binary mode

                        with open(temp_filename,"wb") as decrypted_file:

                            #copies the data into a temporary file for access
                            msf.decrypt(decrypted_file)

                            #access the temp excel file 

                        vendor_wrkbook = openpyxl.load_workbook(temp_filename,data_only=True)

                        print("Successfully loaded file")

                        #In case of an error to prevent lagging
                    except Exception as pw_error:
                        print("Wrong password or decrpytion failed")

                        continue
                else:
                    print("File is not passworded")
                    vendor_wrkbook = openpyxl.load_workbook(file,data_only=True)





            






            #to enabe and accss the active worksheet
            #We  would count the number of sheetnames using the 'sheet_names" method

            if len(vendor_wrkbook.sheetnames) == 1:
                #Remeber len is to count and nothing logical should be inside
                #Assign the active worksheet to the variable vendor worksheet

                vendor_worksheet =  vendor_wrkbook.active
            else:
                #It means is the worksheets are more than one it deal with the active one 
                vendor_worksheet = vendor_wrkbook.active
            

            #NEXT STEP IS TO EXTRACT THE TABLE FROM THE FILE ITERMS OF ROWS
            #store the rows from the table and store each row as a list

            excel_rows = list(vendor_worksheet.iter_rows(values_only=True))
            #The values_only = true endures only values are reognisd not their formulas

            #We have to now seerate the rows into header and other rows

            if len(excel_rows) > 1:
                #Remeber len is to count and nothing logical should be inside

                #We need to call the funtions

                #This one gets the index of th header row for us 

                header_index = find_header_row(excel_rows)

                #Now we use the index to get the actual header row we call the next function

                header = clean_header_rows(excel_rows[header_index])

                #So now the other rows become from after the header row to the end 


               
                other_rows = excel_rows[header_index + 1:]

                #Accesss the rows one by one and processes them

                for row in other_rows:
                    #This goes through the rows and ensres to skip the empty ones to avoid ny roadblock
                    if not any (row):
                        continue
                
                #STORE THE TABLE IN  A DICTIONRY
                    #make the table into a dictionary where the header row is the key

                    row_dict = dict(zip(header,row))

                    # so now we need to append all the rows to the file list
                    file_list.append(row_dict)


                #We now need to append the list(tables) to the almighty dictionary

                almighty_dictionary[filename] = file_list 







            
        except Exception as e:
            print("File Error")






        


#FOR PDF VERSIONS OF THE FILES

#For loop to go through every file
for file in folder.iterdir():
    if file.suffix.lower() == ".pdf":
        #.lower is added ust in case the pdf was saved in uppercse so it sves it there first
        # Save file name so we can use it as the vendor identifier
        #filename = file.name   gives filename with extension
        #file.stem gives filename without extension

        
        filename = file.stem

        # Save vendor name but b splitting the string so i can extract the company name
        vendor_name = filename.split("_")[0]  # So with  this it takes the LHs of the split


        #Step 2 : Open pdf from the location given an dhen read the contents of the file and extract if needed ito the program
        #Use the file as the location
        opened_pdf = fitz.open(file)
        #prints the document object bu-t not the contents to do this loop as page and .get_text()

        #To enable us access passworded files
        #Using .needs_pass

        if opened_pdf.needs_pass:#Checks if it needs password to access the pdf
            print("It is password protected")

            #Enter the password
            pdf_password = input("Enter the correct pdf password for "+ filename)


            #Authenticate the password using .aunthenticate
            auth_code = opened_pdf.authenticate(pdf_password) #if password is correct should return a value greater than 0.

            #handles wrong password
            if auth_code <= 0:
                print("you entered the wrong password,check the letters case ")

                continue#skips th file if password is wrong and moves over to the next file, but if i used break it would have just stopped the whole loop accross all the files
            else:
                    print("The file is open ")


            



        #loop through all pages individual in the table
        for page in opened_pdf:
            #find and store table objects per page
            tables = page.find_tables()

            #Sometimes the stuff might ot autmatically detect the tables so we use this method to manually detect

            if  not tables:
                tables = page.find_tables(vertical_strategy = "text",horizontal_strategy = "text")
                
            #Loop through individual tables
            for table in tables:
                #data in table is stored in list of lists called data , and this data list stores all the tables as list too
                extracted_table_data = table.extract()

                #Now we need the computer to check if the row is empty r if has only the header row so it can skip it

                if not extracted_table_data or len(extracted_table_data) < 2:
                    continue


                #we  have to print the tables indicating page number and filename 
                filename = file.name
                pagenum = page.number + 1

                print(filename)
                print(pagenum)
                

                #We print data, if we print data [0] it will print only the first row of every table
                #data here is the data in the tables
                #print(extracted_table_data)
                print("\n")
                #extracted_table_data[0][1] : this refers to  the first row of  the table and then also  the first item on the first row of the table

                
                
                #Save the header of the table as a diffrent list

                #We call the function to get the header row 

                header_index = find_header_row(extracted_table_data)
                #Next we use the headr index to find the  correct row to be used as the header row 

                header =  clean_header_rows(extracted_table_data[header_index])
                #Save the rows of the data in a diffrent excel file

                #the other rows wil involve from  the header row  down
                
                other_rows = extracted_table_data[header_index + 1:] # this meas save form the second row , exclusind header row into rows , you can also use [1:-1]
                #The next step is to match the elements of the first list to the elemnts of the secod list so that they becoe linked

                # for this we use zip

                #zip returns a zip object though it combines the list so to make the header a key , we need to convert to a dicionary for this we use dict
                #dictionary_table = dict(zip(header,rows))

                #print(dictionary_table)


                #CANT USE ZIP , CUS IT WAS RETURNING A DICTIONARY OF LISTS , MATCHING HEADER CELLS TO ENTIRE ROWS NOT SECIFIC ITEMS
                #SO NOW WE HAVE TO CREATE LIST OF DCITIONARIES

                

                #We initialse the list to be new every table and not every page

                file_list = [] 
                 

                #we use the for loop to access each of the rows in the list of lists 'extracted_table_data'
                for row in other_rows:
                    #here the hadre items are matched to exactly one item on the row
                    row_dict = dict(zip(header,row))

                    # so now we need to append all the rows to the file list
                    file_list.append(row_dict)

                #So now we need to add it to the amighty dictionary

                almighty_dictionary[filename] = file_list

                    


                #Print the table now as structued table but not in 'for' loop as the loop chage th cotentst of the structured table it updated it
#To enable the program iterate over all the components of the structured table and print  it out both excel an pdf
#print(almighty_dictionary)  we cant use this cus it rints it out s disorganised

#So the organised version
print("\n---FINAL STRUCTURED TABLES---")

#The for loop that scans through all the tables and rows in those tables
# The .items ensures it takes note of both the key and the value in the program

for filename,file_list in almighty_dictionary.items():
    #We use the fstring along with the cury braces iside the print statement so as to avoid concatenation

    #So now we print the filename for each of the files using fstring

    print(f"\nThe vendor/filename is {filename}")


    #The number of rows extracted 
    print(f"\n The number of rows per table is {len(file_list)}")

    #This prints every table individually as a list of dcitionaries 

    print(file_list)
    

    #To enable us print out every row in the table

    





                



                
 

                
                
                


