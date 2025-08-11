# -*- coding: utf-8 -*-
"""
Created on Fri Dec  9 23:10:56 2022

@author: behiye
"""

import actr      # Imports the ACT-R module
import time    # Imports the time module
import random     # Imports the random module
global money  # Allows the 'money' variable to be accessed outside functions
global rightletter   # Allows the 'letter' variable to be accessed outside functions
global name
from threading import Thread
from time import sleep      # Used to calculate elapsed time
import xlsxwriter          # Used to write data to Excel
from xlwt import Workbook
from openpyxl import load_workbook
from openpyxl import Workbook
import pandas as pd
import numpy as np


 ## Defining variables ##
start=0
result=0
money = 0
newclick=0
newclick1=0
newclick3=0
newclick4=0
newclick5=0
count=0
trial=1
block=1
p1=45 # Number of trials in the first stage = 45
p2=90 # Number of trials in the second stage = 90 (45+45)
p3=135 # Number of trials in the second stage = 135 (90+45)
row=1
column=1
click_time=[]
min_value_list=[]
total=0
avg_time=0
global sleep_duration     # Allows the 'sleep_duration' variable to be accessed outside functions
global newRowLocation

def main():   #All operations are included in the main function.
   global sleep_duration
   global rightletter
   global leftletter
   global row1
   global row2
   global money
   
   # Variables for positions on the screen #
   x=0
   y=0
   xoffset=(1280-800)/2
   yoffset=(720-350)/2
   def get_max_row_column(df, sheet_name):
    max_row = 1
    max_col = 1
    for sh_name, sh_content in df.items():
        if sh_name == sheet_name:
            max_row = len(sh_content) + 1
            max_col = len(sh_content.columns)
            break
    coordinates = {'max_row': max_row, 'max_col': max_col}
    return coordinates

   #Information about the Excel file is defined
   val = input("Please enter your excel file name: ")
   print(val)
   names = [val]
   for name in names:
    wb = Workbook()
    wb.save('{0}.xlsx'.format(name))
    wrkbk = load_workbook('{0}.xlsx'.format(name))
    ws = wrkbk['Sheet']

   def timer():
        global sleep_duration
        global left_button
        global trial
        global row
        global newclick3
        global newclick4
        global newclick5
        global newRowLocation
        global click_time
        global time_diff
        global IS
        global f
        global total
        global start
        global real_time_start
        global real_time_end
        global money
        start=0
        total=0
        f=0
        IS=[]
        time_diff=0
        sleep_duration = 0 
        count=0
        min_val=[]
        min_value_list=[]
        IS.clear()
        trial_dur=10200
        b11=0
        a11=0
        a3=0
        b3=0
        a2=0
        b2=0
        real_time_start=0
        real_time_end=0
        
      
        while sleep_duration < trial_dur: # if the duration is less than 13 seconds;
            start_time = time.time()
            print("The start time in human form", time.ctime(start_time))
            real_time_start=time.ctime(start_time)
            print(f"the time is {sleep_duration}")  # Print the elapsed time
            wait_sec=1200*0.001
            print(f"TRIAL:{trial}")

            #### Loop required to eliminate deviations ####
            if start==0:  # To run only once at the beginning
               start=1    # Prevent restart
               for rnd in range(11):  # Button visibility time is 1200ms, 11 times makes 13200ms, so we created a list of 11 random numbers for waiting
                  IS.append(random.randrange(500,2000)) # Generated random numbers for waiting
               for top in range(11): # Sums the numbers in the list
                  total=total+IS[top]
                  if total+(top+1)*1200>=13000: # Stops as soon as the total of the list numbers and the button's waiting time of 1200ms exceeds 13000ms
                     diff=(10200-(total+(top+1)*1200))/(top) # top listedeki her bir elemanı temsil ediyor, listedeki elemanların her birine 1200ms bekleme süresi ekleniyor.)
                     break 
               for rnd1 in range(top):
                  IS[rnd1]=IS[rnd1]+diff+IS[top]/top # When total exceeds 12500, the difference is divided by the number of elements and subtracted from each (adding because difference is negative). IS[top]/top is added to other elements to avoid last wait
               IS[top]=0 # Set last delay to zero to avoid final wait
               IS[0]=IS[0]-100 # Below, we delayed so the letter appears 100ms later, subtracting from time
               time.sleep(0.1)# We delayed at the start so the letter appears 100ms later
            ISI=IS[f]*0.001 # Multiplies all list elements by 0.001
            f+=1 # Index for accessing elements in the list sequentially
            
            newRowLocation = ws.max_row +1
            a11=time.time()
            rightside() # Start the right-side task
            b11=time.time()           
            time.sleep(wait_sec)        
            image9=actr.add_image_to_exp_window(window,text="",action='addition2',file="gri3.gif",x=985, y=310, height=120,width=120)           
            if sleep_duration>=4900 and newclick3>0: # If time equals or exceeds 7 seconds
                a1=time.time()
                leftside()   # Start the left-side task
                image20=actr.add_image_to_exp_window(window,text="",action='test',file="gri3.gif", x=630, y=75, width=150, height=60)
                b1=time.time()
                time.sleep(wait_sec-(b1-a1))
                image10=actr.add_image_to_exp_window(window,text="",action='addition3',file="gri3.gif",x=295,y=310,width=120,height=120)           
 
            a1=time.time()    
            
 # Texts to be written into Excel # 
            ws.cell(column=1, row=1, value='RIGHT TASK')  
            ws.cell(column=2, row=1, value='ACCURACY')
            ws.cell(column=3, row=1, value='LEFT TASK')
            ws.cell(column=4, row=1, value='ACCURACY')
            ws.cell(column=5, row=1, value='SCORE')
            ws.cell(column=6, row=1, value='CLICK TIME')
            ws.cell(column=7, row=1, value='MINIMUM CLICK TIME')
            ws.cell(column=8, row=1, value='AVERAGE')
            ws.cell(column=13, row=1, value='REAL TIME START')
            ws.cell(column=14, row=1, value='REAL TIME END')
            ws.cell(column=15, row=1, value='TRIAL')
            ws.cell(column=5, row=newRowLocation, value=money)
            ws.cell(column=13, row=newRowLocation, value=real_time_start)
            ws.cell(column=15, row=newRowLocation, value=trial)
            
            if newclick5>0 or newclick4>0 or newclick3>0:  # When 'Test' button is clicked
               ws.cell(column=6, row=newRowLocation, value=sleep_duration)  # Write the time the button was clicked to Excel
               dev=sleep_duration-7000
               if dev<4900:
                  dev=abs(dev)
                  click_time+=[dev]
                  print(click_time)
               newclick5=0
               newclick4=0
            wrkbk.save(filename='{0}.xlsx'.format(name))
            b1=time.time()
            if (ISI-(b1-a1)-(b11-a11))<0: # Delays are removed from ISI. If this value is less than zero, we wait zero seconds because there will be no negative delay.
               time.sleep(0)
            else:
               time.sleep(ISI-(b1-a1)-(b11-a11)) # If not negative, wait for that duration
               newclick4=0
            wrkbk.save(filename='{0}.xlsx'.format(name))
            b1=time.time()
            if (ISI-(b1-a1)-(b11-a11))<0:
               time.sleep(0)
            else:
               time.sleep(ISI-(b1-a1)-(b11-a11)) # If not negative, wait for that duration
               
            sleep_duration+=(ISI+wait_sec)*1000
            end_time = time.time()
            print("The end time in human form", time.ctime(end_time))
            real_time_end=time.ctime(end_time)
            time_diff+=end_time-start_time
        if sleep_duration>=trial_dur and trial!=p1 and trial!=p2 and trial!=p3:  # When each trial is completed (except 45, 90, and 135)
            real_time_end=time.ctime(end_time)
            ws.cell(column=14, row=newRowLocation, value=real_time_end)
            newclick=0
            newclick1=0
            actr.clear_exp_window(window)  # Clear the screen
            print("timer completed")
            actr.add_text_to_exp_window(window, text="Yüksek Kazanç aşamasının sonu", x=580, y=330, font_size=20)
            sleep(2) # Keep the end-of-phase message on the screen for 2 seconds
            newclick=0
            newclick1=0
            trial=trial+1  
        elif sleep_duration>=trial_dur and trial==p1: # When the first phase ends
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           actr.clear_exp_window(window) # Clear the screen
           newclick=0
           newclick1=0
           actr.add_text_to_exp_window(window, text="1.aşamanın sonu", x=580, y=330, font_size=20)
           sleep(2)
           trial=trial+1
        elif sleep_duration>=trial_dur and trial==p2: # When the second phase ends
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           actr.clear_exp_window(window)
           newclick=0
           newclick1=0
           actr.add_text_to_exp_window(window, text="2.aşamanın sonu", x=580, y=330, font_size=20)
           sleep(2)
           trial=trial+1
        elif sleep_duration>=trial_dur and trial==p3: # When the third phase ends
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           actr.clear_exp_window(window)
           newclick=0
           newclick1=0
           actr.add_text_to_exp_window(window, text="3.aşamanın sonu", x=580, y=280, font_size=20)
           actr.add_text_to_exp_window(window, text="Çalışma sona ermiştir. Katıldığınız için teşekkürler.", x=400, y=360, font_size=20)
           sleep(4)
           trial=trial+1
        if sleep_duration>=trial_dur:
           newclick3=0  # To reset 'Test' in every trial
           newclick=0
           newclick1=0
           if len(click_time)!=0:
              min_val=min(click_time)
              print(min_val)
              click_time=[]
              ws.cell(column=7, row=newRowLocation, value=min_val)
              ws.cell(column=8, row=2, value='= AVERAGE(G2:G5000)')
              if trial>p1 and trial<p2:
                  ws.cell(column=9, row=1, value='a-b minimum')
                  ws.cell(column=9, row=newRowLocation, value=min_val)
                  ws.cell(column=10, row=2, value='= AVERAGE(I2:I5000)')
                  ws.cell(column=10, row=1, value='ORT(a-b)')
              if trial>p2 and trial<p3:
                  ws.cell(column=11, row=1, value='b-c minimum')
                  ws.cell(column=11, row=newRowLocation, value=min_val)
                  ws.cell(column=12, row=2, value='= AVERAGE(K2:K5000)')
                  ws.cell(column=12, row=1, value='ORT(b-c)')
        if trial<=p3: # When the trial count is less than 135
            clear() # Run the clear function
        else:
             actr.close_exp_window(window) # Close the window when all stages end
   def leftside():# addition function
       global money
       global test
       global sample
       global newclick
       single_dig=random.randint(1,9)  # For single-digit numbers
       double_dig=random.randint(10,99) # For double-digit numbers
       add=random.randint(1,9)
       false_add=random.randint(10,200)
       addition=double_dig+single_dig
       strTop = f'{double_dig}''+'f'{single_dig}''='f'{addition}'
       strTop2= f'{double_dig}''+'f'{add}''='f'{false_add}'
       sample=['1', '2']
       test = np.random.choice(tuple(sample), p =[0.5, 0.5])
       print(test)
       actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
       ws.cell(column=3, row=newRowLocation, value=test)
       if test=="1":
           addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition1', x=295, y=310, width=100, height=90)
       if test=="1" and newclick>0:
           money=money+100
           print(money)
           click=0
           newclick=0
           actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
           ws.cell(column=4, row=newRowLocation, value="doğru")
       elif test=="2" and newclick>0:
           addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition1', x=295, y=310, width=100, height=90)
           ws.cell(column=4, row=newRowLocation, value="yanlış")
           print(money)
       elif test=="1" and newclick==0:
          ws.cell(column=4, row=newRowLocation, value="miss")
          print(money)
   def test():  # Function written for the 'Test' button
      # global dnm
      global money
      global newclick3
      global newclick4
      global newclick5
      if sleep_duration<4900 and money!= 0: # If less than 7 seconds have passed and 'Test' is clicked
          newclick4=newclick4+1
          money=money-10 # 10 points are deducted from the score
          print(money)
          actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50, width=90,color='white') # Score is displayed
      if sleep_duration>=4900:
             newclick3=newclick3+1
             newclick5=newclick5+1
             
# Functions written to indicate that buttons have been clicked (for button actions)#
   def addition():
          global newclick1
          newclick1=newclick1+1   
   def addition1():
          global newclick
          newclick=newclick+1
   def addition2(self, self1):
       global newclick1
       newclick1=newclick1+1
   def addition3(self, self1):
       global newclick
       newclick=newclick+1

   def rightside():# addition function
       global money
       global sample
       global newclick1
       global sleep_duration
       single_dig=random.randint(1,9)  # For single-digit numbers
       double_dig=random.randint(10,99) # For double-digit numbers
       eklenen=random.randint(1,9)
       false_add=random.randint(10,200)
       addition=double_dig+single_dig
       strTop = f'{double_dig}''+'f'{single_dig}''='f'{addition}'
       strTop2= f'{double_dig}''+'f'{eklenen}''='f'{false_add}'
       sample=['1', '2']
       test = np.random.choice(tuple(sample), p =[0.5, 0.5])
       print(test)
       ws.cell(column=1, row=newRowLocation, value=test) 
       actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50, width=90, color='white')

       if test=="1":
           addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition', x=985, y=310, width=100, height=90)
       if test=="1" and newclick1>0:
           money=money+30
           print(money)
           newclick1=0
           actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
           ws.cell(column=2, row=newRowLocation, value="doğru")    
       elif test=="2":
           addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition', x=985, y=310, width=100, height=90)
           print(money)
           newclick1=0
       elif test=="2" and newclick1>0:
          ws.cell(column=2, row=newRowLocation, value="yanlış")
          newclick1=0
          print(money)
       elif test=="1" and newclick1==0:
          ws.cell(column=2, row=newRowLocation, value="miss")
          print(money)
       
   def clear():  # Function defining shapes and texts to appear on the screen
       clear=actr.clear_exp_window(window) # Clears the screen
       timer_thread = Thread(target=timer)
       timer_thread.start()
       global sleep_duration 
       global avg_times
       global row1
       global row2
       global col
       global newRowLocation
       actr.add_button_to_exp_window(window, text="0", action='x', x=665, y=330, height=50,width=90,color='white') # Allows the score to change
       money1=actr.add_text_to_exp_window(window, text="Puan", x=685, y=300, font_size=18) # Adds 'Score' text to the window
       
       ## The squares where the alerts will appear are placed ##
       image1=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=120,y=150,width=11,height=450) 
       image2=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=122,y=150,width=455,height=11)
       image3=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=572,y=150,width=11,height=450)
       image4=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=122,y=595,width=460,height=11) 
       image5=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=810,y=150,width=11,height=450)
       image6=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=812,y=150,width=455,height=11)
       image7=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=1260,y=150,width=11,height=450)
       image8=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=812,y=595,width=460,height=11)
       earn=actr.add_text_to_exp_window(window, text="Yüksek Kazanç", x=250, y=120,font_size=20)  # Yüksek Kazanç metni eklenir.
       spend=actr.add_text_to_exp_window(window, text="Düşük Kazanç", x=990, y=120, font_size=20)  # Düşük Kazanç metni eklenir.
       test_button=actr.add_button_to_exp_window(window, text="Test Et", action='test', x=630, y=75, width=130, height=40)
       
        ## Block numbers are printed for the first stage ##
       if trial<=9:
          block=1
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>9 and trial<=18:
          block=2
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>18 and trial<=27:
          block=3
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>27 and trial<=36:
          block=4
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>36 and trial<=45:
          block=5
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
        
        ##Block numbers are printed for the second stage##
       elif trial>45 and trial<=54:
          block=1
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>54 and trial<=63:
          block=2
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>63 and trial<=72:
          block=3
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>72 and trial<=81:
          block=4
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>81 and trial<=90:
          block=5
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       
        ##Block numbers are printed for the third stage##
       elif trial>90 and trial<=99:
          block=1
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>99 and trial<=108:
          block=2
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>108 and trial<=117:
          block=3
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>117 and trial<=126:
          block=4
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)
       elif trial>126 and trial<=135:
          block=5
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (block), x=1100, y=650, font_size=18)     

   # Commands required for button actions   
   actr.add_command("clear", clear, "Closes the button window.")
   actr.add_command("test", test,  "Subtracts 10 from the Money value")
   actr.add_command("addition", addition, "Adds 100 to the Money value")
   actr.add_command("addition1", addition1, "Adds 30 to the Money value")
   actr.add_command("leftside", leftside, "Adds 100 to the Money value")
   actr.add_command("rightside", rightside,"Adds 30 to the Money value")
   actr.add_command("addition2", addition2, "Increases/decreases the score.")
   actr.add_command("addition3", addition3,"Increases/decreases the score.")
   
  
    ## First window: Instructions are provided in this window
   window = actr.open_exp_window("Deney", visible=True, width=1700, height=760) # Opens a window named 'Experiment'
   son1=actr.add_text_to_exp_window (window, text="Şimdi asıl göreve başlamak için aşağıdaki 'Göreve Başla' butonuna tıklayınız.",
                                                   x=225, width=400,
                                                   y=280, font_size=22)
   son2=actr.add_text_to_exp_window (window, text="Unutmayın sol tarafta görev gelebilmesi için 7 saniyenin geçmiş olması ve ",
                                                   x=225, width=400,
                                                   y=350, font_size=22)
   son3=actr.add_text_to_exp_window (window, text="'Test-Et' butonuna tıklamanız gerekmektedir.",
                                                   x=450, width=400,
                                                   y=400, font_size=22)
   start_button3=actr.add_button_to_exp_window(window, text="Göreve Başla", x=620, y=470, action='clear', height=70, width=150, color='gray')

 
if __name__ == "__main__":
    global sleep_duration
    main()
    
    
    

