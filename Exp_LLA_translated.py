# -*- coding: utf-8 -*-
"""
Created on Sun Apr  3 00:50:51 2022

@author:
"""

import actr      #Import the ACT-R module
import time    #Import the time module
import random     #Import the random module
global money  #Make "money" accessible outside functions (global)
global rightletter   #Make "rightletter" accessible outside functions (global)
global name
from threading import Thread
from time import sleep      #Used to measure elapsed time
import xlsxwriter          #Used to write data to Excel
from xlwt import Workbook
from openpyxl import load_workbook
from openpyxl import Workbook
import pandas as pd
import numpy as np

  ##Assign initial values to variables##
start=0
result=0
money = 0
newclick=0
newclick2=0
newclick3=0
newclick4=0
newclick5=0
count=0
click=0
click1=0
trial=1
block=1
p1=45 #Number of trials in phase 1=45
p2=90 #Number of trials in phase 2=90 (45+45)
p3=135 #Number of trials in phase 2=135 (90+45)
click_times=[]
row=1
column=1
global sleep_duration     #allows access to the #sleep_duration variable outside of the function.
global newRowLocation
#sheet = workbook.add_worksheet("Results")  #Define the worksheet name. 
def main():   #all operations are included in the main function.
   global sleep_duration
   global rightletter
   global leftletter
   global row1
   global row2
   sample_set = ['A', 'B']    #Provide the list of letters   
   rightletter = np.random.choice(tuple(sample_set), p =[0.5, 0.5])  #Randomly select a letter for the right-side task
   
   #Position variables for on-screen elements#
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
        global click_times
        global time_diff
        global intervals_ms
        global f
        global total_sum
        global start_flag
        global real_time_start
        global real_time_end
        global money
        start_flag=0
        total_sum=0
        f=0
        intervals_ms=[]
        time_diff=0
        sleep_duration = 0 
        count=0
        min_val=[]
        min_value_list=[]
        intervals_ms.clear()
        trial_dur=11200
        b11=0
        a11=0
        a3=0
        b3=0
        a2=0
        b2=0
        real_time_start=0
        real_time_end=0
            
        while sleep_duration < trial_dur: #While elapsed time is less than the trial duration;
            start_time = time.time()
            print("The start time in human form", time.ctime(start_time))
            real_time_start=time.ctime(start_time)
            print(f"the time is {sleep_duration}")  #Print elapsed time            
            wait_sec=1200*0.001
            print(f"TRIAL:{trial}")

            ####Loops to distribute intervals and reduce timing drift####
            if start_flag==0:  #Run once at the beginning
               start_flag=1    #Prevent it from running again 
               for rnd in range(11):  #Generate 11 random delays (ms) so that, with 1200 ms each, the total fits within the target duration
                  intervals_ms.append(random.randrange(500,2000)) # Generate random delays (ms)
               for top in range(11): #Sum the numbers in the list
                  total_sum=total_sum+intervals_ms[top]
                  if total_sum+(top+1)*1200>=13000: #Stop when cumulative random delays + 1200 ms per display exceed 13000 ms
                     difference_ms=(11200-(total_sum+(top+1)*1200))/(top) #top represents each element in the list, and a 1200ms wait time is added to each element in the list.
                     break 
               for rnd1 in range(top):
                  intervals_ms[rnd1]=intervals_ms[rnd1]+difference_ms+intervals_ms[top]/top #When the total exceeds 12500, the difference_ms is divided by the number of elements and subtracted from each element. (We add them up because difference_ms is a negative number.) We add intervals_ms[top]/top to the other elements in the list to avoid the last wait.
               intervals_ms[top]=0 #Zero the last delay to avoid an extra wait
               intervals_ms[0]=intervals_ms[0]-100 # Subtract 100 ms because the first letter appears after 100 ms
               time.sleep(0.1)#Wait 100 ms before showing the first letter                       
            interval_sec=intervals_ms[f]*0.001 #Convert milliseconds to seconds              
            f+=1 #Advance the index into the intervals list
            
            newRowLocation = ws.max_row +1
            if sleep_duration!=0 and trial<=p2:
                a11=time.time()
                rightside() #Start the right-side task
                b11=time.time()           
                time.sleep(wait_sec)        
                image9=actr.add_image_to_exp_window(window,text="",action='letterbutton3',file="gri3.gif",x=985, y=310, height=120,width=120)           
            if sleep_duration>=5800 and newclick3>0 and trial<=p2: #if duration is equal to or greater than 7
                a1=time.time()
                leftside()   #Start the left-side task
                image23=actr.add_image_to_exp_window(window,text="",action='test',file="gri3.gif", x=630, y=75, width=150, height=60)
                b1=time.time()
                time.sleep(wait_sec-(b1-a1))
                image10=actr.add_image_to_exp_window(window,text="",action='letterbutton4',file="gri3.gif",x=295,y=310,width=120,height=120)
            if sleep_duration!=0 and trial>p2:  # If timing has started (sleep_duration != 0) 
                a2=time.time()
                rightside2()   #Start the right-side task
                b2=time.time()
                time.sleep(wait_sec-(b2-a2))
                image12=actr.add_image_to_exp_window(window,text="",action='addition2',file="gri3.gif",x=985, y=310, height=120,width=120) 
            if sleep_duration>=5800 and newclick3>0 and trial>p2: #if duration is equal to or greater than 7
                a3=time.time()
                leftside2()   #Start the left-side task
                image24=actr.add_image_to_exp_window(window,text="",action='test',file="gri3.gif", x=630, y=75, width=150, height=150)
                b3=time.time()
                time.sleep(wait_sec-(b3-a3))
                image13=actr.add_image_to_exp_window(window,text="",action='addition3',file="gri3.gif",x=295, y=310, width=120, height=120)
            #Define Excel headers#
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
            if newclick5>0 or newclick4>0:  #When the "Test" button is clicked  
                  newclick5=0
                  newclick4=0
            wrkbk.save(filename='{0}.xlsx'.format(name))
            b1=time.time()
            if (interval_sec-(b1-a1)-(b11-a11)-(b3-a3)-(b2-a2))<0: #interval_sec'dan gecikmeleri çıkartıyoruz. eğer bu değer sıfırdan küçükse negatif bekleme olmayacağı için sıfır saniye bekletiyoruz.
               time.sleep(0)
            else:
               time.sleep(interval_sec-(b1-a1)-(b11-a11)-(b3-a3)-(b2-a2)) #Otherwise, wait the remaining time
               
            sleep_duration+=(interval_sec+wait_sec)*1000
            end_time = time.time()
            print("The end time in human form", time.ctime(end_time))
            real_time_end=time.ctime(end_time)
            time_diff+=end_time-start_time
            print("sleep_duration",sleep_duration)
            print("time_diff",time_diff*1000)
        if sleep_duration>=trial_dur and trial!=p1 and trial!=p2 and trial!=p3:  #At the end of each trial (except 45, 90, 135)
            real_time_end=time.ctime(end_time)
            ws.cell(column=14, row=newRowLocation, value=real_time_end)
            actr.clear_exp_window(window)  #Clear the screen
            print("timer completed")
            actr.add_text_to_exp_window(window, text="Yüksek Kazanç aşamasının sonu", x=580, y=330, font_size=20)
            sleep(2) #Display the end-of-phase message for 2 seconds
            trial=trial+1  
        elif sleep_duration>=trial_dur and trial==p1: #When phase 1 ends
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           actr.clear_exp_window(window) #Clear the screen
           actr.add_text_to_exp_window(window, text="1.aşamanın sonu", x=580, y=330, font_size=20)
           sleep(2)
           newclick=0
           newclick2=0
           newclick3=0
           trial=trial+1
        elif sleep_duration>=trial_dur and trial==p2: #When phase 2 ends
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           actr.clear_exp_window(window)
           actr.add_text_to_exp_window(window, text="2.aşamanın sonu", x=580, y=330, font_size=20)
           sleep(2)
           newclick=0
           newclick2=0
           newclick3=0
           trial=trial+1
        elif sleep_duration>=trial_dur and trial==p3: #When phase 3 ends
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=newRowLocation, value=real_time_end)
           actr.clear_exp_window(window)
           actr.add_text_to_exp_window(window, text="3.aşamanın sonu", x=580, y=280, font_size=20)
           actr.add_text_to_exp_window(window, text="Çalışma sona ermiştir. Katıldığınız için teşekkürler.", x=400, y=360, font_size=20)
           sleep(4)
           trial=trial+1
        if sleep_duration>=trial_dur:
           newclick3=0  #Reset the "Test" state for the next trial
           if len(click_times)!=0:
              print(click_times)
              min_val=min(click_times)
              print(min_val)
              click_times=[]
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
        if trial<=p3: #While the trial count is ≤ 135 
            clear() #Run the clear() function
        else:
            actr.close_exp_window(window) #Close the window after all phases
           
   def addition():
          global click
          click=click+1   
   def addition1():
          global click1
          click1=click1+1
   def addition2(self,self1):
          global click
          click=click+1
   def addition3(self,self1):
          global click1
          click1=click1+1
   def leftside(): #Function handling the left-side stimulus and responses
       global money
       global leftletter
       global newclick2
       global style2
       global sleep_duration
       sample_set=['A', 'B']
       leftletter = np.random.choice(tuple(sample_set), p =[0.5, 0.5])  #Makes a random selection with equal probability from the letters A and B.
       left_button=actr.add_button_to_exp_window(window, text=leftletter, action='letterbutton2', x=295, y=310, height=90,width=100,color='gray') #A randomly selected letter appears on the left side.
       actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white') #Display current points
       print(leftletter)
       ws.cell(column=3, row=newRowLocation, value= leftletter)  #Write the presented left-side letter to Excel
       if newclick2==1 and leftletter=="A": #If the left-side letter was clicked and it is "A"
             ws.cell(column=4, row=newRowLocation, value='Dogru')  #Write "Correct" to Excel
       elif newclick2==1 and leftletter=="B": #Sol taraftaki harfe tıklandıysa ve bu harf B ise
             ws.cell(column=4, row=newRowLocation, value='Yanlis')  #Write "Incorrect" to Excel
       elif newclick<1 and leftletter=="A": #If the left-side letter was not clicked and it is "A"
            ws.cell(column=4, row=newRowLocation, value='Miss') #Write "Miss" to Excel
       if leftletter=="A" and newclick2>0: #If the letter is "A" and the button was clicked 
          money=money+100  #Add 100 points
          newclick2=0 #Reset newclick2 to zero
          print(money) 
       else: #Otherwise
          money=money #Keep points unchanged
          print(money) 
       
 
   def leftside2():#Addition task
       global money
       global test
       global sample
       global click
       single_digit=random.randint(1,9)  #For single-digit numbers
       double_digit=random.randint(10,99) #For two-digit numbers
       addend=random.randint(1,9)
       wrong_total=random.randint(10,200)
       correct_sum=double_digit+single_digit
       correct_sum2=double_digit+1
       strTop = f'{double_digit}''+'f'{single_digit}''='f'{correct_sum}'
       strTop2= f'{double_digit}''+'f'{addend}''='f'{wrong_total}'
       sample=['1', '2']
       test = np.random.choice(tuple(sample), p =[0.5, 0.5])
       print(test)
       ws.cell(column=3, row=newRowLocation, value=test)
       if test=="1":
           addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition', x=295, y=310, width=100, height=90)
       if test=="1" and click>0:
           money=money+100
           print(money)
           click=0
           actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')      
           ws.cell(column=4, row=newRowLocation, value="doğru")
       elif test=="2" and click>0:
           addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition', x=295, y=310, width=100, height=90)
           ws.cell(column=4, row=newRowLocation, value="yanlış")
       elif test=="1" and click==0:
           ws.cell(column=4, row=newRowLocation, value="miss")
   def test():  #Handler for the "Test" button
      global sample
      global money
      global newclick3
      global newclick4
      global newclick5
      global click_times
      sample_set = ['A', 'B']
      if sleep_duration<5800 and money!= 0:
          newclick4=newclick4+1 #####
          ws.cell(column=6, row=newRowLocation, value=sleep_duration)
          deviation_ms=sleep_duration-7000
          money=money-10
          print(money)
          actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
          
      if sleep_duration>=5800 and trial>p2:
             newclick3=newclick3+1
             ws.cell(column=6, row=newRowLocation, value=sleep_duration)
             deviation_ms=sleep_duration-7000
             single_digit=random.randint(1,9)  #For single-digit numbers
             double_digit=random.randint(10,99) #For two-digit numbers
             addend=random.randint(1,9)
             wrong_total=random.randint(10,200)
             correct_sum=double_digit+single_digit
             strTop = f'{double_digit}''+'f'{single_digit}''='f'{correct_sum}'
             strTop2= f'{double_digit}''+'f'{addend}''='f'{wrong_total}'
             sample=['1', '2']
             test = np.random.choice(tuple(sample), p =[0.5, 0.5])
             print(test)
             if test=="1":
                 addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition', x=295, y=310, width=100, height=90)
             else:
                 addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition', x=295, y=310, width=100, height=90)
  
      elif sleep_duration>=5800 and trial<=p2:
           newclick3=newclick3+1
           ws.cell(column=6, row=newRowLocation, value=sleep_duration)
           deviation_ms=sleep_duration-7000
           newclick5=newclick5+1
           letter2 = np.random.choice(tuple(sample_set), p =[0.5, 0.5])
           left_button=actr.add_button_to_exp_window(window, text=letter2, action='letterbutton2', x=295, y=310, height=90,width=100,color='gray')
      if deviation_ms<5000:
         dev=abs(deviation_ms)
         click_times+=[dev]
         print(click_times)
   def letterbutton():
       global newclick
       newclick=newclick+1
   def letterbutton2():
       global newclick2
       newclick2=newclick2+1
   def letterbutton3(self,self1):
       global newclick
       newclick=newclick+1
   def letterbutton4(self,self1):
       global newclick2
       newclick2=newclick2+1
    
   def rightside():  #Function handling the right-side stimulus and responses
      #global sayac
      global money
      global rightletter
      global newclick
      global sleep_duration
      print(rightletter)
      ws.cell(column=1, row=newRowLocation, value=rightletter)
      if newclick>0 and rightletter=="A":
            ws.cell(column=2, row=newRowLocation, value='Dogru')
      elif newclick>0 and rightletter=="B":
               ws.cell(column=2, row=newRowLocation, value='Yanlis')
      elif newclick<1 and rightletter=="A":
               ws.cell(column=2, row=newRowLocation, value='Miss')
      if rightletter=="A" and newclick>0:
         money=money+30
         newclick=0
         print(money)
      else:
         money=money
         print(money)
      rightletter = np.random.choice(tuple(sample_set), p =[0.5, 0.5]) 
      right_button=actr.add_button_to_exp_window(window, text=rightletter, action='letterbutton', x=985, y=310, height=90,width=100,color='gray') #sol tarafa random seçilen harf gelir
      actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')

   def rightside2():#Addition task
       global money
       global sample
       global click1
       global sleep_duration
       single_digit=random.randint(1,9)  #For single-digit numbers
       double_digit=random.randint(10,99) #For two-digit numbers
       addend=random.randint(1,9)
       wrong_total=random.randint(10,200)
       correct_sum=double_digit+single_digit
       strTop = f'{double_digit}''+'f'{single_digit}''='f'{correct_sum}'
       strTop2= f'{double_digit}''+'f'{addend}''='f'{wrong_total}'
       sample=['1', '2']
       test = np.random.choice(tuple(sample), p =[0.5, 0.5])
       print(test)
       ws.cell(column=1, row=newRowLocation, value=test) 
       actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')

       if test=="1":
           addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition1', x=985, y=310, width=100, height=90)
       if test=="1" and click1>0:
           money=money+30
           print(money)
           click1=0
           actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
           ws.cell(column=2, row=newRowLocation, value="doğru")    
       elif test=="2":
           addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition1', x=985, y=310, width=100, height=90)
           print(money)
       elif test=="2" and click1>0:
          ws.cell(column=2, row=newRowLocation, value="yanlış")
          print(money)
       elif test=="1" and click1==0:
          ws.cell(column=2, row=newRowLocation, value="miss")  
          print(money)
    
   def clear():  #Define the UI elements shown on the screen
       clear=actr.clear_exp_window(window) #Clear the screenr
       timer_thread = Thread(target=timer)
       timer_thread.start()
       global sleep_duration 
       global avg_times
       global row1
       global row2
       global col
       global newRowLocation
       newRowLocation = ws.max_row +1
       actr.add_button_to_exp_window(window, text="0", action='x', x=665, y=330, height=50,width=90,color='white') #Placeholder to show changing points
       money1=actr.add_text_to_exp_window(window, text="Puan", x=685, y=300, font_size=18) #Add a "Score" label to the window
       image1=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=120,y=150,width=11,height=450) 
       image2=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=122,y=150,width=455,height=11)
       image3=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=572,y=150,width=11,height=450)
       image4=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=122,y=595,width=460,height=11) 
       image5=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=810,y=150,width=11,height=450)
       image6=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=812,y=150,width=455,height=11)
       image7=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=1260,y=150,width=11,height=450)
       image8=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=812,y=595,width=460,height=11)
       earn=actr.add_text_to_exp_window(window, text="Yüksek Kazanç", x=250, y=120,font_size=20)  #Add the "High Reward" label. 
       spend=actr.add_text_to_exp_window(window, text="Düşük Kazanç", x=990, y=120, font_size=20)  #Add the "Low Reward" label.
       test_button=actr.add_button_to_exp_window(window, text="Test Et", action='test', x=630, y=75, width=130, height=40)
       
       
       ##Block numbers are printed for the first stage##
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
       

   #Register button action callbacks  
   actr.add_command("clear", clear, "Button penceresini kapatır.")
   actr.add_command("letterbutton", letterbutton, "Puan arttırır/azaltır.")
   actr.add_command("test", test, "Money değerinden 10 çıkarır")
   actr.add_command("addition", addition, "Money değerine 100 ekler")
   actr.add_command("addition1", addition1, "Money değerine 30 ekler")
   actr.add_command("addition2", addition2, "Money değerine 30 ekler")
   actr.add_command("addition3", addition3, "Money değerine 30 ekler")
   actr.add_command("leftside", leftside, "Money degerine 100 ekler")
   actr.add_command("rightside", rightside, "Money degerine 30 ekler")
   actr.add_command("rightside2", rightside2, "Money degerine 30 ekler")
   actr.add_command("letterbutton2", letterbutton2, "")
   actr.add_command("letterbutton3", letterbutton3, "")
   actr.add_command("letterbutton4", letterbutton4, "")
   
   window = actr.open_exp_window("Deney", visible=True, width=1700, height=760) #Open a window titled "Experiment"
   intro_text1=actr.add_text_to_exp_window (window, text="Şimdi asıl göreve başlamak için aşağıdaki 'Göreve Başla' butonuna tıklayınız.",
                                                   x=225, width=400,
                                                   y=280, font_size=22)
   intro_text2=actr.add_text_to_exp_window (window, text="Unutmayın sol tarafta görev gelebilmesi için 7 saniyenin geçmiş olması ve ",
                                                   x=225, width=400,
                                                   y=350, font_size=22)
   intro_text3=actr.add_text_to_exp_window (window, text="'Test-Et' butonuna tıklamanız gerekmektedir.",
                                                   x=450, width=400,
                                                   y=400, font_size=22)
   start_button3=actr.add_button_to_exp_window(window, text="Göreve Başla", x=620, y=470, action='clear', height=70, width=150, color='gray')

if __name__ == "__main__":
    global sleep_duration
    main()
    
    
    

