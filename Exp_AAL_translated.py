# -*- coding: utf-8 -*-
"""
Created on Sun Apr  3 00:50:51 2022

@author:
"""

import actr      #imports ACT-R module
import time    #imports time module
import random     #imports random module
global money  #make 'money' accessible outside functions
global rightletter   #make 'rightletter' accessible outside functions
global name
from threading import Thread
from time import sleep      #used to compute elapsed time
import xlsxwriter          #used to write data to Excel
from xlwt import Workbook
from openpyxl import load_workbook
from openpyxl import Workbook
import pandas as pd
import numpy as np

 
##Assign values to variables##

money = 0 #variable for score
newclick=0 #variable to reset right-side clicks
newclick2=0 #variable to reset left-side clicks
newclick3=0 #variable to reset right-side clicks
newclick4=0 #variable to reset right-side clicks
newclick5=0 #variable to reset right-side clicks
click=0
click1=0
trial=1
block=1
p1=45 #number of trials in phase 1=45
p2=90 #number of trials in phase 2=90 (45+45)
p3=135 #number of trials in phase 2=135 (90+45)
click_times=[]
row=1
column=1
global sleep_duration     #make 'sleep_duration' accessible outside functions
global new_row_location 
def main():   #all operations are placed inside main().
   global sleep_duration
   global rightletter
   global leftletter
   global row1
   global row2
   
   sample_set = ['A', 'B']    #list of letters is provided   
   rightletter = np.random.choice(tuple(sample_set), p =[0.5, 0.5])  #randomly select a letter for the right task
   
   #variables for positions on the screen#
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
        global new_row_location
        global click_times
        global time_diff
        global IS
        global f
        global total_sum
        global start_flag
        global real_time_start
        global real_time_end
        global money
        start_flag=0
        total_sum=0
        f=0
        IS=[]
        time_diff=0
        sleep_duration = 0 
        count=0
        min_val=[]
        min_value_list=[]
        IS.clear()
        trial_dur=11700
        b11=0
        a11=0
        a3=0
        b3=0
        a2=0
        b2=0
        real_time_start=0
        real_time_end=0
                  
        while sleep_duration < trial_dur: #if total time is less than 13 seconds;
            start_time = time.time()
            print("The start time in human form", time.ctime(start_time))
            real_time_start=time.ctime(start_time)
            print(f"the time is {sleep_duration}")  #geçen zamanı yazdır            
            wait_sec=1200*0.001
            print(f"TRIALL:{trial}")

            ####loops to eliminate timing deviations####
            if start_flag==0:  #to run once at the start
               start_flag=1    #prevent restarting 
               for rnd in range(11):  #button visibility duration 1200ms 11 defa olursa 13200 oluyor, o yüzden 11 elemanlı random sayılardan oluşan (bekleme için) bir liste oluşturduk
                  IS.append(random.randrange(500,2000)) # generate random numbers for waits
               for top in range(11): #sum the numbers in the list
                  total_sum=total_sum+IS[top]
                  if total_sum+(top+1)*1200>=13000: #listedeki sayıların toplamı ve butonun bekleme süresi olan 1200ms'nin toplamının 13000ms'yi geçer geçmez stop
                     diff=(13000-(total_sum+(top+1)*1200))/(top) #top isimli listedeki represents each element in the list, listedeki elemanların her birine 1200ms waiting time is added 
                     break 
               for rnd1 in range(top):
                  IS[rnd1]=IS[rnd1]+diff+IS[top]/top #Toplam 12500'ü geçtiğinde excess amount eleman sayısına bölünüp her bir elemandan çıkarır. (Toplama işlemi yapılır çünkü fark negatif bir sayı), IS[top]/top son beklemeyi yapmamak için listedeki diğer elemanlara eklenir
               IS[top]=0 #zero to avoid a final delay
               IS[0]=IS[0]-100 # aşağıda delay so the letter appears 100 ms after start, süreden çıkarılır
               time.sleep(0.1) #delay so the letter appears 100 ms after start                      
            ISI=IS[f]*0.001 #multiply list entries by 0.001              
            f+=1 #advance through list indices 0,1,2,3,...
            
            newRowLocation = ws.max_row +1
            if sleep_duration!=0 and trial<=p2:
                a11=time.time()
                rightside() #start the right-side task
                b11=time.time()           
                time.sleep(wait_sec)  #stimulus on-screen duration       
                image9=actr.add_image_to_exp_window(window,text="",action='letterbutton3',file="gri3.gif",x=985, y=310, height=120,width=120)           
            if sleep_duration>=5800 and newclick3>0 and trial<=p2: # if duration >= 5800 ms and newclick3 > 0 and trial <= p2
                a1=time.time()
                leftside()   #start the left-side task
                image23=actr.add_image_to_exp_window(window,text="",action='test',file="gri3.gif", x=630, y=75, width=150, height=60) #remove the 'Test' button from screen
                b1=time.time()
                time.sleep(wait_sec-(b1-a1))
                image10=actr.add_image_to_exp_window(window,text="",action='letterbutton4',file="gri3.gif",x=295,y=310,width=120,height=120) #remove the left button from screen
            if sleep_duration!=0 and trial>p2:  # if sleep_duration is not zero (süre başladığında) ve if trial count is greater than 90
                a2=time.time()
                rightside2()   #start the right-side task
                b2=time.time()
                time.sleep(wait_sec-(b2-a2))
                image12=actr.add_image_to_exp_window(window,text="",action='addition2',file="gri3.gif",x=985, y=310, height=120,width=120) 
            if sleep_duration>=5800 and newclick3>0 and trial>p2: # if duration >= 5800 ms and newclick3 > 0 and trial > p2
                a3=time.time()
                leftside2()   #start the left-side task
                image24=actr.add_image_to_exp_window(window,text="",action='test',file="gri3.gif", x=630, y=75, width=150, height=150) #remove the 'Test' button from screen
                b3=time.time()
                time.sleep(wait_sec-(b3-a3))
                image13=actr.add_image_to_exp_window(window,text="",action='addition3',file="gri3.gif",x=295, y=310, width=120, height=120) #remove the addition button
           
            #specify texts to be written to Excel#
            a1=time.time()
            ws.cell(column=1, row=1, value='RIGHT TASK')  
            ws.cell(column=2, row=1, value='ACCURACY')
            ws.cell(column=3, row=1, value='LEFT TASK')
            ws.cell(column=4, row=1, value='ACCURACY')
            ws.cell(column=5, row=1, value='SCORE')
            ws.cell(column=6, row=1, value='CLICK TIME')
            ws.cell(column=7, row=1, value='MİNİMUM CLICK TIME')
            ws.cell(column=8, row=1, value='AVERAGE')
            ws.cell(column=13, row=1, value='REAL START TIME')
            ws.cell(column=14, row=1, value='REAL END TIME')
            ws.cell(column=15, row=1, value='TRIAL')
            ws.cell(column=5, row=new_row_location, value=money)
            ws.cell(column=13, row=new_row_location, value=real_time_start)
            ws.cell(column=15, row=new_row_location, value=trial)
            if newclick5>0 or newclick4>0 or newclick3>0:  # when 'Test' button is clicked
               ws.cell(column=6, row=new_row_location, value=sleep_duration)  #write the time of 'Test' button click to Excel
               sapma=sleep_duration-7000 #subtract 7 seconds from the 'Test' click time
               if sapma<5000: #if this difference is less than 5 seconds, add to list
                   dev=abs(sapma) #take absolute value of the difference
                   click_times+=[dev] #append values to the list
               newclick5=0
               newclick4=0
            wrkbk.save(filename='{0}.xlsx'.format(name)) 
            b1=time.time()
            if (ISI-(b1-a1)-(b11-a11)-(b3-a3)-(b2-a2))<0: #subtract delays from ISI. Eğer bu değer negatifse için sıfır saniye bekletilir
               time.sleep(0)
            else:
               time.sleep(ISI-(b1-a1)-(b11-a11)-(b3-a3)-(b2-a2)) #if not negative, wait that amount
               
            sleep_duration+=(ISI+wait_sec)*1000
            end_time = time.time()
            print("The end time in human form", time.ctime(end_time))
            real_time_end=time.ctime(end_time)
            time_diff+=end_time-start_time
            print("sleep_duration",sleep_duration)
            print("time_diff",time_diff*1000)
        if sleep_duration>=trial_dur and trial!=p1 and trial!=p2 and trial!=p3:  #when each trial is completed (45, 90 ve 135. hariç)
            real_time_end=time.ctime(end_time)
            ws.cell(column=14, row=new_row_location, value=real_time_end)
            actr.clear_exp_window(window)  #clear the screen   
            print("timer completed")
            actr.add_text_to_exp_window(window, text="Yüksek Kazanç aşamasının sonu", x=580, y=330, font_size=20) 
            sleep(2) #show phase-end text for 2 seconds
            newclick=0
            newclick2=0
            newclick3=0
            click=0
            click1=0
            trial=trial+1  
         #when phase 1 ends#   
        elif sleep_duration>=trial_dur and trial==p1: 
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=new_row_location, value=real_time_end)
           actr.clear_exp_window(window) #clear the screen
           click=0
           click1=0
           actr.add_text_to_exp_window(window, text="1.aşamanın sonu", x=580, y=330, font_size=20)
           sleep(2)
           trial=trial+1
        #when phase 2 ends#    
        elif sleep_duration>=trial_dur and trial==p2:
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=new_row_location, value=real_time_end)
           actr.clear_exp_window(window)
           click=0
           click1=0
           actr.add_text_to_exp_window(window, text="2.aşamanın sonu", x=580, y=330, font_size=20)
           sleep(2)
           trial=trial+1
         #when phase 3 ends and the experiment ends#  
        elif sleep_duration>=trial_dur and trial==p3: 
           real_time_end=time.ctime(end_time)
           ws.cell(column=14, row=new_row_location, value=real_time_end)
           actr.clear_exp_window(window)
           newclick=0
           newclick2=0
           newclick3=0
           actr.add_text_to_exp_window(window, text="3.aşamanın sonu", x=580, y=280, font_size=20)
           actr.add_text_to_exp_window(window, text="Çalışma sona ermiştir. Katıldığınız için teşekkürler.", x=400, y=360, font_size=20)
           sleep(4)
           trial=trial+1
        if sleep_duration>=trial_dur:
           newclick3=0  #reset 'Test' clicks for each trial
           if len(click_times)!=0:
              min_val=min(click_times) #identify the smallest value in the list 
              print(min_val)
              tiklama_zamani=[]
              ws.cell(column=7, row=newRowLocation, value=min_val) #write the minimum value
              ws.cell(column=8, row=2, value='= AVERAGE(G2:G5000)') #compute the average value
              if trial<=p1: #45 deneme sayısına eşit ve daha azsa
                  ws.cell(column=16, row=1, value='PHASE 1')
                  ws.cell(column=16, row=newRowLocation, value=min_val)
                  ws.cell(column=17, row=2, value='= AVERAGE(P2:P5000)') #write the average to Excel
                  ws.cell(column=17, row=1, value='ORT_P1')
              if trial>p1 and trial<=p2: #45 deneme ile 91 deneme arasında ise
                  ws.cell(column=9, row=1, value='PHASE 2')
                  ws.cell(column=9, row=new_row_location, value=min_val)
                  ws.cell(column=10, row=2, value='= AVERAGE(I2:I5000)') #write the average to Excel
                  ws.cell(column=10, row=1, value='ORT_P2')
              if trial>p2 and trial<=p3: #91 ile 135. denemeler arasında ise
                  ws.cell(column=11, row=1, value='b-c minimum')
                  ws.cell(column=11, row=newRowLocation, value=min_val)
                  ws.cell(column=12, row=2, value='= AVERAGE(K2:K5000)') #write the average to Excel
                  ws.cell(column=12, row=1, value='ORT_P3')
        if trial<=p3: #when trial count is less than 135 
            clear() #run the clear() function
        else:
            actr.close_exp_window(window) #close the window when all phases end
           
   def addition(): #addition fonksiyonu çağrıldığında
          global click
          click=click+1 #increment click count by one
   def addition1(): #addition1 fonksiyonu çağrıldığında
          global click1
          click1=click1+1 #increment click count by one
   def addition2(self,self1): #addition2 fonksiyonu çağrıldığında
          global click
          click=click+1 #increment click count by one
   def addition3(self,self1): #addition3 fonksiyonu çağrıldığında
          global click1
          click1=click1+1 #increment click count by one
   def letterbutton(): #letterbutton fonksiyonu çağrıldığında
       global newclick
       newclick=newclick+1 #increment click count by one
   def letterbutton2(): #letterbutton2 fonksiyonu çağrıldığında
       global newclick2
       newclick2=newclick2+1
   def letterbutton3(self,self1): #letterbutton3 fonksiyonu çağrıldığında
       global newclick
       newclick=newclick+1
   def letterbutton4(self,self1): #letterbutton4 fonksiyonu çağrıldığında
       global newclick2
       newclick2=newclick2+1
  
          
  ##Commands for left-side addition tasks##
   def leftside():
       global money
       global sec
       global sample
       global click
       single_dig=random.randint(1,9)  #generate random single-digit numbers
       double_dig=random.randint(10,99) #generate random two-digit numbers 
       false_add=random.randint(10,200)
       Addition=double_dig+single_dig
       strTop = f'{double_dig}''+'f'{single_dig}''='f'{Addition}'
       strTop2= f'{double_dig}''+'f'{single_dig}''='f'{false_add}'
       sample=['1', '2']
       sec = np.random.choice(tuple(sample), p =[0.5, 0.5]) #randomly select 1 or 2 with equal probability
       ws.cell(column=3, row=newRowLocation, value=sec)
       if sec=="1": #when '1' is selected
           addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition', x=295, y=310, width=100, height=90) #a correct addition problem appears
           print(sec)
       if sec=="1" and click>0: #when the correct addition appears and is clicked
           money=money+100 #add 100 to score
           print(money)
           click=0
           actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white') #update the score display   
           ws.cell(column=4, row=newRowLocation, value="doğru") #write 'correct' to Excel
       elif sec=="2" and click>0: #when '2' appears and is clicked
           addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition', x=295, y=310, width=100, height=90) #an incorrect addition problem appears
           ws.cell(column=4, row=new_row_location, value="yanlış") #write 'wrong' to Excel
           print(money)
       elif sec=="1" and click==0: #when '1' appears and is not clicked
          ws.cell(column=4, row=newRowLocation, value="miss")  #write 'miss' to Excel
          print(money)          
          
     ##Commands for left-side letter-recognition task#
   def leftside2():
       global money
       global leftletter
       global newclick2
       global style2
       global sleep_duration
       sample_set=['A', 'B']
       leftletter = np.random.choice(tuple(sample_set), p =[0.5, 0.5])  #randomly choose between letters A and B with equal probability
       left_button=actr.add_button_to_exp_window(window, text=leftletter, action='letterbutton2', x=295, y=310, height=90,width=100,color='gray') #randomly selected letter appears on the left
       actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white') #print the score
       print(leftletter)
       ws.cell(column=3, row=new_row_location, value= leftletter)  #write the left-side letters to Excel
       if newclick2==1 and leftletter=="A": #if the left letter was clicked ve bu harf A ise
            ws.cell(column=4, row=newRowLocation, value='Dogru')  #write 'Correct' to Excel
       elif newclick2==1 and leftletter=="B": #if the left letter was clicked ve bu harf B ise
            ws.cell(column=4, row=new_row_location, value='Yanlis')  #write 'Wrong' to Excel
       elif newclick<1 and leftletter=="A": #if the left letter was NOT clicked and the letter is "A"
            ws.cell(column=4, row=newRowLocation, value='Miss') #write 'Miss' to Excel
       if leftletter=="A" and newclick2>0: #if the letter is A and the button was clicked 
          money=money+100  #add 100 points to score
          newclick2=0 #reset newclick to zero
          print(money) 
       else: #otherwise
          money=money #score remains the same
          print(money) 
       
   ## Function for the ‘Test’ button ##
   def test():  
      global sample
      global money
      global newclick3
      global newclick4
      global newclick5
      sample_set = ['A', 'B']   
      if sleep_duration<5800 and money!= 0: #if duration is less than or equal to 7 seconds
          newclick4=newclick4+1 #when 'Test' button is clicked 
          money=money-10 #deduct 10 points
          print(money)
          actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white') #display the score
      if sleep_duration>=5800 and trial<=p2: #if duration is equal to 7 seconds & if test count is equal to 90 & if it is small
             newclick3=newclick3+1 #when 'Test' button is clicked 
             single_dig=random.randint(1,9)  #generate random single-digit numbers
             double_dig=random.randint(10,99) #generate random two-digit numbers
             false_add=random.randint(10,200) #produce an incorrect sum for the addition
             Addition=double_dig+single_dig #sum of the generated numbers 
             strTop = f'{double_dig}''+'f'{single_dig}''='f'{Addition}' #correct addition problem
             strTop2= f'{double_dig}''+'f'{single_dig}''='f'{false_add}' #incorrect addition problem
             sample=['1', '2'] 
             sec = np.random.choice(tuple(sample), p =[0.5, 0.5])
             print(sec)
             if sec=="1":
                 addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition', x=295, y=310, width=100, height=90) #a correct addition problem appears
             else:
                 addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition', x=295, y=310, width=100, height=90) #an incorrect addition problem appears 
  
      elif sleep_duration>=5800 and trial>p2: #if duration is equal to or longer than 7 and if trial count is greater than 90
           newclick3=newclick3+1 #when 'Test' button is clicked
           newclick5=newclick5+1
           letter2 = np.random.choice(tuple(sample_set), p =[0.5, 0.5])
           left_button=actr.add_button_to_exp_window(window, text=letter2, action='letterbutton2', x=295, y=310, height=90,width=100,color='gray') #letter task appears on the left side
 

    
   ##Function for right-side addition task##
   def rightside():
       global money
       global sample
       global click1
       global sleep_duration
       single_dig=random.randint(1,9)  #generate random single-digit numbers
       double_dig=random.randint(10,99) #generate random two-digit numbers
       false_add=random.randint(10,200) 
       Toplama=cift_bas+tek_bas 
       strTop = f'{double_dig}''+'f'{single_dig}''='f'{Addition}'
       strTop2= f'{double_dig}''+'f'{single_dig}''='f'{false_add}'
       sample=['1', '2']
       sec = np.random.choice(tuple(sample), p =[0.5, 0.5])
       ws.cell(column=1, row=newRowLocation, value=sec) 
       actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
       print(sec)
       if sec=="1":
           addition_button=actr.add_button_to_exp_window(window, text=strTop, action='addition1', x=985, y=310, width=100, height=90) #a correct addition problem appears
       if sec=="1" and click1>0:
           money=money+30
           print(money)
           click1=0
           actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')
           ws.cell(column=2, row=newRowLocation, value="doğru")    
       elif sec=="2":
           addition_button=actr.add_button_to_exp_window(window, text=strTop2, action='addition1', x=985, y=310, width=100, height=90) #an incorrect addition problem appears
           print(money)
       elif sec=="2" and click1>0:
          ws.cell(column=2, row=newRowLocation, value="yanlış")
          print(money)
       elif sec=="1" and click1==0:
          ws.cell(column=2, row=newRowLocation, value="miss")   
          print(money)

   ##Function for right-side letter task##                 
   def rightside2():  
      global money
      global rightletter
      global newclick
      global sleep_duration
      print(rightletter)
      ws.cell(column=1, row=newRowLocation, value=rightletter) #write incoming letters to Excel
      if newclick>0 and rightletter=="A": 
            ws.cell(column=2, row=newRowLocation, value='Dogru')
      elif newclick>0 and rightletter=="B":
            ws.cell(column=2, row=newRowLocation, value='Yanlis')
      elif newclick<1 and rightletter=="A":
            ws.cell(column=2, row=newRowLocation, value='Miss')
      if rightletter=="A" and newclick>0: #when the letter A appears and is clicked
         money=money+30 #add 30 points
         newclick=0
         print(money)
      else:
         money=money
         print(money)
      rightletter = np.random.choice(tuple(sample_set), p =[0.5, 0.5]) 
      right_button=actr.add_button_to_exp_window(window, text=rightletter, action='letterbutton', x=985, y=310, height=90,width=100,color='gray') #randomly selected letter appears on the left
      actr.add_button_to_exp_window(window, text=str(money), action='x', x=665, y=330, height=50,width=90,color='white')

   ##Function that defines the shapes and texts to be displayed##   
   def clear():  
       clear=actr.clear_exp_window(window) #clear the screen
       global sleep_duration 
       global avg_times
       global row1
       global row2
       global col
       global newRowLocation
       newRowLocation = ws.max_row +1
       actr.add_button_to_exp_window(window, text="0", action='x', x=665, y=330, height=50,width=90,color='white') #Add a variable for score
       money1=actr.add_text_to_exp_window(window, text="Puan", x=685, y=300, font_size=18) #Add the 'Score' label to the window
       
       ##Place the frames where stimuli will appear##
       image1=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=120,y=150,width=11,height=450) 
       image2=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=122,y=150,width=455,height=11)
       image3=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=572,y=150,width=11,height=450)
       image4=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=122,y=595,width=460,height=11) 
       image5=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=810,y=150,width=11,height=450)
       image6=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=812,y=150,width=455,height=11)
       image7=actr.add_image_to_exp_window(window,text='ss',file="dikey.gif",x=1260,y=150,width=11,height=450)
       image8=actr.add_image_to_exp_window(window,text='ss',file="yatay.gif",x=812,y=595,width=460,height=11)
       earn=actr.add_text_to_exp_window(window, text="Yüksek Kazanç", x=250, y=120,font_size=20)  #Add 'High Reward' label 
       spend=actr.add_text_to_exp_window(window, text="Düşük Kazanç", x=990, y=120, font_size=20)  #Add 'Low Reward' label
       test_button=actr.add_button_to_exp_window(window, text="Test Et", action='test', x=630, y=75, width=130, height=40) #Add 'Test' button
       
       
       ##Print block numbers for phase 1##
       if trial<=9:
          blok=1
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>9 and trial<=18:
          blok=2
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>18 and trial<=27:
          blok=3
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>27 and trial<=36:
          blok=4
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>36 and trial<=45:
          blok=5
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       
       ##Print block numbers for phase 2##
       elif trial>45 and trial<=54:
          blok=1
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>54 and trial<=63:
          blok=2
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>63 and trial<=72:
          blok=3
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>72 and trial<=81:
          blok=4
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>81 and trial<=90:
          blok=5
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       
       ##Print block numbers for phase 3##
       elif trial>90 and trial<=99:
          blok=1
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>99 and trial<=108:
          blok=2
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>108 and trial<=117:
          blok=3
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>117 and trial<=126:
          blok=4
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)
       elif trial>126 and trial<=135:
          blok=5
          actr.add_text_to_exp_window(window, text="Bu, %d. bloktur." % (blok), x=1100, y=650, font_size=18)     
       

   #Commands required for button actions and functions  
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
   
   window = actr.open_exp_window("Deney", visible=True, width=1700, height=760) #Open a window named 'Experiment'
   #Print entry instructions to the screen#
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
    
    
    

