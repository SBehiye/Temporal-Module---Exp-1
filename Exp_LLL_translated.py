# -*- coding: utf-8 -*-
"""
Created on Sun Apr  3 00:50:51 2022

"""

import actr      # Import ACT-R module
import time      # Import time module
import random    # Import random module
global score     # Allows access to score variable outside functions
global right_letter   # Allows access to right_letter variable outside functions
global name
global row1
global row2
global col
from threading import Thread
from time import sleep      # Used to measure elapsed time
import xlsxwriter           # Used to write data to Excel
from xlwt import Workbook
from openpyxl import load_workbook
from openpyxl import Workbook
import pandas as pd
import numpy as np
global new_row_location
from time import process_time
import math

# Assign values to variables
start = 0
result = 0
score = 0  # points
new_click = 0
new_click2 = 0
new_click3 = 0
new_click4 = 0
new_click5 = 0
count = 0
trial = 1
block = 1
row1 = 0
row2 = 0
p1 = 45   # Number of trials in the first phase
p2 = 90   # Number of trials in the second phase
p3 = 135  # Number of trials in the third phase
row = 1   # Row variable
column = 1 # Column variable
click_times = []
min_value_list = []  # Stores the closest click time in a trial
total = 0
avg_time = 0
global sleep_duration     # Allows access to sleep_duration outside functions
global new_row_location


def main():
    global right_letter
    global left_letter
    global row1
    global row2
    global score

    # Letter list
    sample_set = ['A', 'B']
    right_letter = np.random.choice(tuple(sample_set), p=[0.5, 0.5])
    left_letter = np.random.choice(tuple(sample_set), p=[0.5, 0.5])

    # Stimulus positions
    x = 0
    y = 0
    xoffset = (1366 - 800) / 2
    yoffset = (768 - 350) / 2

    # Function for Excel dimensions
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

    val = input("Please enter your Excel file name: ")
    print(val)
    names = [val]
    for name in names:
        wb = Workbook()
        wb.save('{0}.xlsx'.format(name))
        wrkbk = load_workbook('{0}.xlsx'.format(name))
        ws = wrkbk['Sheet']

    # ------------------------------
    # Inner function: timer
    # ------------------------------
    def timer():
        global sleep_duration
        global left_button
        global trial
        global row
        global new_click3
        global new_click4
        global new_click5
        global new_row_location
        global click_times
        global time_diff
        global IS
        global f
        global total_sum
        global start_flag
        global real_time_start
        global real_time_end
        global score

        start_flag = 0
        total_sum = 0
        f = 0
        IS = []
        time_diff = 0
        sleep_duration = 0
        count = 0
        min_val = []
        min_value_list = []
        IS.clear()
        real_time_start = 0
        real_time_end = 0
        trial_duration = 11199  # Trial duration in ms

        while sleep_duration < trial_duration:
            start_time = time.time()
            print("Start time:", time.ctime(start_time))
            real_time_start = time.ctime(start_time)
            print(f"Elapsed: {sleep_duration}")
            wait_sec = 1200 * 0.001
            print(f"TRIAL: {trial}")

            # Adjust inter-stimulus intervals
            if start_flag == 0:
                start_flag = 1
                for rnd in range(11):
                    IS.append(random.randrange(500, 2000))
                for top in range(11):
                    total_sum += IS[top]
                    if total_sum + (top + 1) * 1200 >= 13000:
                        diff = (11199 - (total_sum + (top + 1) * 1200)) / top
                        break
                for rnd1 in range(top):
                    IS[rnd1] = IS[rnd1] + diff + IS[top] / top
                IS[top] = 0
                IS[0] = IS[0] - 100
                time.sleep(0.1)
            ISI = IS[f] * 0.001
            f += 1

            new_row_location = ws.max_row + 1
            a11 = time.time()
            rightside()
            b11 = time.time()
            time.sleep(wait_sec)
            actr.add_image_to_exp_window(window, text="", action='letterbutton3', file="gri3.gif", x=985, y=310, height=120, width=120)

            if sleep_duration >= 5800 and new_click3 > 0:
                a1_left = time.time()
                leftside()
                actr.add_image_to_exp_window(window, text="", action='test', file="gri3.gif", x=630, y=75, width=150, height=60)
                b1_left = time.time()
                time.sleep(wait_sec - (b1_left - a1_left))
                actr.add_image_to_exp_window(window, text="", action='letterbutton4', file="gri3.gif", x=295, y=310, width=120, height=120)

            # Time mark BEFORE writing headers/content (for precise ISI compensation)
            a1 = time.time()

            # Write headers to Excel
            ws.cell(column=1, row=1, value='RIGHT LETTER')
            ws.cell(column=2, row=1, value='ACCURACY')
            ws.cell(column=3, row=1, value='LEFT LETTER')
            ws.cell(column=4, row=1, value='ACCURACY')
            ws.cell(column=5, row=1, value='SCORE')
            ws.cell(column=6, row=1, value='CLICK TIME')
            ws.cell(column=7, row=1, value='MIN CLICK TIME')
            ws.cell(column=8, row=1, value='AVERAGE')
            ws.cell(column=13, row=1, value='REAL START TIME')
            ws.cell(column=14, row=1, value='REAL END TIME')
            ws.cell(column=15, row=1, value='TRIAL')

            ws.cell(column=5, row=new_row_location, value=score)
            ws.cell(column=13, row=new_row_location, value=real_time_start)
            ws.cell(column=15, row=new_row_location, value=trial)

            if new_click5 > 0 or new_click4 > 0 or new_click3 > 0:
                ws.cell(column=6, row=new_row_location, value=sleep_duration)
                deviation = sleep_duration - 7000
                if deviation < 5000:
                    dev = abs(deviation)
                    click_times += [dev]
                    print(click_times)
                new_click5 = 0
                new_click4 = 0

            wrkbk.save(filename='{0}.xlsx'.format(name))
            b1 = time.time()
            if (ISI - (b1 - a1) - (b11 - a11)) < 0:
                time.sleep(0)
            else:
                time.sleep(ISI - (b1 - a1) - (b11 - a11))
            sleep_duration += (ISI + wait_sec) * 1000
            end_time = time.time()
            print("End time:", time.ctime(end_time))
            real_time_end = time.ctime(end_time)
            time_diff += end_time - start_time

            print("sleep_duration", sleep_duration)
            print("time_diff", time_diff * 1000)

        # Handle trial endings
        if sleep_duration >= trial_duration and trial != p1 and trial != p2 and trial != p3:
            ws.cell(column=14, row=new_row_location, value=real_time_end)
            actr.clear_exp_window(window)
            print("timer completed")
            actr.add_text_to_exp_window(window, text="Yüksek kazanç aşamasının sonu", x=580, y=330, font_size=20)
            sleep(2)
            reset_clicks()
            trial += 1

        elif sleep_duration >= trial_duration and trial == p1:
            ws.cell(column=14, row=new_row_location, value=real_time_end)
            actr.clear_exp_window(window)
            reset_clicks()
            actr.add_text_to_exp_window(window, text="Birinci aşamanın sonu", x=580, y=330, font_size=20)
            sleep(2)
            trial += 1

        elif sleep_duration >= trial_duration and trial == p2:
            ws.cell(column=14, row=new_row_location, value=real_time_end)
            actr.clear_exp_window(window)
            reset_clicks()
            actr.add_text_to_exp_window(window, text="İkinci aşamanın sonu", x=580, y=330, font_size=20)
            sleep(2)
            trial += 1

        elif sleep_duration >= trial_duration and trial == p3:
            ws.cell(column=14, row=new_row_location, value=real_time_end)
            actr.clear_exp_window(window)
            reset_clicks()
            actr.add_text_to_exp_window(window, text="Üçüncü aşamanın sonu", x=580, y=280, font_size=20)
            actr.add_text_to_exp_window(window, text="Çalışma sona ermiştir. Katıldığınız için teşekkürler.", x=400, y=360, font_size=20)
            sleep(4)
            trial += 1

        if sleep_duration >= trial_duration:
            new_click3 = 0
            new_click = 0
            new_click1 = 0
            if len(click_times) != 0:
                min_val = min(click_times)
                print(min_val)
                click_times = []
                ws.cell(column=7, row=new_row_location, value=min_val)
                ws.cell(column=8, row=2, value='=AVERAGE(G2:G5000)')
                if trial > p1 and trial < p2:
                    ws.cell(column=9, row=1, value='a-b minimum')
                    ws.cell(column=9, row=new_row_location, value=min_val)
                    ws.cell(column=10, row=2, value='=AVERAGE(I2:I5000)')
                    ws.cell(column=10, row=1, value='AVG(a-b)')
                if trial > p2 and trial < p3:
                    ws.cell(column=11, row=1, value='b-c minimum')
                    ws.cell(column=11, row=new_row_location, value=min_val)
                    ws.cell(column=12, row=2, value='=AVERAGE(K2:K5000)')
                    ws.cell(column=12, row=1, value='AVG(b-c)')

        if trial <= p3:
            clear()
        else:
            actr.close_exp_window(window)

    # Helper to reset click variables
    def reset_clicks():
        global new_click, new_click1, new_click3
        new_click = 0
        new_click1 = 0
        new_click3 = 0

    # Left side task
    def leftside():
        global score, left_letter, new_click2
        print(left_letter)
        ws.cell(column=3, row=new_row_location, value=left_letter)
        if new_click2 == 1 and left_letter == "A":
            ws.cell(column=4, row=new_row_location, value='Correct')
        elif new_click2 == 1 and left_letter == "B":
            ws.cell(column=2, row=new_row_location, value='Wrong')
        elif new_click < 1 and left_letter == "A":
            ws.cell(column=2, row=new_row_location, value='Miss')

        if left_letter == "A" and new_click2 > 0:
            score += 100
            new_click2 = 0
            print(score)
        else:
            print(score)
            new_click2 = 0

        left_letter = np.random.choice(tuple(sample_set), p=[0.5, 0.5])
        actr.add_button_to_exp_window(window, text=left_letter, action='letterbutton2', x=295, y=310, height=90, width=100, color='gray')
        actr.add_button_to_exp_window(window, text=str(score), action='x', x=665, y=330, height=50, width=90, color='white')

    # Test button
    def test():
        global score, new_click3, new_click4, new_click5
        if sleep_duration < 5800 and score != 0:
            new_click4 += 1
            score -= 10
            print(score)
            new_click3 = 0
            actr.add_button_to_exp_window(window, text=str(score), action='x', x=665, y=330, height=50, width=90, color='white')
        if sleep_duration >= 5800:
            new_click3 += 1
            new_click5 += 1

    # Button press handlers
    def letterbutton():
        global new_click
        new_click += 1

    def letterbutton2():
        global new_click2
        new_click2 += 1

    def letterbutton3(self, self1):
        global new_click
        new_click += 1

    def letterbutton4(self, self1):
        global new_click2
        new_click2 += 1

    # Right side task
    def rightside():
        global score, right_letter, new_click
        print(right_letter)
        ws.cell(column=1, row=new_row_location, value=right_letter)
        if new_click > 0 and right_letter == "A":
            ws.cell(column=2, row=new_row_location, value='Correct')
        elif new_click > 0 and right_letter == "B":
            ws.cell(column=2, row=new_row_location, value='Wrong')
        elif new_click < 1 and right_letter == "A":
            ws.cell(column=2, row=new_row_location, value='Miss')

        if right_letter == "A" and new_click > 0:
            score += 30
            new_click = 0
            print(score)
        else:
            print(score)
            new_click = 0

        right_letter = np.random.choice(tuple(sample_set), p=[0.5, 0.5])
        actr.add_button_to_exp_window(
            window, text=right_letter, action='letterbutton',
            x=985, y=310, height=90, width=100, color='gray'
        )
        actr.add_button_to_exp_window(
            window, text=str(score), action='x',
            x=665, y=330, height=50, width=90, color='white'
        )
        new_click = 0

    # Clear & draw screen for a trial
    def clear():
        actr.clear_exp_window(window)
        timer_thread = Thread(target=timer)
        timer_thread.start()

        global sleep_duration
        global row1, row2, col
        global new_row_location

        # Score box
        actr.add_button_to_exp_window(
            window, text="0", action='x',
            x=665, y=330, height=50, width=90, color='white'
        )
        actr.add_text_to_exp_window(window, text="Score", x=685, y=300, font_size=18)

        ## The squares where the alerts will appear are placed ##
        actr.add_image_to_exp_window(window, text='ss', file="dikey.gif", x=120, y=150, width=11, height=450)
        actr.add_image_to_exp_window(window, text='ss', file="yatay.gif", x=122, y=150, width=455, height=11)
        actr.add_image_to_exp_window(window, text='ss', file="dikey.gif", x=572, y=150, width=11, height=450)
        actr.add_image_to_exp_window(window, text='ss', file="yatay.gif", x=122, y=595, width=460, height=11)

        actr.add_image_to_exp_window(window, text='ss', file="dikey.gif", x=810, y=150, width=11, height=450)
        actr.add_image_to_exp_window(window, text='ss', file="yatay.gif", x=812, y=150, width=455, height=11)
        actr.add_image_to_exp_window(window, text='ss', file="dikey.gif", x=1260, y=150, width=11, height=450)
        actr.add_image_to_exp_window(window, text='ss', file="yatay.gif", x=812, y=595, width=460, height=11)

        actr.add_text_to_exp_window(window, text="High Reward", x=250, y=120, font_size=20)
        actr.add_text_to_exp_window(window, text="Low Reward",  x=990, y=120, font_size=20)
        actr.add_button_to_exp_window(window, text="Test", action='test', x=630, y=75, width=130, height=40)

        # Block numbering per phase
        if trial <= 9:
            block = 1
        elif trial <= 18:
            block = 2
        elif trial <= 27:
            block = 3
        elif trial <= 36:
            block = 4
        elif trial <= 45:
            block = 5
        elif trial <= 54:
            block = 1
        elif trial <= 63:
            block = 2
        elif trial <= 72:
            block = 3
        elif trial <= 81:
            block = 4
        elif trial <= 90:
            block = 5
        elif trial <= 99:
            block = 1
        elif trial <= 108:
            block = 2
        elif trial <= 117:
            block = 3
        elif trial <= 126:
            block = 4
        elif trial <= 135:
            block = 5
        else:
            block = 5

        actr.add_text_to_exp_window(
            window, text=f"Bu {block}. bloktur.",
            x=1100, y=650, font_size=18
        )

    # Register ACT-R commands
    actr.add_command("clear", clear, "Closes the instruction window.")
    actr.add_command("letterbutton",  letterbutton,  "Increases/decreases score.")
    actr.add_command("test",          test,          "Deducts 10 points.")
    actr.add_command("leftside",      leftside,      "Adds 100 points.")
    actr.add_command("rightside",     rightside,     "Adds 30 points.")
    actr.add_command("letterbutton2", letterbutton2, "")
    actr.add_command("letterbutton3", letterbutton3, "")
    actr.add_command("letterbutton4", letterbutton4, "")


    # Open experiment window & intro
    window = actr.open_exp_window("Experiment", visible=True, width=1700, height=760)
    actr.add_text_to_exp_window(
        window,
        text="Şimdi asıl göreve başlamak için aşağıdaki 'Göreve Başla' butonuna tıklayınız.",
        x=225, width=400, y=280, font_size=22
    )
    actr.add_text_to_exp_window(
        window,
        text="Unutmayın sol tarafta görev gelebilmesi için 7 saniyenin geçmiş olması ve",
        x=225, width=400, y=350, font_size=22
    )
    actr.add_text_to_exp_window(
        window,
        text="Test-Et' butonuna tıklamanız gerekmektedir",
        x=450, width=400, y=400, font_size=22
    )
    actr.add_button_to_exp_window(
        window, text="Göreve Başla", x=620, y=470, action='clear', height=70, width=150, color='gray'
    )

if __name__ == "__main__":
    global sleep_duration
    main()
