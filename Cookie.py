import pyautogui, time
#import wmi
#from datetime import datetime,date,timedelta
#import os
#from openpyxl import load_workbook, Workbook
#import csv


if not "start and end time":
    start = time.time()
    time.sleep(10)
    end = time.time()
    print(start)
    print(end)
    print(end-start)
    exit()

if  'main':
    cookie_time = []
    pyautogui.moveTo(212,550)
    pyautogui.PAUSE = 0
    delay = 0.02
    time.sleep(2)
    while True:
        x , y = pyautogui.position()
        if x>500:
            print('sleeping 5')
            time.sleep(10)
       
        else:
            if x< 60:#formerly 90 for mid screen and 775 above
                print('gold cookies clicked on:',end=" ")
                print(len(cookie_time))
                exit()
            try:
                pyautogui.click(pyautogui.locateCenterOnScreen(r"C:\Users\COH\Pictures\Screenshots\golden cookie.png" , confidence=.85))
                pyautogui.moveTo(212,550)
                #print(f"cookie clicked at{time.localtime()}")
                cookie_time.append(time.localtime())
                cookie_spree = 1

                #move view to bottom
                for i in range (3):
                    pyautogui.click(1401,943)
                    time.sleep(.01)
                
                try:
                    time.sleep(1)
                    #check that it is indeed a clcick mutiplier condition
                    pyautogui.locateCenterOnScreen(r"C:\Users\COH\Pictures\Screenshots\mutiple aura.png" , confidence=.95)
                    print('aura seen')
                    
                    pyautogui.click(pyautogui.locateCenterOnScreen(r"C:\Users\COH\Pictures\Screenshots\summon.png" , confidence=.85))
                    #click on summon
                    print('summon')

                except:
                    pass
                pyautogui.moveTo(212,550)
            except:
                cookie_spree = 0

            for i in range (10):
                
                if cookie_spree == 1:
                    try:
                        for pos in pyautogui.locateAllOnScreen(r"C:\Users\COH\Pictures\Screenshots\summon.png" , confidence=.85):
                            pyautogui.click(((pos[0]+pos[1])/2),((pos[2]+pos[3])/2))

                            cookie_time.append(time.localtime())

                        pyautogui.moveTo(212,550)
                        time.sleep(.01)
                    except:
                        pass
                
                pyautogui.click()
                time.sleep(delay)
                pyautogui.move(100,0)
                pyautogui.click()
                time.sleep(delay)
                pyautogui.move(0,100)
                pyautogui.click()
                time.sleep(delay)
                pyautogui.move(-100,0)
                pyautogui.click()
                time.sleep(delay)
                pyautogui.move(0,-100)
                time.sleep(delay)
            if y > 600:
                pyautogui.moveTo(500,-100)
                pyautogui.click()
                pyautogui.scroll(-500)
                pyautogui.moveTo(212,550)

        Eleven_sec = Eleven_sec + 1

        delay_zam= 0.1
        if Eleven_sec  > 6: #"G Mill"
            #Click on tool bar scroll
            pyautogui.keyDown("shift")
            #Click on sell
            pyautogui.click(1478,240)
            time.sleep(delay_zam)
            
            #Click on Farms
            pyautogui.click(1502,484)
            time.sleep(delay_zam)

            #Click on grandma
            pyautogui.click(1502,394)
            time.sleep(delay_zam)

            #Click on cursers
            pyautogui.click(1502,304)
            time.sleep(delay_zam)

            #Click on buy
            pyautogui.click(1489,214)
            time.sleep(delay_zam)
            
            #Click on Farms
            pyautogui.click(1502,484)
            time.sleep(delay_zam)

            #Click on grandma
            pyautogui.click(1502,394)
            time.sleep(delay_zam)


            #Click on cursers
            pyautogui.click(1502,304)
            time.sleep(delay_zam)
            pyautogui.keyUp("shift")


            pyautogui.moveTo(212,550)
            
            Eleven_sec = 0

        print(Eleven_sec)
            


    exit()