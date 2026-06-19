import speech_recognition as sr
from text_to_num import text2num
import math
import win32com.client

def oprecogniser():
     
    global operation

    if 'addition' in text.lower() or '+' in text.lower()  or 'add' in text.lower():
          operation="+"
    elif 'subtraction' in text.lower() or '-' in text.lower() or 'suntract' in text.lower():
         operation='-'
    elif 'multiplication' in text.lower() or '*' in text.lower() or 'multiply' in text.lower() or 'into' in text.lower() or 'x' in text.lower():
         operation='*'
    elif 'modulus' in text.lower() or 'remainder' in text.lower():
         operation='||'
    elif 'division' in text.lower() or '/' in text.lower() or 'divide' in text.lower():
         operation='/'
    elif 'square root' in text.lower() or 'squareroot' in text.lower():
         operation='√2'
    elif 'cube root' in text.lower() or 'cuberoot' in text.lower():
         operation='√3'
    elif 'cube' in text.lower():
         operation='^3'
    elif 'factorial' in text.lower():
         operation='!'
    elif 'square' in text.lower():
         operation='^2'
    elif 'power' in text.lower():
         operation='&'
    elif 'percentage' in text.lower() or 'percent' in text.lower():
         operation='%'
    


speaker = win32com.client.Dispatch("SAPI.SpVoice")

speaker.Speak("Initializing Voice Calculator")

while True:
    r = sr.Recognizer()

    with sr.Microphone() as source:
        print("listning...")
        r.adjust_for_ambient_noise(source, duration=2)
        audio = r.listen(source)
        
    try:
         text = r.recognize_google(audio, language="en-IN")
         print(text)
         words=text.split()

         number=[]
         number1=[]
         number_s=[]
         for i in words:
     
                try:
                    num=text2num(i, "en")
                    number.append(num)
                    if num==int(num):
                            number1.append(num)
     
                except:
                     
                      number1=words

         for item in number1:
              
                try:
                    nums=int(item)
                    number_s.append(nums)
               
                except:
                   pass
          
     #     print(number_s)

         oprecogniser()
     #     print(operation)

         a= number_s[0]
         if len(number_s)>1:
             b=number_s[1]

         match operation:
              
              case '+':
                   
                   answer= sum(number_s)
     
                     
              case '-':
                   answer=0
                   for no in number_s:
                           answer=answer-no
                           if number_s[0]==no:
                                   answer=answer*-1

                        
                 
              case '*':
                   answer=1
                   for no in number_s:
                           answer=answer*no
                 
              case '/':
                    for no in number_s:
                      if number_s[0] == no:
                        answer = no
                      else:
                        answer = answer / no
              case '√2':
                     
                    answer= math.sqrt(a) 
              case '^3' :  
                   answer=math.pow(a, 3) 
              case '^2' :  
                   answer=math.pow(a, 2) 
              case '&' :  
                   answer=math.pow(a, b) 
              case '||' :  
                   answer=a%b 
              case '%' :  
                   answer=(a*b) / 100
              case '√3' :  
                   answer = a ** (1/3)
                   
               
              case '!':
                   answer=math.factorial(a) 
                   
         print(number_s)
         print(f"The answer is {answer}")  
     

         speaker = win32com.client.Dispatch("SAPI.SpVoice")
         speaker.Speak(f"The answer is {answer}")


       

    except:
         print("sorry could not understand,Say again")





         

