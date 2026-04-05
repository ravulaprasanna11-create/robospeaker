import win32com.client as wincl
speaker = wincl.Dispatch("SAPI.SpVoice")
print("this a robospeaker created by prasanna")
while True:
    x = input("what you want me to speak: ")
    if x == "hello":
        break
    speaker.Speak(x)