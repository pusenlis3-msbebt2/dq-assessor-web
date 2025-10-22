import tkinter as tk
from tkinter import messagebox, ttk, filedialog
import threading
import winsound
import time
import wave

MORSE = {
    'A': '.-', 'B': '-...', 'C': '-.-.', 'D': '-..', 'E': '.',
    'F': '..-.', 'G': '--.', 'H': '....', 'I': '..', 'J': '.---',
    'K': '-.-', 'L': '.-..', 'M': '--', 'N': '-.', 'O': '---',
    'P': '.--.', 'Q': '--.-', 'R': '.-.', 'S': '...', 'T': '-',
    'U': '..-', 'V': '...-', 'W': '.--', 'X': '-..-', 'Y': '-.--',
    'Z': '--..', '1': '.----', '2': '..---', '3': '...--', '4': '....-', '5': '.....',
    '6': '-....', '7': '--...', '8': '---..', '9': '----.', '0': '-----',
    ',': '--..--', '.': '.-.-.-', '?': '..--..', '/': '-..-.', '-': '-....-', '(': '-.--.', ')': '-.--.-', ' ': '/'
}

playing = False
FREQ = 750

def text_to_morse(text):
    return ' '.join(MORSE.get(c.upper(), '') for c in text)

def play_morse_code(code, wpm, loop=False):
    dot = int(1200 / wpm)
    dash = dot * 3
    global playing
    while playing:
        for s in code:
            if not playing: return
            if s=='.': winsound.Beep(FREQ, dot)
            elif s=='-': winsound.Beep(FREQ, dash)
            elif s==' ': time.sleep(dot/500)
            elif s=='/': time.sleep(dot*6/1000)
            time.sleep(dot/1000)
        if not loop: break

def start_play(loop):
    global playing
    morse = txt_morse.get(1.0, tk.END).strip()
    if not morse: return messagebox.showwarning("Peringatan","Tidak ada sandi Morse!")
    playing = True
    threading.Thread(target=play_morse_code, args=(morse,int(combo_wpm.get()),loop), daemon=True).start()
    lbl_status.config(text=f"Status: {'Looping' if loop else '1X'}", fg="green")

def stop_play():
    global playing
    playing=False
    lbl_status.config(text="Status: Stopped", fg="red")

def save_wav():
    morse = txt_morse.get(1.0, tk.END).strip()
    if not morse: return messagebox.showwarning("Peringatan","Tidak ada sandi Morse!")
    file = filedialog.asksaveasfilename(defaultextension=".wav", filetypes=[("WAV file","*.wav")])
    if not file: return
    dot = int(1200/int(combo_wpm.get()))
    dash = dot*3
    fr = 44100
    data=[]
    for s in morse:
        dur = dot if s=='.' else dash if s=='-' else dot*2 if s==' ' else dot*6
        samples = [0]*int(fr*dur/1000)
        data.extend(samples)
    with wave.open(file,'w') as w:
        w.setparams((1,2,fr,0,'NONE','not compressed'))
        for s in data: w.writeframes(s.to_bytes(2,'little'))
    messagebox.showinfo("Sukses", f"File tersimpan: {file}")

# ===== GUI =====
root = tk.Tk()
root.title("Text to Morse")
root.geometry("500x400")
tk.Label(root,text="Text to Morse Converter",font=("Arial",16,"bold")).pack(pady=5)
tk.Label(root,text="Masukkan Teks:").pack()
entry_text = tk.Entry(root,width=40)
entry_text.pack(pady=5)
tk.Button(root,text="Konversi",command=lambda: txt_morse.delete(1.0,tk.END) or txt_morse.insert(tk.END,text_to_morse(entry_text.get()))).pack()
tk.Label(root,text="Hasil Morse:").pack()
txt_morse = tk.Text(root,height=5,width=50,font=("Courier",12))
txt_morse.pack(pady=5)

frame = tk.Frame(root)
frame.pack(pady=5)
tk.Label(frame,text="Tempo (WPM):").pack(side="left")
combo_wpm = ttk.Combobox(frame, values=list(range(5,55,5)), width=5, state="readonly")
combo_wpm.set(20)
combo_wpm.pack(side="left")

tk.Button(frame,text="Play 1X",command=lambda:start_play(False)).pack(side="left", padx=2)
tk.Button(frame,text="Play Loop",command=lambda:start_play(True)).pack(side="left", padx=2)
tk.Button(frame,text="Stop",command=stop_play).pack(side="left", padx=2)
tk.Button(frame,text="Save",command=save_wav).pack(side="left", padx=2)

lbl_status = tk.Label(root,text="Status: Stopped",fg="red")
lbl_status.pack(pady=5)

root.mainloop()
