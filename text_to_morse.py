import tkinter as tk
from tkinter import messagebox, ttk, filedialog
import threading
import winsound
import time
import wave
import struct

# ===== Kamus Morse =====
MORSE_CODE_DICT = {
    'A': '.-', 'B': '-...', 'C': '-.-.', 'D': '-..', 'E': '.',
    'F': '..-.', 'G': '--.', 'H': '....', 'I': '..', 'J': '.---',
    'K': '-.-', 'L': '.-..', 'M': '--', 'N': '-.', 'O': '---',
    'P': '.--.', 'Q': '--.-', 'R': '.-.', 'S': '...', 'T': '-',
    'U': '..-', 'V': '...-', 'W': '.--', 'X': '-..-', 'Y': '-.--',
    'Z': '--..',
    '1': '.----', '2': '..---', '3': '...--', '4': '....-', '5': '.....',
    '6': '-....', '7': '--...', '8': '---..', '9': '----.', '0': '-----',
    ',': '--..--', '.': '.-.-.-', '?': '..--..', '/': '-..-.',
    '-': '-....-', '(': '-.--.', ')': '-.--.-', ' ': '/'
}

# ===== Global =====
playing = False
frequency = 800  # Hz

# ===== Fungsi konversi =====
def text_to_morse(text):
    morse = []
    for char in text.upper():
        if char in MORSE_CODE_DICT:
            morse.append(MORSE_CODE_DICT[char])
    return ' '.join(morse)

# ===== Hitung durasi berdasarkan WPM =====
def get_dot_duration(wpm):
    # standar: 1 word = 50 unit (International Morse)
    return int(1200 / wpm)  # ms per dot

# ===== Fungsi mainkan beep =====
def play_morse(morse_code, wpm, loop=False):
    global playing
    dot_duration = get_dot_duration(wpm)
    dash_duration = 3 * dot_duration
    while playing:
        for symbol in morse_code:
            if not playing:
                return
            if symbol == '.':
                winsound.Beep(frequency, dot_duration)
            elif symbol == '-':
                winsound.Beep(frequency, dash_duration)
            elif symbol == ' ':
                time.sleep(dot_duration / 1000 * 2)
            elif symbol == '/':
                time.sleep(dot_duration / 1000 * 6)
            time.sleep(dot_duration / 1000)
        if not loop:
            break
        time.sleep(1)  # jeda antar loop

# ===== Tombol konversi =====
def on_convert():
    text = entry_text.get()
    if not text.strip():
        messagebox.showwarning("Peringatan", "Masukkan teks terlebih dahulu!")
        return
    morse = text_to_morse(text)
    text_morse.delete(1.0, tk.END)
    text_morse.insert(tk.END, morse)

# ===== Tombol play 1X =====
def on_play_once():
    global playing
    morse_code = text_morse.get(1.0, tk.END).strip()
    if not morse_code:
        messagebox.showwarning("Peringatan", "Tidak ada sandi Morse untuk dimainkan!")
        return
    wpm = int(combo_wpm.get())
    playing = True
    threading.Thread(target=play_morse, args=(morse_code, wpm, False), daemon=True).start()
    lbl_status.config(text="Status: Playing 1X", fg="green")

# ===== Tombol play loop =====
def on_play_loop():
    global playing
    morse_code = text_morse.get(1.0, tk.END).strip()
    if not morse_code:
        messagebox.showwarning("Peringatan", "Tidak ada sandi Morse untuk dimainkan!")
        return
    wpm = int(combo_wpm.get())
    playing = True
    threading.Thread(target=play_morse, args=(morse_code, wpm, True), daemon=True).start()
    lbl_status.config(text="Status: Playing Loop", fg="green")

# ===== Tombol stop =====
def on_stop():
    global playing
    playing = False
    lbl_status.config(text="Status: Stopped", fg="red")

# ===== Fungsi simpan file .wav =====
def on_save():
    morse_code = text_morse.get(1.0, tk.END).strip()
    if not morse_code:
        messagebox.showwarning("Peringatan", "Tidak ada sandi Morse untuk disimpan!")
        return
    wpm = int(combo_wpm.get())
    dot_duration = get_dot_duration(wpm)
    dash_duration = 3 * dot_duration
    filename = filedialog.asksaveasfilename(defaultextension=".wav",
                                            filetypes=[("WAV file", "*.wav")])
    if not filename:
        return

    framerate = 44100
    amplitude = 16000
    data = []

    # buat beep waveform sederhana
    for symbol in morse_code:
        duration_ms = 0
        if symbol == '.':
            duration_ms = dot_duration
        elif symbol == '-':
            duration_ms = dash_duration
        elif symbol == ' ':
            duration_ms = dot_duration*2
        elif symbol == '/':
            duration_ms = dot_duration*6
        if duration_ms == 0:
            continue
        n_samples = int(framerate * (duration_ms/1000))
        for i in range(n_samples):
            sample = int(amplitude * (1 if symbol in ['.', '-'] else 0))
            data.append(sample)

    # simpan sebagai WAV
    with wave.open(filename, 'w') as wav_file:
        wav_file.setparams((1, 2, framerate, 0, 'NONE', 'not compressed'))
        for sample in data:
            wav_file.writeframes(struct.pack('h', sample))
    messagebox.showinfo("Sukses", f"File berhasil disimpan: {filename}")

# ===== GUI =====
root = tk.Tk()
root.title("TEXT TO MORSE + BEEP PLAYER")
root.geometry("550x450")
root.configure(bg="#ADD8E6")

lbl_title = tk.Label(root, text="TEXT TO MORSE CONVERTER", font=("Arial", 16, "bold"), bg="#ADD8E6")
lbl_title.pack(pady=10)

frame_input = tk.Frame(root, bg="#ADD8E6")
frame_input.pack(pady=5)
lbl_text = tk.Label(frame_input, text="Masukkan Teks:", font=("Arial", 12), bg="#ADD8E6")
lbl_text.pack()
entry_text = tk.Entry(frame_input, font=("Arial", 12), width=45)
entry_text.pack(pady=5)

btn_convert = tk.Button(root, text="Konversi ke Morse", font=("Arial", 11, "bold"),
                        bg="#4682B4", fg="white", command=on_convert)
btn_convert.pack(pady=5)

lbl_morse = tk.Label(root, text="Hasil Sandi Morse:", font=("Arial", 12), bg="#ADD8E6")
lbl_morse.pack()
text_morse = tk.Text(root, height=5, width=60, font=("Courier", 12))
text_morse.pack(pady=5)

# Dropdown tempo
frame_tempo = tk.Frame(root, bg="#ADD8E6")
frame_tempo.pack(pady=5)
lbl_wpm = tk.Label(frame_tempo, text="Atur Tempo (WPM):", font=("Arial", 11), bg="#ADD8E6")
lbl_wpm.pack(side="left", padx=5)
combo_wpm = ttk.Combobox(frame_tempo, values=list(range(5, 55, 5)), width=5, state="readonly")
combo_wpm.set(20)  # default
combo_wpm.pack(side="left")

# Tombol Play/Stop/Save
frame_buttons = tk.Frame(root, bg="#ADD8E6")
frame_buttons.pack(pady=10)
btn_play_once = tk.Button(frame_buttons, text="Play 1X", font=("Arial", 11, "bold"),
                          bg="#32CD32", fg="white", width=10, command=on_play_once)
btn_play_once.grid(row=0, column=0, padx=5)
btn_play_loop = tk.Button(frame_buttons, text="Play Loop", font=("Arial", 11, "bold"),
                          bg="#228B22", fg="white", width=10, command=on_play_loop)
btn_play_loop.grid(row=0, column=1, padx=5)
btn_stop = tk.Button(frame_buttons, text="Stop", font=("Arial", 11, "bold"),
                     bg="#DC143C", fg="white", width=10, command=on_stop)
btn_stop.grid(row=0, column=2, padx=5)
btn_save = tk.Button(frame_buttons, text="Save", font=("Arial", 11, "bold"),
                     bg="#1E90FF", fg="white", width=10, command=on_save)
btn_save.grid(row=0, column=3, padx=5)

# Status
lbl_status = tk.Label(root, text="Status: Stopped", font=("Arial", 10), bg="#ADD8E6", fg="red")
lbl_status.pack(pady=5)

# Footer
lbl_footer = tk.Label(root, text="© 2025 - Morse Translator by Sofan Hadi",
                      font=("Arial", 9), bg="#ADD8E6", fg="#333")
lbl_footer.pack(side="bottom", pady=5)

root.mainloop()
