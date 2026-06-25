from tkinter import *
from tkinter import ttk, messagebox
from deep_translator import GoogleTranslator
import win32com.client

# Text-to-Speech Engine
speaker = win32com.client.Dispatch("SAPI.SpVoice")

# Language Codes
language_codes = {
    "English": "en",
    "Hindi": "hi",
    "Telugu": "te",
    "Tamil": "ta",
    "Kannada": "kn",
    "Malayalam": "ml",
    "French": "fr",
    "German": "de",
    "Spanish": "es",
    "Japanese": "ja",
    "Korean": "ko",
    "Chinese": "zh-CN",
    "Arabic": "ar"
}

# Translate Function
def translate_text():
    try:
        text = input_text.get("1.0", END).strip()

        if not text:
            messagebox.showwarning("Warning", "Please enter text.")
            return

        target_lang = language_codes[language_combo.get()]

        translated = GoogleTranslator(
            source="auto",
            target=target_lang
        ).translate(text)

        output_text.delete("1.0", END)
        output_text.insert(END, translated)

    except Exception as e:
        messagebox.showerror("Translation Error", str(e))

# Speak Function
def speak_text():
    try:
        text = output_text.get("1.0", END).strip()

        if not text:
            messagebox.showwarning(
                "Warning",
                "No translated text available."
            )
            return

        speaker.Speak(text)

    except Exception as e:
        messagebox.showerror("Speech Error", str(e))

# Copy Function
def copy_text():
    text = output_text.get("1.0", END)

    root.clipboard_clear()
    root.clipboard_append(text)

    messagebox.showinfo(
        "Copied",
        "Text copied successfully."
    )

# Clear Function
def clear_text():
    input_text.delete("1.0", END)
    output_text.delete("1.0", END)

# GUI Window
root = Tk()
root.title("Language Translation Tool")
root.geometry("900x700")
root.configure(bg="#f2f6f9")

# Heading
title = Label(
    root,
    text="🌍 Language Translation Tool",
    font=("Arial", 24, "bold"),
    bg="#f2f6f9",
    fg="navy"
)
title.pack(pady=15)

# Input Label
Label(
    root,
    text="Enter Text",
    font=("Arial", 14, "bold"),
    bg="#f2f6f9"
).pack()

# Input Text Area with Scrollbar
input_frame = Frame(root)
input_frame.pack(pady=10)

input_scroll = Scrollbar(input_frame)
input_scroll.pack(side=RIGHT, fill=Y)

input_text = Text(
    input_frame,
    width=90,
    height=10,
    font=("Arial", 12),
    yscrollcommand=input_scroll.set
)

input_text.pack(side=LEFT)
input_scroll.config(command=input_text.yview)

# Language Selection
Label(
    root,
    text="Select Language",
    font=("Arial", 14, "bold"),
    bg="#f2f6f9"
).pack(pady=10)

language_combo = ttk.Combobox(
    root,
    values=list(language_codes.keys()),
    state="readonly",
    width=30
)

language_combo.pack()
language_combo.set("Hindi")

# Buttons
button_frame = Frame(root, bg="#f2f6f9")
button_frame.pack(pady=20)

Button(
    button_frame,
    text="Translate",
    bg="green",
    fg="white",
    font=("Arial", 12, "bold"),
    width=12,
    command=translate_text
).grid(row=0, column=0, padx=10)



Button(
    button_frame,
    text="Copy",
    bg="orange",
    fg="white",
    font=("Arial", 12, "bold"),
    width=12,
    command=copy_text
).grid(row=0, column=2, padx=10)

Button(
    button_frame,
    text="Clear",
    bg="red",
    fg="white",
    font=("Arial", 12, "bold"),
    width=12,
    command=clear_text
).grid(row=0, column=3, padx=10)

# Output Label
Label(
    root,
    text="Translated Text",
    font=("Arial", 14, "bold"),
    bg="#f2f6f9"
).pack()

# Output Text Area with Scrollbar
output_frame = Frame(root)
output_frame.pack(pady=10)

output_scroll = Scrollbar(output_frame)
output_scroll.pack(side=RIGHT, fill=Y)

output_text = Text(
    output_frame,
    width=90,
    height=10,
    font=("Arial", 12),
    yscrollcommand=output_scroll.set
)

output_text.pack(side=LEFT)
output_scroll.config(command=output_text.yview)

# Footer
Label(
    root,
    text="Python Language Translator with Text-to-Speech",
    font=("Arial", 10),
    bg="#f2f6f9",
    fg="gray"
).pack(pady=10)

root.mainloop()