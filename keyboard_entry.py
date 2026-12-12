"""Physical-style keyboard entry into a foreground Windows Excel window."""
import ctypes
import time
from ctypes import wintypes

DEFAULT_WPM = 70

def character_interval(wpm=DEFAULT_WPM):
    if wpm <= 0:
        raise ValueError("WPM must be positive")
    return 60 / (5 * wpm)

def control_formula(value):
    """Encode embedded CSV control characters without using paste or COM writes."""
    if not any(ord(c) < 32 for c in value):
        return None
    parts, text = [], []
    def flush():
        if text:
            parts.append('"' + ''.join(text).replace('"', '""') + '"')
            text.clear()
    for char in value:
        if ord(char) < 32:
            flush()
            parts.append(f"CHAR({ord(char)})")
        else:
            text.append(char)
    flush()
    return "=" + "&".join(parts)

def cell_text(value):
    # A leading apostrophe makes text literal, including leading zeros,
    # punctuation, formulas from untrusted input, and number-like strings.
    return control_formula(value) or ("'" + value if value else "")

class Keyboard:
    def __init__(self, hwnd, wpm=DEFAULT_WPM):
        import win32gui
        import win32api
        self.gui, self.api = win32gui, win32api
        self.hwnd = int(hwnd)
        self.interval = character_interval(wpm)
        self.user32 = ctypes.WinDLL("user32", use_last_error=True)
        ulong_ptr = ctypes.c_size_t
        class KEYBDINPUT(ctypes.Structure):
            _fields_ = [("wVk", wintypes.WORD), ("wScan", wintypes.WORD),
                        ("dwFlags", wintypes.DWORD), ("time", wintypes.DWORD),
                        ("dwExtraInfo", ulong_ptr)]
        class MOUSEINPUT(ctypes.Structure):
            _fields_ = [("dx", wintypes.LONG), ("dy", wintypes.LONG),
                        ("mouseData", wintypes.DWORD), ("dwFlags", wintypes.DWORD),
                        ("time", wintypes.DWORD), ("dwExtraInfo", ulong_ptr)]
        class HARDWAREINPUT(ctypes.Structure):
            _fields_ = [("uMsg", wintypes.DWORD), ("wParamL", wintypes.WORD),
                        ("wParamH", wintypes.WORD)]
        class INPUTUNION(ctypes.Union):
            _fields_ = [("ki", KEYBDINPUT), ("mi", MOUSEINPUT), ("hi", HARDWAREINPUT)]
        class INPUT(ctypes.Structure):
            _fields_ = [("type", wintypes.DWORD), ("value", INPUTUNION)]
        self.INPUT, self.KEYBDINPUT = INPUT, KEYBDINPUT
        self.user32.SendInput.argtypes = (wintypes.UINT, ctypes.POINTER(INPUT), ctypes.c_int)
        self.user32.SendInput.restype = wintypes.UINT

    def check(self):
        # F8 is polled globally; no keyboard input is sent to another app.
        if self.api.GetAsyncKeyState(0x77) & 0x8000:
            raise KeyboardInterrupt("F8 requested stop")
        if self.gui.GetForegroundWindow() != self.hwnd:
            raise RuntimeError("Excel lost foreground focus. Stopped before further typing.")

    def pair(self, vk=0, scan=0, flags=0):
        self.check()
        inputs = (self.INPUT * 2)()
        for i in range(2):
            inputs[i].type = 1
            inputs[i].value.ki = self.KEYBDINPUT(vk, scan, flags | (2 if i else 0), 0, 0)
        if self.user32.SendInput(2, inputs, ctypes.sizeof(self.INPUT)) != 2:
            raise OSError("Windows rejected a keyboard event")

    def type_text(self, value):
        # Unicode keyboard packets preserve non-ASCII characters without clipboard.
        # Pace every character, including any literal-text prefix or formula syntax.
        for char in value:
            start = time.monotonic()
            units = char.encode("utf-16-le")
            for offset in range(0, len(units), 2):
                self.pair(scan=int.from_bytes(units[offset:offset+2], "little"), flags=4)
            time.sleep(max(0, self.interval - (time.monotonic() - start)))

    def key(self, vk):
        self.pair(vk=vk)
        time.sleep(self.interval)

    def type_row(self, row):
        for index, value in enumerate(row):
            if value:
                self.key(0x71)  # F2 explicitly enters in-cell edit mode.
                self.type_text(cell_text(value))
            else:
                self.key(0x2E)  # Delete an existing cell on resumed rows.
            self.key(0x09 if index < len(row)-1 else 0x0D)  # Tab, then Enter
