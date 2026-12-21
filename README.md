# TypewriterAddin

A Microsoft Word global add-in that lets you fake-type pre-written essays character by character. Each keypress outputs the next character from a loaded essay, making it look like you're typing in real time.

## Features

- **3 essay slots** — load up to 3 separate essays and switch between them
- **Character-by-character output** — every keypress types the next character from the essay
- **Resume support** — stop and resume from where you left off
- **Works on any document** — global add-in works with any Word document or template
- **Clean toggle** — normal typing is fully restored when you stop

## Shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl+Shift+1` | Start/stop Essay 1 |
| `Ctrl+Shift+2` | Start/stop Essay 2 |
| `Ctrl+Shift+3` | Start/stop Essay 3 |

## Installation

### Prerequisites

- Microsoft Word (Windows, with macros enabled)
- VBA macro security: Trust Center > Macro Settings > **Enable all macros**
- Trust Center > **Trust access to the VBA project object model** (checked)

### Steps

1. Edit `essay1.txt`, `essay2.txt`, and `essay3.txt` with your essays.
2. Close Word completely.
3. Open a terminal in this folder and run:

```
cscript //nologo build.vbs
```

4. Open Word. The add-in loads automatically.

## Updating Essays

1. Edit the `.txt` files with your new text.
2. Close Word.
3. Run `cscript //nologo build.vbs` again.

## How It Works

The add-in installs as a global template in Word's STARTUP folder. It uses a Windows API keyboard hook (`WH_KEYBOARD`) to intercept keystrokes while active. When you press any typing key, it outputs the next character from the loaded essay instead. Modifier combos (Ctrl, Alt) pass through normally so shortcuts still work.

## Uninstalling

Delete `TypewriterAddin.dotm` from your Word STARTUP folder:

```
%AppData%\Microsoft\Word\STARTUP\TypewriterAddin.dotm
```

## Disclaimer

This tool is provided for personal productivity and educational purposes only. The author is not responsible for any misuse. Users are solely responsible for ensuring their use complies with all applicable rules, policies, and regulations.

## License

MIT
