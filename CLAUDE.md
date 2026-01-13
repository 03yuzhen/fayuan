# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**MyAutoPool** is a Windows-based Python RPA (Robotic Process Automation) application for automating email sending operations to Chinese email services (QQ Mail, 163 Mail) and government court systems.

**Language:** Python 3.12.8
**Primary GUI Framework:** PySide6 (Qt6 for Python)
**Browser Automation:** Playwright with Chromium

## Running Applications

### Main Multi-Service Application
```bash
python gui_app.py
```

### Court System Automation
```bash
python gui_fayuan.py
```

### Standalone QQ Mail (CLI-based)
```bash
python qq.py
```

### Demo Application
```bash
python main.py
```

## Development Environment

### Virtual Environment
The project uses a virtual environment located at `venv/`. Activate it before development:

**Windows:**
```bash
venv\Scripts\activate
```

### Key Dependencies
- **PySide6** (6.10.1) - Qt GUI framework
- **qfluentwidgets** (1.10.5) - Fluent UI components for modern Windows-style interface
- **playwright** (1.57.0) - Browser automation
- **openpyxl** (3.1.5) - Excel file operations
- **ddddocr** (1.5.6) - OCR for Chinese captcha recognition
- **opencv-python-headless** (4.12.0.88) - Image processing

Install Playwright browsers after installation:
```bash
playwright install chromium
```

## Architecture

### Application Structure

The codebase consists of multiple specialized applications sharing common patterns:

```
MyAutoPool/
├── gui_app.py          # Main multi-service email automation (QQ, 163)
├── gui_fayuan.py       # Court system login automation with OCR
├── qq.py               # Standalone QQ mail automation (CLI)
├── old.py              # Legacy version
├── main.py             # Demo application
├── user_data/          # Browser profile for QQ automation
├── user_data_163/      # Browser profile for 163 mail
└── user_data_court/    # Browser profile for court system
```

### Core Design Pattern: Worker Thread with GUI

All GUI applications follow the same architecture pattern:

1. **QThread Worker Class** (`AutomationWorker*`) - Handles automation in background thread
   - Emits `log_signal(str)` for real-time logging to GUI
   - Emits `finished_signal()` when complete
   - Uses Playwright's `sync_playwright()` context

2. **TaskConfigDialog** (MessageBoxBase) - Configuration dialog
   - Excel file selection for batch operations
   - Attachment file selection
   - User credential selection (asset-based for court system)
   - Real-time log display (TextEdit, read-only)
   - Start button that triggers the worker

3. **ScriptListPage** (QFrame) - Main interface
   - Displays available automation scripts as cards
   - Each card has a play button that opens the TaskConfigDialog

4. **FluentWindow** - Main application window
   - Uses Fluent Design (light theme)
   - Navigation with qfluentwidgets components

### Browser Automation Pattern

All automation workers follow this pattern:

```python
with sync_playwright() as p:
    context = p.chromium.launch_persistent_context(
        user_data_dir,
        headless=False,
        args=["--disable-blink-features=AutomationControlled"],
        viewport={'width': 1280, 'height': 800}
    )
    page = context.pages[0]
    # Anti-detection script
    page.add_init_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

    # Automation logic here...

    context.close()
```

**Key Points:**
- Each service has its own `user_data_*` directory for persistent sessions
- `headless=False` allows manual intervention (e.g., captcha solving)
- Anti-detection measures prevent bot detection
- XPath selectors are heavily used for dynamic element targeting

### Data Flow

**Excel Input Format:**
- Row 1: Headers (ignored)
- Row 2+: `[Account/Username, Password, Recipient Email]`

**Court System Asset Management:**
- Credentials stored in `USER_ASSETS` dictionary (gui_fayuan.py:18-20)
- Dropdown selection maps to username/password pairs

### Signal Communication Pattern

Workers communicate with GUI via Qt signals:
```python
# In worker
self.log_signal.emit("Status message")
self.finished_signal.emit()

# In dialog
self.worker.log_signal.connect(lambda t: self.log_text.append(f"[{time.strftime('%H:%M:%S')}] {t}"))
self.worker.finished_signal.connect(lambda: self.start_btn.setEnabled(True))
```

## Code Conventions

### UI Framework Usage
- **qfluentwidgets** components: `FluentWindow`, `CardWidget`, `PushButton`, `PrimaryPushButton`, `LineEdit`, `TextEdit`, `ComboBox`, `StrongBodyLabel`, `CaptionLabel`, `FluentIcon as FIF`
- **Theme:** Light theme (`setTheme(Theme.LIGHT)`)
- **Layouts:** `QVBoxLayout`, `QHBoxLayout` with consistent margins (30, 40, 30, 30)

### Element Selection Strategies

1. **Frame locators** for iframe content:
   ```python
   login_frame = page.frame_locator('iframe[id^="x-URS-iframe"]')
   ```

2. **XPath with partial matching** (for dynamic IDs):
   ```python
   subject_xpath = '//input[contains(@id, "_subjectInput")]'
   ```

3. **Fallback pattern** for unreliable selectors:
   ```python
   try:
       page.locator(xpath_primary).first.click(timeout=5000)
   except:
       page.locator(xpath_fallback).first.click()
   ```

### Chinese Language Considerations
- OCR uses `ddddocr` for Chinese text recognition
- UI text and log messages are in Chinese
- Excel data may contain Chinese characters

## Adding New Automation Scripts

To add a new email service or automation target:

1. **Create Worker Class** - Inherit from `QThread`:
   ```python
   class AutomationWorkerNew(QThread):
       log_signal = Signal(str)
       finished_signal = Signal()

       def __init__(self, excel_path, file_path):
           super().__init__()
           # Initialize parameters

       def run(self):
           # Implementation using sync_playwright
   ```

2. **Add to ScriptListPage** - Create a `ScriptBar` item:
   ```python
   new_item = ScriptBar("图标", "服务名称", self)
   new_item.play_clicked.connect(lambda: self.open_dialog("标题", AutomationWorkerNew))
   ```

3. **Create user_data Directory** - For persistent browser profile:
   ```python
   user_data_dir = os.path.join(os.getcwd(), "user_data_newservice")
   ```

## Important Notes

- **No automated tests** - Manual testing required
- **No formal build process** - Run directly via Python
- **Hardcoded credentials** - `USER_ASSETS` in gui_fayuan.py contains plaintext passwords
- **Manual intervention required** - Captchas may need human interaction
- **Browser profiles** - Each service maintains separate login state in `user_data*` directories
- **Error handling** - Workers catch exceptions and log to GUI, then continue to next account
