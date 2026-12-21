# IoT-Based QR Attendance System

A computer-implemented attendance management system based on the Internet of Things (IoT) designed to automate student attendance tracking during lectures. By utilizing standard hardware (a laptop and a standard webcam) alongside unique QR codes, the system eliminates the slowness of manual roll calls and the high costs associated with specialized scanning equipment.

## Project Overview

The system operates across three main phases:
1. **QR Code Generation:** Reads a list of students from a text file and generates unique, colorized QR codes embedded with a faculty logo (`ftnlogo.png`). These QR codes are distributed to students' mobile devices via a wireless network.
2. **Real-Time Scanning & Logging:** During a lecture, students enter their details (index number, year of study, department, group, and semester) into a desktop graphical user interface (GUI) and present their QR code to a camera connected to the laptop. The system validates the code, prevents duplicate entries, and logs the timestamped attendance into a daily file (`Mmm-DD-YYYY.xlsx`).
3. **Attendance Merging & Aggregation:** After lectures, an automated script processes the daily attendance files, matches student index numbers against the master attendance sheet (`Prisutnost.xlsx`), and increments each student's total attendance count.

## System Architecture

Based on the underlying IoT architecture, the hardware and network workflow consists of:
- **Laptop Computer:** Hosts the QR generator, user interface, computer vision scanner, and temporary local storage.
- **Camera Device:** Wired directly to the laptop to capture and decode QR codes in real time.
- **Mobile Device:** Displays the student's unique QR code downloaded via a base station and wireless network.
- **Router & Internet Network:** Connects the local system to remote cloud storage/databases for centralized tracking, analysis, and point allocation.

## Technologies and Libraries Used

- **Language:** Python 3
- **QR Code Generation:** `MyQR` (`myqr`)
- **Computer Vision & Camera Capture:** OpenCV (`cv2`)
- **QR Decoding:** `pyzbar`
- **Graphical User Interface (GUI):** `tkinter` (`ttk`, `messagebox`, `PhotoImage`)
- **Excel Processing:** `openpyxl`
- **Standard Libraries:** `os`, `sys`, `time`, `datetime`, `glob`

## Repository Structure

- `Generate.py` - Reads student identifiers from `students.txt` and generates high-error-correction (`level='H'`) QR codes saved in the `qr/` directory.
- `Attend.py` - Launches the Tkinter GUI (`Provera Prisutnosti FTN Cacak`), collects student metadata, activates the webcam via OpenCV, decodes QR codes with `pyzbar`, and writes daily records to a date-stamped `.xlsx` file (tab-separated format).
- `AttendanceMerger.py` - Command-line utility that scans for daily attendance files (`Mmm-DD-YYYY.xlsx`), extracts index numbers (supporting both tab-separated and standard Excel formats), and updates the `Prisutnost` column in the master `Prisutnost.xlsx` file.
- `students.txt` - Input text file containing student entries (one per line) used by `Generate.py`.
- `ftnlogo.png` - Optional logo image displayed in the GUI and embedded into generated QR codes.

## Prerequisites and Installation

Install the required Python packages using `pip`:

```bash
pip install MyQR opencv-python pyzbar openpyxl
```

*Note: Depending on your operating system, `pyzbar` may require the `zbar` shared library to be installed on your system. `tkinter` is included with most standard Python installations.*

## Usage

### 1. Generate QR Codes
Create a `students.txt` file in the root directory with one student identifier per line, and optionally place `ftnlogo.png` in the same folder. Run:

```bash
python Generate.py
```

The generated QR codes will be saved in the `qr/` folder.

### 2. Run the Attendance Scanner
Launch the GUI and scanning module:

```bash
python Attend.py
```

1. Fill in all required fields: Index Number (`Broj indexa`), Year (`Godina studija`), Department (`Smer`), Group (`Grupa`), and Semester (`Semestar`).
2. Click `Prijavi se` to open the camera window.
3. Hold the student's QR code in front of the camera. Once scanned and validated, the record is saved to `<Month>-<Day>-<Year>.xlsx` and the application returns to the main form.
4. Press `g` to close the camera window manually and return to the form.

### 3. Merge Daily Attendance into Master File
To update the cumulative attendance counts in `Prisutnost.xlsx`, run:

```bash
python AttendanceMerger.py
```

You can use the interactive menu to process all detected daily files or a specific one. If `Prisutnost.xlsx` does not exist, the script offers to create a sample file automatically.

You can also run it directly via the command line by specifying a daily file:

```bash
python AttendanceMerger.py Dec-21-2026.xlsx
```

## Author

Bogdan Matijević  
Faculty of Technical Sciences Cacak - University of Kragujevac
