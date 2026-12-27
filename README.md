# ESP Serial Weight Monitor

A small desktop app for monitoring weight readings sent by an ESP over a serial
connection. It displays readings in a live chart and records each reading to an
Excel `.xlsx` workbook.

## Setup

1. Install Python 3.9 or newer.
2. From this folder, install the dependencies:

   ```powershell
   python -m pip install -r requirements.txt
   ```

3. Start the app:

   ```powershell
   python serial_monitor.py
   ```

Select a detected port from the list or type a port name such as `COM6`. Choose
the same baud rate configured in the ESP sketch (the default is `115200`), then
press **Start** and choose the Excel workbook path.

The app reads newline-terminated serial messages and uses the first number in
each line as the weight. For example, `Weight: 12.5 g` records `12.5`. Lines
without a number are skipped. The workbook contains a timestamp, numeric weight,
and original serial line; it is saved whenever a reading arrives.
