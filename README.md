# Egyptian-Tax-Login-Helper

A small local desktop utility for an authorized user. It loads named client rows from Excel, displays a searchable list with sequential row numbers, and opens the eTax login page for the selected client.

## AutoLogin: User Guide

AutoLogin shows your client names. Click a name and it opens the Egyptian tax portal in Microsoft Edge with that client's username and password filled in. You type the CAPTCHA and log in.

## 1. Requirements
- Windows 10 or 11 (64-bit)
- Microsoft Edge
- Internet connection
- Microsoft Excel or another editor that saves `.xlsx` files

You do **not** need to install Python.

## 2. Installation
1. Double-click `AutoLogin-Setup.exe` and follow the steps.
2. If Windows shows "Windows protected your PC", confirm the file came from your provider, then click **More info** > **Run anyway**.

Two shortcuts appear on the desktop: **AutoLogin** (the app) and **AutoLogin clients** (your Excel file).

## 3. Add your clients
Open `clients.xlsx` and use the **first sheet**. Keep these column titles in row 1:

| name | userName | pass |
|---|---|---|
| Client A | userA | passA |

- Replace the sample rows with your own, one client per row.
- Rows with an empty name are ignored.
- If a username or password starts with 0, format the cell as **Text** before typing it.
- Save the file, then click **Reload Excel** in the app.

## 4. Daily use
1. Open AutoLogin.
2. Type part of a name in **Search** if the list is long.
3. Click the client name and wait for Edge to open.
4. Type the CAPTCHA and click the login button.
5. Log out and close the browser when you finish.

Keep AutoLogin open while you work. Closing it also closes the browsers it opened.

## 5. Troubleshooting
| Problem | What to do |
|---|---|
| "Could not read clients.xlsx" | Check that the file is in the app's folder (open it with the **AutoLogin clients** shortcut) and keeps that name. |
| "Missing columns" | Check the titles in row 1: `name`, `userName`, `pass`. |
| Error mentioning "Timeout" | Check your internet and that the website opens normally. If it does, contact your provider. |
| Error mentioning "msedge" | Install or update Microsoft Edge. |
| Wrong username or password | Correct it in Excel, save, and click **Reload Excel**. Don't keep retrying. |
| Cursor is not in the CAPTCHA box | Click the box and type. |

## 6. Security
- `clients.xlsx` holds passwords in readable text. Keep it only on a trusted PC with a password-protected Windows account.
- Don't send it by email or chat.
- Lock your screen when you leave the PC.

---

## For the developer: building the .exe
1. Install Python 3.10 or newer (64-bit) from python.org and tick **Add Python to PATH**.
2. Double-click `build.bat` (needs internet).
3. The app is created at `dist\AutoLogin.exe`.
4. Install Inno Setup, open `installer.iss` and click **Compile**.
5. Send users `setup\AutoLogin-Setup.exe`. Keep only sample rows in `clients.xlsx` when compiling.

`config.json` holds the website address and field IDs. You can edit it without rebuilding.
