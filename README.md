# Egyptian Tax Login Helper

Egyptian Tax Login Helper is a Windows desktop application that helps authorized accountants open Egyptian tax services quickly. It imports client accounts from Excel, searches the client list, and opens Microsoft Edge with the selected client's username and password prefilled.

The application requires a valid license and supports three service shortcuts:

- **Tax declaration**
- **Invoice portal**
- **Nafza (النافذة)**

> The application fills login fields only. It does not solve the CAPTCHA, submit login credentials, or complete authentication automatically.

## Features

- Import a custom Excel workbook (`.xlsx` or `.xlsm`) from the application.
- Reload the current workbook without restarting the application.
- Search clients by name with a short, debounced response.
- Open separate login sessions for tax, invoice, and Nafza services.
- Prefill username and password fields in Microsoft Edge.
- Focus the CAPTCHA field for the user to complete manually.
- Display the imported filename and the number of visible clients.
- Prevent duplicate browser sessions for the same client and service.
- Keep browser sessions open until the user closes the Edge window.
- Use an online license key, with local key storage and periodic revalidation.
- Support custom portal URLs and field selectors through `config.json`.

## Requirements

- Windows 10 or 11, 64-bit
- Microsoft Edge
- Internet access
- A valid license key
- Microsoft Excel or another application that can edit `.xlsx` / `.xlsm` files

Python is not required when using the packaged installer.

## Installation

1. Run `setup\Egyptian-Tax-Login-Helper-Setup.exe`.
2. Follow the Windows installer instructions.
3. Start **Egyptian Tax Login Helper** from the Windows Start menu or desktop shortcut.
4. Enter your license key when prompted.

If Windows SmartScreen warns that the installer is unrecognized, verify the installer came from the authorized provider before proceeding.

## License Activation

On the first launch, the application asks for a license key.

- A successful activation is saved in the Windows local application data directory.
- The application validates the saved key again approximately every 24 hours.
- If activation fails or expires, the application displays the verification result and may stop until a valid key is entered.

Each activation is tied to the device using the licensing SDK.

## Excel Setup

Use the **Import Excel** button and select a workbook. The application reads the first worksheet.

The following columns are required:

| Column | Description |
|---|---|
| `name` | Client name shown in the application |
| `userName` | Username for the tax-declaration portal |
| `pass` | Password for the tax-declaration portal |

Example:

| name | userName | pass |
|---|---|---|
| Client A | 123456789 | example-password |
| Client B | 987654321 | another-password |

### Optional Service Credentials

Use these additional columns when separate invoice or Nafza credentials are needed:

| Column prefix | Invoice | Nafza |
|---|---|---|
| Username | `invoice_user` | `nafeza_user` |
| Password | `invoice_pass` | `nafeza_pass` |

Example:

| name | userName | pass | invoice_user | invoice_pass | nafeza_user | nafeza_pass |
|---|---|---|---|---|---|---|
| Client A | tax-user | tax-password | invoice-user | invoice-password | nafeza-user | nafeza-password |

For invoice and Nafza, the application uses the corresponding `_user` and `_pass` columns when the `_user` column exists. Otherwise, it uses the tax `userName` and `pass` credentials.

### Optional Tax Portal URL

The `url` column may contain a custom tax-login URL for an individual client. When supplied, it overrides the tax URL in `config.json`.

### Excel Rules

- Column names are matched without case sensitivity.
- Only rows with a non-empty `name` are loaded.
- Save and close the workbook before reimporting it.
- Format credentials as **Text** when leading zeroes are significant.
- Keep the first worksheet as the active data sheet.
- Use **Reload Data** after updating the same workbook.

## Using the Application

1. Activate the application with a valid license key.
2. Import an Excel workbook.
3. Use the search field to filter client names.
4. Click a service shortcut in the client row:
   - **Tax declaration**
   - **Invoice**
   - **Nafza**
5. Complete the CAPTCHA manually.
6. Continue the normal login process in Edge.

The application can open only one browser session for a selected client and service at a time. The row status remains available in the application's footer.

## Configuration

`config.json` controls login URLs and browser field selectors. The packaged application reads it from the installation directory.

Default tax configuration:

```json
{
  "url": "https://eservice.incometax.gov.eg/etax/account/login",
  "user_field": "#lUserName",
  "pass_field": "#Pass",
  "captcha_field": "#CaptchaInputText"
}
```

Invoice and Nafza configuration can be supplied using service sections:

```json
{
  "invoice": {
    "url": "",
    "user_field": "",
    "pass_field": "",
    "captcha_field": ""
  },
  "nafeza": {
    "url": "",
    "user_field": "",
    "pass_field": "",
    "captcha_field": ""
  }
}
```

Field values are Playwright/CSS locators. Update them only when the portal changes or when directed by the authorized provider.

## Troubleshooting

| Problem | Suggested action |
|---|---|
| License prompt appears repeatedly | Check internet access and verify that the key is active and valid for this device. |
| License has expired | Renew or replace the license key with the authorized provider. |
| Excel import fails | Confirm the file is `.xlsx` or `.xlsm` and contains `name`, `userName`, and `pass` headers. |
| No clients appear | Confirm at least one row has a name in the `name` column. |
| Service shortcut does nothing | Configure the service URL and field selectors in `config.json`, then reopen the application. |
| Missing credentials warning | Add credentials for the selected service to the Excel row. |
| Browser does not open | Install or update Microsoft Edge and check internet access. |
| Wrong username or password | Update the workbook and use **Reload Data**. |
| CAPTCHA field is not focused | Click the CAPTCHA field manually and enter the code. |
| A browser session says it is already open | Close the existing browser window for that client and service, then try again. |

## Security

- Excel files can contain passwords in plain text.
- Store the workbook outside shared folders and protect the Windows account with a strong password.
- Do not send the workbook by email, chat, or unencrypted storage.
- Lock the PC when it is unattended.
- Keep license configuration and activation files private.
- Use the application only on accounts and portals you are authorized to access.

## Building from Source

### Developer requirements

- Windows 10 or 11
- Python 3.10 or newer
- Microsoft Edge
- Inno Setup 6 or 7

Install the Python dependencies:

```bat
python -m pip install -r requirements_licensed.txt
python -m playwright install msedge
```

Build and create the installer:

```bat
build.bat
```

The build script:

1. Installs the packaged dependencies.
2. Builds `Egyptian-Tax-Login-Helper.exe` with PyInstaller.
3. Copies configuration and application resources.
4. Compiles `setup\Egyptian-Tax-Login-Helper-Setup.exe` with Inno Setup.

If Inno Setup is not detected, install it with:

```bat
winget install -e --id JRSoftware.InnoSetup
```

Keep real client credentials and private license configuration out of source control and public releases.
