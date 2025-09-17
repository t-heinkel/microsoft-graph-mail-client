# Microsoft Graph Email Sender

A user-friendly GUI application for sending personalized bulk emails through Microsoft Graph (Office 365/Outlook). This tool allows you to send customized emails to multiple recipients using data from Excel files.

## 📋 Features

- **Graphical User Interface**: Easy-to-use interface with tabs for authentication, configuration, and sending
- **Microsoft Graph Integration**: Secure authentication through Microsoft's OAuth2 device code flow
- **Excel Data Import**: Load recipient data from Excel files (.xlsx, .xls)
- **Email Personalization**: Use placeholders like `{name}` to personalize emails with Excel column data
- **Email Preview**: Preview generated emails before sending
- **Progress Tracking**: Real-time progress bar and status updates during bulk sending
- **Error Handling**: Robust error handling with detailed feedback

## 🚀 Quick Start

### Prerequisites

You need:
1. **Python 3.8 or higher** installed on your computer
2. **Microsoft 365/Office 365 account** with email permissions
3. **Azure App Registration** (we'll help you set this up)

### Step 1: Install Python

#### On Windows:
1. Go to [python.org/downloads](https://www.python.org/downloads/)
2. Download the latest Python 3.x version
3. Run the installer and **make sure to check "Add Python to PATH"**
4. Verify installation by opening Command Prompt and typing: `python --version`

#### On macOS:
1. Go to [python.org/downloads](https://www.python.org/downloads/)
2. Download the latest Python 3.x version
3. Run the installer
4. Verify installation by opening Terminal and typing: `python3 --version`

#### On Linux (Ubuntu/Debian):
```bash
sudo apt update
sudo apt install python3 python3-pip python3-venv
```

### Step 2: Download the Application

1. Download or clone this repository to your computer
2. Extract the files to a folder (e.g., `email-sender`)

### Step 3: Set Up Python Environment

Open Terminal (macOS/Linux) or Command Prompt (Windows) and navigate to the project folder:

```bash
# Navigate to the project folder
cd path/to/email-sender

# Create a virtual environment (recommended)
python -m venv venv

# Activate the virtual environment
# On Windows:
venv\Scripts\activate
# On macOS/Linux:
source venv/bin/activate

# Install required packages
pip install -r requirements.txt
```

### Step 4: Azure App Registration (Microsoft Graph Setup)

You need to register an application in Azure to use Microsoft Graph:

1. **Go to Azure Portal**:
   - Visit [portal.azure.com](https://portal.azure.com)
   - Sign in with your Microsoft account

2. **Register a new application**:
   - Search for "App registrations" and click it
   - Click "New registration"
   - Fill out the form:
     - **Name**: "Email Sender App" (or any name you prefer)
     - **Supported account types**: "Accounts in any organizational directory and personal Microsoft accounts"
     - **Redirect URI**: Leave blank for now
   - Click "Register"

3. **Get Application Details**:
   - After registration, you'll see an **Application (client) ID** - copy this
   - You'll also see a **Directory (tenant) ID** - copy this too

4. **Set API Permissions**:
   - In your app registration, go to "API permissions"
   - Click "Add a permission" → "Microsoft Graph" → "Delegated permissions"
   - Add these permissions:
     - `Mail.Send`
     - `User.Read`
   - Click "Add permissions"
   - **Important**: Click "Grant admin consent" if you're an admin, or ask your admin to do this

### Step 5: Configure the Application

Create a configuration file named `config.cfg` in the project folder:

```ini
[azure]
clientId = YOUR_CLIENT_ID_HERE
tenantId = YOUR_TENANT_ID_HERE
graphUserScopes = User.Read Mail.Send
```

Replace `YOUR_CLIENT_ID_HERE` and `YOUR_TENANT_ID_HERE` with the values from Step 4.

### Step 6: Prepare Your Excel File

Create an Excel file with your email recipients. The file must have:
- An **"email"** column with email addresses
- Any additional columns for personalization (e.g., "name", "company", "order_id")

Example Excel structure:
| email | name | company | order_id |
|-------|------|---------|----------|
| john@example.com | John Doe | Acme Corp | 12345 |
| jane@example.com | Jane Smith | Tech Ltd | 12346 |

### Step 7: Run the Application

```bash
# Make sure your virtual environment is activated
# Then run:
python email_gui.py
```

## 📖 How to Use

### 1. Authentication Tab
- Click "Authenticate" to sign in to Microsoft Graph
- A browser window will open automatically
- Enter the device code shown in the GUI
- Complete the sign-in process
- The GUI will show "Authenticated successfully!" when done

### 2. Configuration Tab
- **Excel Input File**: Browse and select your Excel file
- **Email Subject**: Enter the subject line for your emails
- **Email Message**: Write your email content
  - Use `{column_name}` to insert data from Excel columns
  - Example: "Hello {name}, your order {order_id} is ready!"
- **Load Message from File**: Optionally load email content from a text file

### 3. Send Emails Tab
- **Preview Emails**: Click to see a preview of how emails will look
- **Send All Emails**: Click to send all emails (confirmation dialog will appear)
- Progress bar shows sending status

## 📧 Email Personalization Examples

### Basic Example:
```
Subject: Welcome to our service!

Hello {name},

Thank you for signing up with {company}. 
Your account ID is: {account_id}

Best regards,
The Team
```

### Advanced Example:
```
Subject: Order Update - {order_id}

Dear {name},

Your order #{order_id} placed on {order_date} has been shipped!

Tracking number: {tracking}
Estimated delivery: {delivery_date}

Questions? Reply to this email.

Thanks,
{sender_name}
```

## 🛠️ Troubleshooting

### Common Issues:

**"Graph not initialized" error:**
- Check that `config.cfg` exists and has correct client/tenant IDs
- Verify the file is in the same folder as `email_gui.py`

**Authentication fails:**
- Make sure you granted the required permissions in Azure
- Try re-authenticating by clicking "Re-authenticate"
- Check that your Microsoft account has the necessary privileges

**"No email column found":**
- Your Excel file must have a column named exactly "email"
- Check for extra spaces or different spelling

**Excel file won't load:**
- Make sure the file is saved as .xlsx or .xls format
- Close the Excel file if it's open in Excel
- Try saving the file with a different name

**Emails not sending:**
- Verify your Microsoft account has permission to send emails
- Check that recipient email addresses are valid
- Make sure you're connected to the internet

### Getting Help:

1. **Check the Console**: If running from terminal, error messages appear there
2. **Test with Small Batch**: Try sending to just 1-2 recipients first
3. **Verify Permissions**: Make sure Azure app permissions are granted
4. **Check Excel Format**: Ensure your Excel file matches the expected format

## 📁 Project Structure

```
email-sender/
├── email_gui.py          # Main GUI application
├── graph.py              # Microsoft Graph integration
├── config.cfg            # Configuration file (you create this)
├── requirements.txt      # Python dependencies
├── README.md            # This file
└── venv/                # Virtual environment (created by you)
```

## 🔒 Security Notes

- **Never share your config.cfg file** - it contains sensitive application IDs
- **Use a virtual environment** to avoid conflicts with other Python projects  
- **Test with a small group first** before sending to large lists
- **Review permissions** - the app only requests necessary permissions
- **Keep credentials secure** - Azure handles authentication securely through OAuth2

## 📝 License

This project is provided as-is for educational and business use. Make sure to comply with your organization's email policies and applicable anti-spam laws.

## ❓ Frequently Asked Questions

**Q: Do recipients need special software?**
A: No, emails are sent through Microsoft Graph and appear as regular emails.

**Q: Can I schedule emails for later?**
A: Not currently - emails are sent immediately when you click "Send All Emails".

**Q: What's the maximum number of emails I can send?**
A: This depends on your Microsoft 365 plan limits. Typically 300-10,000 per day.

**Q: Can I send attachments?**
A: Not in the current version, but this could be added as a feature.

**Q: Will this work with Gmail?**
A: No, this specifically uses Microsoft Graph for Office 365/Outlook accounts.

---

**Need more help?** Check the troubleshooting section above or review the Azure App Registration steps carefully.