# Outlook Email Automation

This program automates the sending of personalized emails through the Outlook desktop application using data from an Excel file.

## Prerequisites

- Python 3.x
- Microsoft Outlook (desktop application)

## Installation

1. Clone the repository:
   ```bash
   git clone <repository-url>
   ```
2. Navigate to the project directory:
   ```bash
   cd <project-directory>
   ```
3. Install the required dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

1. **Prepare your Excel file:**
   - Create an Excel file (`.xlsx` or `.xls`) with two columns: `Name` and `Email`.
   - The `Name` column should contain the full name of the recipient.
   - The `Email` column should contain the recipient's email address.

2. **Run the script:**
   ```bash
   python send_email.py
   ```
3. A file dialog will appear. Select the Excel file you prepared.
4. The program will then send personalized emails to each person in the Excel file with a 30-second delay between each email.

## Customization

You can customize the email subject and body by modifying the `subject_template` and `body_template` variables in the `send_email.py` script.

- `[Name]` is a placeholder for the recipient's full name.
- `[CCC]` is a placeholder for the recipient's first name.
