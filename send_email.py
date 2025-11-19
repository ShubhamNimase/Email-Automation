import win32com.client as win32
import pandas as pd
import time
from tkinter import Tk, filedialog

def select_excel_file():
    """Opens a file dialog to select an Excel file."""
    root = Tk()
    root.withdraw()  # Hide the main window
    file_path = filedialog.askopenfilename(
        title="Select Excel File",
        filetypes=(("Excel Files", "*.xlsx *.xls"), ("All files", "*.*"))
    )
    return file_path

def send_outlook_email(recipient, subject, body):
    """Sends an email using the Outlook desktop application."""
    try:
        outlook = win32.Dispatch('outlook.application')
        mail = outlook.CreateItem(0)
        mail.To = recipient
        mail.Subject = subject
        mail.Body = body
        mail.Send()
        print(f"Email sent successfully to {recipient}!")
    except Exception as e:
        print(f"An error occurred while sending to {recipient}: {e}")

def main():
    """Main function to run the email automation process."""
    excel_file = select_excel_file()
    if not excel_file:
        print("No file selected. Exiting program.")
        return

    try:
        df = pd.read_excel(excel_file)
    except Exception as e:
        print(f"Error reading Excel file: {e}")
        return

    # --- Email Templates ---
    # 'Name' will be replaced by the person's full name.
    subject_template = "Meeting with [Name]"
    # 'CCC' will be replaced by the person's first name.
    body_template = "Hi [CCC],\n\nThis is a reminder about our meeting.\n\nBest regards,\nJules"
    # -----------------------

    if 'Name' not in df.columns or 'Email' not in df.columns:
        print("Excel file must contain 'Name' and 'Email' columns. Exiting.")
        return

    for index, row in df.iterrows():
        try:
            full_name = row['Name']
            # Assume the first name is the first word in the full name
            first_name = str(full_name).split()[0]
            recipient_email = row['Email']

            # Personalize the subject and body
            personalized_subject = subject_template.replace('[Name]', str(full_name))
            personalized_body = body_template.replace('[CCC]', str(first_name))

            send_outlook_email(recipient_email, personalized_subject, personalized_body)

            # Wait for 30 seconds before sending the next email
            if index < len(df) - 1:
                print("Waiting 30 seconds before the next email...")
                time.sleep(30)

        except (KeyError, IndexError) as e:
            print(f"Skipping row {index + 2} due to missing data: {e}")
        except Exception as e:
            print(f"An unexpected error occurred at row {index + 2}: {e}")

    print("\nEmail automation process finished.")

if __name__ == "__main__":
    main()
