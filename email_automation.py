import datetime
import gspread
from google.oauth2.service_account import Credentials
from pytube import YouTube
import requests
from msal import PublicClientApplication, SerializableTokenCache
import mammoth
import os
import json

# Campaign configurations - maps campaign names to templates and subject formats
CAMPAIGN_CONFIGS = {
    'APHA 2025': {
        'template': 'APHA 2025 Intro.docx',
        'subject_suffix': 'APHA 2025 Thought Leadership Film Series'
    },
    'AAN 2025': {
        'template': 'AAN 2025 Intro.docx', 
        'subject_suffix': 'AAN 2025 Thought Leadership Film Series'
    },
    'ASHG 2025': {
        'template': 'ASHG 2025 Intro.txt',
        'subject_suffix': 'ASHG 2025 Thought Leadership Film Series'
    }
    # Add more campaigns here as needed
}

# Salesperson configurations
SALESPERSON_CONFIGS = {
    'daniel': {
        'email': 'daniel@websedge.com',
        'full_name': 'Daniel Reis'
    },
    'amrou': {
        'email': 'amrou@websedge.com',
        'full_name': 'Amrou Mokrani'
    }
    # Add more salespeople here as needed
}

class EmailAutomation:
    def __init__(self):
        # Microsoft Auth settings
        self.CLIENT_ID = 'ce1ac2e7-884f-4027-83b7-f4c54ce2d276'
        self.TENANT_ID = '5cd16ef3-1559-4408-9e6f-9bbc015d5979'
        self.AUTHORITY_URL = f'https://login.microsoftonline.com/{self.TENANT_ID}'
        self.SCOPES = ['Mail.ReadWrite', 'Mail.Send', 'offline_access']
        
        # Token cache persisted to disk (works across macOS/Windows/Linux)
        self.cache_path = self._get_cache_path()
        self.cache = SerializableTokenCache()
        if os.path.exists(self.cache_path):
            try:
                with open(self.cache_path, 'r', encoding='utf-8') as f:
                    self.cache.deserialize(f.read())
            except Exception:
                pass
        
        # Initialize Microsoft client with cache
        self.app = PublicClientApplication(self.CLIENT_ID, authority=self.AUTHORITY_URL, token_cache=self.cache)
        self.access_token = self.get_access_token()

    def _get_cache_path(self):
        base_dir = os.getenv('LOCALAPPDATA') or os.path.expanduser('~')
        return os.path.join(base_dir, 'websedge_email_automation_cache.json')

    def get_access_token(self):
        """Get Microsoft Graph API access token (silent -> interactive -> device code)."""
        try:
            accounts = self.app.get_accounts()
            if accounts:
                result = self.app.acquire_token_silent(self.SCOPES, account=accounts[0])
                if result and 'access_token' in result:
                    return result['access_token']

            result = self.app.acquire_token_interactive(scopes=self.SCOPES, prompt='select_account')
            if result and result.get('access_token'):
                self._persist_cache()
                return result['access_token']

            # Fallback to device code if browser-based login is blocked
            flow = self.app.initiate_device_flow(scopes=self.SCOPES)
            if 'user_code' not in flow:
                raise Exception('Failed to initiate device code flow')
            print(flow['message'])
            result = self.app.acquire_token_by_device_flow(flow)
            if result and result.get('access_token'):
                self._persist_cache()
                return result['access_token']
        except Exception as e:
            raise Exception(f"Failed to get access token: {e}")

        raise Exception('Failed to get access token')

    def _persist_cache(self):
        try:
            if self.cache.has_state_changed:
                with open(self.cache_path, 'w', encoding='utf-8') as f:
                    f.write(self.cache.serialize())
        except Exception:
            pass

    def connect_to_google_sheets(self, creds_file, sheet_url):
        """Connect to Google Sheets using credentials"""
        try:
            scope = ['https://spreadsheets.google.com/feeds', 'https://www.googleapis.com/auth/drive']
            creds = Credentials.from_service_account_file(creds_file, scopes=scope)
            client = gspread.authorize(creds)
            sheet = client.open_by_url(sheet_url).sheet1
            print("Successfully connected to Google Sheet")
            return sheet
        except Exception as e:
            print(f"Error connecting to Google Sheets: {e}")
            raise

    def get_youtube_html(self, url):
        """Format YouTube link with title"""
        try:
            if not url:
                return ''
            yt = YouTube(url)
            title = yt.title
            html_title = f'<a href="{url}">{url[8:]}</a>'
            return f"{title}: {html_title}"
        except Exception as e:
            print(f"Error processing YouTube URL: {e}")
            return url

    def get_scheduling_text(self):
        """Get appropriate scheduling text based on current day of week"""
        today = datetime.datetime.now().weekday()  # Monday = 0, Sunday = 6
        
        if today in [0, 1, 2]:  # Monday, Tuesday, Wednesday
            return "this week"
        elif today == 3:  # Thursday
            return "tomorrow or next week"
        else:  # Friday, Saturday, Sunday
            return "next week"

    def load_template(self, template_path):
        """Load template - supports both .txt and .docx files"""
        try:
            file_extension = template_path.lower().split('.')[-1]
            
            if file_extension == 'txt':
                # Load plain text template
                try:
                    with open(template_path, 'r', encoding='utf-8-sig') as txt_file:
                        text_content = txt_file.read()
                except UnicodeDecodeError:
                    with open(template_path, 'r', encoding='cp1252') as txt_file:
                        text_content = txt_file.read()
                
                # Convert text to HTML with proper formatting
                # Split by empty lines (double newlines) for paragraphs
                lines = text_content.split('\n')
                html_paragraphs = []
                current_paragraph = []
                in_bullet_list = False
                bullet_items = []
                
                for line in lines:
                    line = line.strip()
                    
                    if not line:  # Empty line - end current paragraph/list
                        if in_bullet_list and bullet_items:
                            # Close bullet list
                            html_paragraphs.append(f'<ul>{"".join(bullet_items)}</ul>')
                            bullet_items = []
                            in_bullet_list = False
                        elif current_paragraph:
                            # Close regular paragraph
                            paragraph_text = ' '.join(current_paragraph).strip()
                            if paragraph_text:
                                html_paragraphs.append(f'<p>{paragraph_text}</p>')
                            current_paragraph = []
                    
                    elif line.startswith('•') or line.startswith('-'):
                        # Start or continue bullet list
                        if current_paragraph:
                            # Close any open paragraph first
                            paragraph_text = ' '.join(current_paragraph).strip()
                            if paragraph_text:
                                html_paragraphs.append(f'<p>{paragraph_text}</p>')
                            current_paragraph = []
                        
                        in_bullet_list = True
                        bullet_text = line[1:].strip()  # Remove bullet character
                        bullet_items.append(f'<li>{bullet_text}</li>')
                    
                    else:
                        # Regular text line
                        if in_bullet_list and bullet_items:
                            # Close bullet list first
                            html_paragraphs.append(f'<ul>{"".join(bullet_items)}</ul>')
                            bullet_items = []
                            in_bullet_list = False
                        
                        current_paragraph.append(line)
                
                # Handle any remaining content
                if in_bullet_list and bullet_items:
                    html_paragraphs.append(f'<ul>{"".join(bullet_items)}</ul>')
                elif current_paragraph:
                    paragraph_text = ' '.join(current_paragraph).strip()
                    if paragraph_text:
                        html_paragraphs.append(f'<p>{paragraph_text}</p>')
                
                html_body = ''.join(html_paragraphs)
                
                # Add CSS for perfect formatting
                style = """
                <style>
                    body { 
                        font-family: Helvetica, Arial, sans-serif; 
                        font-size: 9pt; 
                        line-height: 1.3; 
                        margin: 0; 
                        padding: 15px; 
                    }
                    p { 
                        font-family: Helvetica, Arial, sans-serif; 
                        font-size: 9pt; 
                        margin: 0 0 12pt 0; 
                        padding: 0; 
                        line-height: 1.3; 
                    }
                    ul { 
                        font-family: Helvetica, Arial, sans-serif; 
                        font-size: 9pt; 
                        margin: 12pt 0 12pt 0; 
                        padding-left: 20px; 
                        line-height: 1.3; 
                    }
                    li { 
                        font-family: Helvetica, Arial, sans-serif; 
                        font-size: 9pt; 
                        margin: 0 0 6pt 0; 
                        padding: 0; 
                        line-height: 1.3; 
                    }
                </style>
                """
                
                html = style + html_body
                print(f"Successfully loaded text template: {template_path}")
                return html
                
            elif file_extension == 'docx':
                # Load Word document (existing code)
                with open(template_path, 'rb') as docx_file:
                    result = mammoth.convert_to_html(docx_file)
                    html = result.value
                    # Keep existing Word CSS for backward compatibility
                    style = """
                    <style>
                        body { font-family: Helvetica, Arial, sans-serif; font-size: 9pt; line-height: 1.3; margin: 0; padding: 15px; }
                        * { font-family: Helvetica, Arial, sans-serif !important; font-size: 9pt !important; }
                        p { margin: 0 0 12pt 0 !important; }
                    </style>
                    """
                    html = style + html
                    print(f"Successfully loaded Word template: {template_path}")
                    return html
            else:
                raise ValueError(f"Unsupported template format: {file_extension}. Use .txt or .docx")
                
        except Exception as e:
            print(f"Error loading template: {e}")
            raise

    def create_email_draft(self, recipient, subject, body, cc_list):
        """Create email draft in Outlook"""
        try:
            headers = {
                'Authorization': f'Bearer {self.access_token}',
                'Content-Type': 'application/json'
            }
            email_msg = {
                'subject': subject,
                'body': {
                    'contentType': 'HTML',
                    'content': body
                },
                'toRecipients': [{'emailAddress': {'address': recipient}}],
                'ccRecipients': [{'emailAddress': {'address': cc}} for cc in cc_list if cc]
            }
            response = requests.post(
                'https://graph.microsoft.com/v1.0/me/messages', 
                headers=headers, 
                json=email_msg
            )
            if response.status_code != 201:
                print(f"Error creating draft: {response.text}")
                return False
            return True
        except Exception as e:
            print(f"Error creating email draft: {e}")
            return False

    def create_email_subject(self, campaign_config, acronym):
        """Create subject line based on campaign and organization acronym"""
        subject_suffix = campaign_config.get('subject_suffix', 'Thought Leadership Film Series')
        return f"{acronym} - {subject_suffix}"

    def process_emails(self, template_path, sheet_url, google_creds_path, campaign_config, salesperson_email, salesperson_name):
        """Main process to generate email drafts"""
        try:
            # Get template name for configuration
            template_name = os.path.basename(template_path)
            print(f"\nProcessing with template: {template_name}")

            # Load template
            template = self.load_template(template_path)
            print("Template loaded successfully")

            # Connect to sheet
            sheet = self.connect_to_google_sheets(google_creds_path, sheet_url)
            data = sheet.get_all_records()
            print(f"Found {len(data)} records in sheet")
            
            # Debug: Print all column headers to verify 'Sent' column exists
            if data:
                headers = list(data[0].keys())
                print(f"Column headers found: {headers}")
                print(f"Number of columns: {len(headers)}")
                
                # Check each header character by character to find issues
                for i, header in enumerate(headers):
                    print(f"Column {i+1}: '{header}' (length: {len(header)})")
                    if 'sent' in header.lower():
                        print(f"  -> Found potential 'Sent' column: '{header}'")
                
                # Check if first record has any sent-related data
                first_record = data[0]
                print(f"First record keys and values:")
                for key, value in first_record.items():
                    if 'sent' in key.lower() or key.strip().lower() == 'sent':
                        print(f"  -> SENT-RELATED: '{key}' = '{value}'")

            # Process each record
            for i, record in enumerate(data, 1):
                print(f"\nProcessing record {i}/{len(data)}")
                
                # Skip if no title/last name or if marked as sent
                if not record.get('Title') or not record.get('Last Name'):
                    print(f"Skipping row {i} (missing Title or Last Name)")
                    continue
                    
                # Check if already sent - try different possible column names
                sent_status = None
                sent_column = None
                
                # Try different variations of the sent column name
                possible_sent_columns = ['Sent', 'sent', 'SENT', 'Sent?', 'Sent ', ' Sent', 'Email Sent']
                for col_name in possible_sent_columns:
                    if col_name in record:
                        sent_status = record[col_name]
                        sent_column = col_name
                        break
                
                # Also check by column position (column N = 14th column)
                if sent_status is None:
                    headers = list(record.keys())
                    if len(headers) >= 14:
                        sent_column = headers[13]  # 14th column (0-indexed)
                        sent_status = record[sent_column]
                        print(f"Using column position 14 ('{sent_column}') for sent status")
                
                print(f"Row {i} - Sent column: '{sent_column}', Status: '{sent_status}' (type: {type(sent_status)})")
                
                # Google Sheets checkboxes return 'TRUE'/'true' when checked, 'FALSE'/'false' when unchecked
                if (sent_status == 'TRUE' or sent_status == 'true' or sent_status == True):
                    print(f"Skipping row {i} (already sent - checkbox is checked)")
                    continue
                else:
                    print(f"Processing row {i} (checkbox not checked - status: '{sent_status}')")

                email_content = template

                # Replace variables in template
                variables = {
                    '{title}': record.get('Title', ''),
                    '{first name}': record.get('First Name', ''),
                    '{surname}': record.get('Last Name', ''),
                    '{organisation name}': record.get('Organisation Name/Project Name', ''),
                    '{link 1}': self.get_youtube_html(record.get('Film Link 1', '')),
                    '{link 2}': self.get_youtube_html(record.get('Film Link 2', '')),
                    '{hook}': record.get('Hook Paragraph', ''),
                    '{scheduling}': self.get_scheduling_text(),
                    '{salesperson}': salesperson_name
                }
                
                # Debug print
                print("Variable values:")
                for var, value in variables.items():
                    print(f"{var}: {value[:50]}..." if value else f"{var}: <empty>")

                for var, value in variables.items():
                    if value:
                        email_content = email_content.replace(var, str(value))

                # Create subject line and CC list
                subject = self.create_email_subject(campaign_config, record.get('Organisation Acronym', ''))
                cc_list = [salesperson_email]
                if record.get('cc'):
                    cc_list.extend(record['cc'].split())
                
                # Create draft
                if record.get('Email Address'):  # Only create draft if email exists
                    success = self.create_email_draft(
                        record['Email Address'],
                        subject,
                        email_content,
                        cc_list
                    )
                    
                    if success:
                        print(f"Created draft for {record['Email Address']}")
                        # Mark as sent in Google Sheet (row i+1 because of header row, column N is column 14)
                        try:
                            sheet.update_cell(i + 1, 14, True)  # Column N (14th column) = Sent checkbox
                            print(f"Marked row {i} as sent")
                        except Exception as e:
                            print(f"Warning: Could not mark row {i} as sent: {e}")
                    else:
                        print(f"Failed to create draft for {record['Email Address']}")
                else:
                    print(f"Skipping row {i} (no email address)")

            print("\nEmail draft generation completed!")

        except Exception as e:
            print(f"Error in process_emails: {e}")
            raise

def main():
    try:
        print("=== WebsEdge Email Automation ===\n")
        
        # Select campaign
        print("Available campaigns:")
        campaigns = list(CAMPAIGN_CONFIGS.keys())
        for i, campaign in enumerate(campaigns, 1):
            print(f"{i}. {campaign}")
        
        while True:
            try:
                choice = int(input("\nSelect campaign (enter number): ")) - 1
                if 0 <= choice < len(campaigns):
                    selected_campaign = campaigns[choice]
                    campaign_config = CAMPAIGN_CONFIGS[selected_campaign]
                    break
                print("Invalid choice. Please try again.")
            except ValueError:
                print("Please enter a valid number.")
        
        print(f"Selected campaign: {selected_campaign}")
        print(f"Template: {campaign_config['template']}")
        
        # Select salesperson
        print("\nAvailable salespeople:")
        salespeople = list(SALESPERSON_CONFIGS.keys())
        for i, person in enumerate(salespeople, 1):
            print(f"{i}. {person.title()}")
        
        while True:
            try:
                choice = int(input("\nSelect salesperson (enter number): ")) - 1
                if 0 <= choice < len(salespeople):
                    selected_salesperson = salespeople[choice]
                    salesperson_email = SALESPERSON_CONFIGS[selected_salesperson]['email']
                    salesperson_name = SALESPERSON_CONFIGS[selected_salesperson]['full_name']
                    break
                print("Invalid choice. Please try again.")
            except ValueError:
                print("Please enter a valid number.")
        
        print(f"Selected salesperson: {salesperson_name}")
        print(f"CC email: {salesperson_email}")
        
        # Resolve absolute paths for Windows/macOS/Linux
        base_dir = os.path.dirname(os.path.abspath(__file__))
        # Check if template exists
        template_path = os.path.join(base_dir, 'templates', campaign_config['template'])
        if not os.path.exists(template_path):
            print(f"\nError: Template file not found: {template_path}")
            print("Please ensure the template file exists in the 'templates' folder.")
            return
        
        # Get sheet URL
        sheet_url = input("\nEnter your Google Sheet URL: ").strip()
        if not sheet_url:
            print("Error: Google Sheet URL is required.")
            return
        
        # Configure credentials path
        google_creds = os.path.join(base_dir, "google_credentials.json")
        if not os.path.exists(google_creds):
            print(f"\nError: Credentials file not found: {google_creds}")
            print("Please ensure your Google credentials file is in the correct location.")
            return
        
        # Initialize automator and process emails
        print(f"\n=== Processing emails for {selected_campaign} campaign ===")
        automator = EmailAutomation()
        automator.process_emails(template_path, sheet_url, google_creds, campaign_config, salesperson_email, salesperson_name)

    except Exception as e:
        print(f"\nError in main: {e}")
        print("\nPlease ensure:")
        print("1. Your templates are in the 'templates' folder with correct names")
        print("2. Your google_credentials.json file is in the correct location")
        print("3. Your Google Sheet URL is correct")
        print("4. You have internet connectivity")
        print("5. The campaign is configured in CAMPAIGN_CONFIGS")

if __name__ == "__main__":
    main()
