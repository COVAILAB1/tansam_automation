import os
import time
import json
import pandas as pd
from googleapiclient.discovery import build
from google.auth.transport.requests import Request
from google.oauth2 import service_account
from datetime import datetime

# Scopes required for the APIs
SCOPES = [
    'https://www.googleapis.com/auth/spreadsheets.readonly',
    'https://www.googleapis.com/auth/drive'
]

class OptimizedFormResponseProcessor:
    def __init__(self, form_response_sheet_id, service_account_file='service_account.json', user_email='qckrishtec@gmail.com'):
        self.form_response_sheet_id = form_response_sheet_id
        self.service_account_file = service_account_file
        self.user_email = user_email  # Your personal email
        self.tracking_file = 'processed_rows.json'
        
        # Load tracking data
        self.tracking_data = self._load_tracking_data()
        
        # Initialize services with service account
        self.creds = self._authenticate_service_account()
        self.drive_service = build('drive', 'v3', credentials=self.creds)
        self.sheets_service = build('sheets', 'v4', credentials=self.creds)
        
        # Get service account email for permissions
        self.service_account_email = self.creds.service_account_email
        print(f"🔑 Service Account Email: {self.service_account_email}")
        print(f"👤 User Email: {self.user_email}")
        
        # Detect correct sheet name and get headers
        self.sheet_name, self.headers = self._detect_sheet_structure()
        
        # Create main folder if it doesn't exist and share it
        self.main_folder_id = self._get_or_create_folder('Tansam-SDP')
        self._share_folder_with_user(self.main_folder_id, self.user_email)
    
    def _share_folder_with_user(self, folder_id, user_email):
        """Share folder with a specific user"""
        try:
            print(f"📤 Sharing folder with {user_email}...")
            
            permission = {
                'type': 'user',
                'role': 'writer',
                'emailAddress': user_email
            }
            
            result = self.drive_service.permissions().create(
                fileId=folder_id,
                body=permission,
                sendNotificationEmail=False  # Set to True if you want email notifications
            ).execute()
            
            # Get folder details for URL
            folder_info = self.drive_service.files().get(fileId=folder_id, fields='name').execute()
            folder_url = f"https://drive.google.com/drive/folders/{folder_id}"
            
            print(f"✅ Successfully shared folder '{folder_info['name']}' with {user_email}")
            print(f"🔗 Folder URL: {folder_url}")
            print(f"📧 Check 'Shared with me' section in your Google Drive")
            
            return True
        except Exception as e:
            error_str = str(e).lower()
            if "already exists" in error_str:
                print(f"✅ Folder already shared with {user_email}")
                return True
            else:
                print(f"❌ Error sharing folder: {e}")
                return False
    
    def _share_all_created_folders(self):
        """Find and share all Tansam-SDP related folders with user"""
        try:
            print(f"\n🔍 Finding all Tansam-SDP folders to share...")
            
            # Search for all folders containing "Tansam-SDP"
            query = f"name contains 'Tansam-SDP' and mimeType='application/vnd.google-apps.folder' and trashed=false"
            results = self.drive_service.files().list(
                q=query,
                fields='files(id,name,parents)'
            ).execute()
            
            folders = results.get('files', [])
            
            if folders:
                print(f"📁 Found {len(folders)} folders to share:")
                for folder in folders:
                    print(f"   - {folder['name']}")
                    self._share_folder_with_user(folder['id'], self.user_email)
            else:
                print("⚠️ No Tansam-SDP folders found")
                
        except Exception as e:
            print(f"❌ Error finding folders to share: {e}")
    
    def _load_tracking_data(self):
        """Load processed rows tracking data from JSON file"""
        try:
            if os.path.exists(self.tracking_file):
                with open(self.tracking_file, 'r') as f:
                    data = json.load(f)
                print(f"📂 Loaded tracking data: {data['processed_rows']} rows already processed")
                return data
            else:
                initial_data = {
                    'last_check': None,
                    'processed_rows': 0,
                    'form_sheet_id': self.form_response_sheet_id
                }
                self._save_tracking_data(initial_data)
                return initial_data
        except Exception as e:
            print(f"❌ Error loading tracking data: {e}")
            return {
                'last_check': None,
                'processed_rows': 0,
                'form_sheet_id': self.form_response_sheet_id
            }
    
    def _save_tracking_data(self, data=None):
        """Save tracking data to JSON file"""
        try:
            if data is None:
                data = self.tracking_data
            
            with open(self.tracking_file, 'w') as f:
                json.dump(data, f, indent=2)
        except Exception as e:
            print(f"❌ Error saving tracking data: {e}")
    
    def _authenticate_service_account(self):
        """Authenticate using service account"""
        try:
            if not os.path.exists(self.service_account_file):
                raise FileNotFoundError(f"Service account file not found: {self.service_account_file}")
            
            credentials = service_account.Credentials.from_service_account_file(
                self.service_account_file, 
                scopes=SCOPES
            )
            print("✅ Successfully authenticated with service account")
            return credentials
        except Exception as e:
            print(f"❌ Error authenticating with service account: {e}")
            raise
    
    def _detect_sheet_structure(self):
        """Detect the correct sheet name and get headers"""
        try:
            sheet_names = ['Form Responses 1', 'Sheet1', 'Form responses 1', 'Responses']
            
            for sheet_name in sheet_names:
                try:
                    print(f"🔍 Trying sheet name: '{sheet_name}'")
                    result = self.sheets_service.spreadsheets().values().get(
                        spreadsheetId=self.form_response_sheet_id,
                        range=f"'{sheet_name}'!1:1"
                    ).execute()
                    
                    headers = result.get('values', [])
                    if headers:
                        print(f"✅ Found sheet '{sheet_name}' with {len(headers[0])} columns")
                        return sheet_name, headers[0]
                        
                except Exception as e:
                    print(f"⚠️ Failed to access '{sheet_name}': {str(e)}")
                    continue
            
            sheet_metadata = self.sheets_service.spreadsheets().get(
                spreadsheetId=self.form_response_sheet_id
            ).execute()
            
            sheets = sheet_metadata.get('sheets', [])
            if sheets:
                actual_sheet_name = sheets[0]['properties']['title']
                print(f"🔍 Using first available sheet: '{actual_sheet_name}'")
                
                result = self.sheets_service.spreadsheets().values().get(
                    spreadsheetId=self.form_response_sheet_id,
                    range=f"'{actual_sheet_name}'!1:1"
                ).execute()
                
                headers = result.get('values', [])
                if headers:
                    return actual_sheet_name, headers[0]
            
            raise Exception("Could not detect sheet structure")
            
        except Exception as e:
            print(f"❌ Error detecting sheet structure: {e}")
            raise
    
    def _get_or_create_folder(self, folder_name, parent_id='root', share_with_user=True):
        """Create folder in Google Drive if it doesn't exist and optionally share it"""
        try:
            query = f"name='{folder_name}' and parents in '{parent_id}' and mimeType='application/vnd.google-apps.folder' and trashed=false"
            results = self.drive_service.files().list(q=query).execute()
            folders = results.get('files', [])
            
            if folders:
                print(f"📁 Found existing folder: {folder_name}")
                folder_id = folders[0]['id']
            else:
                folder_metadata = {
                    'name': folder_name,
                    'mimeType': 'application/vnd.google-apps.folder',
                    'parents': [parent_id]
                }
                
                folder = self.drive_service.files().create(body=folder_metadata).execute()
                folder_id = folder['id']
                print(f"📁 Created new folder: {folder_name}")
            
            # Share folder with user if requested
            if share_with_user and parent_id != 'root':  # Don't share root-level folders automatically
                self._share_folder_with_user(folder_id, self.user_email)
            
            return folder_id
            
        except Exception as e:
            print(f"❌ Error creating/finding folder {folder_name}: {e}")
            raise
    
    def _create_multi_college_folder_structure(self, host_college, cohost1_college=None, cohost2_college=None):
        """Create folder structure for multiple colleges and share with user"""
        print(f"🏗️ Creating and sharing folder structure...")
        
        folder_parts = [host_college]
        if cohost1_college:
            folder_parts.append(cohost1_college)
        if cohost2_college:
            folder_parts.append(cohost2_college)
        
        combined_folder_name = " + ".join(folder_parts)
        print(f"📁 Combined folder: {combined_folder_name}")
        
        # Create and share the combined folder
        combined_folder_id = self._get_or_create_folder(combined_folder_name, self.main_folder_id, share_with_user=True)
        
        college_folders = {}
        
        # Host college folder
        print(f"📁 Creating host college structure: {host_college}")
        host_folder_id = self._get_or_create_folder(host_college, combined_folder_id, share_with_user=True)
        college_folders['host'] = {
            'main_folder_id': host_folder_id,
            'photos': self._get_or_create_folder('photos', host_folder_id, share_with_user=True),
            'videos': self._get_or_create_folder('videos', host_folder_id, share_with_user=True),
            'attendance': self._get_or_create_folder('attendance', host_folder_id, share_with_user=True),
            'college_name': host_college
        }
        
        # Co-host folders
        if cohost1_college:
            print(f"📁 Creating cohost1 structure: {cohost1_college}")
            cohost1_folder_id = self._get_or_create_folder(cohost1_college, combined_folder_id, share_with_user=True)
            college_folders['cohost1'] = {
                'main_folder_id': cohost1_folder_id,
                'photos': self._get_or_create_folder('photos', cohost1_folder_id, share_with_user=True),
                'videos': self._get_or_create_folder('videos', cohost1_folder_id, share_with_user=True),
                'attendance': self._get_or_create_folder('attendance', cohost1_folder_id, share_with_user=True),
                'college_name': cohost1_college
            }
        
        if cohost2_college:
            print(f"📁 Creating cohost2 structure: {cohost2_college}")
            cohost2_folder_id = self._get_or_create_folder(cohost2_college, combined_folder_id, share_with_user=True)
            college_folders['cohost2'] = {
                'main_folder_id': cohost2_folder_id,
                'photos': self._get_or_create_folder('photos', cohost2_folder_id, share_with_user=True),
                'videos': self._get_or_create_folder('videos', cohost2_folder_id, share_with_user=True),
                'attendance': self._get_or_create_folder('attendance', cohost2_folder_id, share_with_user=True),
                'college_name': cohost2_college
            }
        
        print(f"✅ Folder structure created and shared successfully")
        return college_folders
    
    
    def _extract_file_id_from_url(self, file_url):
        """Enhanced file ID extraction with validation"""
        try:
            file_id = None
            
            if '/d/' in file_url:
                file_id = file_url.split('/d/')[1].split('/')[0]
            elif 'id=' in file_url:
                file_id = file_url.split('id=')[1].split('&')[0]
            elif '/open?id=' in file_url:
                file_id = file_url.split('/open?id=')[1].split('&')[0]
            else:
                print(f"❌ Could not extract file ID from URL: {file_url}")
                return None
            
            # Validate file ID format
            if file_id and len(file_id) >= 25:
                return file_id
            else:
                print(f"❌ Invalid file ID format: {file_id}")
                return None
                
        except Exception as e:
            print(f"Error extracting file ID: {e}")
            return None
    
    def _grant_file_access(self, file_id):
        """Automatically grant access to service account for a file"""
        try:
            print(f"🔐 Attempting to grant access to file: {file_id}")
            
            permission = {
                'role': 'writer',
                'type': 'user',
                'emailAddress': self.service_account_email
            }
            
            result = self.drive_service.permissions().create(
                fileId=file_id,
                body=permission,
                sendNotificationEmail=False
            ).execute()
            
            print(f"✅ Successfully granted access to file: {file_id}")
            return True
            
        except Exception as e:
            error_str = str(e)
            if "already exists" in error_str.lower():
                print(f"✅ Service account already has access to file: {file_id}")
                return True
            elif "insufficient permissions" in error_str.lower():
                print(f"⚠️ Cannot grant access - insufficient permissions for file: {file_id}")
                print(f"   File owner needs to manually share with: {self.service_account_email}")
                return False
            else:
                print(f"❌ Error granting access to file {file_id}: {e}")
                return False
    
    def _check_and_ensure_file_access(self, file_id):
        """Check file accessibility and try to gain access if needed"""
        try:
            # First, try to access the file
            file_metadata = self.drive_service.files().get(
                fileId=file_id,
                fields='id,name,parents,permissions'
            ).execute()
            
            print(f"✅ File accessible: {file_metadata.get('name', 'Unknown')}")
            return True, file_metadata
            
        except Exception as e:
            error_str = str(e)
            if "not found" in error_str.lower() or "404" in error_str:
                print(f"❌ File not found: {file_id}")
                
                # Try to grant access first
                if self._grant_file_access(file_id):
                    # Retry accessing after granting permission
                    try:
                        time.sleep(2)  # Wait a bit for permission to propagate
                        file_metadata = self.drive_service.files().get(
                            fileId=file_id,
                            fields='id,name,parents'
                        ).execute()
                        print(f"✅ File now accessible after granting permission: {file_metadata.get('name')}")
                        return True, file_metadata
                    except Exception as retry_e:
                        print(f"❌ Still cannot access file after permission grant: {retry_e}")
                        return False, str(retry_e)
                else:
                    return False, "Could not grant access to file"
            else:
                print(f"❌ Error accessing file {file_id}: {e}")
                return False, str(e)
    
    def _copy_and_rename_file(self, source_file_id, target_folder_id, new_filename):
        """Copy existing Drive file to target folder with new name"""
        try:
            original_file = self.drive_service.files().get(fileId=source_file_id).execute()
            original_extension = ""
            
            if '.' in original_file['name']:
                original_extension = "." + original_file['name'].split('.')[-1]
            
            copy_metadata = {
                'name': new_filename + original_extension,
                'parents': [target_folder_id]
            }
            
            copied_file = self.drive_service.files().copy(
                fileId=source_file_id,
                body=copy_metadata
            ).execute()
            
            print(f"📋 Successfully copied and renamed file to: {new_filename + original_extension}")
            return copied_file['id']
            
        except Exception as e:
            print(f"❌ Error copying file: {e}")
            return None
    
    def _move_file_to_folder(self, file_id, target_folder_id, new_filename=None):
        """Move existing Drive file to target folder and optionally rename"""
        try:
            file_metadata = self.drive_service.files().get(
                fileId=file_id, 
                fields='name,parents'
            ).execute()
            
            current_parents = file_metadata.get('parents', [])
            current_name = file_metadata['name']
            
            update_metadata = {}
            
            if new_filename:
                original_extension = ""
                if '.' in current_name:
                    original_extension = "." + current_name.split('.')[-1]
                update_metadata['name'] = new_filename + original_extension
            
            updated_file = self.drive_service.files().update(
                fileId=file_id,
                body=update_metadata,
                removeParents=','.join(current_parents) if current_parents else None,
                addParents=target_folder_id
            ).execute()
            
            final_name = update_metadata.get('name', current_name)
            print(f"🚚 Successfully moved file to: {final_name}")
            return file_id
            
        except Exception as e:
            print(f"❌ Error moving file: {e}")
            return None
    
    def _organize_existing_file(self, file_url, target_folder_id, new_filename, file_type, copy_mode=False):
        """Organize existing Drive file with automatic access handling"""
        try:
            if not file_url or file_url.strip() == '':
                print(f"⚠️ Empty {file_type} URL, skipping...")
                return None
                
            file_id = self._extract_file_id_from_url(file_url)
            if not file_id:
                return None
            
            # Check and ensure file access
            accessible, result = self._check_and_ensure_file_access(file_id)
            if not accessible:
                print(f"❌ Cannot access {file_type} file: {file_id}")
                print(f"   Please manually share this file with: {self.service_account_email}")
                return None
            
            if copy_mode:
                return self._copy_and_rename_file(file_id, target_folder_id, new_filename)
            else:
                return self._move_file_to_folder(file_id, target_folder_id, new_filename)
                
        except Exception as e:
            print(f"❌ Error organizing file {file_url}: {e}")
            return None
    
    def _get_form_responses(self):
        """Get all responses from Google Form response sheet"""
        try:
            result = self.sheets_service.spreadsheets().values().get(
                spreadsheetId=self.form_response_sheet_id,
                range=f"'{self.sheet_name}'"
            ).execute()
            
            values = result.get('values', [])
            
            if not values:
                return pd.DataFrame()
            
            max_cols = len(self.headers)
            
            padded_rows = []
            for row in values[1:]:
                padded_row = row + [''] * (max_cols - len(row))
                padded_row = padded_row[:max_cols]
                padded_rows.append(padded_row)
            
            df = pd.DataFrame(padded_rows, columns=self.headers)
            return df
            
        except Exception as e:
            print(f"❌ Error reading form responses: {e}")
            return pd.DataFrame()
    
    def _extract_college_names(self, response):
        """Extract college names from response - flexible column matching"""
        institute_columns = [
            'Name and Code of the Institute*', 
            'Name and Code of the Institute',
            'Institute Name',
            'College Name'
        ]
        
        host_college = ''
        for col in institute_columns:
            if col in response and response[col].strip():
                host_college = response[col].strip()
                break
        
        cohost1_college = None
        cohost2_college = None
        
        for col in response.index:
            if 'co-host' in col.lower() and '1' in col:
                val = response[col].strip() if response[col] else ''
                if val:
                    cohost1_college = val
            elif 'co-host' in col.lower() and '2' in col:
                val = response[col].strip() if response[col] else ''
                if val:
                    cohost2_college = val
        
        return host_college, cohost1_college, cohost2_college
    
    def _get_column_value(self, response, possible_columns):
        """Get value from response using multiple possible column names"""
        for col in possible_columns:
            if col in response and response[col]:
                return response[col].strip()
        return ''
    
    def _process_new_response(self, response, row_index, copy_mode=False):
        """Process a single new response with automatic file access"""
        try:
            print(f"\n🔄 Processing row {row_index + 1}...")
            
            # Extract basic data with flexible column matching
            trainer_name = self._get_column_value(response, [
                'Name of the Trainer*', 'Name of the Trainer', 'Trainer Name'
            ])
            
            select_week = self._get_column_value(response, [
                'Select Week*', 'Select Week', 'Week'
            ])
            
            date = self._get_column_value(response, [
                'Date*', 'Date', 'Training Date'
            ])
            
            photos_url = self._get_column_value(response, [
                'Photos*', 'Photos', 'Photo URL'
            ])
            
            videos_url = self._get_column_value(response, [
                'Videos*', 'Videos', 'Video URL'
            ])
            
            host_attendance_url = self._get_column_value(response, [
                'Host Attendance*', 'Host Attendance', 'Attendance'
            ])
            
            cohost1_attendance_url = self._get_column_value(response, [
                'Co-Host_1_Attendance', 'Co-Host 1 Attendance'
            ])
            
            cohost2_attendance_url = self._get_column_value(response, [
                'Co-Host_2_Attendance', 'Co-Host 2 Attendance'
            ])
            
            print(f"📋 Data: {trainer_name}, {select_week}, {date}")
            
            # Extract college names
            host_college, cohost1_college, cohost2_college = self._extract_college_names(response)
            print(f"🏫 Colleges: Host={host_college}, CoHost1={cohost1_college}, CoHost2={cohost2_college}")
            
            # Skip if essential data is missing
            if not host_college or not select_week or not date:
                print(f"⚠️ Skipping row {row_index + 1} - missing essential data")
                return True
            
            # Create folder structure (will be automatically shared)
            college_folders = self._create_multi_college_folder_structure(
                host_college, cohost1_college, cohost2_college
            )
            
            filename_prefix = f"{select_week}_{date}".replace('/', '-').replace(' ', '_')
            print(f"📁 Filename prefix: {filename_prefix}")
            
            photo_file_ids = []
            video_file_ids = []
            
            # Process photos
            if photos_url:
                print("📸 Processing photos...")
                host_photo_id = self._organize_existing_file(
                    photos_url, 
                    college_folders['host']['photos'], 
                    f"{filename_prefix}_photo",
                    'photo',
                    copy_mode=copy_mode
                )
                if host_photo_id:
                    photo_file_ids.append(host_photo_id)
                
                if 'cohost1' in college_folders and host_photo_id:
                    self._copy_and_rename_file(
                        host_photo_id,
                        college_folders['cohost1']['photos'],
                        f"{filename_prefix}_photo"
                    )
                
                if 'cohost2' in college_folders and host_photo_id:
                    self._copy_and_rename_file(
                        host_photo_id,
                        college_folders['cohost2']['photos'],
                        f"{filename_prefix}_photo"
                    )
            
            # Process videos
            if videos_url:
                print("🎥 Processing videos...")
                host_video_id = self._organize_existing_file(
                    videos_url, 
                    college_folders['host']['videos'], 
                    f"{filename_prefix}_video",
                    'video',
                    copy_mode=copy_mode
                )
                if host_video_id:
                    video_file_ids.append(host_video_id)
                
                if 'cohost1' in college_folders and host_video_id:
                    self._copy_and_rename_file(
                        host_video_id,
                        college_folders['cohost1']['videos'],
                        f"{filename_prefix}_video"
                    )
                
                if 'cohost2' in college_folders and host_video_id:
                    self._copy_and_rename_file(
                        host_video_id,
                        college_folders['cohost2']['videos'],
                        f"{filename_prefix}_video"
                    )
            
            # Process attendance files
            print("📋 Processing attendance files...")
            if host_attendance_url:
                self._organize_existing_file(
                    host_attendance_url,
                    college_folders['host']['attendance'],
                    f"{filename_prefix}_host_attendance",
                    'attendance',
                    copy_mode=copy_mode
                )
            
            if cohost1_attendance_url and 'cohost1' in college_folders:
                self._organize_existing_file(
                    cohost1_attendance_url,
                    college_folders['cohost1']['attendance'],
                    f"{filename_prefix}_cohost1_attendance",
                    'attendance',
                    copy_mode=copy_mode
                )
            
            if cohost2_attendance_url and 'cohost2' in college_folders:
                self._organize_existing_file(
                    cohost2_attendance_url,
                    college_folders['cohost2']['attendance'],
                    f"{filename_prefix}_cohost2_attendance",
                    'attendance',
                    copy_mode=copy_mode
                )
            
            colleges_involved = [host_college]
            if cohost1_college:
                colleges_involved.append(cohost1_college)
            if cohost2_college:
                colleges_involved.append(cohost2_college)
            
            print(f"✅ Successfully processed and shared row {row_index + 1} for: {' + '.join(colleges_involved)}")
            return True
            
        except Exception as e:
            print(f"❌ Error processing row {row_index + 1}: {e}")
            return False
    
    def monitor_responses(self, check_interval=60, copy_mode=False):
        """Monitor form responses continuously with row tracking"""
        mode_text = "COPY" if copy_mode else "MOVE"
        print(f"🚀 Starting optimized form monitoring ({mode_text} mode)...")
        print(f"📊 Tracking file: {self.tracking_file}")
        print(f"📋 Detected sheet: '{self.sheet_name}' with {len(self.headers)} columns")
        print(f"🔍 Check interval: {check_interval} seconds")
        print(f"📧 All folders will be shared with: {self.user_email}")
        
        while True:
            try:
                print(f"\n⏰ Checking for new responses at {datetime.now()}")
                
                responses_df = self._get_form_responses()
                
                if not responses_df.empty:
                    current_total_rows = len(responses_df)
                    processed_rows = self.tracking_data['processed_rows']
                    
                    print(f"📊 Total rows in sheet: {current_total_rows}")
                    print(f"✅ Already processed: {processed_rows}")
                    
                    if current_total_rows > processed_rows:
                        new_rows = current_total_rows - processed_rows
                        print(f"🆕 Found {new_rows} new rows to process...")
                        
                        for index in range(processed_rows, current_total_rows):
                            response = responses_df.iloc[index]
                            
                            success = self._process_new_response(
                                response, 
                                index, 
                                copy_mode=copy_mode
                            )
                            
                            if success:
                                self.tracking_data['processed_rows'] = index + 1
                                self.tracking_data['last_check'] = datetime.now().isoformat()
                                self._save_tracking_data()
                                print(f"💾 Updated tracking: {index + 1} rows processed")
                            else:
                                print(f"⚠️ Failed to process row {index + 1}, continuing to next row...")
                                self.tracking_data['processed_rows'] = index + 1
                                self._save_tracking_data()
                    else:
                        print("😴 No new rows to process")
                
                else:
                    print("📝 No responses found in sheet")
                
                self.tracking_data['last_check'] = datetime.now().isoformat()
                self._save_tracking_data()
                
                print(f"⏰ Next check in {check_interval} seconds...")
                time.sleep(check_interval)
                
            except KeyboardInterrupt:
                print("\n🛑 Monitoring stopped by user")
                break
            except Exception as e:
                print(f"❌ Error in monitoring: {e}")
                time.sleep(check_interval)

# Usage
if __name__ == "__main__":
    # Replace with your Google Form response sheet ID
    FORM_RESPONSE_SHEET_ID = "1mJJ7xDFnqK75hgpHHtpBE3Ytyg_F1vzhcZR76cJbBnk"
    
    # Initialize processor with service account and your email
    processor = OptimizedFormResponseProcessor(
        FORM_RESPONSE_SHEET_ID, 
        service_account_file='service_account.json',
        user_email='qckrishtec@gmail.com'  # Your personal email
    )
    
    print("\n" + "="*50)
    print("FOLDER SHARING OPTIONS")
    print("="*50)
    print("1. Start monitoring (new folders will be auto-shared)")
    print("2. Share all existing Tansam-SDP folders")
    print("3. Both - Share existing + Start monitoring")
    
    choice = input("\nEnter choice (1/2/3): ").strip()
    
    if choice == "2":
        processor._share_all_created_folders()
        print("✅ Sharing complete. Check your Google Drive!")
    elif choice == "3":
        processor._share_all_created_folders()
        print("✅ Existing folders shared. Starting monitoring...")
        processor.monitor_responses(check_interval=60, copy_mode=False)
    else:
        # Start monitoring - use copy_mode=True if move operations fail
        processor.monitor_responses(check_interval=60, copy_mode=False)
