// Settings for the Phones & Internet app. See SETUP.md.
window.CONFIG = {
  // Application (client) ID of the Microsoft app registration. This app uses the HH Ledger
  // registration, with this app's address added as a redirect URI (SETUP.md, step 2).
  CLIENT_ID: '1f7292cb-c413-48e3-b150-31ebd576ad28',

  // Where the workbook is inside your OneDrive, with folders separated by /.
  // If the file isn't there, the app creates an empty one.
  FILE_PATH: 'Phone and Internet Bills/Phones and Internet.xlsx',

  // A folder next to the workbook that gets one backup copy on each day you make changes.
  // Set to '' to turn daily backups off.
  BACKUP_FOLDER: 'Backups',

  // Microsoft endpoints for personal accounts (Microsoft 365 Family). Leave as they are.
  AUTHORITY: 'https://login.microsoftonline.com/consumers/oauth2/v2.0',
  GRAPH: 'https://graph.microsoft.com/v1.0',
};
