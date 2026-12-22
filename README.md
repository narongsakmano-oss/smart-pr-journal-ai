# Smart PR Journal AI v2

A Google Apps Script-based web application for managing PR journals with AI-powered content generation using Gemini API.

## Features

- 📝 Create and manage PR journals with role-based access (Admin/Editor/Viewer)
- 🤖 AI-powered journal writing and design suggestions using Google Gemini
- 🖼️ Image upload and management with security checks
- 📊 Built-in templates for consistent journal formats
- 🔐 Server-side permission enforcement with secure authentication
- 📱 Responsive web interface built with HTML5

## Project Structure

```
.
├── Code.gs              # Google Apps Script backend
├── index.html           # Frontend web application
├── appsscript.json      # Google Apps Script manifest
├── README-Deploy.md     # Detailed Thai deployment guide
└── README.md            # This file
```

## Prerequisites

- Google Workspace domain account
- Google Sheets (for database)
- Google Drive access
- Google AI Studio API key (for Gemini integration)

## Quick Start

### 1. Setup Google Apps Script

1. Create a new Google Sheet or use an existing one
2. Go to **Extensions > Apps Script** to create a new project
3. Replace the default code with the contents of `Code.gs`
4. Add an HTML file named `index` and paste the contents of `index.html`
5. Update the manifest in **Project Settings** with contents from `appsscript.json`

### 2. Configure Script Properties

In **Project Settings > Script Properties**, add these properties:

| Property | Required | Value |
|----------|----------|-------|
| `BOOTSTRAP_ADMIN_EMAILS` | Yes (first run) | Comma-separated admin emails |
| `SPREADSHEET_ID` | For standalone projects | Your Spreadsheet ID |
| `GEMINI_API_KEY` | For AI features | API key from Google AI Studio |
| `GEMINI_MODEL` | Optional | Default: `gemini-4-hydrogen` |

**⚠️ Never store API keys in Code.gs, index.html, or publicly visible settings**

### 3. Initialize System

1. Click the Run button for `initializeSystem` function
2. Grant required permissions:
   - Google Sheets
   - Google Drive
   - External requests
3. The system will create necessary sheets: `Settings`, `Journals`, `Templates`, `Assets`, `ActivityLogs`

### 4. Deploy Web App

1. Go to **Deploy > New deployment > Web app**
2. Set **Execute as**: "Me (owner)"
3. Set **Who has access**: Your Workspace domain or specific group (never "Anyone/Anonymous")
4. Deploy and open the web app URL

### 5. Configure Users

1. Open the web app as an Admin
2. Go to Settings page
3. Add user emails for each role:
   - `adminEmails` - Full system access
   - `editorEmails` - Can create/edit their own journals
   - `viewerEmails` - Read-only access

## Role Permissions

| Action | Admin | Editor | Viewer |
|--------|-------|--------|--------|
| View/Download journals | ✓ | ✓ | ✓ |
| Create journals | ✓ | ✓ | ✗ |
| Edit/Delete all journals | ✓ | ✗ (own only) | ✗ |
| Copy journals | ✓ | ✓ | ✗ |
| Manage templates | ✓ | ✓ (own only) | View only |
| AI content generation | ✓ | ✓ | ✗ |
| System settings | ✓ | ✗ | ✗ |
| Upload images | ✓ | ✓ | ✗ |

## Image Handling

- **Supported formats**: JPEG, PNG, WebP
- **Max file size**: 6 MiB (after Base64 decoding)
- **Storage**: Private Google Drive folder
- **Security**: MIME type validation from file signature

## Upgrading from Previous Versions

See `README-Deploy.md` for detailed upgrade instructions in Thai.

## Security Notes

- Backend enforces all permissions (UI controls are secondary)
- API keys stored securely in Script Properties
- All database/Drive operations use authenticated backend account
- Image uploads validated for type and size
- User email verification required via Google Workspace domain

## Troubleshooting

- **Blank email after login**: Ensure users are in the same Google Workspace domain as the script owner
- **Image upload fails**: Check file format (JPEG/PNG/WebP) and size (< 6 MiB)
- **Permission denied on Sheets/Drive**: Verify Execute as is set to "Me" and re-run `initializeSystem`

## Detailed Documentation

For comprehensive setup and troubleshooting, see `README-Deploy.md` (in Thai).

## License

Internal use only. Contact the system administrator for modifications.
