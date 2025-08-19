# Attendee Calendar Integration Demo

A simple Node.js web application demonstrating how to use Attendee's managed calendar integration feature.

## Features

- OAuth sign-in with Google Calendar and Microsoft Calendar
- Simple JSON file database
- User dashboard displaying email after successful authentication
- Session management for authenticated users

## Setup

1. **Install dependencies:**
   ```bash
   npm install
   ```

2. **Configure environment variables:**
   ```bash
   cp .env.example .env
   ```
   
   Edit `.env` and add your OAuth credentials:
   - `GOOGLE_CLIENT_ID` and `GOOGLE_CLIENT_SECRET` from Google Cloud Console
   - `MICROSOFT_CLIENT_ID` and `MICROSOFT_CLIENT_SECRET` from Azure App Registration
   - `ATTENDEE_API_KEY` from your Attendee account

3. **Set up OAuth redirect URIs:**
   
   **Google Cloud Console:**
   - Add `http://localhost:3000/auth/google/callback` to authorized redirect URIs
   
   **Azure App Registration:**
   - Add `http://localhost:3000/auth/microsoft/callback` to redirect URIs

4. **Run the application:**
   ```bash
   npm start
   ```
   
   For development with auto-restart:
   ```bash
   npm run dev
   ```

5. **Access the application:**
   Open http://localhost:3000 in your browser

## How it works

1. Users visit the homepage and choose to sign in with Google or Microsoft
2. OAuth flow redirects to the respective provider for authentication
3. After successful authentication, users are redirected to the dashboard
4. The dashboard displays the user's email address
5. User data is stored in a simple JSON file (`database.json`)

## Next Steps

This basic authentication foundation will be extended to:
- Display calendar events from the connected provider
- Allow users to mark events for bot attendance
- Integrate with Attendee's API for calendar management
- Handle webhooks from Attendee for event updates