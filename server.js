const express = require('express');
const session = require('express-session');
const axios = require('axios');
const crypto = require('crypto');
const fs = require('fs');
const path = require('path');
require('dotenv').config();

const app = express();
const PORT = process.env.PORT || 3000;

// Simple database using JSON file
const DB_FILE = path.join(__dirname, 'database.json');

function readDatabase() {
  try {
    return JSON.parse(fs.readFileSync(DB_FILE, 'utf8'));
  } catch (error) {
    return { users: [], calendars: [], events: [], calendar_sync_state: {} };
  }
}

function writeDatabase(data) {
  fs.writeFileSync(DB_FILE, JSON.stringify(data, null, 2));
}

// Middleware
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
app.use(express.static('public'));

// Session configuration with auto-generated secret
app.use(session({
  secret: crypto.randomBytes(32).toString('hex'),
  resave: false,
  saveUninitialized: false,
  cookie: { secure: false, maxAge: 24 * 60 * 60 * 1000 } // 24 hours
}));

// OAuth configuration
const GOOGLE_CONFIG = {
  clientId: process.env.GOOGLE_CLIENT_ID,
  clientSecret: process.env.GOOGLE_CLIENT_SECRET,
  redirectUri: `http://localhost:${PORT}/auth/google/callback`,
  scopes: ['https://www.googleapis.com/auth/calendar.readonly', 'https://www.googleapis.com/auth/userinfo.email'],
  authUrl: 'https://accounts.google.com/o/oauth2/v2/auth',
  tokenUrl: 'https://oauth2.googleapis.com/token',
  userInfoUrl: 'https://www.googleapis.com/oauth2/v2/userinfo'
};

const MICROSOFT_CONFIG = {
  clientId: process.env.MICROSOFT_CLIENT_ID,
  clientSecret: process.env.MICROSOFT_CLIENT_SECRET,
  redirectUri: `http://localhost:${PORT}/auth/microsoft/callback`,
  scopes: ['https://graph.microsoft.com/calendars.read', 'https://graph.microsoft.com/user.read', 'offline_access'],
  authUrl: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
  tokenUrl: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
  userInfoUrl: 'https://graph.microsoft.com/v1.0/me'
};

// Attendee API configuration
const ATTENDEE_CONFIG = {
  apiKey: process.env.ATTENDEE_API_KEY,
  baseUrl: process.env.ATTENDEE_API_URL || 'https://app.attendee.dev',
  webhookSecret: process.env.WEBHOOK_SECRET
};

// Helper function to make Attendee API requests
async function makeAttendeeRequest(endpoint, method = 'GET', data = null) {
  const config = {
    method,
    url: `${ATTENDEE_CONFIG.baseUrl}${endpoint}`,
    headers: {
      'Authorization': `Token ${ATTENDEE_CONFIG.apiKey}`,
      'Content-Type': 'application/json'
    }
  };
  
  if (data) {
    config.data = data;
  }
  
  try {
    const response = await axios(config);
    return response.data;
  } catch (error) {
    console.error('Attendee API Error:', error.response?.data || error.message);
    throw error;
  }
}

// Helper function to create or update calendar in Attendee
async function createOrUpdateAttendeeCalendar(user) {
  const deduplicationKey = `${user.email}-${user.provider}`;
  
  const calendarData = {
    client_id: user.provider === 'google' ? GOOGLE_CONFIG.clientId : MICROSOFT_CONFIG.clientId,
    client_secret: user.provider === 'google' ? GOOGLE_CONFIG.clientSecret : MICROSOFT_CONFIG.clientSecret,
    refresh_token: user.refreshToken,
    platform: user.provider === 'microsoft' ? 'microsoft' : 'google',
    deduplication_key: deduplicationKey,
    metadata: {
      user_email: user.email,
      updated_at: new Date().toISOString()
    }
  };
  
  try {
    // Try to create new calendar first
    return await makeAttendeeRequest('/api/v1/calendars', 'POST', calendarData);
  } catch (error) {
    // If calendar already exists, find it and update it
    if (error.response?.status === 400 && 
        Array.isArray(error.response?.data?.deduplication_key) &&
        error.response.data.deduplication_key.some(msg => msg.includes('already exists'))) {
      
      console.log('Calendar already exists, finding and updating existing calendar...');
      
      // Get list of calendars to find the existing one
      const calendarsResponse = await makeAttendeeRequest(
        `/api/v1/calendars?deduplication_key=${encodeURIComponent(deduplicationKey)}`
      );
      
      if (calendarsResponse.results && calendarsResponse.results.length > 0) {
        const existingCalendar = calendarsResponse.results[0];
        
        // Update the existing calendar with new credentials
        const updateData = {
          client_secret: calendarData.client_secret,
          refresh_token: calendarData.refresh_token,
          metadata: calendarData.metadata
        };
        
        const updatedCalendar = await makeAttendeeRequest(
          `/api/v1/calendars/${existingCalendar.id}`, 
          'PATCH', 
          updateData
        );
        
        console.log('Updated existing calendar:', updatedCalendar.id);
        return updatedCalendar;
      } else {
        throw new Error('Calendar with deduplication key exists but could not be found');
      }
    } else {
      throw error;
    }
  }
}

// Helper function to sync calendar events from Attendee
async function syncCalendarEvents(attendeeCalendarId, updatedAfter = null) {
  let endpoint = `/api/v1/calendar_events?calendar_id=${attendeeCalendarId}`;
  
  if (updatedAfter) {
    endpoint += `&updated_after=${encodeURIComponent(updatedAfter)}`;
  }
  
  return await makeAttendeeRequest(endpoint);
}

// Helper function to sort keys in an object
function sortKeys(value) {
  if (Array.isArray(value))           return value.map(sortKeys);
  if (value && typeof value === "object" && !(value instanceof Date)) {
    return Object.keys(value)
      .sort()
      .reduce((acc, k) => ({ ...acc, [k]: sortKeys(value[k]) }), {});
  }
  return value;
}

// Helper function to sign a payload with the webhook secret
function signPayload(payload, secretB64) {
  const canonical = JSON.stringify(sortKeys(payload));
  const secretBuf = Buffer.from(secretB64, "base64");
  return crypto
    .createHmac("sha256", secretBuf)
    .update(canonical, "utf8")
    .digest("base64");
}

// Helper function to verify webhook signature
function verifyWebhookSignature(payload, signature) {
  if (!ATTENDEE_CONFIG.webhookSecret) {
    console.warn('Webhook secret not configured, skipping signature verification');
    return true;
  }
  
  const payloadJson = sortKeys(payload);
  const expectedSignature = signPayload(payloadJson, ATTENDEE_CONFIG.webhookSecret);
  
  return expectedSignature === signature;
}

// Routes
app.get('/', (req, res) => {
  if (req.session.user) {
    res.redirect('/dashboard');
    return;
  }
  
  res.send(`
    <!DOCTYPE html>
    <html>
    <head>
        <title>Attendee Calendar Integration Demo</title>
        <style>
            body { font-family: Arial, sans-serif; max-width: 600px; margin: 50px auto; padding: 20px; }
            .login-container { text-align: center; }
            .login-button { 
                display: inline-block; 
                margin: 10px; 
                padding: 15px 30px; 
                background: #4285f4; 
                color: white; 
                text-decoration: none; 
                border-radius: 5px; 
                font-size: 16px;
            }
            .login-button.microsoft { background: #0078d4; }
            .login-button:hover { opacity: 0.9; }
        </style>
    </head>
    <body>
        <div class="login-container">
            <h1>Attendee Calendar Integration Demo</h1>
            <p>Sign in with your calendar provider to get started.</p>
            
            <a href="/auth/google" class="login-button">
                Sign in with Google Calendar
            </a>
            
            <a href="/auth/microsoft" class="login-button microsoft">
                Sign in with Microsoft Calendar
            </a>
        </div>
    </body>
    </html>
  `);
});

// Google OAuth flow
app.get('/auth/google', (req, res) => {
  const state = crypto.randomBytes(32).toString('hex');
  req.session.oauthState = state;
  
  const authUrl = `${GOOGLE_CONFIG.authUrl}?` + new URLSearchParams({
    client_id: GOOGLE_CONFIG.clientId,
    redirect_uri: GOOGLE_CONFIG.redirectUri,
    scope: GOOGLE_CONFIG.scopes.join(' '),
    response_type: 'code',
    state: state,
    access_type: 'offline',
    prompt: 'consent'
  });
  
  res.redirect(authUrl);
});

// Microsoft OAuth flow
app.get('/auth/microsoft', (req, res) => {
  const state = crypto.randomBytes(32).toString('hex');
  req.session.oauthState = state;
  
  const authUrl = `${MICROSOFT_CONFIG.authUrl}?` + new URLSearchParams({
    client_id: MICROSOFT_CONFIG.clientId,
    redirect_uri: MICROSOFT_CONFIG.redirectUri,
    scope: MICROSOFT_CONFIG.scopes.join(' '),
    response_type: 'code',
    state: state,
    response_mode: 'query'
  });
  
  res.redirect(authUrl);
});

// Google OAuth callback
app.get('/auth/google/callback', async (req, res) => {
  const { code, state } = req.query;
  
  if (!code || state !== req.session.oauthState) {
    return res.status(400).send('Invalid OAuth callback');
  }
  
  try {
    // Exchange code for tokens
    const tokenResponse = await axios.post(GOOGLE_CONFIG.tokenUrl, {
      client_id: GOOGLE_CONFIG.clientId,
      client_secret: GOOGLE_CONFIG.clientSecret,
      code: code,
      grant_type: 'authorization_code',
      redirect_uri: GOOGLE_CONFIG.redirectUri
    });
    
    const { access_token, refresh_token } = tokenResponse.data;
    
    // Get user info
    const userResponse = await axios.get(GOOGLE_CONFIG.userInfoUrl, {
      headers: { Authorization: `Bearer ${access_token}` }
    });
    
    const userInfo = userResponse.data;
    
    // Store user info in session
    req.session.user = {
      email: userInfo.email,
      provider: 'google',
      accessToken: access_token,
      refreshToken: refresh_token
    };
    
    // Store in database
    const db = readDatabase();
    const existingUserIndex = db.users.findIndex(u => u.email === userInfo.email);
    
    if (existingUserIndex >= 0) {
      db.users[existingUserIndex] = req.session.user;
    } else {
      db.users.push(req.session.user);
    }
    
    // Create calendar in Attendee API - REQUIRED for app functionality
    try {
      const attendeeCalendar = await createOrUpdateAttendeeCalendar(req.session.user);
      console.log('Created Attendee calendar:', attendeeCalendar.id);
      
      // Store calendar info
      const deduplicationKey = `${req.session.user.email}-${req.session.user.provider}`;
      const existingCalendarIndex = db.calendars.findIndex(c => c.deduplication_key === deduplicationKey);
      
      const calendarData = {
        attendee_id: attendeeCalendar.id,
        user_email: req.session.user.email,
        provider: req.session.user.provider,
        deduplication_key: deduplicationKey,
        state: 'connected',
        connection_failure_data: null,
        created_at: new Date().toISOString(),
        updated_at: new Date().toISOString()
      };
      
      if (existingCalendarIndex >= 0) {
        db.calendars[existingCalendarIndex] = calendarData;
      } else {
        db.calendars.push(calendarData);
      }
      
      // Initialize sync state
      if (!db.calendar_sync_state) {
        db.calendar_sync_state = {};
      }
      db.calendar_sync_state[attendeeCalendar.id] = {
        updated_after_for_next_sync: null,
        last_sync_at: null
      };
      
      writeDatabase(db);
      res.redirect('/dashboard');
      
    } catch (error) {
      console.error('Failed to create Attendee calendar:', error.message);
      // Calendar creation is required - fail the login
      return res.status(500).send(`
        <!DOCTYPE html>
        <html>
        <head>
            <title>Calendar Integration Failed</title>
            <style>
                body { font-family: Arial, sans-serif; max-width: 600px; margin: 50px auto; padding: 20px; text-align: center; }
                .error { color: #dc3545; margin: 20px 0; }
                .retry-btn { 
                    display: inline-block; 
                    margin: 20px 10px; 
                    padding: 10px 20px; 
                    background: #007bff; 
                    color: white; 
                    text-decoration: none; 
                    border-radius: 5px;
                }
            </style>
        </head>
        <body>
            <h1>Calendar Integration Failed</h1>
            <p>Unable to connect your Google Calendar to Attendee. This is required for the app to function.</p>
            <div class="error"><strong>Error:</strong> ${error.response?.data?.detail || error.message}</div>
            <a href="/" class="retry-btn">Try Again</a>
        </body>
        </html>
      `);
    }
    
  } catch (error) {
    console.error('Google OAuth error:', error.response?.data || error.message);
    res.status(500).send('Authentication failed');
  }
});

// Microsoft OAuth callback
app.get('/auth/microsoft/callback', async (req, res) => {
  const { code, state } = req.query;
  
  if (!code || state !== req.session.oauthState) {
    return res.status(400).send('Invalid OAuth callback');
  }
  
  try {
    // Exchange code for tokens
    const tokenResponse = await axios.post(MICROSOFT_CONFIG.tokenUrl, new URLSearchParams({
      client_id: MICROSOFT_CONFIG.clientId,
      client_secret: MICROSOFT_CONFIG.clientSecret,
      code: code,
      grant_type: 'authorization_code',
      redirect_uri: MICROSOFT_CONFIG.redirectUri
    }), {
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' }
    });
    
    const { access_token, refresh_token } = tokenResponse.data;
    
    // Get user info
    const userResponse = await axios.get(MICROSOFT_CONFIG.userInfoUrl, {
      headers: { Authorization: `Bearer ${access_token}` }
    });
    
    const userInfo = userResponse.data;
    
    // Store user info in session
    req.session.user = {
      email: userInfo.mail || userInfo.userPrincipalName,
      provider: 'microsoft',
      accessToken: access_token,
      refreshToken: refresh_token
    };
    
    // Store in database
    const db = readDatabase();
    const existingUserIndex = db.users.findIndex(u => u.email === req.session.user.email);
    
    if (existingUserIndex >= 0) {
      db.users[existingUserIndex] = req.session.user;
    } else {
      db.users.push(req.session.user);
    }
    
    // Create calendar in Attendee API - REQUIRED for app functionality
    try {
      const attendeeCalendar = await createOrUpdateAttendeeCalendar(req.session.user);
      console.log('Created Attendee calendar:', attendeeCalendar.id);
      
      // Store calendar info
      const deduplicationKey = `${req.session.user.email}-${req.session.user.provider}`;
      const existingCalendarIndex = db.calendars.findIndex(c => c.deduplication_key === deduplicationKey);
      
      const calendarData = {
        attendee_id: attendeeCalendar.id,
        user_email: req.session.user.email,
        provider: req.session.user.provider,
        deduplication_key: deduplicationKey,
        state: 'connected',
        connection_failure_data: null,
        created_at: new Date().toISOString(),
        updated_at: new Date().toISOString()
      };
      
      if (existingCalendarIndex >= 0) {
        db.calendars[existingCalendarIndex] = calendarData;
      } else {
        db.calendars.push(calendarData);
      }
      
      // Initialize sync state
      if (!db.calendar_sync_state) {
        db.calendar_sync_state = {};
      }
      db.calendar_sync_state[attendeeCalendar.id] = {
        updated_after_for_next_sync: null,
        last_sync_at: null
      };
      
      writeDatabase(db);
      res.redirect('/dashboard');
      
    } catch (error) {
      console.error('Failed to create Attendee calendar:', error.message);
      // Calendar creation is required - fail the login
      return res.status(500).send(`
        <!DOCTYPE html>
        <html>
        <head>
            <title>Calendar Integration Failed</title>
            <style>
                body { font-family: Arial, sans-serif; max-width: 600px; margin: 50px auto; padding: 20px; text-align: center; }
                .error { color: #dc3545; margin: 20px 0; }
                .retry-btn { 
                    display: inline-block; 
                    margin: 20px 10px; 
                    padding: 10px 20px; 
                    background: #007bff; 
                    color: white; 
                    text-decoration: none; 
                    border-radius: 5px;
                }
            </style>
        </head>
        <body>
            <h1>Calendar Integration Failed</h1>
            <p>Unable to connect your Microsoft Calendar to Attendee. This is required for the app to function.</p>
            <div class="error"><strong>Error:</strong> ${error.response?.data?.detail || error.message}</div>
            <a href="/" class="retry-btn">Try Again</a>
        </body>
        </html>
      `);
    }
    
  } catch (error) {
    console.error('Microsoft OAuth error:', error.response?.data || error.message);
    res.status(500).send('Authentication failed');
  }
});

// Dashboard route
app.get('/dashboard', (req, res) => {
  if (!req.session.user) {
    res.redirect('/');
    return;
  }
  
  res.send(`
    <!DOCTYPE html>
    <html>
    <head>
        <title>Dashboard - Attendee Calendar Integration</title>
        <style>
            body { font-family: Arial, sans-serif; max-width: 1000px; margin: 20px auto; padding: 20px; }
            .header { border-bottom: 1px solid #ccc; padding-bottom: 20px; margin-bottom: 20px; }
            .user-info { background: #f5f5f5; padding: 15px; border-radius: 5px; margin-bottom: 20px; }
            .logout-btn { 
                background: #dc3545; 
                color: white; 
                padding: 8px 16px; 
                text-decoration: none; 
                border-radius: 3px; 
                float: right;
            }
            .events-section { margin-top: 20px; }
            .event-card { 
                border: 1px solid #ddd; 
                border-radius: 8px; 
                padding: 15px; 
                margin-bottom: 15px; 
                background: white;
            }
            .event-header { 
                display: flex; 
                justify-content: space-between; 
                align-items: center; 
                margin-bottom: 10px;
            }
            .event-title { font-weight: bold; font-size: 16px; color: #333; }
            .event-time { color: #666; font-size: 14px; margin-bottom: 10px; }
            .event-details { color: #555; font-size: 14px; margin-bottom: 10px; }
            .bot-toggle { 
                background: #28a745; 
                color: white; 
                border: none; 
                padding: 8px 16px; 
                border-radius: 4px; 
                cursor: pointer;
                font-size: 14px;
            }
            .bot-toggle.disabled { background: #6c757d; }
            .bot-toggle.remove { background: #dc3545; }
            .loading { opacity: 0.6; pointer-events: none; }
            .no-events { text-align: center; color: #666; padding: 40px; }
            .meeting-url { 
                color: #007bff; 
                text-decoration: none; 
                font-size: 12px;
            }
            .attendees { 
                font-size: 12px; 
                color: #666; 
                margin-top: 5px;
            }
            .loading-screen { 
                text-align: center; 
                padding: 60px 20px; 
                color: #666;
            }
            .loading-spinner {
                border: 4px solid #f3f3f3;
                border-top: 4px solid #007bff;
                border-radius: 50%;
                width: 40px;
                height: 40px;
                animation: spin 1s linear infinite;
                margin: 20px auto;
            }
            @keyframes spin {
                0% { transform: rotate(0deg); }
                100% { transform: rotate(360deg); }
            }
            .loading-message {
                margin: 20px 0;
                font-size: 16px;
            }
            .loading-details {
                font-size: 14px;
                color: #888;
                max-width: 400px;
                margin: 0 auto;
                line-height: 1.5;
            }
            .calendar-disconnected {
                background: #f8d7da;
                border: 1px solid #f5c6cb;
                color: #721c24;
                padding: 15px;
                border-radius: 5px;
                margin-bottom: 20px;
            }
            .reconnect-btn {
                background: #dc3545;
                color: white;
                padding: 8px 16px;
                text-decoration: none;
                border-radius: 4px;
                display: inline-block;
                margin-top: 10px;
            }
        </style>
    </head>
    <body>
        <div class="header">
            <h1>Calendar Integration Dashboard</h1>
            <a href="/logout" class="logout-btn">Logout</a>
            <div style="clear: both;"></div>
        </div>
        
        <div class="user-info">
            <h3>Signed in successfully!</h3>
            <p><strong>Email:</strong> ${req.session.user.email}</p>
            <p><strong>Provider:</strong> ${req.session.user.provider}</p>
        </div>
        
        <div class="events-section">
            <h2>Your Calendar Events</h2>
            <div id="events-container">
                <p>Loading events...</p>
            </div>
        </div>

        <script>
            let loadingStartTime = Date.now();
            let isFirstLoad = true;
            let loadingInterval;
            
            async function loadEvents() {
                try {
                    const response = await fetch('/api/events');
                    const data = await response.json();
                    
                    // Check if calendar is disconnected
                    if (data.calendar_state === 'disconnected') {
                        showCalendarDisconnectedMessage(data.connection_failure_data);
                        return;
                    }
                    
                    if (data.events.length === 0) {
                        // If it's the first load and no events, show loading screen
                        if (isFirstLoad) {
                            showLoadingScreen();
                            startLoadingPolling();
                            isFirstLoad = false;
                            return;
                        }
                        
                        // After polling period or subsequent loads, show no events message
                        document.getElementById('events-container').innerHTML = 
                            '<div class="no-events">No calendar events with meeting URLs found. Only events with meeting links (Zoom, Teams, Meet, etc.) will appear here.</div>';
                        return;
                    }
                    
                    // Events found - clear any polling and show events
                    clearLoadingPolling();
                    isFirstLoad = false;
                    
                    const eventsHtml = data.events.map(event => {
                        const startDate = new Date(event.start_time);
                        const endDate = new Date(event.end_time);
                        const isUpcoming = startDate > new Date();
                        
                        const timeFormat = {
                            weekday: 'short',
                            year: 'numeric',
                            month: 'short', 
                            day: 'numeric',
                            hour: '2-digit',
                            minute: '2-digit'
                        };
                        
                        const attendeesList = event.attendees && event.attendees.length > 0 
                            ? event.attendees.map(a => a.name || a.email).join(', ')
                            : 'No attendees listed';
                            
                        return \`
                            <div class="event-card">
                                <div class="event-header">
                                    <div class="event-title">\${event.name || 'Meeting'}</div>
                                    <button 
                                        class="bot-toggle \${event.bot_id ? 'remove' : ''} \${!isUpcoming ? 'disabled' : ''}"
                                        onclick="toggleBot('\${event.attendee_id}', \${!!event.bot_id})"
                                        \${!isUpcoming ? 'disabled' : ''}
                                    >
                                        \${event.bot_id ? 'Remove Bot' : 'Add Bot'}
                                    </button>
                                </div>
                                <div class="event-time">
                                    \${startDate.toLocaleDateString('en-US', timeFormat)} - 
                                    \${endDate.toLocaleTimeString('en-US', {hour: '2-digit', minute: '2-digit'})}
                                </div>
                                \${event.meeting_url ? \`
                                    <div class="event-details">
                                        <a href="\${event.meeting_url}" target="_blank" class="meeting-url">Join Meeting</a>
                                    </div>
                                \` : ''}
                                <div class="attendees">Attendees: \${attendeesList}</div>
                                \${!isUpcoming ? '<div style="color: #999; font-size: 12px; margin-top: 5px;">Past event</div>' : ''}
                            </div>
                        \`;
                    }).join('');
                    
                    document.getElementById('events-container').innerHTML = eventsHtml;
                    
                } catch (error) {
                    console.error('Failed to load events:', error);
                    document.getElementById('events-container').innerHTML = 
                        '<p style="color: red;">Failed to load events. Please refresh the page.</p>';
                }
            }
            
            async function toggleBot(eventId, hasBot) {
                const button = event.target;
                button.classList.add('loading');
                button.disabled = true;
                
                try {
                    const endpoint = hasBot ? 
                        \`/api/events/\${eventId}/remove-bot\` : 
                        \`/api/events/\${eventId}/add-bot\`;
                    
                    const response = await fetch(endpoint, { 
                        method: 'POST',
                        headers: {
                            'Content-Type': 'application/json'
                        }
                    });
                    
                    if (response.ok) {
                        // Reload events to show updated state
                        loadEvents();
                    } else {
                        const error = await response.json();
                        alert('Error: ' + (error.error || 'Failed to update bot'));
                        button.classList.remove('loading');
                        button.disabled = false;
                    }
                } catch (error) {
                    console.error('Failed to toggle bot:', error);
                    alert('Failed to update bot. Please try again.');
                    button.classList.remove('loading');
                    button.disabled = false;
                }
            }
            
            function showLoadingScreen() {
                document.getElementById('events-container').innerHTML = \`
                    <div class="loading-screen">
                        <div class="loading-spinner"></div>
                        <div class="loading-message">Syncing your calendar...</div>
                        <div class="loading-details">
                            Attendee is connecting to your calendar and syncing your events. 
                            This usually takes a few seconds.
                        </div>
                    </div>
                \`;
            }
            
            function startLoadingPolling() {
                loadingInterval = setInterval(async () => {
                    // Check if 60 seconds have passed
                    if (Date.now() - loadingStartTime > 60000) {
                        clearLoadingPolling();
                        document.getElementById('events-container').innerHTML = 
                            '<div class="no-events">No calendar events with meeting URLs found. Only events with meeting links (Zoom, Teams, Meet, etc.) will appear here.</div>';
                        return;
                    }
                    
                    // Try to load events again
                    try {
                        const response = await fetch('/api/events');
                        const data = await response.json();
                        
                        // Check if calendar got disconnected during loading
                        if (data.calendar_state === 'disconnected') {
                            clearLoadingPolling();
                            showCalendarDisconnectedMessage(data.connection_failure_data);
                            return;
                        }
                        
                        if (data.events.length > 0) {
                            clearLoadingPolling();
                            loadEvents(); // Load and display the events
                        }
                    } catch (error) {
                        console.error('Error polling for events:', error);
                    }
                }, 5000); // Poll every 5 seconds
            }
            
            function clearLoadingPolling() {
                if (loadingInterval) {
                    clearInterval(loadingInterval);
                    loadingInterval = null;
                }
            }
            
            function showCalendarDisconnectedMessage(connectionFailureData) {
                const errorDetails = connectionFailureData && connectionFailureData.error 
                    ? connectionFailureData.error 
                    : 'Connection to your calendar provider failed';
                    
                document.getElementById('events-container').innerHTML = \`
                    <div class="calendar-disconnected">
                        <h3>⚠️ Calendar Disconnected</h3>
                        <p>Your calendar connection has been lost and needs to be reconnected.</p>
                        <p><strong>Error:</strong> \${errorDetails}</p>
                        <a href="/logout" class="reconnect-btn">Reconnect Calendar</a>
                    </div>
                \`;
            }
            
            // Load events when page loads
            loadEvents();
            
            // Refresh events every 30 seconds (but only if not in loading state)
            setInterval(() => {
                if (!loadingInterval && !isFirstLoad) {
                    loadEvents();
                }
            }, 30000);
        </script>
    </body>
    </html>
  `);
});

// Webhook endpoint for Attendee callbacks
app.post('/webhook/attendee', async (req, res) => {
  try {
    const payload = req.body;
    const signature = req.headers['x-webhook-signature'];
    
    // Verify webhook signature
    if (!verifyWebhookSignature(payload, signature)) {
      console.error('Invalid webhook signature payload', payload);
      return res.status(400).send('Invalid signature');
    }
    
    console.log('Received Attendee webhook:', payload.trigger);
    
    // Handle calendar events update webhook
    if (payload.trigger === 'calendar.events_update') {
      await handleCalendarEventsUpdate(payload);
    }
    
    // Handle calendar state change webhook  
    if (payload.trigger === 'calendar.state_change') {
      await handleCalendarStateChange(payload);
    }
    
    res.status(200).send('Webhook processed successfully');
    
  } catch (error) {
    console.error('Webhook processing error:', error);
    res.status(500).send('Webhook processing failed');
  }
});

// Handle calendar state change webhook
async function handleCalendarStateChange(payload) {
  const calendarId = payload.calendar_id;
  const newState = payload.data.state;
  const connectionFailureData = payload.data.connection_failure_data;
  
  console.log(`Calendar ${calendarId} state changed to: ${newState}`);
  
  try {
    const db = readDatabase();
    
    // Find and update the calendar in our database
    const calendarIndex = db.calendars.findIndex(c => c.attendee_id === calendarId);
    
    if (calendarIndex >= 0) {
      db.calendars[calendarIndex].state = newState;
      db.calendars[calendarIndex].connection_failure_data = connectionFailureData;
      db.calendars[calendarIndex].updated_at = new Date().toISOString();
      
      // If disconnected, clear events for this calendar to avoid showing stale data
      if (newState === 'disconnected') {
        console.error('Calendar disconnected, clearing events:', connectionFailureData);
        db.events = db.events.filter(e => e.calendar_id !== calendarId);
        
        // Clear sync state
        if (db.calendar_sync_state[calendarId]) {
          delete db.calendar_sync_state[calendarId];
        }
      }
      
      writeDatabase(db);
      console.log(`Updated calendar ${calendarId} state to ${newState}`);
    } else {
      console.warn(`Calendar ${calendarId} not found in local database`);
    }
    
  } catch (error) {
    console.error('Failed to handle calendar state change:', error);
  }
}

// Handle calendar events update webhook
async function handleCalendarEventsUpdate(payload) {
  const calendarId = payload.calendar_id;
  
  try {
    const db = readDatabase();
    const syncState = db.calendar_sync_state[calendarId] || {};
    
    // Capture sync start time before making the API call
    const syncStartTime = new Date().toISOString();
    
    // Sync events from Attendee API
    const eventsResponse = await syncCalendarEvents(
      calendarId, 
      syncState.updated_after_for_next_sync
    );
    
    if (eventsResponse.results && eventsResponse.results.length > 0) {
      // Process and store events
      for (const event of eventsResponse.results) {
        const existingEventIndex = db.events.findIndex(e => e.attendee_id === event.id);
        
        const eventData = {
          attendee_id: event.id,
          calendar_id: calendarId,
          platform_uuid: event.platform_uuid,
          name: event.name,
          meeting_url: event.meeting_url,
          start_time: event.start_time,
          end_time: event.end_time,
          is_deleted: event.is_deleted,
          attendees: event.attendees,
          created_at: event.created_at,
          updated_at: event.updated_at,
          bot_join_enabled: false, // Default to false, user can enable later
          bot_id: null // Track the Attendee bot ID when created
        };
        
        if (existingEventIndex >= 0) {
          // Preserve existing bot information when updating
          eventData.bot_join_enabled = db.events[existingEventIndex].bot_join_enabled || false;
          eventData.bot_id = db.events[existingEventIndex].bot_id || null;
          db.events[existingEventIndex] = eventData;
        } else {
          db.events.push(eventData);
        }
      }
      
      // Update sync state with the sync start time
      db.calendar_sync_state[calendarId] = {
        updated_after_for_next_sync: syncStartTime,
        last_sync_at: new Date().toISOString()
      };
      
      writeDatabase(db);
      console.log(`Synced ${eventsResponse.results.length} events for calendar ${calendarId}`);
    }
    
  } catch (error) {
    console.error('Failed to sync calendar events:', error);
  }
}

// API endpoint to get calendar events for the current user
app.get('/api/events', (req, res) => {
  if (!req.session.user) {
    return res.status(401).json({ error: 'Not authenticated' });
  }
  
  const db = readDatabase();
  const deduplicationKey = `${req.session.user.email}-${req.session.user.provider}`;
  
  // Find user's calendar
  const userCalendar = db.calendars.find(c => c.deduplication_key === deduplicationKey);
  if (!userCalendar) {
    return res.json({ events: [] });
  }
  
  // Get events for this calendar that have meeting URLs
  const userEvents = db.events
    .filter(e => e.calendar_id === userCalendar.attendee_id && !e.is_deleted && e.meeting_url)
    .sort((a, b) => new Date(a.start_time) - new Date(b.start_time));
  
  // Check if calendar is connected
  const calendarState = userCalendar.state || 'connected';
  const connectionFailureData = userCalendar.connection_failure_data || null;
  
  res.json({ 
    events: userEvents,
    calendar_state: calendarState,
    connection_failure_data: connectionFailureData
  });
});

// API endpoint to add bot to an event
app.post('/api/events/:eventId/add-bot', async (req, res) => {
  if (!req.session.user) {
    return res.status(401).json({ error: 'Not authenticated' });
  }
  
  const eventId = req.params.eventId;
  const db = readDatabase();
  
  const eventIndex = db.events.findIndex(e => e.attendee_id === eventId);
  if (eventIndex === -1) {
    return res.status(404).json({ error: 'Event not found' });
  }
  
  const event = db.events[eventIndex];
  
  // Check if bot already exists
  if (event.bot_id) {
    return res.status(400).json({ error: 'Bot already exists for this event' });
  }
  
  // Check if event has a meeting URL
  if (!event.meeting_url) {
    return res.status(400).json({ error: 'Event has no meeting URL' });
  }
  
  try {
    // Create bot using Attendee API
    const botData = {
      calendar_event_id: eventId,
      bot_name: `Calendar Bot - ${req.session.user.email}`,
      metadata: {
        user_email: req.session.user.email,
        event_id: eventId,
        created_via: 'calendar_integration'
      }
    };
    
    const bot = await makeAttendeeRequest('/api/v1/bots', 'POST', botData);
    
    // Update event with bot ID
    db.events[eventIndex].bot_join_enabled = true;
    db.events[eventIndex].bot_id = bot.id;
    writeDatabase(db);
    
    res.json({ 
      success: true, 
      bot_id: bot.id,
      message: 'Bot scheduled successfully' 
    });
    
  } catch (error) {
    console.error('Failed to create bot:', error);
    res.status(500).json({ 
      error: 'Failed to create bot: ' + (error.response?.data?.detail || error.message) 
    });
  }
});

// API endpoint to remove bot from an event
app.post('/api/events/:eventId/remove-bot', async (req, res) => {
  if (!req.session.user) {
    return res.status(401).json({ error: 'Not authenticated' });
  }
  
  const eventId = req.params.eventId;
  const db = readDatabase();
  
  const eventIndex = db.events.findIndex(e => e.attendee_id === eventId);
  if (eventIndex === -1) {
    return res.status(404).json({ error: 'Event not found' });
  }
  
  const event = db.events[eventIndex];
  
  // Check if bot exists
  if (!event.bot_id) {
    return res.status(400).json({ error: 'No bot exists for this event' });
  }
  
  try {
    // Delete bot using Attendee API
    await makeAttendeeRequest(`/api/v1/bots/${event.bot_id}`, 'DELETE');
    
    // Update event to remove bot
    db.events[eventIndex].bot_join_enabled = false;
    db.events[eventIndex].bot_id = null;
    writeDatabase(db);
    
    res.json({ 
      success: true, 
      message: 'Bot removed successfully' 
    });
    
  } catch (error) {
    console.error('Failed to delete bot:', error);
    // If bot doesn't exist in Attendee anymore, still update our database
    if (error.response?.status === 404) {
      db.events[eventIndex].bot_join_enabled = false;
      db.events[eventIndex].bot_id = null;
      writeDatabase(db);
      
      res.json({ 
        success: true, 
        message: 'Bot removed (was already deleted)' 
      });
    } else {
      res.status(500).json({ 
        error: 'Failed to remove bot: ' + (error.response?.data?.detail || error.message) 
      });
    }
  }
});

// Logout route
app.get('/logout', (req, res) => {
  req.session.destroy();
  res.redirect('/');
});

// Start server
app.listen(PORT, () => {
  console.log(`Server running on http://localhost:${PORT}`);
});
