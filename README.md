# Mailbox CRM - Deployment Instructions

This is your complete CRM system for MyMailboxNeedsHelp.com with Twilio integration, customer management, expenses tracking, and real-time messaging.

## Features

- **Customer Management**: Track customers through pipeline stages
- **Real-Time Messaging**: Send and receive SMS via Twilio
- **Expense Tracking**: Monitor business expenses
- **Financial Dashboard**: Revenue, expenses, and profit tracking
- **Secure Login**: Username/password authentication
- **Cloud-Based**: Access from anywhere

## Files Created

- `server.js` - Main server application
- `package.json` - Dependencies
- `public/index.html` - CRM interface
- `.env.example` - Environment variables template

## How to Deploy to Render.com (FREE)

### Step 1: Create Render.com Account

1. Go to https://render.com
2. Click "Get Started"
3. Sign up with GitHub, GitLab, or email

### Step 2: Upload Your Code

You have two options:

**Option A: Use GitHub (Recommended)**
1. Create a GitHub account if you don't have one
2. Create a new repository
3. Upload all these files to the repository
4. Connect Render to your GitHub repository

**Option B: Direct Upload**
1. In Render dashboard, click "New +"
2. Select "Web Service"
3. Choose "Deploy from a Git repository" or use Render's direct upload

### Step 3: Configure the Web Service

In Render, set these values:

- **Name**: mailbox-crm (or whatever you want)
- **Environment**: Node
- **Build Command**: `npm install`
- **Start Command**: `npm start`
- **Plan**: Free

### Step 4: Set Environment Variables

In Render dashboard, go to "Environment" tab and add:

```
TWILIO_ACCOUNT_SID = your_account_sid_here
TWILIO_AUTH_TOKEN = your_auth_token_here
TWILIO_PHONE_NUMBER = (your Twilio phone number when porting completes, format: +1234567890)
SESSION_SECRET = (make up a random string, like: mailbox-secret-key-12345)
NODE_ENV = production
```

### Step 5: Deploy

1. Click "Create Web Service"
2. Wait for deployment (takes 2-3 minutes)
3. You'll get a URL like: https://mailbox-crm.onrender.com

### Step 6: Configure Twilio Webhook

1. Log into Twilio console
2. Go to Phone Numbers → Manage → Active Numbers
3. Click your phone number
4. Under "Messaging Configuration"
5. Set "A message comes in" webhook to:
   ```
   https://your-render-url.onrender.com/api/webhooks/twilio/incoming
   ```
6. Save

## First Login

**Default credentials:**
- Username: `admin`
- Password: `admin123`

**IMPORTANT**: Change this password immediately after first login!

To create additional users, you'll need to add them to the database (let me know if you need help with this).

## Using the CRM

1. Go to your Render URL
2. Log in
3. Start adding customers, expenses, and sending messages!

## Troubleshooting

- **Can't log in**: Check that deployment succeeded in Render dashboard
- **Messages not sending**: Verify Twilio credentials in environment variables
- **Incoming messages not showing**: Verify webhook URL is set correctly in Twilio

## Support

If you need help, provide:
1. Error message (if any)
2. What you were trying to do
3. Screenshots if relevant
