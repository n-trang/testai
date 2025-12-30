require('dotenv').config();
const express = require('express');

// Import required bot services.
const {
    CloudAdapter,
    ConfigurationServiceClientCredentialFactory,
    createBotFrameworkAuthenticationFromConfiguration
} = require('botbuilder');

// This bot's main dialog.
const { TeamsBot } = require('./bot');

// Create HTTP server
const server = express();
server.use(express.json());

const port = process.env.port || process.env.PORT || 3978;
server.listen(port, () => {
    console.log(`\nServer listening to http://localhost:${port}`);
});

const credentialsFactory = new ConfigurationServiceClientCredentialFactory({
    MicrosoftAppId: process.env.MicrosoftAppId,
    MicrosoftAppPassword: process.env.MicrosoftAppPassword,
    MicrosoftAppType: process.env.MicrosoftAppType,
    MicrosoftAppTenantId: process.env.MicrosoftAppTenantId
});

const botFrameworkAuthentication = createBotFrameworkAuthenticationFromConfiguration(null, credentialsFactory);

// Create adapter.
const adapter = new CloudAdapter(botFrameworkAuthentication);

// Catch-all for errors.
adapter.onTurnError = async (context, error) => {
    console.error(`\n [onTurnError] unhandled error: ${error}`);
    await context.sendTraceActivity('OnTurnError Trace', `${error}`, 'https://www.botframework.com/schemas/error', 'TurnError');
    await context.sendActivity('The bot encountered an error or bug.');
};

// Create the bot that will handle incoming messages.
const bot = new TeamsBot();

// Status Page HTML
const statusPage = (message) => `
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Teams Bot Status</title>
    <link href="https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600&display=swap" rel="stylesheet">
    <style>
        :root {
            --bg: #0f172a;
            --card-bg: rgba(30, 41, 59, 0.7);
            --primary: #38bdf8;
            --text: #f8fafc;
            --text-dim: #94a3b8;
        }
        body {
            margin: 0;
            padding: 0;
            font-family: 'Outfit', sans-serif;
            background: radial-gradient(circle at top left, #1e293b, #0f172a);
            color: var(--text);
            display: flex;
            align-items: center;
            justify-content: center;
            min-height: 100vh;
        }
        .card {
            background: var(--card-bg);
            backdrop-filter: blur(12px);
            border: 1px solid rgba(255, 255, 255, 0.1);
            padding: 3rem;
            border-radius: 24px;
            box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.5);
            max-width: 500px;
            width: 90%;
            text-align: center;
            animation: fadeIn 0.8s ease-out;
        }
        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(20px); }
            to { opacity: 1; transform: translateY(0); }
        }
        .icon {
            font-size: 3rem;
            margin-bottom: 1rem;
            display: block;
        }
        h1 {
            margin: 0 0 1rem;
            font-weight: 600;
            background: linear-gradient(to right, #38bdf8, #818cf8);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }
        p {
            line-height: 1.6;
            color: var(--text-dim);
            margin-bottom: 2rem;
        }
        .status-badge {
            display: inline-block;
            padding: 0.5rem 1rem;
            background: rgba(56, 189, 248, 0.1);
            color: var(--primary);
            border-radius: 99px;
            font-size: 0.875rem;
            font-weight: 600;
            margin-bottom: 1.5rem;
            border: 1px solid rgba(56, 189, 248, 0.2);
        }
        .links {
            display: flex;
            flex-direction: column;
            gap: 1rem;
        }
        .link {
            text-decoration: none;
            color: var(--text);
            background: rgba(255, 255, 255, 0.05);
            padding: 0.75rem;
            border-radius: 12px;
            transition: all 0.3s ease;
            font-weight: 400;
            border: 1px solid transparent;
        }
        .link:hover {
            background: rgba(255, 255, 255, 0.1);
            border-color: rgba(255, 255, 255, 0.2);
            transform: scale(1.02);
        }
        .code {
            font-family: monospace;
            background: #000;
            padding: 0.2rem 0.4rem;
            border-radius: 4px;
            color: #fb7185;
        }
    </style>
</head>
<body>
    <div class="card">
        <span class="icon">🤖</span>
        <div class="status-badge">Bot Online</div>
        <h1>Teams Bot</h1>
        <p>${message}</p>
        <div class="links">
            <a href="/" class="link">Go to Dashboard</a>
            <a href="https://github.com/microsoft/botframework-emulator" target="_blank" class="link">Download Bot Emulator</a>
        </div>
    </div>
</body>
</html>
`;

// Listen for incoming requests.
server.get('/', (req, res) => {
    res.send(statusPage('Your Teams Bot is running and ready to receive messages.'));
});

server.get('/api/messages', (req, res) => {
    res.send(statusPage('This endpoint is reserved for <span class="code">POST</span> requests from the Bot Framework.'));
});

// WSL Networking Middleware: Redirect localhost serviceUrl to Windows Host
server.post('/api/messages', async (req, res, next) => {
    if (req.body && req.body.serviceUrl) {
        // From WSL, '172.24.48.1' is your Windows machine where the Emulator is running.
        req.body.serviceUrl = req.body.serviceUrl.replace('localhost', '172.24.48.1').replace('127.0.0.1', '172.24.48.1');
    }
    next();
});

server.post('/api/messages', async (req, res) => {
    await adapter.process(req, res, (context) => bot.run(context));
});

// Jira Webhook Endpoint
server.post('/api/jira/webhook', async (req, res) => {
    console.log('\n[DEBUG] Received Jira Webhook!');
    const jiraData = req.body;
    await bot.handleJiraNotification(adapter, jiraData);
    res.sendStatus(200);
});

// Salesforce Webhook Endpoint
server.post('/api/salesforce/webhook', async (req, res) => {
    const sfData = req.body;
    await bot.handleSalesforceNotification(adapter, sfData);
    res.sendStatus(200);
});
