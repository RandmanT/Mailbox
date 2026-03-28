const express = require('express');
const session = require('express-session');
const bcrypt = require('bcrypt');
const twilio = require('twilio');
const bodyParser = require('body-parser');
const path = require('path');
const sqlite3 = require('sqlite3').verbose();

const app = express();
const PORT = process.env.PORT || 3000;

// Twilio credentials from environment variables
const TWILIO_ACCOUNT_SID = process.env.TWILIO_ACCOUNT_SID;
const TWILIO_AUTH_TOKEN = process.env.TWILIO_AUTH_TOKEN;
const TWILIO_PHONE_NUMBER = process.env.TWILIO_PHONE_NUMBER;

const twilioClient = twilio(TWILIO_ACCOUNT_SID, TWILIO_AUTH_TOKEN);

// Middleware
app.use(bodyParser.urlencoded({ extended: false }));
app.use(bodyParser.json());
app.use(express.static('public'));
app.use(session({
    secret: process.env.SESSION_SECRET || 'mailbox-crm-secret-key-change-in-production',
    resave: false,
    saveUninitialized: false,
    cookie: { secure: process.env.NODE_ENV === 'production' }
}));

// Database setup
const db = new sqlite3.Database('./crm.db', (err) => {
    if (err) {
        console.error('Error opening database:', err);
    } else {
        console.log('Database connected');
        initializeDatabase();
    }
});

function initializeDatabase() {
    // Users table
    db.run(`CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password TEXT NOT NULL,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    // Customers table
    db.run(`CREATE TABLE IF NOT EXISTS customers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT,
        phone TEXT NOT NULL,
        contact_name TEXT NOT NULL,
        email TEXT,
        address TEXT,
        neighborhood TEXT,
        stage TEXT NOT NULL,
        mailbox_type TEXT,
        notes TEXT,
        amount_billed REAL,
        payment_status TEXT,
        payment_method TEXT,
        tip_amount REAL,
        date_paid TEXT,
        request_details TEXT,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
        updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    // Messages table
    db.run(`CREATE TABLE IF NOT EXISTS messages (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        customer_phone TEXT NOT NULL,
        direction TEXT NOT NULL,
        message_body TEXT,
        twilio_sid TEXT,
        status TEXT,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    // Expenses table
    db.run(`CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        date TEXT NOT NULL,
        where_bought TEXT NOT NULL,
        items TEXT NOT NULL,
        cost REAL NOT NULL,
        tax REAL NOT NULL,
        total REAL NOT NULL,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    // Templates table
    db.run(`CREATE TABLE IF NOT EXISTS templates (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        message_text TEXT NOT NULL,
        created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )`);

    // Create default admin user if no users exist
    db.get("SELECT COUNT(*) as count FROM users", [], (err, row) => {
        if (!err && row.count === 0) {
            const defaultPassword = 'admin123'; // Change this!
            bcrypt.hash(defaultPassword, 10, (err, hash) => {
                if (!err) {
                    db.run("INSERT INTO users (username, password) VALUES (?, ?)", 
                        ['admin', hash],
                        (err) => {
                            if (!err) {
                                console.log('Default admin user created (username: admin, password: admin123)');
                                console.log('CHANGE THIS PASSWORD IMMEDIATELY!');
                            }
                        }
                    );
                }
            });
        }
    });

    // Create default templates
    db.get("SELECT COUNT(*) as count FROM templates", [], (err, row) => {
        if (!err && row.count === 0) {
            const defaultTemplates = [
                { name: 'Initial Response', text: 'Hi! Thanks for contacting MyMailboxNeedsHelp.com. We received your request and will get back to you shortly with a quote. Can you send us a photo of your mailbox?' },
                { name: 'Quote Sent', text: 'Based on your mailbox, we can refurbish it for $[AMOUNT]. This includes [DETAILS]. Would you like to schedule an appointment?' },
                { name: 'On My Way', text: 'Hi! We\'re on our way to your location now. Should arrive in about [TIME] minutes.' },
                { name: 'Job Complete', text: 'Your mailbox refurbishing is complete! Thank you for choosing MyMailboxNeedsHelp.com. We\'d love if you could leave us a review!' }
            ];

            defaultTemplates.forEach(template => {
                db.run("INSERT INTO templates (name, message_text) VALUES (?, ?)", 
                    [template.name, template.text]
                );
            });
        }
    });
}

// Authentication middleware
function requireAuth(req, res, next) {
    if (req.session.userId) {
        next();
    } else {
        res.status(401).json({ error: 'Unauthorized' });
    }
}

// Routes

// Login
app.post('/api/login', (req, res) => {
    const { username, password } = req.body;
    
    db.get("SELECT * FROM users WHERE username = ?", [username], (err, user) => {
        if (err) {
            return res.status(500).json({ error: 'Database error' });
        }
        
        if (!user) {
            return res.status(401).json({ error: 'Invalid credentials' });
        }
        
        bcrypt.compare(password, user.password, (err, result) => {
            if (result) {
                req.session.userId = user.id;
                req.session.username = user.username;
                res.json({ success: true, username: user.username });
            } else {
                res.status(401).json({ error: 'Invalid credentials' });
            }
        });
    });
});

// Logout
app.post('/api/logout', (req, res) => {
    req.session.destroy();
    res.json({ success: true });
});

// Check auth status
app.get('/api/auth/check', (req, res) => {
    if (req.session.userId) {
        res.json({ authenticated: true, username: req.session.username });
    } else {
        res.json({ authenticated: false });
    }
});

// Customer routes
app.get('/api/customers', requireAuth, (req, res) => {
    db.all("SELECT * FROM customers ORDER BY created_at DESC", [], (err, rows) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json(rows);
        }
    });
});

app.post('/api/customers', requireAuth, (req, res) => {
    const { date, phone, contact_name, email, address, neighborhood, stage, mailbox_type, 
            notes, amount_billed, payment_status, payment_method, tip_amount, date_paid, request_details } = req.body;
    
    db.run(`INSERT INTO customers (date, phone, contact_name, email, address, neighborhood, stage, 
            mailbox_type, notes, amount_billed, payment_status, payment_method, tip_amount, date_paid, request_details)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
        [date, phone, contact_name, email, address, neighborhood, stage, mailbox_type, 
         notes, amount_billed, payment_status, payment_method, tip_amount, date_paid, request_details],
        function(err) {
            if (err) {
                res.status(500).json({ error: 'Database error' });
            } else {
                res.json({ id: this.lastID, success: true });
            }
        }
    );
});

app.put('/api/customers/:id', requireAuth, (req, res) => {
    const { id } = req.params;
    const { date, phone, contact_name, email, address, neighborhood, stage, mailbox_type, 
            notes, amount_billed, payment_status, payment_method, tip_amount, date_paid, request_details } = req.body;
    
    db.run(`UPDATE customers SET date=?, phone=?, contact_name=?, email=?, address=?, neighborhood=?, 
            stage=?, mailbox_type=?, notes=?, amount_billed=?, payment_status=?, payment_method=?, 
            tip_amount=?, date_paid=?, request_details=?, updated_at=CURRENT_TIMESTAMP
            WHERE id=?`,
        [date, phone, contact_name, email, address, neighborhood, stage, mailbox_type, 
         notes, amount_billed, payment_status, payment_method, tip_amount, date_paid, request_details, id],
        (err) => {
            if (err) {
                res.status(500).json({ error: 'Database error' });
            } else {
                res.json({ success: true });
            }
        }
    );
});

app.delete('/api/customers/:id', requireAuth, (req, res) => {
    const { id } = req.params;
    
    db.run("DELETE FROM customers WHERE id=?", [id], (err) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json({ success: true });
        }
    });
});

// Expense routes
app.get('/api/expenses', requireAuth, (req, res) => {
    db.all("SELECT * FROM expenses ORDER BY date DESC", [], (err, rows) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json(rows);
        }
    });
});

app.post('/api/expenses', requireAuth, (req, res) => {
    const { date, where_bought, items, cost, tax, total } = req.body;
    
    db.run(`INSERT INTO expenses (date, where_bought, items, cost, tax, total)
            VALUES (?, ?, ?, ?, ?, ?)`,
        [date, where_bought, items, cost, tax, total],
        function(err) {
            if (err) {
                res.status(500).json({ error: 'Database error' });
            } else {
                res.json({ id: this.lastID, success: true });
            }
        }
    );
});

app.delete('/api/expenses/:id', requireAuth, (req, res) => {
    const { id } = req.params;
    
    db.run("DELETE FROM expenses WHERE id=?", [id], (err) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json({ success: true });
        }
    });
});

// Template routes
app.get('/api/templates', requireAuth, (req, res) => {
    db.all("SELECT * FROM templates ORDER BY name", [], (err, rows) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json(rows);
        }
    });
});

app.post('/api/templates', requireAuth, (req, res) => {
    const { name, message_text } = req.body;
    
    db.run(`INSERT INTO templates (name, message_text) VALUES (?, ?)`,
        [name, message_text],
        function(err) {
            if (err) {
                res.status(500).json({ error: 'Database error' });
            } else {
                res.json({ id: this.lastID, success: true });
            }
        }
    );
});

app.put('/api/templates/:id', requireAuth, (req, res) => {
    const { id } = req.params;
    const { name, message_text } = req.body;
    
    db.run(`UPDATE templates SET name=?, message_text=? WHERE id=?`,
        [name, message_text, id],
        (err) => {
            if (err) {
                res.status(500).json({ error: 'Database error' });
            } else {
                res.json({ success: true });
            }
        }
    );
});

app.delete('/api/templates/:id', requireAuth, (req, res) => {
    const { id } = req.params;
    
    db.run("DELETE FROM templates WHERE id=?", [id], (err) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json({ success: true });
        }
    });
});

// Message routes
app.get('/api/messages/:phone', requireAuth, (req, res) => {
    const { phone } = req.params;
    
    db.all("SELECT * FROM messages WHERE customer_phone=? ORDER BY created_at ASC", 
        [phone], (err, rows) => {
        if (err) {
            res.status(500).json({ error: 'Database error' });
        } else {
            res.json(rows);
        }
    });
});

// Send SMS
app.post('/api/sms/send', requireAuth, async (req, res) => {
    const { to, message } = req.body;
    
    try {
        const twilioMessage = await twilioClient.messages.create({
            body: message,
            from: TWILIO_PHONE_NUMBER,
            to: to
        });
        
        // Store in database
        db.run(`INSERT INTO messages (customer_phone, direction, message_body, twilio_sid, status)
                VALUES (?, ?, ?, ?, ?)`,
            [to, 'outbound', message, twilioMessage.sid, twilioMessage.status],
            function(err) {
                if (err) {
                    console.error('Error storing message:', err);
                }
            }
        );
        
        res.json({ success: true, sid: twilioMessage.sid });
    } catch (error) {
        console.error('Twilio error:', error);
        res.status(500).json({ error: 'Failed to send message' });
    }
});

// Twilio webhook - incoming messages
app.post('/api/webhooks/twilio/incoming', (req, res) => {
    const { From, Body, MessageSid } = req.body;
    
    // Store incoming message
    db.run(`INSERT INTO messages (customer_phone, direction, message_body, twilio_sid, status)
            VALUES (?, ?, ?, ?, ?)`,
        [From, 'inbound', Body, MessageSid, 'received'],
        (err) => {
            if (err) {
                console.error('Error storing incoming message:', err);
            }
        }
    );
    
    // Respond to Twilio with empty TwiML (no auto-response)
    res.type('text/xml');
    res.send('<?xml version="1.0" encoding="UTF-8"?><Response></Response>');
});

// Serve the frontend
app.get('/', (req, res) => {
    res.sendFile(path.join(__dirname, 'public', 'index.html'));
});

app.listen(PORT, () => {
    console.log(`Server running on port ${PORT}`);
});
