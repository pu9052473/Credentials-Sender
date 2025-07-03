const express = require("express");
const multer = require("multer");
const nodemailer = require("nodemailer");
const xlsx = require("xlsx");
const backoff = require("exponential-backoff");
const path = require("path");

const app = express();
const upload = multer({
  storage: multer.memoryStorage(),
  fileFilter: (req, file, cb) => {
    if (file.fieldname === "participantsList") {
      if (
        ![
          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          "application/vnd.ms-excel",
        ].includes(file.mimetype)
      ) {
        cb(new Error("Please upload a valid Excel file"));
      } else {
        cb(null, true);
      }
    } else {
      cb(null, true);
    }
  },
  limits: {
    fileSize: 5 * 1024 * 1024, // 5MB limit
  },
});

app.use(express.json({ limit: "10mb" }));
app.use(express.static("public"));

// Store active SSE clients
const clients = new Set();

// Email configuration variables
let emailTransporter = null;
let lastConnectionTime = null;
const CONNECTION_TIMEOUT = 1000 * 60 * 30; // 30 minutes

// Track progress
let progress = {
  current: 0,
  total: 0,
  percentage: 0,
  participants: [],
  failures: [],
};

// Function to send progress updates to all connected clients
function sendProgressToClients() {
  const data = `data: ${JSON.stringify(progress)}\n\n`;
  clients.forEach((client) => {
    try {
      client.write(data);
    } catch (error) {
      console.error("Error sending progress to client:", error);
      clients.delete(client);
    }
  });
}

// SSE endpoint for progress updates
app.get("/progress", (req, res) => {
  res.writeHead(200, {
    "Content-Type": "text/event-stream",
    "Cache-Control": "no-cache",
    Connection: "keep-alive",
    "Access-Control-Allow-Origin": "*",
    "Access-Control-Allow-Headers": "Cache-Control",
  });

  // Add client to set
  clients.add(res);

  // Send initial progress
  res.write(`data: ${JSON.stringify(progress)}\n\n`);

  // Remove client on connection close
  req.on("close", () => {
    clients.delete(res);
  });

  req.on("error", () => {
    clients.delete(res);
  });
});

// Email transport management
async function getEmailTransporter(email, password) {
  try {
    if (
      emailTransporter &&
      lastConnectionTime &&
      Date.now() - lastConnectionTime < CONNECTION_TIMEOUT
    ) {
      return { success: true, transporter: emailTransporter };
    }

    emailTransporter = nodemailer.createTransport({
      host: "smtp.gmail.com",
      port: 465,
      secure: true,
      auth: { user: email, pass: password.replace(/\s/g, "") },
      tls: { rejectUnauthorized: true },
      pool: true,
      maxConnections: 1,
      maxMessages: 100,
      rateDelta: 1000,
      rateLimit: 30,
    });

    await emailTransporter.verify();
    lastConnectionTime = Date.now();
    return { success: true, transporter: emailTransporter };
  } catch (error) {
    emailTransporter = null;
    lastConnectionTime = null;
    console.error("Transporter setup error:", error);
    return {
      success: false,
      error: `Email configuration error: ${error.message}`,
    };
  }
}

async function sendEmailWithRetry(mailOptions, retries = 3) {
  const backoffOptions = {
    numOfAttempts: retries,
    startingDelay: 1000,
    timeMultiple: 2,
    maxDelay: 10000,
  };

  let attemptCount = 0;

  return backoff.backOff(async () => {
    try {
      attemptCount++;
      const result = await emailTransporter.sendMail(mailOptions);
      console.log(
        `Credentials sent to ${mailOptions.to} (attempt ${attemptCount}/${retries})`
      );
      return result;
    } catch (error) {
      if (error.code === "EAUTH" || error.code === "ESOCKET") {
        emailTransporter = null;
        lastConnectionTime = null;
      }
      console.error(
        `Failed attempt ${attemptCount}/${retries} for ${mailOptions.to}:`,
        error.message
      );
      throw error;
    }
  }, backoffOptions);
}

// EMAIL_USER=udaypanchal162@gmail.com
// EMAIL_PASS=ymmt njqk ykuw ljli

function processExcelSheet(buffer) {
  try {
    const workbook = xlsx.read(buffer, { type: "buffer" });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const data = xlsx.utils.sheet_to_json(firstSheet);

    // Validate required columns
    const requiredColumns = ["name", "email", "userEmail", "userPassword"];
    if (data.length === 0) {
      throw new Error("Excel file is empty");
    }

    const firstRow = data[0];
    const missingColumns = requiredColumns.filter((col) => !(col in firstRow));

    if (missingColumns.length > 0) {
      throw new Error(`Missing required columns: ${missingColumns.join(", ")}`);
    }

    // Clean and validate data
    const cleanedData = data.map((row, index) => {
      const cleanRow = {};
      requiredColumns.forEach((col) => {
        cleanRow[col] = row[col] ? String(row[col]).trim() : "";
      });

      // Validate email format
      const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
      if (!emailRegex.test(cleanRow.email)) {
        throw new Error(
          `Invalid email format in row ${index + 2}: ${cleanRow.email}`
        );
      }

      // Validate required fields
      requiredColumns.forEach((col) => {
        if (!cleanRow[col]) {
          throw new Error(`Missing ${col} in row ${index + 2}`);
        }
      });

      return cleanRow;
    });

    return cleanedData;
  } catch (error) {
    console.error("Error processing Excel file:", error);
    throw error;
  }
}
function generateCodeWarsEmailHTML(participant) {
  return `
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>CodeWars Competition - Login Credentials</title>
        <style>
            /* Reset and Base Styles */
            * {
                margin: 0;
                padding: 0;
                box-sizing: border-box;
            }
            
            body { 
                font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
                line-height: 1.6; 
                color: #2c3e50; 
                margin: 0;
                padding: 0;
                background-color: #f8f9fa;
                -webkit-text-size-adjust: 100%;
                -ms-text-size-adjust: 100%;
            }
            
            /* Container with responsive width */
            .container { 
                max-width: 650px; 
                width: 100%;
                margin: 0 auto; 
                background-color: white;
                border-radius: 15px;
                box-shadow: 0 10px 30px rgba(0, 0, 0, 0.1);
                overflow: hidden;
            }
            
            /* Header Section */
            .header { 
                background: linear-gradient(135deg, #2c3e50 0%, #34495e 50%, #4a6741 100%); 
                color: white; 
                padding: 30px 20px; 
                text-align: center; 
                position: relative;
                overflow: hidden;
            }
            
            .header::before {
                content: '';
                position: absolute;
                top: -50%;
                left: -50%;
                width: 200%;
                height: 200%;
                background: url('data:image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100"><defs><pattern id="grid" width="10" height="10" patternUnits="userSpaceOnUse"><path d="M 10 0 L 0 0 0 10" fill="none" stroke="rgba(255,255,255,0.1)" stroke-width="1"/></pattern></defs><rect width="100" height="100" fill="url(%23grid)"/></svg>');
                opacity: 0.3;
                z-index: 1;
            }
            
            .header-content {
                position: relative;
                z-index: 2;
            }
            
            .logo {
                font-size: 28px;
                font-weight: bold;
                margin-bottom: 10px;
                text-shadow: 2px 2px 4px rgba(0, 0, 0, 0.3);
            }
            
            .competition-title {
                font-size: 20px;
                font-weight: 600;
                margin-bottom: 5px;
                color: #5dade2;
            }
            
            .tagline {
                font-size: 14px;
                opacity: 0.9;
                margin-bottom: 15px;
            }
            
            /* Content Section */
            .content { 
                padding: 30px 20px;
                background-color: #ffffff;
            }
            
            .greeting {
                font-size: 16px;
                color: #2c3e50;
                margin-bottom: 20px;
                text-align: center;
            }
            
            /* Excitement Section */
            .excitement-section {
                background: linear-gradient(135deg, #e8f4f8 0%, #f0f8ff 100%);
                border-left: 5px solid #4a6741;
                padding: 20px;
                border-radius: 10px;
                margin: 20px 0;
            }
            
            .excitement-section h2 {
                color: #2c3e50;
                margin-top: 0;
                font-size: 18px;
                margin-bottom: 15px;
            }
            
            .excitement-section p {
                margin-bottom: 0;
                font-size: 14px;
                line-height: 1.6;
            }
            
            /* Credentials Section */
            .credentials-section {
                background: linear-gradient(135deg, #f8f9fa 0%, #e9ecef 100%);
                border: 2px solid #4a6741;
                border-radius: 12px;
                padding: 25px;
                margin: 25px 0;
                box-shadow: 0 5px 15px rgba(0, 0, 0, 0.1);
            }
            
            .credentials-title {
                color: #2c3e50;
                font-size: 18px;
                font-weight: bold;
                margin-bottom: 20px;
                text-align: center;
                border-bottom: 2px solid #4a6741;
                padding-bottom: 10px;
            }
            
            .credential-item { 
                margin: 15px 0; 
                background: white;
                padding: 15px;
                border-radius: 8px;
                border-left: 4px solid #5dade2;
            }
            
            .credential-label { 
                font-weight: bold; 
                color: #2c3e50; 
                font-size: 14px;
                margin-bottom: 8px;
            }
            
            .credential-value { 
                background: #2c3e50; 
                color: white;
                padding: 12px 16px; 
                border-radius: 6px; 
                font-family: 'Courier New', monospace; 
                font-size: 14px;
                font-weight: bold;
                letter-spacing: 0.5px;
                border: 2px solid #4a6741;
                word-break: break-all;
                overflow-wrap: break-word;
            }
            
            /* Competition Details */
            .competition-details {
                background: linear-gradient(135deg, #fff3e0 0%, #ffe0b2 100%);
                border: 2px solid #ff9800;
                border-radius: 12px;
                padding: 20px;
                margin: 20px 0;
            }
            
            .details-title {
                color: #e65100;
                font-size: 16px;
                font-weight: bold;
                margin-bottom: 15px;
                text-align: center;
            }
            
            .detail-item {
                display: flex;
                align-items: flex-start;
                margin: 10px 0;
                padding: 8px 0;
                border-bottom: 1px solid #ffcc02;
            }
            
            .detail-item:last-child {
                border-bottom: none;
            }
            
            .detail-icon {
                font-size: 18px;
                margin-right: 12px;
                width: 25px;
                text-align: center;
                flex-shrink: 0;
            }
            
            .detail-text {
                font-weight: 500;
                color: #bf360c;
                font-size: 14px;
                line-height: 1.4;
            }
            
            /* Important Rules */
            .important-rules {
                background: linear-gradient(135deg, #ffebee 0%, #fce4ec 100%);
                border: 2px solid #e91e63;
                border-radius: 12px;
                padding: 20px;
                margin: 20px 0;
            }
            
            .rules-title {
                color: #c2185b;
                font-size: 16px;
                font-weight: bold;
                margin-bottom: 15px;
                text-align: center;
            }
            
            .rule-item {
                margin: 10px 0;
                padding: 8px 0;
                color: #880e4f;
                font-weight: 500;
                font-size: 14px;
                line-height: 1.4;
            }
            
            .rule-item::before {
                content: '⚠️';
                margin-right: 10px;
            }
            
            /* Prizes Section */
            .prizes-section {
                background: linear-gradient(135deg, #fff9c4 0%, #f9fbe7 100%);
                border: 2px solid #689f38;
                border-radius: 12px;
                padding: 20px;
                margin: 20px 0;
                text-align: center;
            }
            
            .prizes-title {
                color: #388e3c;
                font-size: 16px;
                font-weight: bold;
                margin-bottom: 15px;
            }
            
            .prize-item {
                background: white;
                padding: 12px;
                margin: 8px 0;
                border-radius: 8px;
                border-left: 4px solid #4caf50;
                color: #2e7d32;
                font-weight: 500;
                font-size: 14px;
                text-align: left;
            }
            
            /* Attachment Note */
            .attachment-note {
                background: #e8f5e8;
                border: 1px solid #4caf50;
                border-radius: 8px;
                padding: 15px;
                margin: 20px 0;
                text-align: center;
                color: #2e7d32;
                font-weight: 500;
                font-size: 14px;
                line-height: 1.5;
            }
            
            .attachment-link {
                color: #2e7d32;
                text-decoration: none;
                font-weight: bold;
                border-bottom: 2px solid #4caf50;
                transition: all 0.3s ease;
            }
            
            .attachment-link:hover {
                color: #1b5e20;
                border-bottom-color: #2e7d32;
            }
            
            /* CTA Button */
            .cta-button {
                display: inline-block;
                background: linear-gradient(135deg, #4a6741 0%, #5dade2 100%);
                color: white;
                padding: 15px 25px;
                text-decoration: none;
                border-radius: 8px;
                font-weight: bold;
                font-size: 16px;
                margin: 20px 0;
                box-shadow: 0 4px 15px rgba(0, 0, 0, 0.2);
                transition: all 0.3s ease;
            }
            
            .divider {
                height: 3px;
                background: linear-gradient(135deg, #4a6741 0%, #5dade2 100%);
                margin: 25px 0;
                border-radius: 2px;
            }
            
            /* Footer */
            .footer { 
                background: linear-gradient(135deg, #2c3e50 0%, #34495e 100%);
                color: white;
                text-align: center; 
                padding: 25px 20px;
                font-size: 14px; 
            }
            
            .footer-title {
                font-size: 16px;
                font-weight: bold;
                margin-bottom: 10px;
                color: #5dade2;
            }
            
            .footer p {
                margin: 8px 0;
            }
            
            /* Mobile Responsiveness */
            @media only screen and (max-width: 600px) {
                .container {
                    margin: 0;
                    border-radius: 0;
                    box-shadow: none;
                }
                
                .header {
                    padding: 25px 15px;
                }
                
                .logo {
                    font-size: 24px;
                    gap: 8px;
                }
                
                .logo-image {
                    width: 40px;
                    height: 40px;
                }
                
                .competition-title {
                    font-size: 18px;
                }
                
                .tagline {
                    font-size: 13px;
                }
                
                .content {
                    padding: 20px 15px;
                }
                
                .credentials-section,
                .competition-details,
                .important-rules,
                .prizes-section {
                    padding: 20px 15px;
                    margin: 15px 0;
                }
                
                .credentials-title,
                .details-title,
                .rules-title,
                .prizes-title {
                    font-size: 16px;
                }
                
                .excitement-section {
                    padding: 15px;
                }
                
                .excitement-section h2 {
                    font-size: 16px;
                }
                
                .credential-value {
                    font-size: 13px;
                    padding: 10px 12px;
                }
                
                .detail-item {
                    align-items: flex-start;
                }
                
                .detail-text {
                    font-size: 13px;
                }
                
                .rule-item {
                    font-size: 13px;
                }
                
                .prize-item {
                    font-size: 13px;
                }
                
                .attachment-note {
                    font-size: 13px;
                    padding: 12px;
                }
                
                .cta-button {
                    padding: 12px 20px;
                    font-size: 14px;
                }
                
                .footer {
                    padding: 20px 15px;
                    font-size: 13px;
                }
            }
            
            /* Extra small screens */
            @media only screen and (max-width: 480px) {
                .logo {
                    font-size: 20px;
                    flex-direction: column;
                    gap: 5px;
                }
                
                .logo-image {
                    width: 35px;
                    height: 35px;
                }
                
                .competition-title {
                    font-size: 16px;
                }
                
                .credentials-section,
                .competition-details,
                .important-rules,
                .prizes-section {
                    padding: 15px 10px;
                }
                
                .detail-item {
                    flex-direction: column;
                    align-items: flex-start;
                }
                
                .detail-icon {
                    margin-bottom: 5px;
                }
            }
            
            /* Email client specific fixes */
            @media only screen and (max-width: 480px) {
                .container {
                    width: 100% !important;
                    min-width: 100% !important;
                }
                
                .content,
                .header,
                .footer {
                    width: 100% !important;
                    min-width: 100% !important;
                }
            }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <div class="header-content">
                    <div class="logo">⚔️ CODEWARS ⚔️</div>
                    <div class="competition-title">Competitive Programming Battle</div>
                    <div class="tagline">Where Code Meets Combat</div>
                </div>
            </div>
            
            <div class="content">
                <div class="greeting">
                    Dear <strong style="color: #4a6741;">${participant.name}</strong>,
                </div>
                
                <div class="excitement-section">
                    <h2>🎉 Get Ready for the Ultimate Coding Battle!</h2>
                    <p>
                        You've been selected to participate in <strong>CodeWars</strong> - the most thrilling competitive programming competition! 
                        Prepare yourself for an intense coding battle where only the sharpest minds will emerge victorious.
                    </p>
                </div>

                <div class="credentials-section">
                    <div class="credentials-title">🔐 Your Competition Credentials</div>
                    <div class="credential-item">
                        <div class="credential-label">Login Email:</div>
                        <div class="credential-value">${participant.userEmail}</div>
                    </div>
                    <div class="credential-item">
                        <div class="credential-label">Password:</div>
                        <div class="credential-value">${participant.userPassword}</div>
                    </div>
                </div>

                <div class="competition-details">
                    <div class="details-title">📅 Competition Details</div>
                    <div class="detail-item">
                        <div class="detail-icon">📍</div>
                        <div class="detail-text">Venue: Computer Labs, SPCE</div>
                    </div>
                    <div class="detail-item">
                        <div class="detail-icon">📅</div>
                        <div class="detail-text">Date: 05/07/2025</div>
                    </div>
                    <div class="detail-item">
                        <div class="detail-icon">⏰</div>
                        <div class="detail-text">Time: 9:00 AM – 11:00 AM (2 Hours of Pure Coding)</div>
                    </div>
                    <div class="detail-item">
                        <div class="detail-icon">🚪</div>
                        <div class="detail-text">Reporting Time: 8:30 AM SHARP</div>
                    </div>
                </div>

                <div class="important-rules">
                    <div class="rules-title">⚠️ Critical Battle Rules</div>
                    <div class="rule-item">Bring your college ID card for verification</div>
                    <div class="rule-item">Entry after 9:00 AM will NOT be permitted</div>
                    <div class="rule-item">Full-screen mode mandatory - Tab switching = Disqualification</div>
                    <div class="rule-item">No external help or devices allowed</div>
                    <div class="rule-item">Original solutions only - Plagiarism leads to permanent ban</div>
                </div>

                <div class="prizes-section">
                    <div class="prizes-title">🏆 Victory Rewards</div>
                    <div class="prize-item">🥇 Top 3 Winners: Premium Goodies + Winner Certificates</div>
                    <div class="prize-item">🎖️ All Participants: E-Certificates of Participation</div>
                </div>

                <div class="attachment-note">
                    <strong>📎 Complete Code of Conduct:</strong> 
                    <a href="https://drive.google.com/file/d/1OmDmz2gm54MUrnyAzgATyfPtwiNsW_lI/view?usp=sharing" 
                      class="attachment-link" 
                      target="_blank" 
                      rel="noopener noreferrer">
                        View PDF
                    </a>
                    <br>Please read thoroughly before the competition!
                </div>

                <div class="divider"></div>

                <p style="font-size: 16px; text-align: center; color: #2c3e50;">
                    <strong>The battlefield is set, the weapons are ready. Are you prepared to claim victory?</strong>
                </p>

                <div style="text-align: center;">
                    <div class="cta-button">May the Best Code Win! 🚀</div>
                </div>
            </div>
            
            <div class="footer">
                <div class="footer-title">CodeWars Team</div>
                <p>Good luck, warrior! See you on the battlefield! ⚔️</p>
                <p style="font-size: 12px; opacity: 0.8;">
                    This is an automated email. Please do not reply to this message.
                </p>
            </div>
        </div>
    </body>
    </html>
  `;
}

app.post("/validate-email-config", async (req, res) => {
  const { email, password } = req.body;

  if (!email || !password) {
    return res.status(400).json({
      success: false,
      error: "Email and password are required",
    });
  }

  if (!email.endsWith("@gmail.com")) {
    return res.status(400).json({
      success: false,
      error: "Only Gmail accounts are supported",
    });
  }

  try {
    const result = await getEmailTransporter(email, password);
    res.json({ success: result.success, error: result.error });
  } catch (error) {
    console.error("Email validation error:", error);
    res.status(500).json({
      success: false,
      error: `Server error validating email: ${error.message}`,
    });
  }
});

app.post(
  "/send-credentials",
  upload.fields([{ name: "participantsList", maxCount: 1 }]),
  async (req, res) => {
    try {
      // Validate uploaded files
      if (!req.files || !req.files.participantsList) {
        return res.status(400).json({
          success: false,
          error:
            "Both code of conduct PDF and participants list Excel file are required",
        });
      }

      let participants;
      try {
        participants = processExcelSheet(req.files.participantsList[0].buffer);
      } catch (error) {
        return res.status(400).json({
          success: false,
          error: `Excel file error: ${error.message}`,
        });
      }

      const emailConfig = JSON.parse(req.body.emailConfig);

      // Initialize progress with all participants
      progress = {
        current: 0,
        total: participants.length,
        percentage: 0,
        participants: participants.map((p) => ({
          name: p.name,
          email: p.email,
          status: "pending",
        })),
        failures: [],
      };

      // Send initial progress to all clients
      sendProgressToClients();

      // Send immediate response
      res.json({
        success: true,
        message: "CodeWars credentials sending process started",
      });

      // Get email transporter
      const transporterResult = await getEmailTransporter(
        emailConfig.email,
        emailConfig.password
      );
      if (!transporterResult.success) {
        throw new Error(transporterResult.error);
      }

      // Process each participant
      for (let i = 0; i < participants.length; i++) {
        const participant = participants[i];

        try {
          // Update participant status to processing
          progress.participants[i].status = "processing";
          sendProgressToClients();

          // Generate email content
          const emailHTML = generateCodeWarsEmailHTML(participant);

          // Prepare email options
          const mailOptions = {
            from: {
              name: "CodeWars Team",
              address: emailConfig.email,
            },
            to: participant.email,
            subject: "⚔️ CodeWars - Your CodeWars Login Credentials!",
            html: emailHTML,
          };

          // Send email with retry logic
          await sendEmailWithRetry(mailOptions);

          // Update progress
          progress.current++;
          progress.percentage = Math.round(
            (progress.current / progress.total) * 100
          );
          progress.participants[i].status = "sent";

          console.log(
            `✅ CodeWars credentials sent to ${participant.name} (${participant.email})`
          );
        } catch (error) {
          console.error(
            `❌ Error sending CodeWars credentials to ${participant.name}:`,
            error
          );

          progress.failures.push({
            name: participant.name,
            email: participant.email,
            error: error.message,
          });

          progress.participants[i].status = "failed";
        }

        // Send progress update after each participant
        sendProgressToClients();

        // Small delay to prevent overwhelming the email service
        await new Promise((resolve) => setTimeout(resolve, 1000));
      }

      console.log(
        `🎉 CodeWars process completed: ${progress.current} sent, ${progress.failures.length} failed`
      );
    } catch (error) {
      console.error("❌ Error processing CodeWars credentials:", error);

      // Update all pending participants to failed status
      if (progress.participants) {
        progress.participants.forEach((participant) => {
          if (participant.status === "pending") {
            participant.status = "failed";
          }
        });
        sendProgressToClients();
      }
    }
  }
);

// Serve the HTML file
app.get("/", (req, res) => {
  res.sendFile(path.join(__dirname, "index.html"));
});

// Health check endpoint
app.get("/health", (req, res) => {
  res.json({
    status: "OK",
    service: "CodeWars Competition Server",
    timestamp: new Date().toISOString(),
  });
});

// Error handling middleware
app.use((err, req, res, next) => {
  console.error("Server error:", err.stack);

  if (err instanceof multer.MulterError) {
    if (err.code === "LIMIT_FILE_SIZE") {
      return res.status(400).json({
        success: false,
        error: "File too large. Maximum size allowed is 5MB.",
      });
    }
  }

  res.status(500).json({
    success: false,
    error: "Internal server error",
  });
});

// Handle 404 errors
app.use((req, res) => {
  res.status(404).json({
    success: false,
    error: "Endpoint not found",
  });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`Server is running on http://localhost:${PORT}`);
});
