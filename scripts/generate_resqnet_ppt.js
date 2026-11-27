const pptxgen = require('pptxgenjs');
const path = require('path');

async function buildResQNetPresentation() {
  const pres = new pptxgen();
  pres.layout = 'LAYOUT_16x9';
  pres.author = 'Shreyas';
  pres.company = 'ResQNet Disaster Response Systems';
  pres.title = 'ResQNet - AI-Powered Disaster Response Platform';

  // Palette: Emergency & High-Tech Command Theme
  const BG_COLOR = '0B1120';      // Midnight Slate
  const CARD_BG = '1E293B';       // Slate Blue/Gray
  const ACCENT_RED = 'EF4444';    // Alert Crimson
  const ACCENT_CYAN = '06B6D4';   // Tech Teal / Cyan
  const ACCENT_AMBER = 'F59E0B';  // Safety Orange / Amber
  const ACCENT_GREEN = '10B981';  // Relief Emerald Green
  const TEXT_WHITE = 'F8FAFC';    // Pure White
  const TEXT_MUTED = '94A3B8';    // Light Slate
  const BORDER_COLOR = '334155';  // Card Border

  const FONT_TITLE = 'Arial';
  const FONT_BODY = 'Calibri';

  // Helper: Header on content slides
  function addHeader(slide, category, title) {
    slide.background = { color: BG_COLOR };
    // Category pill
    slide.addText(category.toUpperCase(), {
      x: 0.8, y: 0.4, w: 10, h: 0.3,
      fontSize: 11, fontFace: FONT_TITLE, bold: true, color: ACCENT_RED,
      charSpacing: 2
    });
    // Main Title
    slide.addText(title, {
      x: 0.8, y: 0.65, w: 11.5, h: 0.6,
      fontSize: 24, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
    });
    // Divider line
    slide.addShape(pres.ShapeType.line, {
      x: 0.8, y: 1.25, w: 11.7, h: 0,
      line: { color: ACCENT_CYAN, width: 1.5 }
    });
  }

  // ==========================================
  // SLIDE 1: TITLE SLIDE
  // ==========================================
  {
    const slide = pres.addSlide();
    slide.background = { color: BG_COLOR };

    slide.addText('CRITICAL INCIDENT INTELLIGENCE & DISASTER RESPONSE', {
      x: 1.0, y: 1.4, w: 11, h: 0.4,
      fontSize: 13, fontFace: FONT_TITLE, bold: true, color: ACCENT_RED,
      charSpacing: 3
    });

    slide.addText('ResQNet', {
      x: 1.0, y: 1.8, w: 11, h: 1.1,
      fontSize: 48, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
    });

    slide.addText('AI-Powered Disaster Response & Emergency Coordination Platform\nUnifying Citizens, NGOs, and Government Command via Real-Time Machine Learning', {
      x: 1.0, y: 2.9, w: 11, h: 1.0,
      fontSize: 18, fontFace: FONT_BODY, color: TEXT_MUTED, lineSpacing: 26
    });

    const badges = [
      { label: '🤖 5 Trained CatBoost Models', sub: 'NASA FIRMS, GDACS & EM-DAT Data', color: ACCENT_RED },
      { label: '⚡ Automated Incident Triage', sub: 'Priority Scoring & Load-Balanced Dispatch', color: ACCENT_AMBER },
      { label: '🛡️ Tri-Role Security Architecture', sub: 'Citizen • NGO • Government Command', color: ACCENT_CYAN }
    ];

    badges.forEach((b, idx) => {
      const xPos = 1.0 + idx * 3.8;
      slide.addShape(pres.ShapeType.roundRect, {
        x: xPos, y: 4.4, w: 3.5, h: 1.3,
        fill: { color: CARD_BG },
        line: { color: b.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(b.label, {
        x: xPos + 0.2, y: 4.6, w: 3.1, h: 0.4,
        fontSize: 13, fontFace: FONT_TITLE, bold: true, color: b.color
      });
      slide.addText(b.sub, {
        x: xPos + 0.2, y: 5.0, w: 3.1, h: 0.5,
        fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE
      });
    });

    slide.addText('Stack: React 18 • Vite • TypeScript • Django 5 • CatBoost ML • Leaflet GIS • SimpleJWT', {
      x: 1.0, y: 6.4, w: 11, h: 0.4,
      fontSize: 11, fontFace: FONT_BODY, color: TEXT_MUTED
    });

    slide.addNotes(
      "Good morning team and leadership. Today I am presenting ResQNet — an intelligent, full-stack disaster response and coordination platform.\n" +
      "During major natural disasters, the difference between life and death is measured in minutes. However, modern emergency response suffers from a critical communication and data disconnect between affected citizens, on-the-ground NGOs, and government command centers.\n" +
      "ResQNet unifies all three stakeholders under a single high-availability architecture backed by 5 production CatBoost machine learning models that evaluate disaster risk and automate emergency resource triage."
    );
  }

  // ==========================================
  // SLIDE 2: THE PROBLEM
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Problem Statement', 'The Communication & Intelligence Breakdown in Disasters');

    const problems = [
      {
        title: '📢 1. Information Fragmentation',
        color: ACCENT_AMBER,
        points: [
          'Citizens report emergencies across fragmented social media channels and unmonitored hotlines.',
          'Critical distress signals get lost in the noise, leading to delayed rescues.',
          'Lack of geo-referenced incident reporting creates confusion regarding ground truth.'
        ]
      },
      {
        title: '⏳ 2. Inefficient NGO Dispatch',
        color: ACCENT_RED,
        points: [
          'Relief organizations lack real-time visibility into which areas are already covered.',
          'Multiple NGOs inadvertently duplicate efforts at one camp while adjacent disaster zones remain unassisted.',
          'Manual phone-based triage fails under high incident volumes during flood or earthquake peaks.'
        ]
      },
      {
        title: '📊 3. Predictive Intelligence Gap',
        color: ACCENT_CYAN,
        points: [
          'Government agencies lack automated tools to predict if an emerging event will become high-impact.',
          'Decision-makers rely on retrospective post-disaster data rather than predictive ML risk scoring.',
          'No unified dashboard linking citizen distress reports with scientific climate models.'
        ]
      }
    ];

    problems.forEach((p, idx) => {
      const xPos = 0.8 + idx * 3.9;
      slide.addShape(pres.ShapeType.roundRect, {
        x: xPos, y: 1.6, w: 3.7, h: 4.8,
        fill: { color: CARD_BG },
        line: { color: p.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(p.title, {
        x: xPos + 0.25, y: 1.8, w: 3.2, h: 0.6,
        fontSize: 16, fontFace: FONT_TITLE, bold: true, color: p.color
      });

      const bullets = p.points.map(pt => ({
        text: pt + '\n\n',
        options: { fontSize: 12, fontFace: FONT_BODY, color: TEXT_WHITE, bullet: true }
      }));
      slide.addText(bullets, {
        x: xPos + 0.25, y: 2.5, w: 3.2, h: 3.6
      });
    });

    slide.addNotes(
      "When a cyclone, flood, or earthquake strikes, emergency infrastructure breaks down in three distinct ways.\n" +
      "First: Information chaos. Citizens turn to Twitter or WhatsApp, creating unverified noise while real victims remain unlocated.\n" +
      "Second: NGO resource misallocation. Without centralized dispatch, three rescue teams arrive at the same school, while a neighboring village receives zero aid.\n" +
      "Third: The lack of predictive risk intelligence. Authorities cannot easily forecast whether a localized flash flood will cascade into a catastrophic inundation.\n" +
      "ResQNet solves these challenges through structured reporting, automated triage algorithms, and trained machine learning models."
    );
  }

  // ==========================================
  // SLIDE 3: THE SOLUTION - RESQNET
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Platform Overview', 'ResQNet: The Tri-Stakeholder Disaster Ecosystem');

    const roles = [
      {
        badge: 'ROLE: CITIZEN',
        title: 'Ground Truth & Fast Incident Reporting',
        desc: 'Enables citizens to report emergencies with GPS coordinates, severity, victim count, and urgent descriptions in seconds. Features interactive community alert maps and real-time safety advisories.',
        color: ACCENT_GREEN
      },
      {
        badge: 'ROLE: RELIEF NGO',
        title: 'Automated Incident Triage & Simulation',
        desc: 'Load-balanced incident assignment queue. NGOs receive prioritized tickets based on ML risk and urgency keywords. Built-in simulation sandbox (/ngo/simulation) for relief planning.',
        color: ACCENT_AMBER
      },
      {
        badge: 'ROLE: GOVERNMENT COMMAND',
        title: 'High-Level Oversight & AI Risk Prediction',
        desc: 'Unified command center dashboard (/command) monitoring multi-hazard geospatial maps, regional relief stats, and on-demand ML risk inference (/ai-prediction) across 5 disaster types.',
        color: ACCENT_CYAN
      }
    ];

    roles.forEach((r, idx) => {
      const yPos = 1.6 + idx * 1.6;
      slide.addShape(pres.ShapeType.roundRect, {
        x: 0.8, y: yPos, w: 11.7, h: 1.45,
        fill: { color: CARD_BG },
        line: { color: r.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(r.badge, {
        x: 1.1, y: yPos + 0.15, w: 3.0, h: 0.35,
        fontSize: 11, fontFace: FONT_TITLE, bold: true, color: r.color
      });
      slide.addText(r.title, {
        x: 4.0, y: yPos + 0.15, w: 8.0, h: 0.35,
        fontSize: 14, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
      });
      slide.addText(r.desc, {
        x: 1.1, y: yPos + 0.55, w: 11.1, h: 0.75,
        fontSize: 12, fontFace: FONT_BODY, color: TEXT_MUTED, lineSpacing: 18
      });
    });

    slide.addNotes(
      "ResQNet introduces a unified tri-stakeholder architecture.\n" +
      "For Citizens, it provides a simple, accessible interface to report incidents and check local safety maps.\n" +
      "For NGOs, it acts as an intelligent dispatch board where incoming crises are scored and routed to the most available team.\n" +
      "For Government command, it provides a high-level situational awareness center with access to our AI risk prediction engine."
    );
  }

  // ==========================================
  // SLIDE 4: SYSTEM ARCHITECTURE
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'System Architecture', 'Decoupled Full-Stack Architecture & API Integration');

    const tiers = [
      {
        tier: 'FRONTEND PRESENTATION LAYER',
        tech: 'React 18 • Vite • TypeScript • Tailwind CSS • shadcn/ui • Leaflet Map',
        color: ACCENT_CYAN,
        items: [
          'Vite Dev Proxy: Seamlessly proxies /api/* requests to Django backend on port 8001',
          'Role-Based Navigation: ProtectedRoute enforcement for Citizen, NGO, and Command portals',
          'Session Memory Security: Access tokens stored strictly in memory; refresh token rotation',
          'Geospatial Mapping: Leaflet-powered crisis map with dynamic clustered incident markers'
        ]
      },
      {
        tier: 'BACKEND SERVICES & REST API',
        tech: 'Django 5.0 • Django REST Framework • SimpleJWT • SQLite/PostgreSQL',
        color: ACCENT_AMBER,
        items: [
          'Authentication Service: Strict role enforcement, registration limits, and rate throttling',
          'Incident Processing Engine: /api/incidents/create/ with automated priority scoring',
          'User Preferences API: Granular alert radius (1-500 km), theme, and notification configs',
          'Robust Test Coverage: 28 automated backend unit & integration tests'
        ]
      },
      {
        tier: 'IN-PROCESS MACHINE LEARNING ENGINE',
        tech: 'CatBoost • scikit-learn • Joblib • Spatial Cross-Validation',
        color: ACCENT_RED,
        items: [
          'Predict Endpoint: POST /api/ml/predict/ returning calibrated risk score & model confidence',
          'Pre-Trained Artifacts: Fast in-process inference via joblib without external cloud API latency',
          'Dual Inference Engine: Strict validation mode with rule-based fallback for unseen hazards',
          'Model Provenance: Automated versioning and metadata logging (meta.json)'
        ]
      }
    ];

    tiers.forEach((t, idx) => {
      const yPos = 1.5 + idx * 1.7;
      slide.addShape(pres.ShapeType.roundRect, {
        x: 0.8, y: yPos, w: 11.7, h: 1.5,
        fill: { color: CARD_BG },
        line: { color: t.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(t.tier, {
        x: 1.1, y: yPos + 0.15, w: 5.5, h: 0.35,
        fontSize: 13, fontFace: FONT_TITLE, bold: true, color: t.color
      });
      slide.addText(t.tech, {
        x: 6.8, y: yPos + 0.15, w: 5.4, h: 0.35,
        fontSize: 11, fontFace: FONT_BODY, color: TEXT_MUTED, align: 'right'
      });

      const bullets = t.items.map(it => ({
        text: it + '   •   ',
        options: { fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE }
      }));
      slide.addText(bullets, {
        x: 1.1, y: yPos + 0.55, w: 11.1, h: 0.8
      });
    });

    slide.addNotes(
      "Architecturally, ResQNet is built for speed and high operational reliability.\n" +
      "The frontend is a modern React/Vite single-page app utilizing shadcn/ui and Leaflet GIS mapping. The Vite dev server proxies all API calls directly to Django on port 8001.\n" +
      "The backend runs Django 5 with DRF and SimpleJWT. Notice that the ML engine runs in-process using pre-loaded CatBoost models via Joblib, meaning predictions execute with zero external API calls or network latency."
    );
  }

  // ==========================================
  // SLIDE 5: USER ROLES & ACCESS MODEL
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Role-Based Access Control', 'Multi-Tenant Permissions & Secure Credential Model');

    const roleCards = [
      {
        role: 'CITIZEN PORTAL',
        access: 'Public Self-Signup',
        color: ACCENT_GREEN,
        features: [
          'Self-registration permitted via /api/auth/register/',
          'Incident creation endpoint with geo-coordinates',
          'Interactive emergency shelter & community map',
          'Configurable alert radius (1 to 500 km)',
          'Personal reliability score tracking (default 100)'
        ]
      },
      {
        role: 'NGO DISPATCH PORTAL',
        access: 'Admin-Issued Account',
        color: ACCENT_AMBER,
        features: [
          'Restricted account created by system admin',
          'Automated incident queue with urgency ranking',
          'Relief resource tracking & shelter status management',
          'Disaster Simulation Sandbox (/ngo/simulation)',
          'Triage notes and status lifecycle updates'
        ]
      },
      {
        role: 'GOVERNMENT COMMAND',
        access: 'Admin-Issued Account',
        color: ACCENT_CYAN,
        features: [
          'High-clearance oversight for emergency agencies',
          'Command Center dashboard (/command)',
          'Multi-hazard geographic risk heatmaps',
          'Live ML Risk Prediction Portal (/ai-prediction)',
          'Cross-jurisdictional emergency coordination'
        ]
      }
    ];

    roleCards.forEach((c, idx) => {
      const xPos = 0.8 + idx * 3.9;
      slide.addShape(pres.ShapeType.roundRect, {
        x: xPos, y: 1.6, w: 3.7, h: 4.8,
        fill: { color: CARD_BG },
        line: { color: c.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(c.role, {
        x: xPos + 0.25, y: 1.8, w: 3.2, h: 0.35,
        fontSize: 15, fontFace: FONT_TITLE, bold: true, color: c.color
      });
      slide.addText('Clearance: ' + c.access, {
        x: xPos + 0.25, y: 2.15, w: 3.2, h: 0.3,
        fontSize: 11, fontFace: FONT_BODY, bold: true, color: TEXT_MUTED
      });

      const bullets = c.features.map(f => ({
        text: f + '\n\n',
        options: { fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE, bullet: true }
      }));
      slide.addText(bullets, {
        x: xPos + 0.25, y: 2.6, w: 3.2, h: 3.6
      });
    });

    slide.addNotes(
      "Security and role integrity are paramount in emergency software.\n" +
      "ResQNet enforces strict role segregation. Self-registration is restricted strictly to citizens.\n" +
      "NGO and Government accounts cannot be created by the public — they are provisioned exclusively by authorized administrators.\n" +
      "Every API view is guarded by role-specific permission classes: IsCitizen, IsNGO, and IsGovernment, preventing privilege escalation."
    );
  }

  // ==========================================
  // SLIDE 6: THE MACHINE LEARNING ENGINE
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Machine Learning Architecture', 'Trained CatBoost Models with Probability Calibration');

    // Left Column: What ML does
    slide.addShape(pres.ShapeType.roundRect, {
      x: 0.8, y: 1.6, w: 5.6, h: 4.8,
      fill: { color: CARD_BG },
      line: { color: ACCENT_RED, width: 2 },
      rectRadius: 0.1
    });
    slide.addText('THE CORE ML OBJECTIVE', {
      x: 1.1, y: 1.8, w: 5.0, h: 0.4,
      fontSize: 14, fontFace: FONT_TITLE, bold: true, color: ACCENT_RED
    });
    slide.addText('Given a disaster type, location, and severity: "How likely is this to become a high-impact catastrophe?"', {
      x: 1.1, y: 2.3, w: 5.0, h: 0.7,
      fontSize: 13, fontFace: FONT_BODY, color: TEXT_WHITE, lineSpacing: 20
    });

    const mlPoints = [
      { text: 'Gradient Boosted Decision Trees: CatBoost classifiers selected for superior handling of geographic coordinates and categorical splits.\n\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } },
      { text: 'Probability Calibration: Raw model logits are calibrated using Isotonic Regression (for large samples) and Sigmoid (for smaller sets).\n\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } },
      { text: 'Output Metrics: Returns calibrated Risk Score (0-100%) and Model Confidence = max(p, 1-p) * 100.\n\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } },
      { text: 'Zero External Latency: Model artifacts (.joblib) are cached in memory during server startup for sub-millisecond inference.\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } }
    ];
    slide.addText(mlPoints, { x: 1.1, y: 3.1, w: 5.0, h: 3.1 });

    // Right Column: Spatial Cross-Validation
    slide.addShape(pres.ShapeType.roundRect, {
      x: 6.9, y: 1.6, w: 5.6, h: 4.8,
      fill: { color: CARD_BG },
      line: { color: ACCENT_CYAN, width: 2 },
      rectRadius: 0.1
    });
    slide.addText('HONEST EVALUATION: SPATIAL-CV', {
      x: 7.2, y: 1.8, w: 5.0, h: 0.4,
      fontSize: 14, fontFace: FONT_TITLE, bold: true, color: ACCENT_CYAN
    });
    slide.addText('Preventing Geographic Data Leakage via 15° Block Splits', {
      x: 7.2, y: 2.3, w: 5.0, h: 0.4,
      fontSize: 12, fontFace: FONT_BODY, color: TEXT_MUTED
    });

    const cvPoints = [
      { text: 'The Spatial Leakage Trap: Standard random train/test splits overestimate accuracy because adjacent geographic coordinates share climate profiles.\n\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } },
      { text: 'Spatial Block Cross-Validation: ResQNet partitions the globe into 15° x 15° spatial blocks, holding out entire geographic regions during testing.\n\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } },
      { text: 'True Out-of-Region Reliability: Validates how accurately the model assesses disaster severity in regions it has never seen during training.\n', options: { fontSize: 11, color: TEXT_WHITE, bullet: true } }
    ];
    slide.addText(cvPoints, { x: 7.2, y: 2.8, w: 5.0, h: 3.4 });

    slide.addNotes(
      "Let's dive into the machine learning engine.\n" +
      "Each model answers one critical question: Given an event's type, severity, and latitude/longitude, what is the probability that it will escalate into a high-impact crisis?\n" +
      "We chose CatBoost because of its exceptional handling of spatial non-linearities. Furthermore, we didn't just use standard random train-test splits — we implemented 15-degree spatial block cross-validation to guarantee that the models generalize to unseen geographic regions."
    );
  }

  // ==========================================
  // SLIDE 7: THE 5 DISASTER MODELS
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Model Portfolio', 'Performance Scorecard Across 5 Natural Hazard Types');

    const modelTable = [
      [
        { text: 'Disaster Hazard', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Training Data Source', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Sample Size / Positives', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Held-Out ROC-AUC', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Spatial-CV ROC-AUC', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Model Configuration', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } }
      ],
      [
        { text: '🔥 Wildfire', options: { bold: true, color: TEXT_WHITE } },
        { text: 'NASA FIRMS (MODIS/VIIRS)', options: { color: TEXT_MUTED } },
        { text: '26,736 / 11,920', options: { color: TEXT_WHITE } },
        { text: '0.913', options: { bold: true, color: ACCENT_GREEN } },
        { text: '0.882', options: { bold: true, color: ACCENT_GREEN } },
        { text: 'CatBoost Depth 6, Isotonic', options: { color: TEXT_WHITE } }
      ],
      [
        { text: '🌊 Flood', options: { bold: true, color: TEXT_WHITE } },
        { text: 'GDACS Global Alert Feed', options: { color: TEXT_MUTED } },
        { text: '2,848 / 410', options: { color: TEXT_WHITE } },
        { text: '0.826', options: { bold: true, color: ACCENT_GREEN } },
        { text: '0.827', options: { bold: true, color: ACCENT_GREEN } },
        { text: 'CatBoost Depth 3, Isotonic', options: { color: TEXT_WHITE } }
      ],
      [
        { text: '🌍 Earthquake', options: { bold: true, color: TEXT_WHITE } },
        { text: 'EM-DAT Disaster Database', options: { color: TEXT_MUTED } },
        { text: '457 / 143', options: { color: TEXT_WHITE } },
        { text: '0.893', options: { bold: true, color: ACCENT_GREEN } },
        { text: '0.785', options: { bold: true, color: ACCENT_AMBER } },
        { text: 'CatBoost Depth 3, Isotonic', options: { color: TEXT_WHITE } }
      ],
      [
        { text: '🌊 Tsunami', options: { bold: true, color: TEXT_WHITE } },
        { text: 'NOAA Tsunami Catalogue', options: { color: TEXT_MUTED } },
        { text: '500 / 129', options: { color: TEXT_WHITE } },
        { text: '0.752', options: { bold: true, color: ACCENT_CYAN } },
        { text: '0.698', options: { bold: true, color: ACCENT_AMBER } },
        { text: 'CatBoost Depth 3, Isotonic', options: { color: TEXT_WHITE } }
      ],
      [
        { text: '☀️ Drought', options: { bold: true, color: TEXT_WHITE } },
        { text: 'GDACS Global Alert Feed', options: { color: TEXT_MUTED } },
        { text: '261 / 43', options: { color: TEXT_WHITE } },
        { text: '0.746', options: { bold: true, color: ACCENT_CYAN } },
        { text: '0.720', options: { bold: true, color: ACCENT_AMBER } },
        { text: 'CatBoost Depth 3, Sigmoid', options: { color: TEXT_WHITE } }
      ]
    ];

    slide.addTable(modelTable, {
      x: 0.8, y: 1.6, w: 11.7, h: 3.5,
      fontSize: 11, fontFace: FONT_BODY,
      border: { pt: 0.5, color: BORDER_COLOR },
      fill: CARD_BG
    });

    slide.addShape(pres.ShapeType.roundRect, {
      x: 0.8, y: 5.3, w: 11.7, h: 1.1,
      fill: { color: CARD_BG },
      line: { color: ACCENT_AMBER, width: 1.5 },
      rectRadius: 0.1
    });
    slide.addText('KEY ML TAKEAWAY', {
      x: 1.1, y: 5.4, w: 3.0, h: 0.3,
      fontSize: 10, fontFace: FONT_TITLE, bold: true, color: ACCENT_AMBER
    });
    slide.addText(
      'Models achieve high discriminant power (Wildfire ROC-AUC 0.913, Flood 0.826). The API enforces strict schema validation and never guesses coordinates. If an untrained disaster type is received, the engine safely triggers deterministic rule-based fallback scoring.', {
      x: 1.1, y: 5.7, w: 11.1, h: 0.6,
      fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE
    });

    slide.addNotes(
      "Here is the empirical scorecard across our five disaster models.\n" +
      "Wildfire trained on NASA FIRMS satellite active-fire data achieved a 0.913 ROC-AUC on held-out data and 0.882 under strict spatial cross-validation.\n" +
      "Flood and Earthquake models demonstrated robust generalization at 0.826 and 0.893 ROC-AUC respectively.\n" +
      "Notice that we openly publish our spatial-CV numbers, giving emergency agencies an honest, calibrated assessment of out-of-region predictive accuracy."
    );
  }

  // ==========================================
  // SLIDE 8: AUTOMATED TRIAGE & DISPATCH
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Emergency Orchestration', 'Automated Triage Algorithm & Load-Balanced NGO Dispatch');

    // Formula Banner
    slide.addShape(pres.ShapeType.roundRect, {
      x: 0.8, y: 1.5, w: 11.7, h: 0.9,
      fill: { color: CARD_BG },
      line: { color: ACCENT_AMBER, width: 1.5 },
      rectRadius: 0.1
    });
    slide.addText('Priority Formula:   Score = (Risk * 0.6) + (Severity * 5) + (Affected * 2) + UrgentBoost (+15)', {
      x: 1.1, y: 1.7, w: 11.1, h: 0.5,
      fontSize: 15, fontFace: 'Courier New', bold: true, color: ACCENT_AMBER
    });

    // 3 Workflow Steps
    const flowSteps = [
      {
        num: 'STEP 1',
        title: 'Citizen Incident Intake',
        color: ACCENT_GREEN,
        desc: 'Citizen reports event via POST /api/incidents/create/ with GPS coordinates, severity (1-5), victim estimates, and descriptive text.'
      },
      {
        num: 'STEP 2',
        title: 'Hybrid ML & NLP Scoring',
        color: ACCENT_RED,
        desc: 'ML engine evaluates calibrated Risk Score (0-100%). NLP regex checks for urgent keywords ("trapped", "critical", "urgent") adding +15 boost.'
      },
      {
        num: 'STEP 3',
        title: 'Load-Balanced Auto-Dispatch',
        color: ACCENT_CYAN,
        desc: 'System automatically assigns the incident to the registered NGO with the fewest open tickets, balancing operational workload.'
      }
    ];

    flowSteps.forEach((s, idx) => {
      const xPos = 0.8 + idx * 3.9;
      slide.addShape(pres.ShapeType.roundRect, {
        x: xPos, y: 2.6, w: 3.7, h: 3.8,
        fill: { color: CARD_BG },
        line: { color: s.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(s.num, {
        x: xPos + 0.25, y: 2.8, w: 3.2, h: 0.35,
        fontSize: 12, fontFace: FONT_TITLE, bold: true, color: s.color
      });
      slide.addText(s.title, {
        x: xPos + 0.25, y: 3.2, w: 3.2, h: 0.6,
        fontSize: 15, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
      });
      slide.addText(s.desc, {
        x: xPos + 0.25, y: 3.9, w: 3.2, h: 2.2,
        fontSize: 12, fontFace: FONT_BODY, color: TEXT_MUTED, lineSpacing: 18
      });
    });

    slide.addNotes(
      "How does ResQNet eliminate manual dispatch bottlenecks?\n" +
      "When a citizen submits an incident, the backend triggers an automated pipeline.\n" +
      "First, the ML engine evaluates the event's geographical and severity risk.\n" +
      "Second, an NLP scanner looks for distress keywords like 'trapped' or 'critical', boosting urgency.\n" +
      "Third, our load-balancing algorithm automatically assigns the ticket to the NGO with the lowest workload, ensuring immediate action."
    );
  }

  // ==========================================
  // SLIDE 9: SECURITY & AUTHENTICATION
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Security & Reliability', 'Enterprise Hardening & Defense-in-Depth Architecture');

    const secCards = [
      {
        title: '🔑 Token Security & Rotation',
        color: ACCENT_CYAN,
        points: [
          'Access tokens live strictly in React memory (accessRef), never exposed to localStorage.',
          'Refresh tokens rotate on every usage and are tracked in the database blacklist table.',
          'Single-flight token refresh mutex prevents race conditions on parallel API requests.'
        ]
      },
      {
        title: '🛡️ Rate Limiting & Throttling',
        color: ACCENT_AMBER,
        points: [
          'Django ScopedRateThrottle limits login to 10/min and registration to 10/min per IP.',
          'Public prediction API throttled to 60 requests/min to prevent compute abuse.',
          'Protection against credential stuffing, brute force, and Denial-of-Service attacks.'
        ]
      },
      {
        title: '🔒 Zero User Enumeration',
        color: ACCENT_GREEN,
        points: [
          'Unified error messaging: unknown email, bad password, and role mismatch return identical 401s.',
          'Dummy password hashing executed on non-existent users to eliminate timing attacks.',
          'Role validation embedded as signed JWT claims to prevent client-side role tampering.'
        ]
      }
    ];

    secCards.forEach((sc, idx) => {
      const xPos = 0.8 + idx * 3.9;
      slide.addShape(pres.ShapeType.roundRect, {
        x: xPos, y: 1.6, w: 3.7, h: 4.8,
        fill: { color: CARD_BG },
        line: { color: sc.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(sc.title, {
        x: xPos + 0.25, y: 1.8, w: 3.2, h: 0.6,
        fontSize: 16, fontFace: FONT_TITLE, bold: true, color: sc.color
      });

      const bullets = sc.points.map(pt => ({
        text: pt + '\n\n',
        options: { fontSize: 12, fontFace: FONT_BODY, color: TEXT_WHITE, bullet: true }
      }));
      slide.addText(bullets, {
        x: xPos + 0.25, y: 2.5, w: 3.2, h: 3.6
      });
    });

    slide.addNotes(
      "In emergency software, security and uptime are non-negotiable.\n" +
      "ResQNet implements bank-grade authentication practices. Access tokens live strictly in application RAM, completely protected from XSS localStorage attacks.\n" +
      "We implement token rotation with a server-side blacklist and enforce zero user enumeration — timing attacks are neutralized by executing dummy password hashes for unknown emails."
    );
  }

  // ==========================================
  // SLIDE 10: QUALITY & BENCHMARKS
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Engineering Quality', 'Automated Test Coverage & Performance Benchmarks');

    // Test Suite Table
    const testData = [
      [
        { text: 'Quality & Verification Check', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Scope & Coverage', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Benchmark / Standard', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } },
        { text: 'Verification Status', options: { bold: true, color: ACCENT_CYAN, fill: CARD_BG } }
      ],
      [
        { text: 'Django Backend Test Suite', options: { bold: true, color: TEXT_WHITE } },
        { text: 'Auth, Permissions, Triage, ML Inference', options: { color: TEXT_MUTED } },
        { text: '28 Automated Tests', options: { bold: true, color: ACCENT_GREEN } },
        { text: '🟢 100% Passing (python manage.py test)', options: { color: ACCENT_GREEN } }
      ],
      [
        { text: 'Frontend TypeScript Typing', options: { bold: true, color: TEXT_WHITE } },
        { text: 'Strict type validation across components', options: { color: TEXT_MUTED } },
        { text: 'Zero TS Errors', options: { bold: true, color: ACCENT_GREEN } },
        { text: '🟢 Clean (tsc --noEmit)', options: { color: ACCENT_GREEN } }
      ],
      [
        { text: 'ML Inference Latency', options: { bold: true, color: TEXT_WHITE } },
        { text: 'CatBoost in-process joblib execution', options: { color: TEXT_MUTED } },
        { text: '< 100 ms', options: { bold: true, color: ACCENT_GREEN } },
        { text: '🟢 Sub-10ms In-Memory Response', options: { color: ACCENT_GREEN } }
      ],
      [
        { text: 'Production Asset Build', options: { bold: true, color: TEXT_WHITE } },
        { text: 'Vite production bundling & minification', options: { color: TEXT_MUTED } },
        { text: 'Optimized Chunk Sizes', options: { bold: true, color: ACCENT_GREEN } },
        { text: '🟢 Production Build Verified', options: { color: ACCENT_GREEN } }
      ]
    ];

    slide.addTable(testData, {
      x: 0.8, y: 1.6, w: 11.7, h: 3.2,
      fontSize: 11, fontFace: FONT_BODY,
      border: { pt: 0.5, color: BORDER_COLOR },
      fill: CARD_BG
    });

    // Tech Stack Summary Box
    slide.addShape(pres.ShapeType.roundRect, {
      x: 0.8, y: 5.0, w: 11.7, h: 1.4,
      fill: { color: CARD_BG },
      line: { color: ACCENT_CYAN, width: 1.5 },
      rectRadius: 0.1
    });
    slide.addText('PRODUCTION READINESS', {
      x: 1.1, y: 5.15, w: 5.0, h: 0.3,
      fontSize: 11, fontFace: FONT_TITLE, bold: true, color: ACCENT_CYAN
    });
    slide.addText(
      'ResQNet is not a conceptual mockup — it is an end-to-end verified platform. The backend includes 28 automated test cases covering registration rules, token lifecycle, rate throttling, and model score floors. The frontend compiles cleanly with zero TypeScript errors.', {
      x: 1.1, y: 5.5, w: 11.1, h: 0.8,
      fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE, lineSpacing: 18
    });

    slide.addNotes(
      "Our engineering rigor is reflected in our automated test suites.\n" +
      "The backend features 28 unit and integration tests covering role barriers, token blacklisting, ML inference fallbacks, and score floors.\n" +
      "The frontend passes strict TypeScript checks with zero type errors. Everything has been engineered to production standards."
    );
  }

  // ==========================================
  // SLIDE 11: ROADMAP & ENTERPRISE SCALING
  // ==========================================
  {
    const slide = pres.addSlide();
    addHeader(slide, 'Strategic Roadmap', 'Future Enhancements & Enterprise Disaster Deployment');

    const roadmap = [
      {
        quarter: 'PHASE 1: CURRENT',
        title: 'Core Engine & Role Portals',
        color: ACCENT_GREEN,
        items: [
          '5 Trained CatBoost risk models active',
          'Vite/React dashboards with Leaflet maps',
          'Automated incident scoring & NGO dispatch',
          'SimpleJWT authentication & rate limiting'
        ]
      },
      {
        quarter: 'PHASE 2: NEAR-TERM',
        title: 'Real-Time Telemetry & SMS',
        color: ACCENT_AMBER,
        items: [
          'WebSocket live incident updates via Django Channels',
          'Offline SMS/Twilio bridge for low-connectivity zones',
          'PostgreSQL production migration with PostGIS spatial indexing',
          'Live weather API telemetry feeds (IMD, NOAA, ECMWF)'
        ]
      },
      {
        quarter: 'PHASE 3: ENTERPRISE',
        title: 'National Disaster Grid',
        color: ACCENT_CYAN,
        items: [
          'Satellite imagery damage assessment integration',
          'NDRF / State Emergency Operations Center API gateway',
          'Distributed Redis caching for high-concurrency disaster spikes',
          'Multi-lingual citizen voice emergency reporting'
        ]
      }
    ];

    roadmap.forEach((rm, idx) => {
      const xPos = 0.8 + idx * 3.9;
      slide.addShape(pres.ShapeType.roundRect, {
        x: xPos, y: 1.6, w: 3.7, h: 4.8,
        fill: { color: CARD_BG },
        line: { color: rm.color, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(rm.quarter, {
        x: xPos + 0.25, y: 1.8, w: 3.2, h: 0.35,
        fontSize: 12, fontFace: FONT_TITLE, bold: true, color: rm.color
      });
      slide.addText(rm.title, {
        x: xPos + 0.25, y: 2.15, w: 3.2, h: 0.6,
        fontSize: 15, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
      });

      const bullets = rm.items.map(it => ({
        text: it + '\n\n',
        options: { fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE, bullet: true }
      }));
      slide.addText(bullets, {
        x: xPos + 0.25, y: 2.8, w: 3.2, h: 3.3
      });
    });

    slide.addNotes(
      "Looking forward at our product roadmap:\n" +
      "In Phase 2, we plan to introduce WebSocket live sync via Django Channels, alongside SMS fallback bridges for disaster zones where mobile data is knocked offline.\n" +
      "In Phase 3, we envision enterprise integration with national disaster agencies like NDRF, linking satellite optical feeds with localized ground reports."
    );
  }

  // ==========================================
  // SLIDE 12: DEMO & CONCLUSION
  // ==========================================
  {
    const slide = pres.addSlide();
    slide.background = { color: BG_COLOR };

    slide.addText('LIVE DEMONSTRATION & CONCLUSION', {
      x: 1.0, y: 1.0, w: 10, h: 0.4,
      fontSize: 13, fontFace: FONT_TITLE, bold: true, color: ACCENT_RED,
      charSpacing: 3
    });

    slide.addText('Experience ResQNet Live', {
      x: 1.0, y: 1.4, w: 11, h: 0.8,
      fontSize: 36, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
    });

    const demoSteps = [
      { num: '1', title: 'Citizen Reporting', desc: 'Submitting an emergency flood distress report with live coordinates and description' },
      { num: '2', title: 'NGO Automated Dispatch', desc: 'Observing priority calculation and ticket allocation in the NGO dashboard' },
      { num: '3', title: 'Government AI Risk Predictor', desc: 'Running CatBoost model inference for Wildfire and Flood risk scores (/ai-prediction)' },
      { num: '4', title: 'Geospatial Crisis Map', desc: 'Viewing clustered crisis markers and relief camp allocations on Leaflet GIS' }
    ];

    demoSteps.forEach((s, idx) => {
      const yPos = 2.4 + idx * 0.95;
      slide.addShape(pres.ShapeType.roundRect, {
        x: 1.0, y: yPos, w: 7.2, h: 0.8,
        fill: { color: CARD_BG },
        line: { color: ACCENT_CYAN, width: 1.5 },
        rectRadius: 0.1
      });
      slide.addText(s.num, {
        x: 1.2, y: yPos + 0.15, w: 0.5, h: 0.5,
        fontSize: 18, fontFace: FONT_TITLE, bold: true, color: ACCENT_RED
      });
      slide.addText(s.title + ' — ', {
        x: 1.7, y: yPos + 0.18, w: 2.2, h: 0.45,
        fontSize: 12, fontFace: FONT_TITLE, bold: true, color: TEXT_WHITE
      });
      slide.addText(s.desc, {
        x: 3.9, y: yPos + 0.18, w: 4.1, h: 0.45,
        fontSize: 11, fontFace: FONT_BODY, color: TEXT_MUTED
      });
    });

    // Right Box: Q&A
    slide.addShape(pres.ShapeType.roundRect, {
      x: 8.5, y: 2.4, w: 4.0, h: 3.65,
      fill: { color: CARD_BG },
      line: { color: ACCENT_RED, width: 2 },
      rectRadius: 0.15
    });

    slide.addText('QUESTIONS &\nDISCUSSION', {
      x: 8.8, y: 2.7, w: 3.4, h: 0.9,
      fontSize: 20, fontFace: FONT_TITLE, bold: true, color: ACCENT_RED, align: 'center'
    });

    slide.addText(
      'Default Demo Accounts:\n' +
      '• citizen@resqnet.com\n' +
      '• ngo@resqnet.com\n' +
      '• government@resqnet.com\n' +
      '(Password: ResQNet@2026!)\n\n' +
      'Frontend: localhost:8080\n' +
      'Backend: localhost:8001\n\n' +
      'Thank you for your time!', {
      x: 8.8, y: 3.7, w: 3.4, h: 2.2,
      fontSize: 11, fontFace: FONT_BODY, color: TEXT_WHITE, align: 'center', lineSpacing: 18
    });

    slide.addNotes(
      "To conclude: ResQNet bridges the critical operational gap during catastrophic disasters.\n" +
      "By unifying citizens, NGOs, and government command with trained CatBoost machine learning models, we ensure that aid reaches those who need it most, without delay.\n" +
      "We have the live system and demo accounts ready to showcase. Thank you, and I look forward to your questions."
    );
  }

  // Save the presentation directly to Desktop
  const outputPath = 'C:/Users/shreyas/Desktop/ResQNet_Presentation.pptx';
  await pres.writeFile({ fileName: outputPath });
  console.log('SUCCESS: ResQNet PowerPoint saved to ' + outputPath);
}

buildResQNetPresentation().catch(err => {
  console.error('ERROR:', err);
  process.exit(1);
});
