$templatePath = "C:\Users\shreyas\Downloads\Phase I Review Template (2).ppt"
$outputPath = "C:\Users\shreyas\Desktop\ResQNet_Major_Project_Phase_I.pptx"

# Always refresh from original template
Copy-Item -Path $templatePath -Destination $outputPath -Force

$ppt = New-Object -ComObject PowerPoint.Application
$ppt.Visible = [Microsoft.Office.Core.MsoTriState]::msoTrue

$pres = $ppt.Presentations.Open($outputPath)

# ========================================================
# SLIDE 1: TITLE SLIDE
# ========================================================
$s1 = $pres.Slides.Item(1)
foreach ($shape in $s1.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
        $txt = $shape.TextFrame.TextRange.Text
        if ($txt -match "<TITLE OF THE PROJECT") {
            $shape.TextFrame.TextRange.Text = "RESQNET: AI-POWERED DISASTER RESPONSE & EMERGENCY COORDINATION PLATFORM`nTeam No: 08"
            $shape.TextFrame.TextRange.Font.Size = 22
            $shape.TextFrame.TextRange.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x002060 # Navy
        }
        elseif ($txt -match "Under the Supervision") {
            $shape.TextFrame.TextRange.Text = "Under the Supervision of`nDr./Prof. Project Guide Name`nAssistant Professor, Dept. of CSE"
            $shape.TextFrame.TextRange.Font.Size = 14
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x005522 # Dark Green
        }
        elseif ($txt -match "Presented By:") {
            $shape.TextFrame.TextRange.Text = "Presented By:`nShreyas (1DS21CS001)`nStudent Name 2 (1DS21CS002)`nStudent Name 3 (1DS21CS003)`nStudent Name 4 (1DS21CS004)"
            $shape.TextFrame.TextRange.Font.Size = 13
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x222222
        }
    }
}
$s1.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Good morning respected evaluators, department head, and dear faculty members. Today, our team is presenting our Major Project Phase-I on 'ResQNet: AI-Powered Disaster Response and Emergency Coordination Platform'. Our project addresses the critical communication, triage, and predictive intelligence gap during natural disasters by unifying citizens, relief NGOs, and government emergency management agencies under a real-time machine-learning framework."

# ========================================================
# SLIDE 2: OVERVIEW
# ========================================================
$s2 = $pres.Slides.Item(2)
foreach ($shape in $s2.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text -match "Abstract") {
        $shape.TextFrame.TextRange.Text = "• Abstract`n• Project Scope & Boundaries`n• Requirement Specification & Validation`n• Innovation & Societal Impact (SDGs)`n• Literature Survey & Comparative Analysis`n• High-Level Design & System Architecture`n• List of Phase-I Deliverables`n• References (IEEE Format)"
        $shape.TextFrame.TextRange.Font.Size = 17
        $shape.TextFrame.TextRange.Font.Color.RGB = 0x1E293B
        $shape.TextFrame.TextRange.ParagraphFormat.LineRuleWithin = [Microsoft.Office.Core.MsoTriState]::msoTrue
        $shape.TextFrame.TextRange.ParagraphFormat.SpaceWithin = 1.3
    }
}
$s2.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Here is the presentation overview. We will begin with the project abstract and scope, walk through the requirements and validation, highlight our key innovations and sustainable development goals, summarize our literature survey, present the high-level system architecture and data flows, and conclude with our Review-1 deliverables and academic references."

# ========================================================
# SLIDE 3: ABSTRACT
# ========================================================
$s3 = $pres.Slides.Item(3)
foreach ($shape in $s3.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text -match "Give only key points") {
        $shape.TextFrame.TextRange.Text = "• Why This Work (Problem): Natural disasters (floods, earthquakes, wildfires) cause catastrophic human and economic losses. Emergency operations suffer from severe information fragmentation between distressed citizens, overburdened NGOs, and government command centers.`n`n• What We Plan to Do (Objective): Build ResQNet, a centralized, intelligent multi-tenant platform connecting citizens, NGOs, and government agencies with a real-time machine-learning risk prediction engine.`n`n• How We Do It (Approach):`n   - Train 5 calibrated CatBoost gradient-boosted classifiers on real global datasets (NASA FIRMS, GDACS, EM-DAT, NOAA) using spatial-block cross-validation.`n   - Implement an automated triage algorithm calculating priority scores and auto-dispatching incidents to the least-burdened NGO.`n   - Construct a decoupled full-stack architecture (React 18 + Leaflet GIS frontend with Django 5 REST API and SimpleJWT auth).`n`n• Expected Results: Sub-10ms risk prediction, 100% elimination of manual dispatch bottlenecks, real-time crisis mapping, and enterprise role-based security."
        $shape.TextFrame.TextRange.Font.Size = 13
        $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
    }
}
$s3.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "This slide outlines our abstract following the required key questions: Why this work, What we plan to do, How we do it, and the Expected results. Notice that we avoid long paragraphs and focus strictly on actionable points. In particular, our approach incorporates spatial cross-validation to guarantee that our CatBoost models accurately assess risks in unseen geographical zones."

# ========================================================
# SLIDE 4: PROJECT SCOPE & CLARITY
# ========================================================
$s4 = $pres.Slides.Item(4)
foreach ($shape in $s4.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
        $txt = $shape.TextFrame.TextRange.Text
        if ($txt -match "This section defines") {
            $shape.TextFrame.TextRange.Text = "Defining the operational boundaries, target beneficiaries, tools, and constraints of ResQNet:"
            $shape.TextFrame.TextRange.Font.Size = 13
            $shape.TextFrame.TextRange.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x0284C7
        }
        elseif ($txt -match "A clear statement") {
            $shape.TextFrame.TextRange.Text = "• Project Purpose: Develop an end-to-end disaster coordination platform bridging emergency distress intake, ML hazard prediction, and automated NGO resource dispatch.`n`n• In-Scope Boundaries:`n   - Geospatial incident intake across 5 disaster types: Flood, Earthquake, Wildfire, Tsunami, Drought.`n   - Calibrated ML risk prediction endpoint (POST /api/ml/predict/) with model confidence metrics.`n   - Automated priority calculation: Priority = (Risk * 0.6) + (Severity * 5) + (Affected * 2) + UrgentNLP (+15).`n   - Role-based multi-tenant portals: Citizen reporting, NGO incident triage, Government command oversight.`n`n• Out-of-Scope (Phase-I): Physical automated drone dispatch, cellular carrier SMS broadcast integrations.`n`n• Target Users & Beneficiaries: Affected citizens, humanitarian NGOs, State/National Disaster Management Authorities.`n`n• Success Criteria & Tech Stack: Sub-10ms ML inference, 28/28 passing backend test suites, zero user enumeration. Built with React 18, Vite, TypeScript, Tailwind, Django 5, DRF, CatBoost, and Leaflet."
            $shape.TextFrame.TextRange.Font.Size = 11.5
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
        }
    }
}
$s4.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Slide 4 establishes our clear project boundaries. In-scope are the 5 natural hazard models, automated triage formulas, and role-based portals for citizens, NGOs, and government officials. Out-of-scope for Phase-I are hardware integrations like automated drones, which are earmarked for future iterations. Our core success metrics include sub-10ms inference and zero-enumeration JWT security."

# ========================================================
# SLIDE 5: REQUIREMENT SPECIFICATION & VALIDATION
# ========================================================
$s5 = $pres.Slides.Item(5)
foreach ($shape in $s5.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
        $txt = $shape.TextFrame.TextRange.Text
        if ($txt -match "This section details") {
            $shape.TextFrame.TextRange.Text = "Detailed Functional & Non-Functional Requirements aligned with testable verification suites:"
            $shape.TextFrame.TextRange.Font.Size = 13
            $shape.TextFrame.TextRange.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x0284C7
        }
        elseif ($txt -match "A clear statement") {
            $shape.TextFrame.TextRange.Text = "• Functional Requirements (FR):`n   - FR1 (Distress Intake): Citizen incident creation with GPS coordinates, severity (1-5), and victims.`n   - FR2 (ML Risk Engine): Prediction API returning calibrated risk score (0-100%) and model confidence.`n   - FR3 (Smart Triage): Auto-assignment of incidents to the NGO holding the fewest active tickets.`n   - FR4 (RBAC Security): SimpleJWT authentication with memory-isolated access tokens and refresh blacklisting.`n   - FR5 (User Customization): Granular alert radius preferences (1-500 km) and theme selection.`n`n• Non-Functional Requirements (NFR):`n   - Performance: ML inference latency under 100ms (achieved <10ms via in-process joblib loading).`n   - Security: Scoped rate throttling (10/min for auth, 60/min for predictions); zero user enumeration.`n   - Availability & Fallback: Strict schema validation with deterministic rule-based fallback for unseen types.`n`n• Validation Strategy:`n   - 28 Automated Django Test Cases verifying registration, authentication, permissions, and inference.`n   - Spatial-Block Cross-Validation (15° blocks) to prevent geographic data leakage.`n   - Strict compile-time TypeScript type verification across all frontend components (tsc --noEmit)."
            $shape.TextFrame.TextRange.Font.Size = 11.5
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
        }
    }
}
$s5.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "For Requirement Specification and Validation, we have decoupled requirements into clear functional requirements like incident intake and ML prediction, and non-functional requirements like sub-100ms latency and rate throttling. Most importantly, every requirement is validated through our 28 automated Django test cases and spatial-block cross-validation."

# ========================================================
# SLIDE 6: INNOVATION & POTENTIAL IMPACT
# ========================================================
$s6 = $pres.Slides.Item(6)
foreach ($shape in $s6.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText) {
        $txt = $shape.TextFrame.TextRange.Text
        if ($txt -match "This section highlights") {
            $shape.TextFrame.TextRange.Text = "Novelty in approach, real-world societal impact, and alignment with UN Sustainable Development Goals:"
            $shape.TextFrame.TextRange.Font.Size = 13
            $shape.TextFrame.TextRange.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x0284C7
        }
        elseif ($txt -match "The unique aspects") {
            $shape.TextFrame.TextRange.Text = "• Novelty & Technical Differentiators:`n   - In-Process ML Inference: CatBoost models loaded directly into Django memory via Joblib, eliminating external API latencies and recurring cloud inference costs.`n   - Spatial-Block Cross-Validation: Partitions the globe into 15° blocks to rigorously test true out-of-region model generalizability without spatial data leakage.`n   - Hybrid Priority Engine: Blends ML predictive risk with NLP distress keyword scanning (regex for 'trapped', 'critical', 'urgent' adds +15 priority boost).`n`n• Alignment with Sustainable Development Goals (SDGs):`n   - SDG 11 (Sustainable Cities & Communities): Protects urban populations by accelerating rescue coordination and minimizing disaster casualties.`n   - SDG 13 (Climate Action): Mitigates the impacts of climate-induced extreme events (floods, droughts, wildfires) through data-driven preparedness.`n`n• Societal & Scalability Impact:`n   - Eliminates redundant NGO deployments and balances volunteer workloads during peak disaster hours.`n   - Modular architecture easily scales to municipal emergency services, fire departments, and flood rescue squads."
            $shape.TextFrame.TextRange.Font.Size = 11.5
            $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
        }
    }
}
$s6.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Here we highlight our key innovations. ResQNet is novel because it combines calibrated CatBoost spatial models with automated triage algorithms, eliminating external cloud API delays. It directly maps to UN Sustainable Development Goals 11 and 13 for disaster-resilient communities, while solving real-world NGO bottlenecking."

# ========================================================
# SLIDE 7: LITERATURE SURVEY (TABLE)
# ========================================================
$s7 = $pres.Slides.Item(7)
foreach ($shape in $s7.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text -match "Literature survey") {
        $shape.TextFrame.TextRange.Text = "Comparative analysis of key research papers guiding ResQNet's ML and architectural design:"
        $shape.TextFrame.TextRange.Font.Size = 13
        $shape.TextFrame.TextRange.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
        $shape.TextFrame.TextRange.Font.Color.RGB = 0x0284C7
    }
    if ($shape.HasTable) {
        $tbl = $shape.Table
        # Ensure 5 rows total (1 header + 4 data)
        while ($tbl.Rows.Count -lt 5) {
            $tbl.Rows.Add() | Out-Null
        }

        # Row 1: Headers
        $tbl.Cell(1, 1).Shape.TextFrame.TextRange.Text = "Author & Paper Title"
        $tbl.Cell(1, 2).Shape.TextFrame.TextRange.Text = "Conference / Journal & Year"
        $tbl.Cell(1, 3).Shape.TextFrame.TextRange.Text = "Technology / Design"
        $tbl.Cell(1, 4).Shape.TextFrame.TextRange.Text = "Results Shared"
        $tbl.Cell(1, 5).Shape.TextFrame.TextRange.Text = "Inference & Contribution to ResQNet"

        # Row 2: CatBoost paper
        $tbl.Cell(2, 1).Shape.TextFrame.TextRange.Text = "Prokhorenkova et al.`n'CatBoost: unbiased boosting with categorical features'"
        $tbl.Cell(2, 2).Shape.TextFrame.TextRange.Text = "NeurIPS`n2018"
        $tbl.Cell(2, 3).Shape.TextFrame.TextRange.Text = "Ordered boosting & target statistics on tabular data"
        $tbl.Cell(2, 4).Shape.TextFrame.TextRange.Text = "Outperformed XGBoost & LightGBM on categorical & spatial sets"
        $tbl.Cell(2, 5).Shape.TextFrame.TextRange.Text = "CatBoost handles latitude/longitude & severity quintiles without data leakage. Chosen as our primary ML engine."

        # Row 3: Spatial CV paper
        $tbl.Cell(3, 1).Shape.TextFrame.TextRange.Text = "Roberts et al.`n'Cross-validation strategies for spatial/temporal structure'"
        $tbl.Cell(3, 2).Shape.TextFrame.TextRange.Text = "Ecography`n2017"
        $tbl.Cell(3, 3).Shape.TextFrame.TextRange.Text = "Spatial-block cross-validation vs random k-fold"
        $tbl.Cell(3, 4).Shape.TextFrame.TextRange.Text = "Random CV overestimates accuracy by 15-30% on spatial data"
        $tbl.Cell(3, 5).Shape.TextFrame.TextRange.Text = "Enforced 15° spatial blocking across our 5 models, giving honest out-of-region predictive metrics."

        # Row 4: Imran Disaster NLP paper
        $tbl.Cell(4, 1).Shape.TextFrame.TextRange.Text = "Imran et al.`n'Processing Social Media Messages in Mass Emergency'"
        $tbl.Cell(4, 2).Shape.TextFrame.TextRange.Text = "ACM Computing Surveys`n2015"
        $tbl.Cell(4, 3).Shape.TextFrame.TextRange.Text = "NLP classification & urgency keyword extraction"
        $tbl.Cell(4, 4).Shape.TextFrame.TextRange.Text = "Automated classification reduces coordination delays by >40%"
        $tbl.Cell(4, 5).Shape.TextFrame.TextRange.Text = "Guided our regex keyword urgency scanner ('trapped', 'critical') to boost incident prioritization."

        # Row 5: GDACS paper
        $tbl.Cell(5, 1).Shape.TextFrame.TextRange.Text = "De Groeve et al.`n'Global Disaster Alert and Coordination System'"
        $tbl.Cell(5, 2).Shape.TextFrame.TextRange.Text = "IEEE GHTC`n2014"
        $tbl.Cell(5, 3).Shape.TextFrame.TextRange.Text = "Multi-hazard severity alert modeling & GeoJSON feeds"
        $tbl.Cell(5, 4).Shape.TextFrame.TextRange.Text = "Real-time automated alerting enables rapid resource mobilization"
        $tbl.Cell(5, 5).Shape.TextFrame.TextRange.Text = "Adopted GDACS severity scales for flood & drought models, mapping raw sensor feeds into 1-5 quintiles."

        # Format table cells
        for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
            for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
                $cellRange = $tbl.Cell($r, $c).Shape.TextFrame.TextRange
                $cellRange.Font.Name = "Calibri"
                if ($r -eq 1) {
                    $cellRange.Font.Size = 10.5
                    $cellRange.Font.Bold = [Microsoft.Office.Core.MsoTriState]::msoTrue
                    $tbl.Cell($r, $c).Shape.Fill.Solid()
                    $tbl.Cell($r, $c).Shape.Fill.ForeColor.RGB = 0x0284C7 # Teal/Blue
                    $cellRange.Font.Color.RGB = 0xFFFFFF
                } else {
                    $cellRange.Font.Size = 9.5
                    $cellRange.Font.Color.RGB = 0x0F172A
                }
            }
        }
    }
}
$s7.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Our literature survey compares four foundational research papers: Prokhorenkova's NeurIPS paper establishing CatBoost superiority on tabular/spatial data, Roberts' Ecography paper demonstrating why spatial-block CV is necessary to prevent spatial leakage, Imran's ACM survey on NLP disaster message triage, and De Groeve's IEEE paper on GDACS multi-hazard severity feeds."

# ========================================================
# SLIDE 8: HIGH-LEVEL DESIGN
# ========================================================
$s8 = $pres.Slides.Item(8)
foreach ($shape in $s8.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text -match "A high-level design will include") {
        $shape.TextFrame.TextRange.Text = "• System Architecture Overview:`n   - Decoupled 3-Tier Web System: Client Presentation Tier, RESTful Service Tier, and Machine Learning Inference Engine.`n   - Reverse-Proxy Architecture: Vite dev server forwards all /api/* requests directly to Django at localhost:8001.`n`n• Subsystems & Core Modules:`n   - Presentation Subsystem: React 18 SPA with Leaflet GIS mapping, TanStack Query for caching, and shadcn/ui components.`n   - Authentication & Security Subsystem: Django SimpleJWT with token blacklist table, rate throttles, and role permissions.`n   - Incident Orchestration Subsystem: Intake handler calculating priority scores and auto-dispatching to the least-busy NGO.`n   - ML Inference Subsystem: In-process model loader caching 5 CatBoost model artifacts via Joblib for instant predictions.`n`n• Database Schema Design (Key Relational Entities):`n   - User Entity: Custom AbstractUser model with role ('citizen', 'ngo', 'government') and reliability score (default 100).`n   - UserPreferences Entity: 1-to-1 profile with alert radius (1-500 km), coordinates, and notification preferences.`n   - Incident Entity: Stores disaster type, severity (1-5), location (lat/lon), victims, priority score, and assigned NGO foreign key.`n   - OutstandingToken / BlacklistedToken: Tracks invalidated JWT refresh tokens upon user logout and rotation."
        $shape.TextFrame.TextRange.Font.Size = 12
        $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
    }
}
$s8.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Slide 8 details our high-level design: the decoupled 3-tier architecture, our subsystems spanning presentation, authentication, incident orchestration, and in-process ML inference, as well as our relational schema entities: User, UserPreferences, Incident, and the TokenBlacklist."

# ========================================================
# SLIDE 9: HIGH-LEVEL DESIGN - DIAGRAMS & DATA FLOW
# ========================================================
$s9 = $pres.Slides.Item(9)
# Remove old sample images if present
$shapesToRemove = @()
foreach ($shape in $s9.Shapes) {
    if ($shape.Type -eq [Microsoft.Office.Core.MsoShapeType]::msoPicture) {
        $shapesToRemove += $shape
    }
}
foreach ($sh in $shapesToRemove) {
    $sh.Delete()
}

# Add Architecture Component Boxes on Slide 9
# Box 1: Client Tier
$b1 = $s9.Shapes.AddShape([Microsoft.Office.Core.MsoAutoShapeType]::msoShapeRoundedRectangle, 40, 130, 200, 260)
$b1.Fill.Solid(); $b1.Fill.ForeColor.RGB = 0xF0FDF4 # Light Green
$b1.Line.ForeColor.RGB = 0x16A34A; $b1.Line.Weight = 2
$b1.TextFrame.TextRange.Text = "CLIENT PRESENTATION TIER`n(React 18 + Vite • Port 8080)`n`n• Citizen Portal (/citizen)`n   - Incident Reporting Form`n   - Leaflet Geospatial Map`n`n• NGO Portal (/ngo)`n   - Triage Queue & Actions`n   - Simulation Sandbox (/ngo/simulation)`n`n• Government Portal (/command)`n   - National Command Dashboard`n   - ML Risk Predictor (/ai-prediction)`n`n• Session Security:`n   - In-memory JWT accessRef`n   - Refresh token in localStorage"
$b1.TextFrame.TextRange.Font.Size = 9
$b1.TextFrame.TextRange.Font.Color.RGB = 0x0F172A

# Box 2: Backend REST API Tier
$b2 = $s9.Shapes.AddShape([Microsoft.Office.Core.MsoAutoShapeType]::msoShapeRoundedRectangle, 260, 130, 200, 260)
$b2.Fill.Solid(); $b2.Fill.ForeColor.RGB = 0xEFF6FF # Light Blue
$b2.Line.ForeColor.RGB = 0x0284C7; $b2.Line.Weight = 2
$b2.TextFrame.TextRange.Text = "BACKEND SERVICES TIER`n(Django 5 + DRF • Port 8001)`n`n• Auth & Security Services:`n   - SimpleJWT Token Rotation`n   - ScopedRateThrottle (10-60 req/min)`n   - Zero User Enumeration`n`n• Incident Processing:`n   - POST /api/incidents/create/`n   - Priority Scoring Formula`n   - Load-Balanced Auto Dispatch`n`n• User Preferences API:`n   - Alert Radius (1-500 km)`n   - Theme & Notification Configs"
$b2.TextFrame.TextRange.Font.Size = 9
$b2.TextFrame.TextRange.Font.Color.RGB = 0x0F172A

# Box 3: Machine Learning Engine
$b3 = $s9.Shapes.AddShape([Microsoft.Office.Core.MsoAutoShapeType]::msoShapeRoundedRectangle, 480, 130, 200, 125)
$b3.Fill.Solid(); $b3.Fill.ForeColor.RGB = 0xFEF2F2 # Light Red
$b3.Line.ForeColor.RGB = 0xDC2626; $b3.Line.Weight = 2
$b3.TextFrame.TextRange.Text = "ML INFERENCE ENGINE`n(In-Process via Joblib)`n`n• POST /api/ml/predict/`n• 5 Trained CatBoost Models`n• Probability Calibration (Isotonic)`n• Latency: < 10 ms (In-memory)`n• Fallback: Rule-based heuristic"
$b3.TextFrame.TextRange.Font.Size = 8.5
$b3.TextFrame.TextRange.Font.Color.RGB = 0x0F172A

# Box 4: Database Tier
$b4 = $s9.Shapes.AddShape([Microsoft.Office.Core.MsoAutoShapeType]::msoShapeRoundedRectangle, 480, 265, 200, 125)
$b4.Fill.Solid(); $b4.Fill.ForeColor.RGB = 0xFAF5FF # Light Purple
$b4.Line.ForeColor.RGB = 0x9333EA; $b4.Line.Weight = 2
$b4.TextFrame.TextRange.Text = "DATABASE & STORAGE`n(SQLite / PostgreSQL)`n`n• Custom User & Roles Table`n• UserPreferences Profile Table`n• Incident Records Table`n• JWT Token Blacklist Table`n• Model Artifacts (meta.json)"
$b4.TextFrame.TextRange.Font.Size = 8.5
$b4.TextFrame.TextRange.Font.Color.RGB = 0x0F172A

$s9.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "On Slide 9, we present the concrete architectural diagram of ResQNet. The Client Presentation Tier talks to the Backend Services Tier through reverse-proxy endpoints. The Django backend interfaces directly with our in-process CatBoost ML engine for instant predictions, while persisting users, incidents, and token blacklists into the database."

# ========================================================
# SLIDE 10: LIST OF DELIVERABLES
# ========================================================
$s10 = $pres.Slides.Item(10)
foreach ($shape in $s10.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text -match "List all the deliverables") {
        $shape.TextFrame.TextRange.Text = "• Review-1 Completed Deliverables:`n   1. Problem Definition & Comprehensive Software Requirements Specification (SRS).`n   2. Literature Survey & Comparative Analysis covering CatBoost, Spatial-CV, and disaster triage.`n   3. System Architecture Design & Detailed Component Specification.`n   4. Disaster Data Ingestion & Preprocessing Pipeline (NASA FIRMS, GDACS, EM-DAT, NOAA).`n   5. Baseline ML Model Prototyping across all 5 hazard types.`n`n• Major Project Phase-I Final Deliverables:`n   1. Full-Stack Web Application (React 18 + Vite frontend with Leaflet GIS mapping).`n   2. Production Django 5 REST API Backend with SimpleJWT authentication & token blacklisting.`n   3. 5 Calibrated CatBoost ML Hazard Models (Wildfire ROC-AUC 0.913, Flood 0.826, Earthquake 0.893).`n   4. Automated Incident Triage & Smart NGO Load-Balancing Dispatch Algorithm.`n   5. Comprehensive Automated Test Suite: 28 Backend Unit & Integration Tests (100% Passing).`n   6. Complete Technical Documentation & Comprehensive Project Guide (PROJECT_GUIDE.md)."
        $shape.TextFrame.TextRange.Font.Size = 12
        $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
    }
}
$s10.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Here is our comprehensive list of deliverables. We have completed all Review-1 requirements including the SRS, literature survey, and baseline ML models. For Major Project Phase-I, we deliver the complete full-stack web application, 5 calibrated CatBoost models, automated triage dispatch, 28 passing automated tests, and complete documentation."

# ========================================================
# SLIDE 11: REFERENCES (IEEE FORMAT)
# ========================================================
$s11 = $pres.Slides.Item(11)
foreach ($shape in $s11.Shapes) {
    if ($shape.HasTextFrame -and $shape.TextFrame.HasText -and $shape.TextFrame.TextRange.Text -match "List of all the papers") {
        $shape.TextFrame.TextRange.Text = "[1] L. Prokhorenkova, G. Gusev, A. Vorobev, A. V. Dorogush, and A. Gulin, 'CatBoost: unbiased boosting with categorical features,' in Advances in Neural Information Processing Systems (NeurIPS), vol. 31, 2018, pp. 6638–6648.`n`n[2] D. R. Roberts et al., 'Cross-validation strategies for data with spatial, temporal, hierarchical or phylogenetic structure,' Ecography, vol. 40, no. 8, pp. 913–929, 2017.`n`n[3] M. Imran, C. Castillo, F. Diaz, and S. Vieweg, 'Processing social media messages in mass emergency: A survey,' ACM Computing Surveys (CSUR), vol. 47, no. 4, pp. 1–38, 2015.`n`n[4] T. De Groeve, P. Vernaccini, and L. Annunziato, 'Global Disaster Alert and Coordination System (GDACS),' in IEEE Global Humanitarian Technology Conference (GHTC), 2014, pp. 523–530.`n`n[5] C. Guha-Sapir, R. Below, and P. Hoyois, 'EM-DAT: The CRED/OFDA International Disaster Database,' Universite Catholique de Louvain, Brussels, Belgium, 2024.`n`n[6] NASA FIRMS, 'Fire Information for Resource Management System: Near Real-Time MODIS and VIIRS Active Fire Data,' NASA Earth Science Data, 2025."
        $shape.TextFrame.TextRange.Font.Size = 11.5
        $shape.TextFrame.TextRange.Font.Color.RGB = 0x0F172A
    }
}
$s11.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Finally, our academic references formatted strictly in IEEE standard format. These cite foundational literature in categorical gradient boosting, spatial cross-validation, emergency social NLP processing, global disaster alert systems, and historical disaster catalogues from NASA, NOAA, and EM-DAT. Thank you, and we now welcome questions from the review panel."

# Save and close presentation cleanly
$pres.Save()
$pres.Close()
$ppt.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
Write-Output "SUCCESS: ResQNet Phase-I presentation updated and saved to: $outputPath"
