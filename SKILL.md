---
name: geo-deep-dive
description: "Deep GEO (Generative Engine Optimization) analysis for a single company. Use this skill when the user wants an in-depth analysis of a specific company's AI visibility, GEO status, digital presence, and optimization opportunities. Triggers include: 'ניתוח עומק GEO', 'deep dive GEO', 'ניתוח חברה', analyzing a single company's presence across AI engines, checking a company's LinkedIn/Wikipedia/Knowledge Panel status, or when the user picks a company from a GEO sector analysis and wants to go deeper. Always produces both Excel (.xlsx) and PDF outputs."
---

# GEO Deep Dive — In-Depth GEO Analysis for a Single Company

## What This Skill Does

Takes a company name and produces a professional deep analysis of its GEO status — including business background, digital presence, detailed scores, social media audit, competitive comparison, failures, and recommendations with potential impact estimates. Output: Excel (.xlsx) and PDF files. **Everything in English.**

## Workflow

### Step 1: Company Background Research

Search (web search) for comprehensive information and collect:

**Company Profile:**
- Full name (English + Hebrew if Israeli)
- Founded year
- HQ / main location
- Founders / current CEO
- Main sector/industry
- Number of employees (if available)
- Revenue / size (if available)
- Main URL

**Activity in Israel:**
- What the company does in Israel
- Number of branches / points of sale
- Main products / services
- Target audience

**International Activity (if applicable):**
- Which countries it operates in
- Nature of international activity
- Percentage of revenue from abroad (if available)

**Advertising / Marketing Agency:**
Search for the company's ad, digital, or PR agency. Use queries like:
- `"[company name]" agency OR advertising OR marketing`
- `"[company name]" advertising agency Israel`
If not found, write "No agency identified".

### Step 2: Digital Presence Check

Check each of the following channels and write findings **in English**:

**LinkedIn:**
- Does the company have a LinkedIn page?
- Number of followers (approximate)
- Activity level (posting frequency)
- Content quality (corporate updates only vs. thought leadership)
- Employee engagement

**Social Media (Instagram, Facebook, TikTok, YouTube):**
For each platform found:
- Follower/subscriber count
- Engagement rate (likes/comments relative to followers)
- Posting frequency
- Content quality and type (promotional vs. engaging)
- Presence of verified badge

**Wikipedia:**
- Does a Wikipedia article exist? In which languages?
- Article quality and length
- Last edit date
- Sources cited
- Is the article at risk of deletion (stub, unreferenced)?

**Wikidata:**
- Does a Wikidata entry exist?
- How complete is the entry (properties filled)?
- Are key identifiers linked (website, social, stock ticker)?

**Google Knowledge Panel:**
- Does a Knowledge Panel appear when searching the company?
- How complete is it (logo, description, social links, reviews)?
- Is the information accurate and current?

**Google Reviews:**
- Average rating (out of 5)
- Number of reviews
- Sentiment summary (common praise/complaints)

**TrustPilot:**
- Is the company listed on TrustPilot?
- Rating and number of reviews
- Response rate from the company

**Glassdoor:**
- Is the company on Glassdoor?
- Overall rating
- CEO approval percentage
- This affects how AI engines perceive the company's reputation

**AI Engine Presence (per engine: ChatGPT, Gemini, Google AI Overview, Claude, Grok):**
- Search for the company in each AI engine context
- Is the company mentioned when asking about its sector?
- Is it recommended or just listed?
- Is the information accurate and up-to-date?
- What kind of queries trigger the company to appear?
- What competitors appear instead?

**Website Technical Analysis:**
- Overall content quality
- Blog presence and frequency
- FAQ pages (with or without schema markup)
- Structured data / Schema.org markup
- Page speed signals
- Mobile responsiveness
- Content in multiple languages
- E-commerce functionality quality
- About page depth
- Domain authority score (estimate based on backlink indicators)
- Backlink profile strength (search for backlink references)
- robots.txt AI crawler rules — check if GPTBot, ClaudeBot, or other AI crawlers are blocked (search `site:[company-url] robots.txt` or check `[company-url]/robots.txt`)

### Step 3: Competitive Comparison

Identify the **top 3 competitors** of the analyzed company in its sector. For each competitor:
- Research their GEO presence briefly (score 1-10 per engine)
- Calculate their weighted score
- This gives the client context — where they stand vs. the competition

Include competitor data in the output JSON under `competitors`:
```json
"competitors": [
  {"name": "Competitor A", "url": "...", "weighted_score": 7.2},
  {"name": "Competitor B", "url": "...", "weighted_score": 6.1},
  {"name": "Competitor C", "url": "...", "weighted_score": 5.5}
]
```

### Step 4: GEO Scoring

**Scores per AI engine (1-10):**
- ChatGPT (35%)
- Gemini (5%)
- Google AI Overview (25%)
- Claude (5%)
- Grok (5%)
- Google Organic (25%)

Ask the user if they want to change the weights. If not, use the defaults above.

**Failures (up to 15):**
Each failure must be:
- Specific (not "the website is bad" but "No FAQ page with structured data markup")
- Linked to the AI engine(s) it affects
- With severity level (Critical / High / Medium / Low)

**Recommendations (up to 15):**
Each recommendation must include:
- Actionable description (not "improve the website")
- Linked to a specific failure
- Priority (High / Medium / Low)
- Effort estimate (Quick Win / Medium Effort / Major Project)
- **Potential Impact**: estimated score improvement if implemented (e.g., "+0.5 to weighted score")

**Impact Summary:**
After listing all recommendations, calculate and include:
- Current weighted score
- Estimated score after implementing all High-priority recommendations
- Format: "Implementing all High-priority recommendations could improve the GEO score from X.X to approximately Y.Y"

### Step 5: Generate Excel File

Use the script `scripts/generate_deep_dive_excel.py`.

**File structure — 6 Sheets:**

**Sheet 1: "Dashboard"**
- Company name and date as title
- GEO Health Score prominently displayed (large, color-coded)
- Quick summary: current score, potential score, # of critical failures
- Radar chart showing scores across all 6 AI engines
- Competitor comparison bar chart (company vs. 3 competitors)

**Sheet 2: "Company Profile"**
- Two-column table: Field | Value
- Fields: Name, Founded, Location, CEO, Sector, Employees, URL, Ad Agency
- Activity in Israel (description)
- International activity (description)

**Sheet 3: "Digital Presence"**
- Table with findings for each channel: LinkedIn, Instagram, Facebook, TikTok, YouTube, Wikipedia, Wikidata, Knowledge Panel, Google Reviews, TrustPilot, Glassdoor, Website, robots.txt
- Plus AI engines: ChatGPT, Gemini, Google AI Overview, Claude, Grok
- Per channel: Status (Active/Missing/Partial), Score (1-10), Key Findings
- Conditional formatting on scores (green 8+, yellow 5-7, red <5)

**Sheet 4: "GEO Scores"**
- Score table per AI engine with weights
- Weighted score
- Conditional formatting (green/yellow/red)
- Radar chart of engine scores

**Sheet 5: "Competitive Comparison"**
- Table: Company | Weighted Score | vs. analyzed company
- Bar chart comparing all 4 companies

**Sheet 6: "Failures & Recommendations"**
- Failures table: #, Failure, Severity, Affected Engines
- Recommendations table: #, Recommendation, Priority, Effort, Potential Impact, Related Failure
- Impact summary line at the bottom

**Design:**
- Professional style with dark primary color (RGB: 2B3A67)
- Freeze panes on every sheet
- Auto-fit column widths
- Wrap text on long-text cells
- Charts using openpyxl chart library

### Step 6: Generate PDF File

Use the script `scripts/generate_deep_dive_pdf.py`.

**PDF structure:**
1. **Cover page / Dashboard**: Company name, date, GEO Health Score gauge (speedometer visual from red to green), current score vs. potential score, top 3 critical findings
2. **Company Profile** — background, activity, ad agency
3. **Digital Presence** — all channels with scores and findings
4. **GEO Scores** — score table with weighted score
5. **Competitive Comparison** — company vs. 3 competitors
6. **Key Failures** — table with severity levels
7. **Recommendations** — table with priority, effort, and potential impact
8. **Impact Summary** — "Your score could improve from X.X to Y.Y"

### Step 7: Present Results

1. Save both files (Excel + PDF) to the output folder
2. Show a brief summary: weighted score, top 3 critical failures, top 3 recommendations, potential score improvement
3. Provide links to both files

## Important Notes

- **Everything in English** — all output (Excel + PDF) must be in English only. No Hebrew in files.
- **Conservative scoring**: conservative scores, better to say "no data found" than to guess
- **Specificity**: every failure and recommendation must be specific to the company, not generic
- **Potential Impact must be realistic** — don't promise unrealistic score jumps
