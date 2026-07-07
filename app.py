from flask import Flask, render_template, request, jsonify, send_file
import json, io, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

app = Flask(__name__)

# ─────────────────────────────────────────────────────────────
#  TEMPLATE ENGINE  (no API key required)
# ─────────────────────────────────────────────────────────────

TEMPLATES = {
    "startup": {
        "label": "Startup Pitch",
        1:  { "title": "{name}",
              "bullets": ["Transforming {industry} through innovation",
                          "Built for {audience} who deserve better",
                          "From idea to impact — starting today"],
              "visual": "Striking logo on dark background with a bold one-line tagline",
              "notes": "Welcome everyone. Today I'm presenting {name} — a venture set to reshape {industry}. We identified a genuine gap and built a solution that is both scalable and impactful. Let me walk you through our vision and why now is the right moment." },
        2:  { "title": "The Problem",
              "bullets": ["{audience} struggle with inefficient, outdated {industry} processes",
                          "Current tools are too expensive, too complex, or too fragmented",
                          "Teams lose valuable time and money every single day",
                          "No single platform addresses the full workflow end-to-end"],
              "visual": "Split 'before vs after' image — frustrated user vs seamless workflow",
              "notes": "The problem we are solving affects {audience} daily. Existing tools are either too costly or too narrow. This results in wasted resources and missed opportunities. We validated this pain point through extensive user research and interviews." },
        3:  { "title": "Market Opportunity",
              "bullets": ["Global {industry} market valued at $50B+ growing at 18% YoY",
                          "Over 500M {audience} underserved by existing solutions",
                          "Digital transformation accelerating rapid adoption",
                          "First-mover advantage available in key emerging segments"],
              "visual": "TAM / SAM / SOM concentric circle diagram with market size figures",
              "notes": "The market opportunity is massive. The {industry} space is a multi-billion dollar industry growing at double-digit rates. We are targeting an addressable segment ready to switch to a modern solution. Even a small share represents a significant revenue opportunity." },
        4:  { "title": "Our Solution",
              "bullets": ["{name} delivers a seamless, intelligent {industry} experience",
                          "One unified platform — from onboarding to outcome",
                          "Reduces time-to-value by up to 70% vs existing tools",
                          "Designed with {audience} at the center of every feature"],
              "visual": "Clean product screenshot or workflow diagram showing the solution",
              "notes": "{name} directly addresses every pain point we identified. We built it from the ground up with simplicity and power in mind. Our platform integrates seamlessly into existing workflows so users see value from day one." },
        5:  { "title": "Product Overview",
              "bullets": ["Intuitive dashboard — get started in under 5 minutes",
                          "Smart automation that learns and adapts to user behaviour",
                          "Real-time collaboration for teams of any size",
                          "Robust analytics and reporting built in from day one",
                          "Mobile-first design accessible from any device"],
              "visual": "Product UI mockup with main dashboard and key feature callouts",
              "notes": "The product is built around three pillars: simplicity, intelligence, and collaboration. Onboarding is frictionless — users are up and running in minutes. The analytics suite gives decision-makers the insights they need without extra tooling." },
        6:  { "title": "Business Model",
              "bullets": ["SaaS subscription — Starter $29/mo · Pro $99/mo · Enterprise custom",
                          "Usage-based upsell for high-volume power users",
                          "Annual plans at 20% discount to drive strong LTV",
                          "Enterprise licensing and white-label partnerships",
                          "Target CAC payback period under 6 months"],
              "visual": "Pricing tier table or revenue model breakdown chart",
              "notes": "We operate on a straightforward SaaS model with multiple tiers to capture different segments. The freemium entry point drives top-of-funnel growth while Pro and Enterprise tiers generate high-margin recurring revenue. Our target LTV-to-CAC ratio is above 5×." },
        7:  { "title": "Traction",
              "bullets": ["500+ beta users acquired in 60 days with zero paid marketing",
                          "4.8 / 5 average satisfaction score from early adopters",
                          "3 enterprise pilots signed — $120K committed ARR",
                          "Featured in 2 industry publications and 1 major podcast",
                          "Month-over-month growth rate of 35%"],
              "visual": "Growth chart showing user acquisition curve with key milestones",
              "notes": "Our early traction validates both the problem and our solution. We have grown primarily through word of mouth, which speaks to the genuine value we deliver. The enterprise pipeline is particularly exciting — these deals anchor revenue as we scale." },
        8:  { "title": "Competitive Landscape",
              "bullets": ["Legacy players lack modern UX and AI-native capabilities",
                          "Point solutions are fragmented — no one owns the full workflow",
                          "{name} is the only platform combining speed, depth, and simplicity",
                          "Proprietary data advantage compounds with every new user",
                          "Switching costs increase over time — strong retention moat"],
              "visual": "2×2 competitive matrix: Innovation vs Ease of Use, competitors plotted",
              "notes": "The competitive landscape is fragmented. Incumbents are slow to innovate and burdened by legacy architecture. Newer entrants solve one piece of the puzzle but miss the full picture. {name} is uniquely positioned to own this category." },
        9:  { "title": "Go-to-Market Strategy",
              "bullets": ["Phase 1 — Product-led growth targeting {audience} via content & SEO",
                          "Phase 2 — Inside sales team focused on SMB and mid-market",
                          "Phase 3 — Channel partnerships with {industry} service providers",
                          "Community building through events, webinars, and user groups",
                          "Target 1,000 paying customers within 12 months of launch"],
              "visual": "Three-phase roadmap timeline with key milestones per phase",
              "notes": "Our go-to-market is phased and capital-efficient. We lead with product-led growth to build an organic user base, then layer in a sales motion once we have repeatable conversion patterns. Partnerships will be a force multiplier in phase three." },
        10: { "title": "Team & The Ask",
              "bullets": ["Founding team with 20+ years combined experience in {industry}",
                          "Previously built and exited two venture-backed companies",
                          "Advisors include industry veterans and top-tier investors",
                          "Raising $1.5M seed round to fuel product and GTM",
                          "Join us in building the future of {industry}"],
              "visual": "Team headshots in a clean grid with names, titles, and LinkedIn icons",
              "notes": "Our team is uniquely qualified to execute on this vision. We have deep domain expertise, prior startup experience, and a network that gives us unfair access to customers and talent. We are raising a seed round to accelerate product development and our first sales hires." }
    },

    "business": {
        "label": "Business Review",
        1:  { "title": "{name}",
              "bullets": ["Strategic overview for {audience}",
                          "Driving growth in the {industry} sector",
                          "Presented by the {name} leadership team"],
              "visual": "Company logo with executive summary header and date",
              "notes": "Good [morning/afternoon]. Today we present a comprehensive business review of our {industry} operations. We will cover performance highlights, market position, key challenges, and strategic priorities. Our goal is to align stakeholders on the path forward." },
        2:  { "title": "Business Context",
              "bullets": ["Operating in a rapidly evolving {industry} landscape",
                          "{audience} expectations shifting towards digital-first experiences",
                          "Macro trends creating both headwinds and tailwinds",
                          "Strategic inflection point requiring decisive action"],
              "visual": "Industry trend chart or market context infographic",
              "notes": "Context matters before we dive into performance. The {industry} sector is undergoing significant structural change. {audience} are demanding more from providers. Understanding this backdrop helps explain both our results and our strategic choices." },
        3:  { "title": "Performance Highlights",
              "bullets": ["Revenue up 24% YoY — exceeding Q3 targets by 8%",
                          "Customer satisfaction score improved to 87 NPS (+12 pts)",
                          "Operational efficiency gains reduced cost base by 11%",
                          "New customer acquisition up 31% vs same period last year"],
              "visual": "KPI dashboard with revenue, NPS, cost, and acquisition metrics",
              "notes": "The headline numbers are strong. Revenue growth of 24% year-over-year demonstrates the market is responding positively to our repositioned offering. The NPS improvement is particularly encouraging as it drives organic referral growth and reduces churn risk." },
        4:  { "title": "Strategic Priorities",
              "bullets": ["Priority 1 — Accelerate {industry} digital transformation",
                          "Priority 2 — Deepen relationships with {audience} segment",
                          "Priority 3 — Expand product portfolio through M&A and build",
                          "Priority 4 — Strengthen operational resilience and scalability"],
              "visual": "Priority matrix or strategic roadmap with initiatives mapped",
              "notes": "Our four strategic priorities are deliberately sequenced. Digital transformation unlocks the efficiency gains that fund growth investments. Deepening {audience} relationships drives retention and upsell. Portfolio expansion broadens our addressable market." },
        5:  { "title": "Product & Service Overview",
              "bullets": ["Core offering: end-to-end {industry} platform for {audience}",
                          "Three product tiers serving SMB, mid-market, and enterprise",
                          "Services layer providing implementation and ongoing support",
                          "Technology infrastructure built for scale and compliance",
                          "Roadmap: 6 major feature releases planned for next 12 months"],
              "visual": "Product portfolio diagram with tier breakdown and feature highlights",
              "notes": "Our product and service portfolio has been streamlined over the past 18 months. We now offer a clear three-tier structure that maps directly to customer segments. The services layer is a key differentiator — it drives higher contract values and significantly better retention." },
        6:  { "title": "Financial Summary",
              "bullets": ["FY revenue: $42M (+24% YoY) · Gross margin: 71%",
                          "ARR: $38M · NRR: 112% · Churn: 4.2% annually",
                          "EBITDA margin: 18% — on track for 22% by year-end",
                          "Cash position: $12M · Runway: 24+ months",
                          "Next raise: Series B targeted for Q2 next fiscal year"],
              "visual": "Financial waterfall chart or P&L summary with YoY comparison",
              "notes": "The financial profile reflects disciplined growth. Revenue growth is accelerating while margins are expanding — a combination that validates our operating model. The 112% net revenue retention means our existing customers are growing their spend with us every year." },
        7:  { "title": "Customer Success",
              "bullets": ["420 active customers across 14 countries",
                          "Average contract value: $92K ARR · Up 18% YoY",
                          "Top 10 customers represent 31% of revenue — healthy concentration",
                          "3 landmark case studies demonstrating 4× ROI for {audience}",
                          "Referral programme responsible for 28% of new business"],
              "visual": "Customer logo wall with case study highlights and ROI metrics",
              "notes": "Customer success is the foundation of our growth model. We have invested heavily in our customer success function and it is paying off — average contract values are rising, churn is falling, and referrals now represent nearly a third of new business pipeline." },
        8:  { "title": "Competitive Position",
              "bullets": ["Ranked #2 in {industry} by independent analyst firm (up from #4)",
                          "Differentiated on: integration depth, compliance, and UX",
                          "Win rate vs primary competitor improved to 58% (from 44%)",
                          "Brand awareness in {audience} segment up 19 points YoY",
                          "Two patents filed covering core automation methodology"],
              "visual": "Competitive positioning map with market share and win rate data",
              "notes": "Our competitive position has strengthened considerably. Moving from ranked fourth to second in an independent analyst report validates the product investments we have made. The improvement in win rate reflects better sales execution and a genuinely stronger product." },
        9:  { "title": "Roadmap & Outlook",
              "bullets": ["Q1 — Launch AI-powered automation module for {audience}",
                          "Q2 — Expand to 3 new geographies in APAC and EMEA",
                          "Q3 — Introduce marketplace ecosystem with 20+ partners",
                          "Q4 — Achieve $55M ARR milestone and prepare Series B",
                          "3-year vision: category leader in {industry} globally"],
              "visual": "Quarterly roadmap timeline with milestones and revenue targets",
              "notes": "Our roadmap is ambitious but grounded in execution capacity. Each quarter has a clear theme and measurable outcome. The international expansion in Q2 opens two large untapped markets. The marketplace in Q3 creates a network-effect moat that will be difficult for competitors to replicate." },
        10: { "title": "Summary & Next Steps",
              "bullets": ["Strong momentum: 24% revenue growth, 112% NRR, rising NPS",
                          "Clear strategy: digital-first, {audience}-centric, globally scalable",
                          "Capable team with a track record of execution",
                          "Immediate next steps: close Q4 pipeline and finalize Series B prep",
                          "We are building the defining {industry} platform for {audience}"],
              "visual": "Summary scorecard with key metrics and call-to-action slide",
              "notes": "To summarise: the business is performing well, our strategy is clear, and our team is executing. We have strong momentum heading into the next fiscal year. The ask today is alignment on the three strategic priorities and approval of the Q1 budget to accelerate execution." }
    },

    "academic": {
        "label": "Academic / Research",
        1:  { "title": "{name}",
              "bullets": ["A structured exploration of {industry}",
                          "Prepared for {audience}",
                          "Evidence-based findings and recommendations"],
              "visual": "Title slide with institution logo, author names, and date",
              "notes": "Good [morning/afternoon]. Today I present research on {name}, focusing on the {industry} domain. This work was motivated by a gap in existing literature and aims to contribute meaningful insights for {audience}. I will walk you through the methodology, findings, and implications." },
        2:  { "title": "Research Background",
              "bullets": ["Growing importance of {industry} in contemporary discourse",
                          "Existing literature leaves key questions unanswered",
                          "This study addresses the gap through primary research",
                          "Scope: {audience} across three geographic contexts"],
              "visual": "Literature map or timeline of key research milestones in the field",
              "notes": "The background to this research lies in an observed gap between practitioner experience and academic understanding. While much has been written about {industry} broadly, the specific context of {audience} has received limited attention. This study aims to address that directly." },
        3:  { "title": "Research Objectives",
              "bullets": ["RQ1: How does {industry} impact outcomes for {audience}?",
                          "RQ2: What factors moderate the relationship?",
                          "RQ3: What interventions produce the most positive results?",
                          "Objective: generate actionable frameworks for practitioners"],
              "visual": "Research framework diagram showing objectives, methods, and outcomes",
              "notes": "The research is structured around three core questions. Each question builds on the previous — we first establish impact, then understand moderation effects, and finally identify practical interventions. The goal is to produce both theoretical contribution and practical utility." },
        4:  { "title": "Methodology",
              "bullets": ["Mixed-methods design: quantitative survey + qualitative interviews",
                          "Survey: n=412 respondents from {audience} population",
                          "Interviews: 24 semi-structured sessions (60–90 minutes each)",
                          "Analysis: regression modelling and thematic coding (NVivo)",
                          "Validity: peer review, member checking, triangulation"],
              "visual": "Methodology flowchart showing data collection and analysis pipeline",
              "notes": "We chose a mixed-methods design to capture both breadth and depth. The large-scale survey gives us statistical power to identify patterns. The interviews allow us to understand the 'why' behind those patterns. Combining both approaches significantly strengthens the validity of our conclusions." },
        5:  { "title": "Key Findings",
              "bullets": ["Finding 1 — Strong positive correlation (r=0.74, p<0.001)",
                          "Finding 2 — Moderated by organisational size and sector",
                          "Finding 3 — Three intervention types show significant effect",
                          "Finding 4 — Outcomes vary markedly across geographic contexts",
                          "Finding 5 — {audience} report high confidence in adoption"],
              "visual": "Data visualisation: regression plot and thematic findings matrix",
              "notes": "The findings are robust and consistent across sub-groups. The strong correlation in Finding 1 was replicated across all three geographic contexts, which strengthens our confidence in the result. The moderation effects are nuanced but actionable — they tell us which interventions work best for which contexts." },
        6:  { "title": "Analysis & Discussion",
              "bullets": ["Results align with — and extend — existing theoretical frameworks",
                          "Unexpected finding: negative moderation in large organisations",
                          "Practical implication: context-specific intervention design",
                          "Limitations: cross-sectional design, self-report bias",
                          "Future research: longitudinal study and causal inference"],
              "visual": "Annotated findings chart with theoretical framework overlay",
              "notes": "The discussion centres on three contributions. First, we extend existing theory by introducing a context-sensitivity dimension. Second, the unexpected negative moderation in large organisations challenges prevailing assumptions and warrants further investigation. Third, our framework provides practitioners with a decision-making tool." },
        7:  { "title": "Case Studies",
              "bullets": ["Case A — Early adoption in {industry}: 40% outcome improvement",
                          "Case B — Structural barriers and how they were overcome",
                          "Case C — Scaling from pilot to enterprise-wide deployment",
                          "Cross-case analysis reveals three success factors",
                          "Transferability assessed across different {audience} types"],
              "visual": "Three-panel case study summary cards with key metrics per case",
              "notes": "The three case studies were selected to represent maximum variation in context. Together they illustrate the full range of experiences — from highly successful adoption to significant structural challenges. The cross-case analysis identifies the common factors that distinguish success from struggle." },
        8:  { "title": "Theoretical Contributions",
              "bullets": ["Extends the {industry} framework with a new contextual dimension",
                          "Proposes the '{name} Model' for practitioner use",
                          "Challenges two widely-held assumptions in the literature",
                          "Introduces a validated 12-item measurement scale",
                          "Cited by 3 working papers currently under peer review"],
              "visual": "Conceptual model diagram showing the proposed theoretical framework",
              "notes": "The theoretical contributions are threefold. We extend an established framework, propose a new practitioner model, and introduce a validated measurement scale. The scale in particular fills a long-standing methodological gap and is already being adopted by other researchers in the field." },
        9:  { "title": "Practical Recommendations",
              "bullets": ["Recommendation 1 — Implement phased adoption roadmap",
                          "Recommendation 2 — Invest in {audience} capability building",
                          "Recommendation 3 — Establish cross-functional governance",
                          "Recommendation 4 — Measure outcomes against standardised scale",
                          "Recommendation 5 — Share learnings through community of practice"],
              "visual": "Recommendation priority matrix: Impact vs Implementation Effort",
              "notes": "The five recommendations are sequenced for implementation. Start with governance — it is the foundation. Capability building and phased adoption can then proceed in parallel. Standardised measurement ensures you can track progress and demonstrate ROI to stakeholders." },
        10: { "title": "Conclusion & Future Work",
              "bullets": ["Research confirms the significance of {industry} for {audience}",
                          "Three actionable interventions identified and validated",
                          "The '{name} Model' provides a replicable framework",
                          "Future work: longitudinal study, causal modelling, cross-sector",
                          "Full paper available — contact the research team for access"],
              "visual": "Conclusion summary card with QR code linking to full paper",
              "notes": "In conclusion, this research makes a meaningful contribution to both theory and practice. The findings are robust, the framework is actionable, and the recommendations are grounded in evidence. We welcome collaboration and are keen to pursue the longitudinal study as the natural next step." }
    },

    "general": {
        "label": "General Presentation",
        1:  { "title": "{name}",
              "bullets": ["A compelling presentation for {audience}",
                          "Exploring the future of {industry}",
                          "Clear thinking. Decisive action. Real impact."],
              "visual": "Bold title slide with strong visual and single-sentence summary",
              "notes": "Welcome, and thank you for joining. Today's presentation covers {name} — a topic of growing importance for {audience} in the {industry} space. I will take you through the context, the insights, and the path forward. My goal is to leave you with clarity and conviction." },
        2:  { "title": "Setting the Scene",
              "bullets": ["{industry} is at a critical inflection point",
                          "{audience} face mounting pressure to adapt and innovate",
                          "The old playbook no longer delivers the same returns",
                          "Those who act now will define the next decade"],
              "visual": "Industry trend visualization or contextual landscape overview",
              "notes": "Before diving into specifics, it helps to understand the broader context. {industry} is changing faster than at any point in recent history. The forces driving that change — technology, regulation, and shifting {audience} expectations — are not slowing down. The question is not whether to adapt, but how." },
        3:  { "title": "The Core Opportunity",
              "bullets": ["A $50B+ addressable opportunity hiding in plain sight",
                          "{audience} spend 40% of their time on low-value activities",
                          "Early movers are already capturing disproportionate value",
                          "The window for competitive advantage is open — but closing"],
              "visual": "Opportunity sizing chart with competitive landscape overview",
              "notes": "The opportunity is both large and urgent. {audience} currently waste significant time on activities that could be automated or eliminated. The organisations addressing this are pulling ahead rapidly. This presentation lays out a practical path to capturing that opportunity." },
        4:  { "title": "Our Approach",
              "bullets": ["{name} delivers a proven framework for {audience}",
                          "Built on three pillars: clarity, speed, and measurable impact",
                          "Designed to integrate with existing workflows seamlessly",
                          "Evidence-based methodology refined across 50+ engagements"],
              "visual": "Three-pillar framework diagram with approach overview",
              "notes": "Our approach is deliberately practical. We have refined it across dozens of engagements with {audience} in the {industry} space. The three-pillar model provides a clear structure that can be adapted to different contexts while maintaining a consistent core methodology." },
        5:  { "title": "How It Works",
              "bullets": ["Step 1 — Diagnose: assess current state against best practice",
                          "Step 2 — Design: co-create a tailored implementation roadmap",
                          "Step 3 — Deploy: execute with embedded support and governance",
                          "Step 4 — Measure: track outcomes against agreed KPIs",
                          "Step 5 — Scale: embed learnings and expand across the organisation"],
              "visual": "Five-step process flow diagram with timeline and deliverables",
              "notes": "The five-step process is designed to be both comprehensive and flexible. Each step has clear inputs, outputs, and decision points. The embedded support in the Deploy phase is where most value is created — it ensures momentum is maintained through the inevitable implementation challenges." },
        6:  { "title": "Value Delivered",
              "bullets": ["Average 35% reduction in time spent on manual processes",
                          "18% improvement in {audience} satisfaction scores",
                          "ROI typically realised within 6 months of deployment",
                          "90% of clients renew and expand scope in year two",
                          "Net Promoter Score of 74 across all engagements"],
              "visual": "Impact dashboard: time saved, satisfaction uplift, ROI timeline",
              "notes": "The value delivered is both tangible and measurable. The 35% time reduction translates directly into cost savings or redeployment of talent to higher-value activities. The 90% renewal rate is our most important metric — it demonstrates that clients see sustained value, not just short-term gains." },
        7:  { "title": "Proof Points",
              "bullets": ["Client A — 42% efficiency gain in {industry} operations",
                          "Client B — $2.4M annual savings from process automation",
                          "Client C — NPS improved from 34 to 71 in 9 months",
                          "Industry award: Best Innovation in {industry} 2024",
                          "Independent validation by leading research institution"],
              "visual": "Three-column case study summary with client logos and key metrics",
              "notes": "The proof points speak for themselves. Across a diverse set of {audience} clients we have consistently delivered results that exceed initial targets. The independent validation from a leading research institution gives stakeholders confidence that our methodology is rigorous and replicable." },
        8:  { "title": "Why Now",
              "bullets": ["Technology costs have fallen 80% — making adoption viable at scale",
                          "Regulatory tailwinds mandate change within 18 months",
                          "Competitor activity accelerating — first movers gain lasting advantage",
                          "Talent market shifting — {audience} demanding modern tools",
                          "Funding environment favours bold, well-timed initiatives"],
              "visual": "Urgency matrix or 'burning platform' visual with key forcing factors",
              "notes": "The timing question is critical. Several independent forcing factors are converging simultaneously: falling technology costs, regulatory pressure, and accelerating competitor activity. Organisations that act in the next 12 months will establish advantages that are genuinely difficult to replicate later." },
        9:  { "title": "The Path Forward",
              "bullets": ["Month 1–3: Discovery, alignment, and quick wins",
                          "Month 4–6: Core deployment and capability building",
                          "Month 7–9: Scale, measure, and iterate",
                          "Month 10–12: Full embedding and ROI realisation",
                          "Year 2+: Continuous improvement and ecosystem expansion"],
              "visual": "12-month implementation roadmap with quarterly milestones",
              "notes": "The path forward is clear and structured. We deliberately front-load quick wins in months one to three — this builds internal confidence and momentum. The core deployment phase is the most intensive, but by month six {audience} are already seeing measurable improvements in their day-to-day experience." },
        10: { "title": "Summary & Call to Action",
              "bullets": ["{industry} is changing — {audience} must adapt now or fall behind",
                          "{name} provides the clearest, fastest path to meaningful impact",
                          "Proven methodology · measurable ROI · world-class support",
                          "Next step: schedule a 30-minute discovery conversation",
                          "The best time to start was yesterday. The second best time is today."],
              "visual": "Bold closing slide with single call-to-action and contact details",
              "notes": "To close: the case for action is clear. {industry} is evolving, {audience} expectations are rising, and the window for competitive advantage is open. {name} offers a proven, practical path to capturing that opportunity. I would love to continue this conversation — let us schedule 30 minutes to explore what this could look like for your specific context." }
    }
}

SLIDE_STRUCTURE = [
    "Title Slide", "Problem / Context", "Market Opportunity",
    "Solution / Approach", "Product / How It Works", "Business Model / Value",
    "Traction / Proof Points", "Competitive Landscape", "Go-to-Market / Roadmap",
    "Team & Closing"
]


def detect_context(prompt: str) -> dict:
    p = prompt.lower()

    # Detect deck type
    if any(w in p for w in ["investor", "pitch", "fund", "seed", "venture", "startup", "raise", "valuation"]):
        deck_type = "startup"
    elif any(w in p for w in ["research", "academic", "study", "paper", "university", "thesis", "findings", "methodology"]):
        deck_type = "academic"
    elif any(w in p for w in ["review", "quarterly", "annual", "board", "executive", "strategy", "business review", "kpi"]):
        deck_type = "business"
    else:
        deck_type = "general"

    # Detect industry
    industry_map = {
        "healthcare": ["health", "medical", "clinic", "hospital", "doctor", "patient", "pharma", "wellness"],
        "fintech": ["finance", "bank", "payment", "invest", "loan", "insurance", "crypto", "fintech"],
        "education": ["edu", "learn", "school", "student", "teach", "course", "university", "training"],
        "e-commerce": ["retail", "shop", "store", "ecommerce", "product", "sell", "marketplace"],
        "foodtech": ["food", "restaurant", "delivery", "meal", "kitchen", "recipe", "catering"],
        "proptech": ["real estate", "property", "home", "rent", "house", "apartment", "proptech"],
        "HR tech": ["hr", "recruit", "hire", "employee", "workforce", "talent", "payroll"],
        "marketing tech": ["marketing", "advertis", "brand", "social media", "content", "seo"],
        "legaltech": ["legal", "law", "contract", "compliance", "litigation"],
        "logistics": ["logistics", "supply chain", "shipping", "warehouse", "delivery"],
        "cleantech": ["energy", "solar", "sustainab", "green", "climate", "carbon"],
        "fitness tech": ["fit", "gym", "workout", "sport", "wellness", "health"],
        "AI / ML": ["ai", "machine learning", "data", "automat", "chatbot", "llm", "model"],
        "SaaS": ["saas", "software", "platform", "app", "tool", "dashboard"],
        "travel tech": ["travel", "hotel", "flight", "booking", "trip", "tourism"],
    }
    industry = "technology"
    for ind, keywords in industry_map.items():
        if any(k in p for k in keywords):
            industry = ind
            break

    # Detect audience
    audience_map = {
        "startup founders": ["startup", "founder", "entrepreneur"],
        "investors": ["investor", "vc", "fund", "portfolio"],
        "enterprise teams": ["enterprise", "corporate", "fortune 500"],
        "small businesses": ["small business", "smb", "local business"],
        "students": ["student", "graduate", "undergraduate"],
        "educators": ["teacher", "educator", "professor", "academic"],
        "healthcare professionals": ["doctor", "clinician", "nurse", "healthcare professional"],
        "developers": ["developer", "engineer", "programmer", "coder"],
        "designers": ["designer", "creative", "ux", "ui"],
        "remote workers": ["remote", "freelancer", "distributed team"],
        "executives": ["executive", "ceo", "cto", "board", "c-suite"],
        "marketers": ["marketer", "growth", "demand gen", "brand"],
    }
    audience = "professionals"
    for aud, keywords in audience_map.items():
        if any(k in p for k in keywords):
            audience = aud
            break

    # Generate name
    words = re.sub(r'[^\w\s\-&]', '', prompt).strip().split()
    stop = {"a","an","the","for","and","or","to","of","in","on","at","by","is","are","that","this","with","from","build","create","make","develop","launch"}
    key_words = [w.capitalize() for w in words if w.lower() not in stop][:3]
    if key_words:
        name = " ".join(key_words)
    else:
        name = " ".join(w.capitalize() for w in words[:3])

    return {"name": name, "industry": industry, "audience": audience, "deck_type": deck_type}


def fill(text: str, ctx: dict) -> str:
    for k, v in ctx.items():
        text = text.replace("{" + k + "}", v)
    return text


def generate_slides(prompt: str, tone: str) -> list:
    ctx = detect_context(prompt)
    deck_type = ctx["deck_type"]

    # tone override
    if tone == "analytical" and deck_type == "startup":
        deck_type = "business"
    elif tone == "bold" and deck_type not in ("startup",):
        deck_type = "startup"

    tmpl = TEMPLATES[deck_type]
    slides = []
    for i in range(1, 11):
        s = tmpl[i]
        slides.append({
            "slideNumber": i,
            "title": fill(s["title"], ctx),
            "bullets": [fill(b, ctx) for b in s["bullets"]],
            "suggestedVisual": fill(s["visual"], ctx),
            "speakerNotes": fill(s["notes"], ctx),
            "structure": SLIDE_STRUCTURE[i - 1],
            "deckType": tmpl["label"],
        })
    return slides


# ─────────────────────────────────────────────────────────────
#  ROUTES
# ─────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
def generate():
    data = request.get_json()
    prompt = (data.get("prompt") or "").strip()
    tone   = (data.get("tone")   or "visionary").strip()
    if not prompt:
        return jsonify({"error": "Please describe your idea or topic."}), 400
    try:
        slides = generate_slides(prompt, tone)
        return jsonify({"slides": slides})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/export", methods=["POST"])
def export_pptx():
    data       = request.get_json()
    slides_data = data.get("slides", [])
    title       = data.get("title", "PitchGen Deck")
    if not slides_data:
        return jsonify({"error": "No slides to export."}), 400
    prs = build_pptx(slides_data)
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    safe = re.sub(r"[^\w\s-]", "", title)[:40].strip().replace(" ", "_")
    return send_file(buf, as_attachment=True,
                     download_name=f"{safe}_PitchDeck.pptx",
                     mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")


# ─────────────────────────────────────────────────────────────
#  PPTX BUILDER
# ─────────────────────────────────────────────────────────────

C_NAVY   = RGBColor(0x1E, 0x1B, 0x4B)
C_PURPLE = RGBColor(0x53, 0x4A, 0xB7)
C_GOLD   = RGBColor(0xF5, 0xC5, 0x18)
C_WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT  = RGBColor(0xF4, 0xF3, 0xFF)
C_MUTED  = RGBColor(0x6B, 0x72, 0x80)
C_CARD   = RGBColor(0xEE, 0xED, 0xFE)
C_CBORD  = RGBColor(0xAF, 0xA9, 0xEC)
W = Inches(13.33)
H = Inches(7.5)


def bg(slide, color):
    f = slide.background.fill; f.solid(); f.fore_color.rgb = color


def tb(slide, text, l, t, w, h, size=16, bold=False, color=C_WHITE,
       align=PP_ALIGN.LEFT, italic=False, name="Inter"):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf  = box.text_frame; tf.word_wrap = True
    p   = tf.paragraphs[0]; p.alignment = align
    r   = p.add_run(); r.text = text
    r.font.name = name; r.font.size = Pt(size)
    r.font.bold = bold; r.font.color.rgb = color; r.font.italic = italic


def rect(slide, l, t, w, h, fill, line=None):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if line: s.line.color.rgb = line
    else: s.line.fill.background()


def title_slide(prs, s):
    sl = prs.slides.add_slide(prs.slide_layouts[6]); bg(sl, C_NAVY)
    # Left accent bar
    rect(sl, Inches(0), Inches(0), Inches(0.15), H, C_PURPLE)
    # Glow circle background
    rect(sl, Inches(7), Inches(1.5), Inches(5.5), Inches(4.5), RGBColor(0x2D, 0x27, 0x7A))
    # Slide label
    tb(sl, "PITCH DECK", Inches(0.4), Inches(0.3), Inches(6), Inches(0.4),
       size=9, color=C_CBORD)
    # Main title
    tb(sl, s["title"], Inches(0.4), Inches(1.8), Inches(6.5), Inches(2),
       size=38, bold=True, color=C_WHITE)
    # Tagline
    if s.get("bullets"):
        tb(sl, s["bullets"][0], Inches(0.4), Inches(4.0), Inches(6.5), Inches(0.7),
           size=16, color=C_GOLD, italic=True)
    # Deck type pill
    tb(sl, s.get("deckType", "Presentation"), Inches(0.4), Inches(5.2),
       Inches(3), Inches(0.5), size=11, color=C_CBORD)
    sl.notes_slide.notes_text_frame.text = s.get("speakerNotes", "")


def content_slide(prs, s):
    sl = prs.slides.add_slide(prs.slide_layouts[6]); bg(sl, C_LIGHT)
    # Header band
    rect(sl, Inches(0), Inches(0), W, Inches(1.2), C_PURPLE)
    # Slide number badge
    rect(sl, Inches(0.3), Inches(0.28), Inches(0.55), Inches(0.55), C_NAVY)
    tb(sl, str(s["slideNumber"]), Inches(0.3), Inches(0.25), Inches(0.55), Inches(0.6),
       size=14, bold=True, color=C_GOLD, align=PP_ALIGN.CENTER)
    # Structure label
    tb(sl, s.get("structure","").upper(), Inches(6.5), Inches(0.08),
       Inches(6.5), Inches(0.4), size=8, color=C_GOLD, align=PP_ALIGN.RIGHT)
    # Title
    tb(sl, s["title"], Inches(1.05), Inches(0.2), Inches(11.5), Inches(0.8),
       size=24, bold=True, color=C_WHITE)
    # Bullets as cards
    bullets = s.get("bullets", [])
    cols  = 2 if len(bullets) >= 3 else 1
    cw    = Inches(5.9) if cols == 2 else Inches(12.0)
    gap   = Inches(0.25)
    ch    = Inches(1.5)
    sx    = Inches(0.55)
    sy    = Inches(1.4)
    for i, b in enumerate(bullets):
        col = i % cols; row = i // cols
        x = sx + col * (cw + gap)
        y = sy + row * (ch + Inches(0.18))
        rect(sl, x, y, cw, ch, C_CARD, C_CBORD)
        # Number dot
        rect(sl, x + Inches(0.14), y + Inches(0.16), Inches(0.32), Inches(0.32), C_PURPLE)
        tb(sl, str(i+1), x + Inches(0.14), y + Inches(0.13), Inches(0.32), Inches(0.38),
           size=11, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        tb(sl, b, x + Inches(0.58), y + Inches(0.1), cw - Inches(0.75), ch - Inches(0.2),
           size=12, color=C_NAVY)
    # Visual hint at bottom
    vis = s.get("suggestedVisual", "")
    if vis:
        tb(sl, f"💡 {vis}", Inches(0.55), Inches(6.85), Inches(12), Inches(0.45),
           size=9, color=C_MUTED, italic=True)
    sl.notes_slide.notes_text_frame.text = s.get("speakerNotes", "")


def closing_slide(prs, s):
    sl = prs.slides.add_slide(prs.slide_layouts[6]); bg(sl, C_NAVY)
    rect(sl, Inches(0), Inches(0), W, Inches(0.1), C_PURPLE)
    rect(sl, Inches(0), H - Inches(0.1), W, Inches(0.1), C_GOLD)
    # Slide number
    rect(sl, Inches(0.4), Inches(0.28), Inches(0.55), Inches(0.55), C_PURPLE)
    tb(sl, str(s["slideNumber"]), Inches(0.4), Inches(0.25), Inches(0.55), Inches(0.6),
       size=14, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(sl, s["title"], Inches(1.15), Inches(0.22), Inches(11.5), Inches(0.75),
       size=26, bold=True, color=C_WHITE)
    # Divider
    rect(sl, Inches(1.15), Inches(1.15), Inches(11.0), Inches(0.05), C_PURPLE)
    y = Inches(1.38)
    for b in s.get("bullets", []):
        rect(sl, Inches(1.15), y + Inches(0.14), Inches(0.1), Inches(0.1), C_GOLD)
        tb(sl, b, Inches(1.42), y, Inches(10.8), Inches(0.65), size=14, color=C_WHITE)
        y += Inches(0.75)
    sl.notes_slide.notes_text_frame.text = s.get("speakerNotes", "")


def dark_slide(prs, s):
    sl = prs.slides.add_slide(prs.slide_layouts[6]); bg(sl, C_NAVY)
    rect(sl, Inches(0), Inches(0), W, Inches(0.08), C_PURPLE)
    rect(sl, Inches(0.4), Inches(0.25), Inches(0.55), Inches(0.55), C_PURPLE)
    tb(sl, str(s["slideNumber"]), Inches(0.4), Inches(0.22), Inches(0.55), Inches(0.6),
       size=14, bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(sl, s.get("structure","").upper(), Inches(6.5), Inches(0.08),
       Inches(6.5), Inches(0.4), size=8, color=C_GOLD, align=PP_ALIGN.RIGHT)
    tb(sl, s["title"], Inches(1.15), Inches(0.18), Inches(11.5), Inches(0.72),
       size=26, bold=True, color=C_WHITE)
    rect(sl, Inches(1.15), Inches(1.1), Inches(11.0), Inches(0.05), C_PURPLE)
    y = Inches(1.32)
    for b in s.get("bullets", []):
        rect(sl, Inches(1.15), y + Inches(0.14), Inches(0.1), Inches(0.1), C_CBORD)
        tb(sl, b, Inches(1.42), y, Inches(10.8), Inches(0.65), size=14, color=C_WHITE)
        y += Inches(0.75)
    vis = s.get("suggestedVisual", "")
    if vis:
        tb(sl, f"💡 {vis}", Inches(1.15), Inches(6.85), Inches(11.5), Inches(0.45),
           size=9, color=C_CBORD, italic=True)
    sl.notes_slide.notes_text_frame.text = s.get("speakerNotes", "")


def build_pptx(slides_data):
    prs = Presentation()
    prs.slide_width  = W
    prs.slide_height = H
    for s in slides_data:
        n = s.get("slideNumber", 1)
        if   n == 1:  title_slide(prs, s)
        elif n == 2:  dark_slide(prs, s)
        elif n == 10: closing_slide(prs, s)
        else:         content_slide(prs, s)
    return prs


if __name__ == "__main__":
    app.run(debug=True, port=5000)
