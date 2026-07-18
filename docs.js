const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageNumber, PageBreak, Header, Footer, TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

const BRAND_BLUE = "1F4E79";
const ACCENT = "2E75B6";
const LIGHT_BLUE = "D6E4F0";
const MEDIUM_BLUE = "BDD7EE";
const DARK_TEXT = "1A1A1A";
const SUBHEAD_GRAY = "404040";
const LIGHT_GRAY = "F5F5F5";
const RED = "C00000";
const GREEN = "375623";
const AMBER = "7F6000";

const cellBorder = { style: BorderStyle.SINGLE, size: 1, color: "C9C9C9" };
const cellBorders = { top: cellBorder, bottom: cellBorder, left: cellBorder, right: cellBorder };
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 480, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 4 } },
    children: [new TextRun({ text, bold: true, size: 36, color: BRAND_BLUE, font: "Arial" })]
  });
}

function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 320, after: 100 },
    children: [new TextRun({ text, bold: true, size: 28, color: ACCENT, font: "Arial" })]
  });
}

function h3(text) {
  return new Paragraph({
    spacing: { before: 200, after: 60 },
    children: [new TextRun({ text, bold: true, size: 24, color: SUBHEAD_GRAY, font: "Arial" })]
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 60 },
    children: [new TextRun({ text, size: 22, font: "Arial", color: DARK_TEXT, ...opts })]
  });
}

function callout(text, color = LIGHT_BLUE) {
  return new Paragraph({
    spacing: { before: 120, after: 120 },
    indent: { left: 360, right: 360 },
    shading: { fill: color, type: ShadingType.CLEAR },
    border: { left: { style: BorderStyle.SINGLE, size: 20, color: ACCENT } },
    children: [new TextRun({ text, size: 22, font: "Arial", color: DARK_TEXT, italics: true })]
  });
}

function bullet(text, bold_prefix = null) {
  const children = [];
  if (bold_prefix) {
    children.push(new TextRun({ text: bold_prefix + " ", bold: true, size: 22, font: "Arial", color: DARK_TEXT }));
  }
  children.push(new TextRun({ text: bold_prefix ? text : text, size: 22, font: "Arial", color: DARK_TEXT }));
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 40 },
    children
  });
}

function space() {
  return new Paragraph({ spacing: { before: 60, after: 60 }, children: [new TextRun("")] });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function kpiTable(items) {
  // items = [{label, value, note}]
  const cols = items.length;
  const colW = Math.floor(9360 / cols);
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: items.map(() => colW),
    rows: [
      new TableRow({
        children: items.map(item => new TableCell({
          borders: noBorders,
          width: { size: colW, type: WidthType.DXA },
          shading: { fill: BRAND_BLUE, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 200, right: 200 },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.value, bold: true, size: 48, font: "Arial", color: "FFFFFF" })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.label, size: 18, font: "Arial", color: "BDD7EE" })] }),
            item.note ? new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: item.note, size: 16, font: "Arial", color: "9DC3E6", italics: true })] }) : new Paragraph({ children: [] })
          ]
        }))
      })
    ]
  });
}

function twoColTable(headers, rows, colWidths = [3120, 3120, 3120]) {
  const totalW = colWidths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: totalW, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [
      new TableRow({
        tableHeader: true,
        children: headers.map((h, i) => new TableCell({
          borders: cellBorders,
          width: { size: colWidths[i], type: WidthType.DXA },
          shading: { fill: BRAND_BLUE, type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, size: 20, font: "Arial", color: "FFFFFF" })] })]
        }))
      }),
      ...rows.map((row, ri) => new TableRow({
        children: row.map((cell, ci) => new TableCell({
          borders: cellBorders,
          width: { size: colWidths[ci], type: WidthType.DXA },
          shading: { fill: ri % 2 === 0 ? "FFFFFF" : LIGHT_GRAY, type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 120, right: 120 },
          children: [new Paragraph({ children: [new TextRun({ text: cell, size: 20, font: "Arial", color: DARK_TEXT })] })]
        }))
      }))
    ]
  });
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } }]
      }
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: BRAND_BLUE },
        paragraph: { spacing: { before: 480, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: ACCENT },
        paragraph: { spacing: { before: 320, after: 100 }, outlineLevel: 1 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 1 } },
            children: [
              new TextRun({ text: "eBUDDY — INVESTOR-GRADE MARKET ANALYSIS", size: 18, font: "Arial", color: ACCENT }),
              new TextRun({ text: "  |  STRICTLY CONFIDENTIAL  |  June 2026", size: 18, font: "Arial", color: "888888" })
            ]
          })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            border: { top: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 1 } },
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
            children: [
              new TextRun({ text: "Prepared for Internal Strategic Review  |  Not for External Distribution", size: 16, font: "Arial", color: "888888" }),
              new TextRun({ text: "\tPage ", size: 16, font: "Arial", color: "888888" }),
              new TextRun({ children: [new PageNumber()], size: 16, font: "Arial", color: "888888" })
            ]
          })
        ]
      })
    },
    children: [

      // ─── COVER PAGE ────────────────────────────────────────────────
      space(), space(), space(), space(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 0 },
        children: [new TextRun({ text: "eBUDDY", bold: true, size: 96, font: "Arial", color: BRAND_BLUE })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 80, after: 0 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT, space: 8 } },
        children: [new TextRun({ text: "Recommerce Marketplace — India", size: 32, font: "Arial", color: ACCENT })]
      }),
      space(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "INVESTOR-GRADE STRATEGIC MARKET ANALYSIS", bold: true, size: 36, font: "Arial", color: BRAND_BLUE })]
      }),
      space(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Prepared in the Style of a McKinsey/BCG/Tier-1 VC Report", size: 22, font: "Arial", color: "888888", italics: true })]
      }),
      space(), space(),
      kpiTable([
        { label: "India Refurb Market (2025)", value: "$14.1B", note: "Electronics" },
        { label: "India CAGR (2025–2035)", value: "13.2%", note: "Smartphones: 19.5%" },
        { label: "Global Market (2024)", value: "$80B+", note: "Smartphones alone" },
        { label: "Cashify Revenue FY24", value: "~₹1,000Cr", note: "Loss-making" }
      ]),
      space(), space(),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "June 2026  |  Version 1.0  |  For Internal Use Only", size: 18, font: "Arial", color: "888888" })]
      }),
      pageBreak(),

      // ─── EXECUTIVE SUMMARY ─────────────────────────────────────────
      h1("EXECUTIVE SUMMARY"),
      callout("Bottom line up front: The eBuddy marketplace concept is directionally sound but strategically incomplete. The India recommerce market is real, fast-growing, and structurally under-served. However, a pure listing marketplace without a differentiated trust mechanism, proprietary supply pipeline, or a unique moat will struggle to survive, let alone scale. This report provides a brutally honest analysis, a clear risk map, and a recommended path to a defensible ₹1,000+ crore business."),
      space(),
      body("The refurbished electronics market in India is experiencing a structural, not cyclical, shift. Rising flagship device prices, 5G upgrade cycles, environmental consciousness, and digital payment penetration are converging to create a generational opportunity. India had 24 million refurbished smartphone sales in 2024 and is the world's fastest-growing market at a projected 19.5% CAGR through 2034."),
      space(),
      body("Yet the market is plagued by persistent trust deficits, inconsistent device grading, opaque pricing, and abysmal warranty execution. The leading incumbent — Cashify — approaches ₹1,000 crore in revenue but remains loss-making after 15 years and $140M in funding, having been forced to abandon its original marketplace model for an inventory-heavy full-stack approach. This is the cautionary tale that eBuddy must study, not emulate."),
      space(),
      body("The Back Market model — a curated, asset-light marketplace with vetted sellers, standardised grading, and rigid quality enforcement — represents the superior global archetype. Back Market reached $2.8B GMV in 2024, achieved global profitability, and did so without owning a single device. This is the model eBuddy should study, localise, and execute with Indian-market precision."),

      pageBreak(),

      // ─── SECTION 1: MARKET ANALYSIS ───────────────────────────────
      h1("1. MARKET ANALYSIS"),

      h2("1.1 Global Market Size & Growth"),
      body("The global refurbished smartphone market was valued at approximately $80–82 billion in 2024 and is projected to reach $256–259 billion by 2034, growing at a CAGR of 12.1–12.4% over the decade. In volume terms, over 320 million used and refurbished smartphones were sold globally in 2024, representing roughly 28% of all smartphone transactions. By 2030, volumes are projected to reach 430 million units."),
      space(),
      kpiTable([
        { label: "Global Refurb Smartphones (2024)", value: "$80B+", note: "Market Value" },
        { label: "Projected 2034", value: "$259B", note: "CAGR: 12.4%" },
        { label: "Units Sold Globally (2024)", value: "320M+", note: "28% of all phones" },
        { label: "APAC Growth Share", value: "45%", note: "Incremental 2026–30" }
      ]),
      space(),
      body("The broader used and refurbished mobile phone market (including non-certified, peer-to-peer) stood at an estimated $42–65 billion in 2025 depending on the research scope, underscoring that this is not a niche — it is a mainstream consumer category."),
      space(),

      h2("1.2 Indian Market Size & Growth"),
      body("India is the world's fastest-growing refurbished smartphone market. Key data points:"),
      bullet("The India refurbished electronics market was estimated at $12.46 billion in 2024, growing to $14.11 billion in 2025 and projected to reach $48.75 billion by 2035 at a 13.2% CAGR."),
      bullet("The refurbished smartphone segment specifically is expected to grow at a 19.5% CAGR through 2034 — the highest of any major country globally."),
      bullet("India had approximately 24 million refurbished smartphone sales in 2024, making it one of the top three markets globally."),
      bullet("However, a significant supply-demand imbalance exists. An estimated 100–125 million devices are eligible to enter the second-hand market annually, but only 20 million get traded — and of those, only 1 million get formally refurbished. The informal market dominates."),
      bullet("Unit volumes actually dipped 5–7% in 2025 due to supply constraints, even as revenue at incumbents like Cashify continued growing — indicating a shift toward premium, higher-ASP devices."),
      space(),

      h2("1.3 Consumer Trends Driving Recommerce"),
      body("Six structural forces are driving this market, and they are compounding:"),
      bullet("Price inflation of new flagships", "Flagship price pressure:"),
      body("Premium smartphones now routinely exceed ₹1 lakh (iPhone 16 Pro Max: ~$1,400). Certified refurbished alternatives offer 30–50% savings, making this a rational, not compromise, purchase for a growing middle class."),
      bullet("5G upgrade cycle creating premium supply", "Supply windfall:"),
      body("The 5G rollout is generating millions of nearly-new, high-spec 4G devices entering the secondary market. These are 1–2 year old phones with strong consumer appeal."),
      bullet("Shifting consumer perception", "Generational shift:"),
      body("Over 40% of Gen Z and millennial buyers globally have switched to refurbished devices. Refurbished is no longer stigmatised — it is increasingly seen as the smart, sustainable choice."),
      bullet("Sustainability and e-waste awareness", "ESG tailwind:"),
      body("Environmental savings of ~60kg CO2 per refurbished device are resonating. India's e-waste volumes are massive, with only ~12.8% properly recycled — creating regulatory and social pressure to formalise the market."),
      bullet("Digital financial infrastructure", "UPI / BNPL enablement:"),
      body("India's UPI payments ecosystem and the rise of BNPL (buy now, pay later) are dramatically reducing friction in refurbished device purchases, especially in Tier 2 and 3 cities."),
      bullet("Warranty-backed demand growth", "Quality expectations rising:"),
      body("Warranty-backed purchases rose 18% year-over-year globally. Indian consumers are actively avoiding unverified devices and moving toward certified, warranted options — a direct market-creation opportunity."),
      space(),

      h2("1.4 Fastest-Growing Segments"),
      twoColTable(
        ["Category", "Growth Driver", "Strategic Priority"],
        [
          ["Refurbished iPhones", "Aspirational demand; Pro variants now outpacing base models in secondary market share", "Very High"],
          ["5G Refurbished Devices", "Supply wave from 5G upgrades; only viable 5G path for budget buyers", "High"],
          ["Refurbished Laptops", "AI hardware upgrade cycle flooding market with near-new enterprise devices", "High"],
          ["Premium Refurb (>₹30K)", "Fastest-growing price band; higher margins, lower returns", "High"],
          ["Enterprise B2B", "Corporate cost cuts + ESG mandates; largely untapped", "Very High"],
          ["Tier 2/3 City Expansion", "Under-served but high aspiration; digital payment penetration accelerating", "High"]
        ],
        [3120, 4320, 1920]
      ),

      pageBreak(),

      // ─── SECTION 2: COMPETITIVE LANDSCAPE ─────────────────────────
      h1("2. COMPETITIVE LANDSCAPE"),
      callout("Critical observation: No player in India has fully solved the trust problem. Every incumbent has a fatal gap that a well-designed marketplace can exploit. The opportunity is not in competing on GMV — it is in out-executing on quality, transparency, and experience."),
      space(),

      h2("2.1 Cashify"),
      h3("The cautionary tale every recommerce founder must study."),
      body("Cashify (formerly ReGlobe) has raised $140M, has 30M app users, 120+ stores in 45 cities, and posted ~₹955–1,000 crore revenue in FY24. Yet it has never been profitable."),
      bullet("Business model: Originally a C2B marketplace (consumer sells to Cashify). Pivoted to full-stack inventory ownership after realising the margin and trust advantages. Now buys, refurbishes, and sells under its PhonePro brand."),
      bullet("Revenue model: Spread between buy and sell price (buy-refurb-sell). PhonePro contributes ~20% of revenue."),
      bullet("Strength: Largest collection network in India, OEM partnerships (Xiaomi, Samsung, Amazon, Apple), brand ambassador investment (Rajkummar Rao, Rashmika Mandanna), Google partnership (Pixel trade-in)."),
      bullet("Fatal weakness: Loss-making at scale after 15 years. Its full-stack model is capital intensive. Quality consistency across its massive volume is impossible to maintain. Customer complaints about grading inconsistency are widespread. Its IPO ambitions (FY28) require profitability it has not demonstrated."),
      bullet("What it's missing: A trust layer that scales without inventory. Cashify's answer to 'trust' is 'we own the phone' — but that doesn't scale to ₹10,000 crore. A marketplace model with enforced quality standards is the answer Cashify gave up on too early."),
      space(),

      h2("2.2 Back Market (Global Benchmark)"),
      body("Back Market is the clearest proof point that a marketplace model — not inventory ownership — is the right architecture for recommerce at scale."),
      bullet("Business model: Pure marketplace. 2,700+ vetted professional refurbishers. Zero inventory. 25-point inspection standards enforced on sellers."),
      bullet("Revenue model: 10% commission on all sales + €50/month seller fee + 2% consumer service fee + warranty/insurance revenue share. 68% from seller commissions, 14% from consumer fees, 18% from add-ons."),
      bullet("Scale: $2.8B GMV in 2024. $415M revenue. 17 million customers in 17 markets. First year of global profitability in 2025. €3B+ GMV projected for 2025."),
      bullet("Key insight for eBuddy: Back Market is not in India. The Indian market is structurally similar to France in 2014 when Back Market launched. The same thesis applies: organised, trust-certified marketplace, zero inventory, professional seller network."),
      bullet("What it's missing in India context: Back Market's European model assumes a mature refurbisher ecosystem. India's refurbishers are fragmented, inconsistent, and largely informal. A localised version must solve supply-side quality first."),
      space(),

      h2("2.3 Amazon Renewed & Flipkart Refurbished"),
      bullet("Business model: Marketplace listings within existing e-commerce platforms. Amazon Renewed vets sellers and enforces quality standards. Flipkart's Yaantra subsidiary (B2B wholesale) feeds Flipkart's refurb listings."),
      bullet("Strength: Massive existing customer trust, logistics infrastructure, payment systems, and return policies. No new customer acquisition problem."),
      bullet("Fatal weakness: Refurbished is not their core business. Quality standards enforcement is inconsistent. Grading is opaque — 'Amazon Renewed' means different things from different sellers. Customer service for refurbished disputes is poor. They will never build a specialised, recommerce-native experience."),
      bullet("Opportunity: eBuddy can be the specialised, category-native alternative — the way Booking.com beat Hotels.com by focusing exclusively on one category."),
      space(),

      h2("2.4 ReFit Global"),
      bullet("Business model: B2B refurbisher. Sources exchange phones from Flipkart/Amazon, refurbishes, and supplies to distributors/retailers across India. Launched B2C in 2023 via RefitGlobal.com."),
      bullet("Scale: ~₹200 crore revenue FY23. Targets ₹350–425 crore by FY24. Bootstrapped. 15 lakh+ devices sold. 47-point quality check."),
      bullet("Strength: Strong supply-side operations, Tier 2/3 distribution reach, deep OEM relationship with Flipkart and Amazon as source partner."),
      bullet("Weakness: B2C is nascent. Consumer trust in the ReFit brand is limited. No consumer app. Very thin marketing."),
      bullet("Strategic note for eBuddy: ReFit is a potential supply partner, not a primary competitor. They have supply; eBuddy would bring demand."),
      space(),

      h2("2.5 Yaantra"),
      bullet("Business model: B2B wholesale marketplace for refurbished, unboxed, and pre-owned phones. Supplies retail stores across India."),
      bullet("Strength: Massive B2B volume, pan-India retailer network, Flipkart affiliation."),
      bullet("Weakness: Zero consumer brand. Retail-focused. End consumers have no direct access to its quality standards. Another potential eBuddy supply partner."),
      space(),

      h2("2.6 ControlZ"),
      bullet("Business model: D2C refurbished phone brand. Focus on quality, cosmetic refurbishment, transparent grading. Recently launched refurbished iPhone 14 line."),
      bullet("Strength: Strong brand positioning around quality. Younger audience. Good social media presence."),
      bullet("Weakness: Limited scale, limited SKU range, high dependence on iPhones. Not a marketplace — can't scale without inventory."),
      space(),

      h2("2.7 Competitive Gap Summary"),
      twoColTable(
        ["Player", "Fatal Gap", "eBuddy Opportunity"],
        [
          ["Cashify", "Loss-making, cannot scale inventory model profitably", "Asset-light marketplace with enforced quality"],
          ["Amazon Renewed", "Recommerce not core; inconsistent standards", "Category-native trust & specialisation"],
          ["Flipkart/Yaantra", "B2B only; no consumer experience", "B2C curated marketplace they can't build"],
          ["ReFit Global", "B2C brand-new; no consumer acquisition engine", "Partner for supply; eBuddy provides demand"],
          ["ControlZ", "Inventory model; limited scale", "Marketplace listing partner"],
          ["Back Market", "Not in India", "The exact model to replicate, localised"]
        ],
        [2340, 3510, 3510]
      ),

      pageBreak(),

      // ─── SECTION 3: MARKET GAPS ────────────────────────────────────
      h1("3. MARKET GAPS — THE REAL OPPORTUNITIES"),
      callout("This is the most important section. Do not read this as a list of features. Read it as a map of moats. Every gap below is a sustainable competitive advantage if solved correctly."),
      space(),

      h2("3.1 The Grading Standardisation Crisis"),
      body("This is the single largest unsolved problem in Indian recommerce. Today, 'Grade A' means something different on Cashify, Amazon Renewed, OLX, and a local store. There is no RBI for recommerce grading. A buyer purchasing a 'Grade A' phone from two different sources gets completely different experiences."),
      body("Back Market's solution: Enforce a universal grading rubric across all sellers. Penalise deviations. Publish seller scorecards publicly. eBuddy can do the same — and go further with AI-assisted grading verification (photo analysis, diagnostic report upload requirements)."),
      callout("Market evidence: Consumer surveys show that 65% of refurbished buyers expect a warranty, and satisfaction rates for refurbished (89%) vastly exceed used/unverified (76%). The gap is trust, not product quality. Standardised grading closes that gap."),
      space(),

      h2("3.2 The Warranty Execution Failure"),
      body("Every major player offers warranties. Almost none execute them well. Cashify's warranty claims process is widely criticised in consumer forums. Amazon Renewed pushes warranty claims to individual sellers. ControlZ has limited service network. The industry promises warranties; it routinely fails to deliver them."),
      body("The opportunity is not to offer a better warranty — it is to operationally deliver on the warranty. eBuddy can do this by: (1) requiring all marketplace sellers to maintain warranty service infrastructure, (2) partnering with pan-India repair networks (iCare, authorized service centres), (3) building a claims resolution SLA enforced with seller penalties and buyer compensation."),
      space(),

      h2("3.3 Device History Reports — The CARFAX Moment"),
      body("In the US used car market, CARFAX transformed trust by providing verified vehicle history reports. No such equivalent exists for smartphones in India. Is this device stolen? Was it water-damaged? How many repair cycles? What is the battery cycle count?"),
      body("eBuddy can partner with CEIR (Central Equipment Identity Register, Government of India), IMEI check providers, and diagnostic API providers to build device history reports. This is a defensible, proprietary data asset that becomes more valuable with scale."),
      callout("This is a moat. It is data-intensive, requires API partnerships, and creates network effects. A competitor cannot replicate it in six months."),
      space(),

      h2("3.4 The B2B/Enterprise Segment — Completely Ignored"),
      body("The corporate sector contributed $4.98 billion to India's refurbished electronics market in 2024 and is projected to grow to $19.5 billion by 2035. Yet no Indian recommerce startup has built a dedicated B2B enterprise offering. Corporate buyers have different needs: bulk procurement, device management software compatibility, extended warranties, data sanitisation certification, and invoice/GST compliance."),
      body("eBuddy could build an enterprise portal alongside its consumer marketplace — same supply network, radically higher AOV, and sticky B2B contracts that generate predictable revenue."),
      space(),

      h2("3.5 The Student / Education Market"),
      body("India has 40+ million higher education students and 250+ million school students. Post-COVID, the need for affordable laptops and smartphones for education is structurally permanent. No recommerce platform has built a purpose-designed student marketplace with education verification, EMI integration, and academic institution partnerships."),
      body("eBuddy could partner with universities, coaching institutes, and state governments to create a verified student recommerce channel. This is a recurring, seasonal demand cycle with high retention."),
      space(),

      h2("3.6 Financing & BNPL Integration"),
      body("The refurbished segment's natural buyer is price-sensitive. Yet BNPL (buy now, pay later) and device financing are almost non-existent in Indian recommerce. New phone buyers routinely access 0% EMI through brand partnerships. Refurbished buyers largely cannot."),
      body("eBuddy can partner with BNPL providers (ZestMoney successor, LazyPay, Bajaj Finserv, KreditBee) to offer EMI on refurbished devices. This expands the addressable buyer base by making ₹25,000 devices accessible at ₹2,000/month — a completely different purchasing decision."),
      space(),

      h2("3.7 The Upgrade Programme — Circular Subscription"),
      body("Apple's iPhone Upgrade Program (US) generates billions in locked-in recurring revenue. Samsung's Galaxy AI Subscription Club launched in 2025. No Indian recommerce company has built an equivalent."),
      body("eBuddy can build an 'eBuddy Upgrade Circle' — pay a monthly subscription, receive a refurbished device, and upgrade every 12 months by returning the current device. This creates: (1) recurring subscription revenue, (2) guaranteed supply of quality trade-in devices, (3) extremely high customer retention. It is the single most defensible business model in recommerce."),
      space(),

      h2("3.8 Repair Ecosystem Integration"),
      body("India has thousands of independent repair shops with no quality standard, no digital presence, and no customer discovery mechanism. Simultaneously, refurbished device buyers often need repair services. No recommerce marketplace has integrated a vetted repair network into the buyer journey."),
      body("eBuddy can build a 'repair marketplace' alongside its device marketplace — certify repair shops, enable discovery and booking, and earn a commission on repairs. This creates a post-purchase relationship that drives retention and repeat purchases."),

      pageBreak(),

      // ─── SECTION 4: CUSTOMER PAIN POINTS ──────────────────────────
      h1("4. CUSTOMER PAIN POINTS — RANKED BY SEVERITY"),

      h2("4.1 Buyer Pain Points"),
      twoColTable(
        ["Pain Point", "Severity (1–10)", "Evidence"],
        [
          ["Inconsistent device grading — 'Grade A' means nothing", "10/10", "Universal consumer complaint; no standard exists"],
          ["Warranty not honoured in practice", "9/10", "Widespread complaints on consumer forums; Cashify rated poorly on warranty execution"],
          ["Fear of stolen/blacklisted devices", "9/10", "IMEI scams are real; buyers have no easy verification tool"],
          ["Hidden defects discovered post-purchase", "8/10", "30-day return windows too short; battery health a common deception"],
          ["No financing / EMI on refurbished", "7/10", "New phone buyers get 0% EMI; refurb buyers cannot"],
          ["No device history visibility", "7/10", "Cannot verify repair history, water damage, battery cycles"],
          ["Pricing opacity — unsure if fair value", "6/10", "Cannot benchmark price easily; sellers exploit information asymmetry"],
          ["Poor post-purchase support", "6/10", "Customer service is slow; dispute resolution poor"]
        ],
        [3240, 1440, 4680]
      ),
      space(),

      h2("4.2 Seller / Refurbisher Pain Points"),
      twoColTable(
        ["Pain Point", "Severity (1–10)", "Evidence"],
        [
          ["Customer acquisition is expensive — no platform brings quality buyers", "9/10", "Most refurbishers depend on Flipkart/Amazon commission"],
          ["No standardised grading means constant disputes", "8/10", "Grading disputes are the #1 return driver"],
          ["Cash flow: paid after delivery in most marketplaces", "8/10", "Working capital constraints limit scale"],
          ["Warranty claim abuse by buyers", "7/10", "Cosmetic damage claimed as manufacturing defect"],
          ["No discovery mechanism for enterprise buyers", "7/10", "B2B requires relationship selling; no digital channel"]
        ],
        [3960, 1440, 3960]
      ),
      space(),

      h2("4.3 Enterprise / SMB Pain Points"),
      bullet("Bulk procurement requires individual vetting of each device — no enterprise-grade seller exists"),
      bullet("No GST invoicing with warranties — tax compliance is a blocker"),
      bullet("No data sanitisation certification for corporate data security compliance"),
      bullet("Device management and MDM compatibility not verified pre-purchase"),

      pageBreak(),

      // ─── SECTION 5: UNTAPPED OPPORTUNITIES ────────────────────────
      h1("5. UNTAPPED OPPORTUNITIES & MOAT ANALYSIS"),
      callout("A startup cannot win on price. Price is not a moat — it is a race to the bottom. The question is: what can eBuddy build that competitors cannot replicate in 12 months?"),
      space(),

      h2("5.1 The Trust Stack — eBuddy's Primary Moat"),
      body("Back Market built its moat on trust infrastructure. eBuddy must do the same, but adapted for India. The 'Trust Stack' consists of:"),
      bullet("Standardised eBuddy Certification Grade (A+, A, B, C) with published, non-negotiable criteria"),
      bullet("Mandatory diagnostic report upload at listing (IMEI, battery health %, display test)"),
      bullet("AI-assisted listing verification — flag anomalies between photos and claimed condition"),
      bullet("CEIR/IMEI blacklist check as a mandatory listing requirement"),
      bullet("Seller Performance Score — publicly displayed; minimum score required to list"),
      bullet("eBuddy Warranty Assurance — platform-backed warranty, not just seller-backed"),
      body("This Trust Stack becomes a moat because: (1) it requires data infrastructure competitors cannot build overnight, (2) it creates a quality signal buyers trust and return for, and (3) it raises the bar for sellers in ways that systematically exclude bad actors."),
      space(),

      h2("5.2 The Enterprise Channel — Highest-Margin, Lowest-CAC Segment"),
      body("Enterprise buyers purchase in bulk, pay on invoice, have predictable reorder cycles, and generate significantly higher AOV than consumers. A single corporate client buying 500 devices per quarter is worth more than 500 individual consumers. No Indian recommerce startup has built this vertical. eBuddy can build an 'eBuddy Business' portal with: GST-compliant invoicing, bulk pricing tiers, device management certification, data-wiping certificates, and a dedicated B2B account manager layer."),
      space(),

      h2("5.3 Device History Reports — The Data Moat"),
      body("As described in Section 3, a device history report product is a defensible data asset. The more devices eBuddy processes, the richer its IMEI/repair/grading dataset becomes. This creates a network effect: more transactions = better data = more trustworthy platform = more transactions. This is the flywheel that Back Market cannot easily replicate in India and Cashify has not built."),
      space(),

      h2("5.4 The Subscription Upgrade Model — Recurring Revenue Moat"),
      body("The 'eBuddy Upgrade Circle' subscription model (pay monthly, upgrade annually) creates: locked-in recurring revenue, predictable supply of quality trade-ins, extremely high LTV, and a consumer relationship that transcends individual transactions. This is not being done by any Indian recommerce company. It requires working capital and supply consistency, which can be built incrementally."),
      space(),

      h2("5.5 Tier 2/3 Offline + Online Hybrid"),
      body("ReFit Global identified that a larger share of its addressable market is in Tier 2/3 cities. Yet its distribution relies on wholesale networks, not direct consumer relationships. eBuddy can build an 'eBuddy Partner' programme — certify local electronics retailers in Tier 2/3 cities as authorised eBuddy outlets, where devices listed online can be inspected and purchased physically. This gives eBuddy the reach of Cashify's 120 stores without the capital expenditure."),

      pageBreak(),

      // ─── SECTION 6: BUSINESS MODEL EVALUATION ─────────────────────
      h1("6. BUSINESS MODEL EVALUATION"),

      h2("6.1 The Three Models Compared"),
      twoColTable(
        ["Dimension", "Pure Marketplace", "Inventory-Led", "Hybrid (Recommended)"],
        [
          ["Capital Required", "Low (₹2–5 Cr seed)", "Very High (₹50–200 Cr)", "Medium (₹5–20 Cr)"],
          ["Gross Margin", "70–80% (commission)", "10–20% (buy-sell spread)", "35–55%"],
          ["GMV Scalability", "High — no inventory ceiling", "Low — constrained by capital", "High with controlled inventory"],
          ["Quality Control", "Difficult — seller dependent", "Full control", "Moderate — must enforce standards"],
          ["Risk", "Low (no inventory)", "High (price volatility, unsold stock)", "Moderate"],
          ["Profitability Timeline", "Faster (18–24 months)", "Slow (5–7 years)", "Medium (24–36 months)"],
          ["Investor Attractiveness", "High (asset-light)", "Medium (capital intensive)", "High (best of both)"],
          ["Competitive Example", "Back Market ($2.8B GMV)", "Cashify (loss-making at ₹1,000Cr)", "Swappie, ControlZ (niche)"]
        ],
        [2520, 1800, 1980, 2160]
      ),
      space(),

      h2("6.2 The Verdict: Asset-Light Marketplace with Quality Enforcement"),
      body("The data is unambiguous. Cashify — with 15 years, $140M funding, and 120+ stores — cannot turn a profit with inventory ownership. Back Market — with a marketplace model, no inventory, and rigorous quality standards — reached $2.8B GMV and global profitability. The conclusion is not a matter of opinion."),
      space(),
      callout("Recommendation: eBuddy should build a curated, asset-light marketplace with mandatory quality enforcement. Do NOT own inventory at launch. Earn commissions. Use the first 12 months to build the Trust Stack and seller network. Only consider selective inventory positions in the highest-margin segments (refurbished iPhones, enterprise bulk) once GMV exceeds ₹50 crore monthly."),
      space(),

      h2("6.3 Unit Economics Model"),
      twoColTable(
        ["Metric", "Assumption", "Year 1", "Year 3"],
        [
          ["Average Order Value (AOV)", "Consumer refurb device", "₹15,000", "₹20,000"],
          ["Seller Commission", "% of GMV", "8%", "10%"],
          ["Consumer Service Fee", "Per transaction", "₹150", "₹200"],
          ["Warranty/Insurance Rev Share", "% of warranty revenue", "15%", "20%"],
          ["Gross Margin (Marketplace)", "On net revenue", "72%", "75%"],
          ["CAC (Blended)", "Paid + organic", "₹600", "₹400"],
          ["LTV (12-month)", "Avg repeat purchase", "₹1,200", "₹2,400"],
          ["LTV:CAC Ratio", "Target >3x", "2.0x", "6.0x"],
          ["Monthly GMV Target (Y1 end)", "Conservative", "₹5 Cr", "₹40 Cr"]
        ],
        [3240, 2520, 1800, 1800]
      ),
      space(),
      body("The unit economics improve dramatically at scale as CAC falls (organic search, word-of-mouth, repeat buyers) while LTV grows (repeat purchases, warranty upsell, subscription). This is the fundamental advantage of the marketplace model over inventory ownership."),

      pageBreak(),

      // ─── SECTION 7: RISK ANALYSIS ──────────────────────────────────
      h1("7. RISK ANALYSIS & MITIGATION"),

      h2("7.1 Critical Risk Register"),
      twoColTable(
        ["Risk", "Severity", "Probability", "Mitigation Strategy"],
        [
          ["Trust/Quality Failure: Sellers misrepresent device condition", "Critical", "High", "Mandatory diagnostic reports; AI listing verification; buyer protection fund; seller deposit mechanism; published scorecards"],
          ["Fraud: Stolen devices listed on platform", "Critical", "Medium", "Mandatory CEIR/IMEI check at listing; seller KYC with GST/Aadhaar verification; auto-blacklist repeat offenders"],
          ["Customer Acquisition Cost spiral", "High", "High", "Build SEO moat early; referral programme; B2B anchor clients for word-of-mouth; institution partnerships (colleges)"],
          ["Incumbent retaliation (Cashify price war)", "High", "Medium", "Differentiate on trust/quality, not price. Cashify cannot easily build a marketplace — they have committed to inventory model"],
          ["Warranty abuse / claim fraud", "Medium", "Medium", "Time-stamped photo verification at delivery; device fingerprinting; 48-hour inspection window with photo evidence required"],
          ["GST / Regulatory compliance", "Medium", "Low", "Hire CA familiar with e-waste/GST on used goods; build compliance from day 1; use HSN codes correctly for refurbished electronics"],
          ["Supply constraint / seller network quality", "High", "High", "Start with 20–30 vetted, certified sellers. Quality over quantity. Use ReFit, Yaantra, ControlZ as anchor partners"],
          ["Working capital for Upgrade/Subscription model", "Medium", "Medium", "Launch subscription only in Y2 after GMV stability; partner with NBFC for device financing pool"],
          ["Price volatility / device depreciation", "Medium", "High", "As marketplace, eBuddy does not hold inventory — price risk is seller's, not platform's"],
          ["Counterfeit / duplicate IMEI devices", "High", "Medium", "CEIR integration; require original purchase invoice or alternate proof of ownership for high-value devices"]
        ],
        [2520, 1080, 1080, 4680]
      ),

      pageBreak(),

      // ─── SECTION 8: SUSTAINABLE COMPETITIVE ADVANTAGE ─────────────
      h1("8. BUILDING THE AMAZON OF RECOMMERCE IN INDIA"),
      callout("If you are serious about building a ₹1,000+ crore company, you need more than a marketplace. You need a platform that becomes harder to leave the longer customers use it. Here is the 10-year blueprint."),
      space(),

      h2("8.1 Vision"),
      body("eBuddy becomes India's most trusted recommerce ecosystem — the single platform where consumers buy, sell, upgrade, repair, finance, and insure their devices, supported by a certified network of sellers, refurbishers, and service providers."),
      space(),

      h2("8.2 Positioning"),
      body("\"Buy with Confidence. Sell with Certainty. Upgrade Anytime.\" — eBuddy is not the cheapest place to buy a refurbished phone. It is the most trustworthy. Cheap without trust is noise. Trust at a fair price is a brand."),
      space(),

      h2("8.3 The 10-Year Roadmap"),
      twoColTable(
        ["Phase", "Timeline", "Focus", "Key Milestones"],
        [
          ["Phase 1: Trust Foundation", "Y1 (2026)", "Build seller network, Trust Stack, device history reports. Consumer marketplace launch in 3–5 cities.", "20 vetted sellers; 500 monthly orders; ₹75L GMV/month; LTV:CAC >2x"],
          ["Phase 2: Scale & Diversify", "Y2–Y3 (2027–28)", "Expand to 15 cities. Launch eBuddy Business (B2B). Integrate BNPL. Launch repair marketplace. Begin subscription pilot.", "₹30–50 Cr GMV/month; B2B contributing 20% revenue; 50K active buyers"],
          ["Phase 3: Platform & Ecosystem", "Y4–Y5 (2029–30)", "eBuddy Upgrade Circle at scale. Data monetisation (device history API). OEM partnerships. Tier 2/3 partner network.", "₹100 Cr+ GMV/month; subscription MRR ₹5 Cr; Series B raise"],
          ["Phase 4: Category Dominance", "Y6–Y10 (2031–35)", "Category-leading position. Potential IPO or strategic acquisition. Consider selective international expansion (SEA, MENA).", "₹1,000 Cr+ GMV; EBITDA positive; market leadership"]
        ],
        [1800, 1080, 2160, 4320]
      ),
      space(),

      h2("8.4 Revenue Diversification — Beyond Commissions"),
      twoColTable(
        ["Revenue Stream", "Timeline", "Margin Profile", "Scale Potential"],
        [
          ["Seller commission (8–12% GMV)", "Day 1", "70–75%", "Scales linearly with GMV"],
          ["Consumer service fee (₹150–200/order)", "Day 1", "90%+", "Scales with order volume"],
          ["eBuddy Protect (warranty/insurance)", "Y1–Y2", "15–25% rev share", "₹100–500 Cr market"],
          ["eBuddy Business (B2B)", "Y2", "Higher AOV, lower CAC", "Corporate sector growing to $19.5B by 2035"],
          ["Repair Marketplace commission", "Y2", "20–30%", "Fragmented ₹10,000 Cr repair market"],
          ["Device History Report API", "Y3", "90%+", "B2B SaaS model, recurring"],
          ["eBuddy Upgrade Circle (subscription)", "Y2–Y3", "Recurring MRR", "Highest LTV model in recommerce"],
          ["Seller advertising/featured listings", "Y2", "90%+", "Back Market earns 18% from add-ons"]
        ],
        [3240, 1080, 1620, 3420]
      ),

      pageBreak(),

      // ─── SECTION 9: INVESTOR PERSPECTIVE ──────────────────────────
      h1("9. INVESTOR PERSPECTIVE — WOULD A VC INVEST?"),
      callout("Honest answer: Not yet. But with the right milestones achieved in 12–18 months, this becomes a fundable thesis. Here is what a Tier-1 Indian VC would think."),
      space(),

      h2("9.1 What Investors Would Say About the Opportunity"),
      bullet("Market timing is excellent: 19.5% CAGR in India, consumer behaviour shifting, 5G upgrade wave creating premium supply"),
      bullet("Asset-light marketplace model is investor-friendly: high margins, low capex, scalable"),
      bullet("Back Market proof point de-risks the model: the global template works at $2.8B GMV"),
      bullet("Category is fragmented: Cashify is the only scaled player and it is loss-making — the incumbent is beatable"),
      bullet("Multiple revenue streams provide defensibility beyond pure GMV commission"),
      space(),

      h2("9.2 What Investors Would Challenge"),
      bullet("Why will sellers list on eBuddy over Amazon/Flipkart/Cashify? You need to answer this with evidence, not logic."),
      bullet("What is your CAC and where does it come from? The market is crowded with ad spend."),
      bullet("How do you enforce quality without owning inventory? This is the Back Market question — your answer must be operational, not philosophical."),
      bullet("What stops Cashify from launching a marketplace arm? (Answer: they are structurally committed to inventory — but you must know this argument cold.)"),
      bullet("You have no moat at launch. A marketplace with no sellers and no buyers is a website. What is your 90-day plan to break the chicken-and-egg?"),
      space(),

      h2("9.3 Key Metrics Before Raising Seed (₹2–5 Crore)"),
      twoColTable(
        ["Metric", "Target Before Raising", "Why It Matters"],
        [
          ["Monthly GMV", "₹50–75 Lakh/month", "Proof of transaction velocity"],
          ["Active verified sellers", "15–25", "Supply side credibility"],
          ["Monthly orders", "300–500", "Demand side proof"],
          ["Seller retention (>6 months)", ">70%", "Supply quality stability"],
          ["NPS / Buyer satisfaction", ">50", "Trust validation"],
          ["CAC", "<₹500 blended", "Marketing efficiency"],
          ["Return rate", "<8%", "Quality enforcement proof"],
          ["Repeat purchase rate (90-day)", ">25%", "LTV validation"]
        ],
        [2700, 2340, 4320]
      ),
      space(),

      h2("9.4 Target Investors for eBuddy"),
      body("For Seed: Blume Ventures (invested in Cashify, understands the space), Stellaris Venture Partners, Antler India, Artha Venture Fund, BEENEXT."),
      body("For Series A (once GMV >₹30 Cr/month): Accel India, Nexus VP, Peak XV Partners, Elevation Capital."),
      body("Strategic investors to court early: OEM trade-in partnerships (Xiaomi, Samsung) are not just supply deals — they are credibility signals for investors and customers alike."),

      pageBreak(),

      // ─── SECTION 10: FINAL RECOMMENDATION ─────────────────────────
      h1("10. FINAL RECOMMENDATION — BRUTALLY HONEST"),
      callout("Here is what I would tell you if I were your lead investor, not your advisor."),
      space(),

      h2("10.1 Should You Pursue This Marketplace Idea?"),
      body("Yes — but not the version you've described. A marketplace that simply 'allows partners to list and sell' is not a business. It is a directory. The world does not need another OLX."),
      body("The version worth building is a trust-enforced, quality-certified, data-rich marketplace with multiple revenue streams — modelled on Back Market but adapted for Indian market realities (fragmented supply, informal refurbishers, price sensitivity, Tier 2/3 scale requirements)."),
      space(),

      h2("10.2 What Would I Build If Starting Today with Limited Capital?"),
      body("This is the honest answer, sequenced for capital efficiency:"),
      bullet("Month 0–3: Sign 10–15 vetted refurbishers/sellers in one city (Bengaluru or Mumbai). Not 100. Ten. Run every single transaction manually. Be obsessed with quality. Build the Trust Stack before the tech stack."),
      bullet("Month 3–6: Launch a clean, focused marketplace with mandatory diagnostic reports, IMEI verification, standardised grading, and a platform-backed 6-month warranty. Charge sellers 10% commission. No consumer fee initially."),
      bullet("Month 6–12: Use the transaction data to identify the best-performing seller categories and device types. Expand to 3 cities. Begin B2B corporate outreach. Add BNPL partnership."),
      bullet("Month 12–18: Raise seed round off demonstrated unit economics. Expand seller network. Launch eBuddy Protect (warranty/insurance). Begin repair marketplace pilot."),
      bullet("Month 18–36: Launch eBuddy Business (B2B enterprise). Begin subscription upgrade pilot. Build device history report product."),
      space(),

      h2("10.3 The Highest-Probability Path to ₹1,000 Crore"),
      twoColTable(
        ["Element", "What to Do"],
        [
          ["Primary Model", "Asset-light curated marketplace. Commission-based. Zero inventory at launch."],
          ["Primary Moat", "Trust Stack: standardised grading + device history reports + platform warranty + seller scorecards"],
          ["Secondary Moat", "Enterprise B2B channel (high AOV, low CAC, recurring contracts)"],
          ["Tertiary Moat", "Subscription upgrade model (eBuddy Upgrade Circle) — built in Y2"],
          ["Geographic Focus", "Start: Bengaluru or Mumbai metro. Y2: Top 5 metros. Y3: Tier 2 partner network."],
          ["Customer Acquisition", "SEO-first strategy (high purchase-intent queries). College/institution partnerships. OEM co-marketing. Referral programme."],
          ["Revenue at ₹1,000 Cr", "~₹100 Cr GMV/month at 10% take rate = ₹120 Cr/year revenue. Achievable in Y4–Y5 with execution."],
          ["Fund Requirement", "₹2–5 Cr seed (Y1 runway). ₹25–50 Cr Series A (Y2–Y3 expansion). ₹100–200 Cr Series B (enterprise + subscription scale)."]
        ],
        [2880, 6480]
      ),
      space(),

      h2("10.4 The Biggest Risk to Watch"),
      callout("FINAL WARNING: The graveyard of Indian recommerce is filled with marketplace startups that confused technology with trust. A beautiful app is not a moat. Your moat is the quality enforcement infrastructure that makes every transaction on eBuddy more reliable than anywhere else. If you build that, you build a company. If you skip it and focus on GMV growth, you build a problem that capital cannot fix."),
      space(),
      body("The recommerce market in India is real, large, fast-growing, and under-served. The timing is better now than it was when Cashify started — and Cashify, despite being loss-making, has proven that ₹1,000 crore in revenue is achievable. eBuddy's opportunity is to prove that ₹1,000 crore in revenue with positive unit economics is achievable — and the marketplace model, executed rigorously, is the only path there."),
      space(),
      body("Build the trust infrastructure. Find the best sellers. Protect the buyer. Everything else follows."),

      space(), space(),
      new Paragraph({
        border: { top: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 4 } },
        spacing: { before: 240, after: 60 },
        children: [new TextRun({ text: "DISCLAIMER & SOURCES", bold: true, size: 20, font: "Arial", color: BRAND_BLUE })]
      }),
      body("This report draws on publicly available data from: Counterpoint Research, Market Research Future, Future Market Insights, Mordor Intelligence, Technavio, Spherical Insights, Sacra, ICEA, YourStory, Entrackr, TechCrunch, Back Market press releases, Cashify Wikipedia/SEC filings, and PitchBook/Tracxn. Market projections are from third-party research firms and carry inherent forecast uncertainty. All assumptions regarding eBuddy's unit economics are illustrative and should be validated against actual transaction data. This report is prepared for strategic planning purposes only and does not constitute investment advice.", { italics: true }),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/eBuddy_Market_Analysis_2026.docx", buffer);
  console.log("Done");
}).catch(err => {
  console.error(err);
  process.exit(1);
});