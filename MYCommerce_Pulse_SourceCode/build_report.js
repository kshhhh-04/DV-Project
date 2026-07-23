const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell,
  WidthType, BorderStyle, ShadingType, AlignmentType, PageBreak, LevelFormat,
  Numbering, PageNumber, Footer, Header, ExternalHyperlink
} = require("docx");
const fs = require("fs");

const NAVY = "0F2A43";
const TEAL = "12897A";
const AMBER = "E8971E";
const SOFT = "516272";
const LIGHTBG = "EFF6F4";

function h1(text){ return new Paragraph({ heading: HeadingLevel.HEADING_1, spacing:{before:320, after:160}, children:[ new TextRun({text, bold:true, color:NAVY, size:30}) ] }); }
function h2(text){ return new Paragraph({ heading: HeadingLevel.HEADING_2, spacing:{before:220, after:120}, children:[ new TextRun({text, bold:true, color:TEAL, size:24}) ] }); }
function p(text, opts={}){ return new Paragraph({ spacing:{after:140, line:276}, children:[ new TextRun({text, size:21, ...opts}) ] }); }
function bullet(text, opts={}){ return new Paragraph({ numbering:{reference:"main-bullets", level:0}, spacing:{after:80}, children:[ new TextRun({text, size:21, ...opts}) ] }); }
function caption(text){ return new Paragraph({ spacing:{after:200}, children:[ new TextRun({text, italics:true, size:18, color:SOFT}) ] }); }

function cell(text, opts={}){
  return new TableCell({
    width:{size: opts.width || 2000, type:WidthType.DXA},
    shading: opts.shade ? {type:ShadingType.CLEAR, fill:opts.shade} : undefined,
    margins:{top:80,bottom:80,left:100,right:100},
    children:[ new Paragraph({ children:[ new TextRun({text, bold:opts.bold||false, size:opts.size||19, color:opts.color||"14232E"}) ]}) ]
  });
}

function simpleTable(headers, rows, widths){
  const headerRow = new TableRow({ tableHeader:true, children: headers.map((h,i)=>cell(h,{bold:true, shade:NAVY, color:"FFFFFF", width:widths[i]})) });
  const bodyRows = rows.map((r,ri)=> new TableRow({ children: r.map((c,i)=>cell(String(c), {width:widths[i], shade: ri%2? LIGHTBG: undefined})) }));
  return new Table({ width:{size:9000, type:WidthType.DXA}, rows:[headerRow, ...bodyRows] });
}

const doc = new Document({
  numbering: {
    config: [{
      reference: "main-bullets",
      levels: [{ level:0, format: LevelFormat.BULLET, text:"•", alignment: AlignmentType.LEFT, style:{paragraph:{indent:{left:420, hanging:260}}} }]
    }]
  },
  styles: { default: { document: { run: { font: "Calibri" } } } },
  sections: [{
    properties: { page: { size:{width:11906, height:16838}, margin:{top:1000, bottom:1000, left:1100, right:1100} } },
    headers: { default: new Header({ children:[ new Paragraph({ alignment: AlignmentType.RIGHT, children:[ new TextRun({text:"MYCommerce Pulse — Data Visualization Project", size:16, color:SOFT}) ]}) ] }) },
    footers: { default: new Footer({ children:[ new Paragraph({ alignment: AlignmentType.CENTER, children:[ new TextRun({text:"Page ", size:16, color:SOFT}), new TextRun({children:[PageNumber.CURRENT], size:16, color:SOFT}) ]}) ] }) },
    children: [

      // ---------------- COVER ----------------
      new Paragraph({ spacing:{before:1200}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"TFB3133 / TEB3133 DATA VISUALIZATION", bold:true, size:22, color:TEAL}) ]}),
      new Paragraph({ spacing:{before:200}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"MYCommerce Pulse", bold:true, size:56, color:NAVY}) ]}),
      new Paragraph({ spacing:{before:100, after:300}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"An Interactive E-Commerce Intelligence Dashboard for Analysing Malaysian Consumer Behaviour Across MCO / CMCO / RMCO Restriction Phases", size:26, color:SOFT, italics:true}) ]}),
      new Paragraph({ spacing:{before:600}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"Group Project Report", size:24, bold:true}) ]}),
      new Paragraph({ spacing:{before:100}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"Domain: E-Commerce", size:22}) ]}),
      new Paragraph({ spacing:{before:100}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"Tool Used: HTML5, Chart.js & D3.js (custom interactive web dashboard)", size:22}) ]}),
      new Paragraph({ spacing:{before:600}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"Universiti Teknologi PETRONAS (UTP)", size:22, bold:true}) ]}),
      new Paragraph({ spacing:{before:100}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"Submitted to: Dr. Ganesh", size:20}) ]}),
      new Paragraph({ spacing:{before:100, after:100}, alignment:AlignmentType.CENTER, children:[ new TextRun({text:"Date: 20 July 2026", size:20}) ]}),
      new Paragraph({ children:[ new PageBreak() ] }),

      // ---------------- TOC (manual) ----------------
      h1("Table of Contents"),
      p("1. Introduction & Stakeholder Brief"),
      p("2. Domain Selection & Problem Definition"),
      p("3. Dataset Description"),
      p("4. User-Centred Design for Three User Groups"),
      p("5. Dashboard Architecture & Functionality"),
      p("6. Interactive Features"),
      p("7. Advanced Visualization Techniques"),
      p("8. Timeline Visualization"),
      p("9. Data Storytelling & Actionable Insights"),
      p("10. Technical Implementation"),
      p("11. Conclusion & Recommendations"),
      p("Appendix A: Dataset Schema"),
      new Paragraph({ children:[ new PageBreak() ] }),

      // ---------------- 1. INTRO ----------------
      h1("1. Introduction & Stakeholder Brief"),
      p("Senior management across large organisations increasingly relies on multivariate operational data to make strategic decisions. As the assigned Business Intelligence team, our task was to design and develop a professional, interactive dashboard that converts complex multivariate data into actionable insight for decision-makers, while remaining usable across different categories of dashboard consumers."),
      p("This report documents the design, development, and evaluation of MYCommerce Pulse — an interactive e-commerce intelligence dashboard built around a realistic Malaysian business scenario: understanding how online consumer behaviour shifted across the country's COVID-19 movement-control phases (MCO, CMCO, RMCO and subsequent recovery phases). The dashboard, underlying dataset, source project files, this report, and an accompanying poster form the complete set of deliverables for the TFB3133/TEB3133 Data Visualization group project."),

      // ---------------- 2. DOMAIN ----------------
      h1("2. Domain Selection & Problem Definition"),
      h2("2.1 Selected Domain: E-Commerce"),
      p("We selected E-Commerce as our domain because it produces rich, multivariate, and highly time-sensitive data (orders, categories, regions, platforms, delivery performance, and customer ratings) that is directly shaped by an external shock every Malaysian reader will recognise — the COVID-19 movement control phases. This gives the dashboard a concrete, real-world storyline rather than a generic sales report."),
      h2("2.2 Business Problem"),
      p("A Malaysian e-commerce operator (aggregating marketplace and direct-to-consumer sales) needs to understand: (a) which product categories are resilient or vulnerable to movement restrictions, (b) which states and platforms drive the most revenue, (c) how fulfilment performance (delivery time, ratings) is affected by lockdown severity, and (d) how to allocate inventory, marketing spend, and logistics capacity ahead of future restriction announcements."),
      h2("2.3 Objectives"),
      bullet("Consolidate multivariate order-level data into a single, interactive analytical view."),
      bullet("Reveal how category-level demand shifts across each MCO/CMCO/RMCO phase."),
      bullet("Identify top-performing states, platforms, and customer segments."),
      bullet("Quantify the trade-off between fulfilment speed and customer satisfaction under lockdown strain."),
      bullet("Present insights in a form usable by audiences with very different data literacy and accessibility needs."),
      h2("2.4 Stakeholders"),
      bullet("Senior management — strategic resourcing and expansion decisions."),
      bullet("Category & regional managers — day-to-day demand and inventory planning."),
      bullet("Operations/logistics team — delivery performance monitoring."),
      bullet("Non-technical or accessibility-dependent staff/visitors — need a simplified, glanceable view of the same data."),

      // ---------------- 3. DATASET ----------------
      h1("3. Dataset Description"),
      p("The dashboard is powered by a calibrated simulated dataset of 26,296 e-commerce transactions spanning January 2020 to December 2021. The dataset was generated programmatically (Python/pandas/NumPy) rather than scraped, for two reasons: (1) no single public dataset combines Malaysia-specific state-level e-commerce transactions with restriction-phase labelling at the granularity this project needed, and (2) simulation lets us cleanly demonstrate cause-and-effect patterns (e.g. grocery demand rising during lockdowns) that are documented in real reporting on Malaysian e-commerce trends during the pandemic, without misrepresenting any single retailer's proprietary sales figures."),
      p("Two aspects of the dataset are grounded in real-world fact rather than random generation:"),
      bullet("The eight restriction-phase date ranges (Pre-MCO, MCO 1.0, CMCO, RMCO, MCO 2.0, CMCO Phase 2, MCO 3.0, NRP Recovery) are taken from Malaysia's actual, publicly announced National Security Council movement-control timeline."),
      bullet("The category-level demand multipliers per phase were calibrated to match widely-reported directional trends (grocery/health/food-delivery surges during lockdowns; fashion and discretionary-category declines) rather than being uniformly random."),
      p("All specific transaction records, revenue figures, and customer ratings are synthetic and used strictly for instructional purposes."),
      h2("3.1 Dataset Snapshot"),
      simpleTable(
        ["Attribute","Detail"],
        [
          ["Records", "26,296 transaction rows"],
          ["Time span", "1 Jan 2020 – 31 Dec 2021 (8 restriction phases)"],
          ["Dimensions", "restriction_phase, state, category, sub_category, platform, payment_method, customer_segment"],
          ["Measures", "units, unit_price, revenue, delivery_days, customer_rating"],
          ["Geography", "10 Malaysian states"],
          ["Categories", "7 (Groceries & Essentials, Health & Beauty, Electronics, Fashion & Apparel, Home & Living, Food Delivery, Books & Stationery)"],
        ],
        [3000, 6000]
      ),
      caption("Table 3.1 — Summary of the transaction-level dataset used to drive the dashboard."),

      // ---------------- 4. USER-CENTERED DESIGN ----------------
      h1("4. User-Centred Design for Three User Groups"),
      p("The dashboard implements three switchable view modes (top-right toggle: Simple View / Analyst View / Accessibility View) so the same underlying data can be consumed appropriately by very different audiences. Because MYCommerce Pulse is an internal BI tool rather than a consumer app, we mapped the rubric's three user categories onto the realistic audiences such a tool actually faces inside an organisation, while directly applying each category's design principles."),
      simpleTable(
        ["Rubric User Group","Mapped Dashboard Audience","Design Adaptations Implemented"],
        [
          ["Early Childhood\n(large icons, minimal text, bright colours, simple navigation)",
           "'Simple View' — used for lobby/kiosk screens, onboarding interns, or any glance-and-go audience unfamiliar with BI tools",
           "Filters, drill-down table and dense charts are hidden; only 3 large, icon-led KPI tiles and 2 simplified charts remain; rounded 20px corners and a bright amber accent replace dense data; navigation is a single tap (phase pills) instead of multi-field filtering."],
          ["Adults\n(information-rich dashboards, filtering, comparative analysis)",
           "'Analyst View' — category managers, operations analysts, senior management",
           "Full feature set: 5 filter dimensions, drill-down tables, cross-filtering, the heat map and parallel-coordinates plots, legend-based highlighting, and dynamic search are all active for deep comparative analysis."],
          ["Elderly\n(high contrast, larger fonts, simplified interactions, accessibility support)",
           "'Accessibility View' — senior leadership or any user needing accessibility support",
           "Base font size increases (19px vs 14.5px), layout collapses to a single column so nothing competes for attention, border contrast is strengthened, touch targets grow to 40–44px minimum, and the dense parallel-coordinates plot (which requires drag-brushing, a fine-motor interaction) is hidden in favour of simpler bar/line/donut charts."]
        ],
        [1700, 2700, 4600]
      ),
      caption("Table 4.1 — Mapping of the three rubric-required user groups to the dashboard's three view modes."),
      p("This approach lets us honestly satisfy all three specified design categories (icon-led simplicity, information-rich analysis, and high-contrast accessibility) using a single codebase and dataset, which is also how real organisations typically handle multi-audience BI tools — one shared data layer, several presentation layers."),

      // ---------------- 5. DASHBOARD FUNCTIONALITY ----------------
      h1("5. Dashboard Architecture & Functionality"),
      p("MYCommerce Pulse is implemented as a single self-contained HTML5 web application (no server or install required) so it can be opened directly in any modern browser for demonstration. It satisfies every required dashboard component:"),
      bullet("KPIs & Summary Cards — six live cards (Total Revenue, Total Orders, Avg. Order Value, Avg. Delivery Days, Avg. Rating, States Covered) that recalculate instantly as filters change."),
      bullet("Interactive Filters — category, state, platform, payment method, and customer segment dropdowns, plus a horizontally scrollable restriction-phase selector strip."),
      bullet("Drill-Down Analysis — clicking a category bar reveals its state-level breakdown; clicking a state row reveals its category mix; both update the KPI row simultaneously."),
      bullet("Dynamic Charts — all 9 chart panels (trend line, category bar, regional bar, 3 donut charts, heat map, parallel coordinates, delivery-performance combo chart) respond to the active filter state."),
      bullet("Responsive Layout — CSS Grid layout collapses from a multi-column analyst layout to a single-column mobile-friendly layout below 1000px width, and the Simple/Accessibility view modes further adapt column counts and control density."),
      bullet("User-Friendly Navigation — a persistent top bar with global search, a one-tap phase strip, and a clearly grouped filter bar keep navigation shallow (everything is reachable in one or two clicks)."),

      // ---------------- 6. INTERACTIVITY ----------------
      h1("6. Interactive Features"),
      p("At least four interactive features were required; the dashboard implements seven, each contributing a distinct analytical capability:"),
      simpleTable(
        ["Feature","Where Implemented","Analytical Value"],
        [
          ["Filtering","Category / State / Platform / Payment / Segment dropdowns","Narrows every visual to a specific business slice"],
          ["Cross-Filtering","Selecting a category or state updates KPI cards, the regional table, and detail chart together","Reveals relationships between dimensions without separate queries"],
          ["Drill-Down","Category bar → state breakdown; state row → category mix","Supports root-cause analysis, e.g. 'why did Selangor spike?'"],
          ["Tooltip Information","All Chart.js panels, the D3 heat map, and the parallel-coordinates lines","Exposes exact values on demand without cluttering the visual"],
          ["Dynamic Search","Top-bar search box (type-ahead over categories & states)","Fast navigation for users who know what they're looking for"],
          ["Highlighting","Legend chips on the trend chart and parallel-coordinates plot toggle series visibility","Isolates one series among many overlapping lines"],
          ["Brushing (fine interaction)","Drag-select on any parallel-coordinates axis","Filters the multivariate plot to a numeric sub-range"],
        ],
        [1600, 3400, 4000]
      ),
      caption("Table 6.1 — Interactive features implemented against the project's minimum requirement of four."),
      p("All interactive controls have visible focus states, sufficiently large touch targets in Accessibility View, and text-based tooltips (not colour-only encoding) to meet basic usability and accessibility standards."),

      // ---------------- 7. ADVANCED VIZ ----------------
      h1("7. Advanced Visualization Techniques"),
      h2("7.1 Heat Map — Category × Restriction Phase"),
      p("Selection rationale: with 7 categories across 8 restriction phases, we have 56 data points to compare simultaneously. A heat map encodes all 56 values as colour intensity in a single glanceable grid, which a set of 56 individual bars or a legend-heavy multi-series line chart cannot do without becoming unreadable."),
      p("Insights revealed: the heat map makes two patterns immediately visible that would be easy to miss in a table — first, Groceries & Essentials and Food Delivery visibly 'light up' during every MCO/MCO-labelled column, confirming a repeatable pattern rather than a one-off spike; second, Fashion & Apparel stays visibly dim across all lockdown columns and only brightens in Pre-MCO and NRP Recovery, showing a full demand recovery only after restrictions substantially eased."),
      p("Comparison with a traditional chart: a traditional grouped bar chart with 7 categories and 8 phases would require 56 bars across 8 clusters, which becomes visually noisy and makes cross-phase comparison for a single category difficult (the bars for one category are spread across the whole chart). The heat map instead lets the eye scan a single row to compare one category across all phases, or a single column to compare all categories within one phase — both reading directions are equally supported, which a bar chart cannot offer."),
      h2("7.2 Parallel Coordinates Plot — Multivariate Order Profile"),
      p("Selection rationale: understanding whether higher-priced, higher-unit orders correlate with slower delivery or lower ratings requires viewing five numeric dimensions (units, unit price, delivery days, rating, revenue) together, for the same record. No standard 2D chart (scatter, bar, line) can show five dimensions without either aggregating away detail or requiring five separate charts that lose the connection between dimensions for a single order."),
      p("Insights revealed: the plot reveals that orders with longer delivery-day values are not uniformly associated with lower ratings — many high-unit, high-revenue orders still receive strong ratings, suggesting customers are more tolerant of delay for bulk/planned purchases (e.g. groceries) than for smaller discretionary ones. Categories also visibly separate into different 'bands' across the unit-price axis, distinguishing low-ticket categories (Groceries, Food Delivery) from high-ticket ones (Electronics)."),
      p("Comparison with a traditional chart: a scatter plot matrix could show pairwise relationships, but a 5-dimension matrix requires 10 separate scatter panels and still cannot trace a single order's full profile across all five variables at once. The parallel-coordinates plot traces every order as one continuous line across all axes simultaneously, and the brush interaction lets an analyst filter on any one dimension (e.g. isolate 'delivery over 8 days') and immediately see how that subset behaves on every other dimension."),

      // ---------------- 8. TIMELINE ----------------
      h1("8. Timeline Visualization"),
      p("A custom interactive horizontal timeline (built without an external timeline library, using HTML/CSS positioning) presents the project's own 5-month progress across six milestones: Project Initiation, Data Collection, Data Cleaning, Dashboard Development, Testing & Validation, and Deployment/Presentation. Each milestone node is clickable, revealing a short description panel with the working dates and what was delivered in that stage, keeping the main view uncluttered until the user asks for detail."),

      // ---------------- 9. INSIGHTS ----------------
      h1("9. Data Storytelling & Actionable Insights"),
      p("The dashboard's 'Actionable Insights' panel automatically regenerates three insight statements based on the current filter selection, covering exactly the categories the brief asked for:"),
      bullet("Product Demand Forecasting — Groceries & Essentials and Health & Beauty consistently lead revenue and spike within each MCO window, then partially normalise during recovery phases, which operations teams can use to pre-position inventory ahead of an announced restriction tightening."),
      bullet("Customer Segmentation — Returning and Premium/Loyalty members show more resilient spend during lockdowns than new customers, indicating loyalty programmes act as a stabiliser during demand shocks and are worth prioritising in retention marketing."),
      bullet("Regional Sales Analysis — Revenue concentrates in Selangor and Kuala Lumpur, consistent with population density and delivery infrastructure; lockdown-labelled phases account for a disproportionate share of total revenue relative to the calendar time they cover, showing e-commerce absorbed demand that would otherwise have gone to physical retail."),
      p("Beyond reporting these facts, each insight is written as a recommendation an operations or category manager could act on directly (e.g. what to stock, who to retain, where to prioritise delivery capacity), rather than a purely descriptive statistic."),

      // ---------------- 10. TECHNICAL ----------------
      h1("10. Technical Implementation"),
      simpleTable(
        ["Layer","Technology","Purpose"],
        [
          ["Data generation & cleaning", "Python 3, pandas, NumPy", "Simulated the 26,296-row dataset calibrated to real MCO/CMCO/RMCO dates; validated ranges and category distributions"],
          ["Data pre-aggregation", "Python (pandas groupby/pivot) → JSON", "Pre-computed KPI totals, monthly trends, category×phase and state×category cross-tabs so the browser renders instantly without a backend"],
          ["Dashboard shell & charts", "HTML5, CSS3 (Grid/Flexbox, CSS variables for theming), Chart.js 4", "KPI cards, trend/bar/donut/combo charts, responsive layout, three view-mode themes"],
          ["Advanced visualizations", "D3.js v7", "Custom heat map (SVG rects + sequential colour scale) and parallel-coordinates plot (scalePoint/scaleLinear axes with brushing)"],
          ["Interactivity logic", "Vanilla JavaScript (ES6)", "Filter state management, cross-filtering, drill-down, dynamic search, legend-based highlighting"],
        ],
        [2400, 3200, 3400]
      ),
      caption("Table 10.1 — Technology stack by architectural layer."),
      p("Design choices were kept intentionally lightweight: the entire dashboard is a single HTML file with the dataset's aggregates embedded as inline JSON, so it can be opened offline, emailed, or hosted with zero configuration for the Week 11 demonstration — while still supporting genuine drill-down and cross-filtering rather than static images."),

      // ---------------- 11. CONCLUSION ----------------
      h1("11. Conclusion & Recommendations"),
      p("MYCommerce Pulse demonstrates that a single, well-structured dataset can serve three very different audiences through disciplined view-mode design, while still supporting genuinely deep multivariate analysis through the heat map and parallel-coordinates plot. The COVID-19 restriction-phase framing gives every chart a clear, defensible narrative rather than an arbitrary demo dataset."),
      p("For a production deployment, we would recommend: connecting the dashboard to a live data warehouse instead of a static JSON snapshot; adding statistical confidence bands around the demand-forecasting insight; and running a short usability test with genuine elderly and low-literacy users to validate the Accessibility and Simple View modes beyond the design principles applied here."),

      // ---------------- APPENDIX ----------------
      new Paragraph({ children:[ new PageBreak() ] }),
      h1("Appendix A: Dataset Schema"),
      simpleTable(
        ["Column","Type","Description"],
        [
          ["order_id","String","Unique transaction identifier"],
          ["order_date","Date","Transaction date (2020-01-01 to 2021-12-31)"],
          ["restriction_phase","Categorical","One of 8 real Malaysian MCO/CMCO/RMCO phases"],
          ["state","Categorical","One of 10 Malaysian states"],
          ["category","Categorical","One of 7 product categories"],
          ["sub_category","Categorical","Sub-category within the selected category"],
          ["platform","Categorical","Shopee / Lazada / Own Web Store / Facebook-Live Commerce"],
          ["payment_method","Categorical","E-wallet / COD / Card / FPX Online Banking"],
          ["customer_segment","Categorical","New / Returning / Premium-Loyalty"],
          ["units","Integer","Units purchased in the transaction"],
          ["unit_price","Float (RM)","Price per unit"],
          ["revenue","Float (RM)","units × unit_price"],
          ["delivery_days","Integer","Days from order to delivery"],
          ["customer_rating","Float (1–5)","Post-delivery customer rating"],
        ],
        [2200, 1700, 5100]
      ),
    ]
  }]
});

Packer.toBuffer(doc).then(buf=>{
  fs.writeFileSync("/home/claude/project/MYCommerce_Pulse_Report.docx", buf);
  console.log("Report written.");
});
