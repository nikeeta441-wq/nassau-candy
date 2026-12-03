const fs = require("fs");
const D = require("docx");
const { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, ShadingType, AlignmentType,
        HeadingLevel, BorderStyle, LevelFormat, Footer, PageNumber, PageBreak, TabStopType } = D;

const COCOA = "4A2C22", RASP = "B3203F", SAND = "E9DAC1", MUTED = "7A5C50";
const W = 9638; // A4 minus 2 x 1134 margins
const fig = (f) => `figures/${f}`;
function png(file, widthPx) {
  const b = fs.readFileSync(fig(file)); const w = b.readUInt32BE(16), h = b.readUInt32BE(20);
  return new ImageRun({ type: "png", data: b, transformation: { width: widthPx, height: Math.round(widthPx * h / w) },
    altText: { title: file, description: file, name: file } });
}
const t = (text, o = {}) => new TextRun({ text, font: "Calibri", size: 22, color: "2B1B17", ...o });
const p = (text, o = {}) => new Paragraph({ spacing: { after: 130, line: 288 }, alignment: AlignmentType.LEFT, ...o, children: Array.isArray(text) ? text : [t(text)] });
const b = (text) => new TextRun({ text, bold: true, font: "Calibri", size: 22, color: COCOA });
const h1 = (s) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: s })] });
const h2 = (s) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: s })] });
const bullet = (children) => new Paragraph({ numbering: { reference: "bul", level: 0 }, spacing: { after: 70, line: 280 }, children: Array.isArray(children) ? children : [t(children)] });
const cap = (s) => new Paragraph({ spacing: { before: 40, after: 200 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: s, italics: true, size: 18, color: MUTED, font: "Calibri" })] });
const img = (file, w, caption) => [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 120, after: 0 }, keepNext: true, children: [png(file, w)] }), cap(caption)];

const bd = { style: BorderStyle.SINGLE, size: 4, color: "D9C7A8" };
const borders = { top: bd, bottom: bd, left: bd, right: bd };
function table(cols, header, rows, opts = {}) {
  const sum = cols.reduce((a, c) => a + c, 0);
  const cell = (txt, i, head, shade) => new TableCell({
    width: { size: cols[i], type: WidthType.DXA }, borders,
    shading: head ? { fill: COCOA, type: ShadingType.CLEAR } : (shade ? { fill: "FBF6EE", type: ShadingType.CLEAR } : undefined),
    margins: { top: 70, bottom: 70, left: 100, right: 100 }, verticalAlign: "center",
    children: [new Paragraph({ alignment: i === 0 || opts.leftAll ? AlignmentType.LEFT : AlignmentType.CENTER,
      children: [new TextRun({ text: String(txt), font: "Calibri", size: 19, bold: head, color: head ? "FFFFFF" : "2B1B17" })] })] });
  return new Table({ width: { size: sum, type: WidthType.DXA }, columnWidths: cols, alignment: AlignmentType.CENTER,
    rows: [new TableRow({ tableHeader: true, children: header.map((x, i) => cell(x, i, true)) }),
           ...rows.map((r, ri) => new TableRow({ cantSplit: true, children: r.map((x, i) => cell(x, i, false, ri % 2 === 1)) }))] });
}
const styles = {
  default: { document: { run: { font: "Calibri", size: 22 } } },
  paragraphStyles: [
    { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: "Georgia", size: 32, bold: true, color: COCOA }, paragraph: { spacing: { before: 360, after: 140 }, keepNext: true, outlineLevel: 0 } },
    { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: "Georgia", size: 25, bold: true, color: RASP }, paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 1 } },
  ] };
const numbering = { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
  style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] };
const footer = (label) => new Footer({ children: [new Paragraph({ tabStops: [{ type: TabStopType.RIGHT, position: W }],
  border: { top: { style: BorderStyle.SINGLE, size: 4, color: SAND, space: 6 } },
  children: [new TextRun({ text: label, size: 16, color: MUTED }), new TextRun({ children: ["\tPage ", PageNumber.CURRENT], size: 16, color: MUTED })] })] });
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } };

// ============================================================ RESEARCH PAPER
const paper = [
  new Paragraph({ spacing: { before: 600, after: 80 }, children: [new TextRun({ text: "RESEARCH PAPER", size: 18, bold: true, color: RASP, characterSpacing: 60 })] }),
  new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: "Which Factory Should Make Which Candy?", font: "Georgia", size: 52, bold: true, color: COCOA })] }),
  new Paragraph({ spacing: { after: 200 }, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: RASP, space: 8 } },
    children: [new TextRun({ text: "Factory reallocation and shipping optimisation for Nassau Candy Distributor", font: "Georgia", size: 28, color: MUTED })] }),

  h1("Abstract"),
  p("Nassau Candy assigns each product to a factory using fixed legacy rules. This paper asks whether re-assigning products can shorten delivery times without eroding margin, and builds a decision tool to answer that question for any product, region and ship mode. We clean 10,194 order lines, train three regression models to predict lead time, cluster 119 factory-to-state routes, and simulate every product against every factory."),
  p([t("Two findings shape everything that follows. First, the raw ship dates in the file are shifted by 2.5 to 4.5 years; once that artefact is removed, true lead time ranges from 0 to 8 days. Second, in this data "), b("ship mode explains lead time almost completely, and distance to the factory explains none of it"), t(" (Spearman ρ = 0.001). Production location can therefore only improve speed through assumptions about transit that the history cannot confirm. We make those assumptions explicit and adjustable, and show that the recommended moves survive the whole plausible range.")]),
  p([t("Under default settings the system recommends moving five Wonka Bar products out of the two western and south-eastern plants into more central ones. Predicted lead time on the moved volume falls by about "), b("8%"), t(", freight cost falls by roughly "), b("$1,200"), t(" over the two-year sample, and no recommended move reduces net profit. Confidence is moderate (55 out of 100), because every proposed pairing is new to the factory concerned. We recommend a staged pilot rather than a full switch.")]),

  h1("1. Problem and approach"),
  p("Leadership’s question is not “what happened?” but “what should we change?” The legacy mapping sends three Wonka Bars to Lot’s O’ Nuts in Arizona and two to Wicked Choccy’s in Georgia, while most customers sit on the eastern and Pacific seaboards. Nobody can currently say what a different mapping would do to delivery time, margin or risk before committing to it."),
  p("The project therefore has four parts: prepare the data; predict lead time from product, factory, destination region and ship mode; simulate each product at each factory; and rank the alternatives on speed, risk and profit. The result is delivered as a Streamlit dashboard, this paper and a short executive summary."),

  h1("2. Data and preparation"),
  h2("2.1 The file"),
  p("The dataset holds 10,194 order lines (8,549 orders, 5,041 customers) across the US and Canada, covering 15 products from five factories, order dates from January 2024 to December 2025. Sales total about $141,400 and gross profit about $93,300, a 66% margin. Five Wonka Bars account for 97% of lines."),
  h2("2.2 The date-shift problem"),
  p("Subtracting Order Date from Ship Date gives lead times between 904 and 1,642 days. That is not shipping; it is a date-shift artefact. The distribution is three tight clusters centred 2.5, 3.5 and 4.5 years out, each about eight days wide (Figure 1). We treat the position inside each cluster as the real dispatch-to-door time and subtract the cluster offset. The recovered values behave exactly as logistics would predict: Same Day orders arrive in 0 days (95% of them), Standard Class in 4 to 7. This reconstruction is an inference, not something the file documents, and we flag it for confirmation with the data owner."),
  ...img("fig1_dateshift.png", 520, "Figure 1. Raw lead time (left) and lead time after removing the date shift (right)."),
  h2("2.3 Cleaning, encoding, features"),
  bullet("Dropped 5 lines whose recovered lead time fell outside 0 to 8 days, and 1 extreme-value order (3×IQR on log sales, top 0.1% of units). 10,188 lines remain."),
  bullet("Encoded product, factory, region and ship mode with one-hot encoding; standardised distance, units and sales."),
  bullet("Derived distance as the great-circle miles from each factory to the centroid of the customer’s state or province. This is coarse; postal-code geocoding would sharpen it."),
  bullet("Mapped each product to its current factory from the supplied correlation table."),

  h1("3. What drives delivery time"),
  p("Average lead time is 3.96 days. By ship mode it is 0.05 (Same Day), 2.18 (First Class), 3.24 (Second Class) and 5.00 (Standard Class) days. By destination region it is 3.91 to 4.05 days, and by factory 3.70 to 4.30. Standard Class carries 60% of volume."),
  ...img("fig2_mode_distance.png", 520, "Figure 2. Lead time by ship mode (left) and against distance from the factory (right)."),
  p("The right-hand panel is the key exhibit. Orders shipped 200 miles and 2,400 miles show the same distribution of lead time. A formal test agrees: the factory effect on mode-adjusted lead time is not significant (p = 0.28) and distance correlates with lead time at ρ = 0.001. A state-level effect is statistically detectable (F = 5.3), but it is small (a standard deviation of about a quarter of a day across well-sampled states) and unrelated to distance, so it cannot be fixed by moving production."),

  h1("4. Predictive modelling"),
  p("We predict lead time from product, factory, region, ship mode, distance, units and sales using three models: linear regression as the baseline, a random forest (300 trees) and gradient boosting (250 trees, depth 3). Each is evaluated on a stratified 20% hold-out and by five-fold cross-validation."),
  table([2900, 1350, 1350, 1350, 1344, 1344], ["Model", "RMSE", "MAE", "R²", "CV RMSE", "CV R²"], [
    ["Linear regression (selected)", "1.032", "0.835", "0.658", "1.017", "0.664"],
    ["Random forest", "1.052", "0.858", "0.644", "1.031", "0.654"],
    ["Gradient boosting", "1.029", "0.839", "0.660", "1.012", "0.667"]]),
  p("", { spacing: { after: 60 } }),
  p("All three land within 2% of each other, which tells us the signal is simple. We therefore select the most interpretable model that is within 2% of the best RMSE, which is linear regression. Permutation importance confirms why (Figure 3): shuffling ship mode raises RMSE by 1.23 days, while shuffling region, product, factory or distance changes it by less than 0.001 days."),
  ...img("fig3_models.png", 520, "Figure 3. Hold-out error by model (left) and permutation importance of the selected model (right)."),
  p([b("An identification caveat."), t(" In the history each product is made at exactly one factory, so “product” and “factory” are nearly the same variable, and the model cannot learn a clean factory effect from observation. Distance varies by customer and is the only lever that separates them. That is why the simulation layer adds a transparent transit assumption rather than trusting the fitted factory coefficients.")]),

  h1("5. Route and product clustering"),
  p("We aggregated 119 routes (factory × destination state, at least five orders), described each by mode-adjusted lead time, lead-time variability, distance, volume and margin, and clustered them with k-means; silhouette selection chose three clusters (silhouette 0.34)."),
  table([3200, 1100, 1500, 1500, 2338], ["Cluster", "Routes", "Orders", "Excess lead (d)", "Reading"], [
    ["High-volume core (on-norm)", "79", "9,528", "+0.09", "Carries 94% of orders; performs at the ship-mode norm"],
    ["Consistently fast", "23", "287", "-0.41", "Small routes that beat the norm"],
    ["Low-volume, mixed", "17", "213", "-0.06", "Too thin to judge"]]),
  p("", { spacing: { after: 60 } }),
  ...img("fig4_clusters.png", 400, "Figure 4. Routes by distance and lead time relative to the ship-mode norm."),
  p("No cluster is “consistently slow”. Region × product congestion scoring (volume percentile combined with excess lead) flags the busiest lanes, led by Milk Chocolate into the Pacific and Interior regions and Fudge Mallows into the Pacific, but the excess is under 0.1 day in every case. Congestion is a volume story here, not a delay story."),

  h1("6. Scenario simulation and optimisation"),
  h2("6.1 Simulation"),
  p("For each product we push its historical orders through the model as if they had shipped from each of the five factories. Distance is recomputed per order, the model gives a predicted lead time, and the difference from the same model’s prediction at the current factory is the effect of the move. Comparing the model with itself removes its bias."),
  h2("6.2 Planning assumptions"),
  p("Because the history contains neither freight invoices nor a distance effect, two assumptions carry the economics. Both are sliders in the dashboard."),
  bullet([b("Transit penalty: "), t("0.8 days per 1,000 extra miles for Standard Class, scaled to 0.75, 0.5 and 0 for Second Class, First Class and Same Day. Setting it to zero takes the data literally.")]),
  bullet([b("Freight rate: "), t("$0.08, $0.12, $0.18 and $0.35 per unit per 1,000 miles for Standard, Second, First and Same Day. Profit impact is the change in this freight cost.")]),
  h2("6.3 Ranking and guard-rails"),
  p("Each option gets a 0-100 score: 80% a blend of lead-time reduction and profit impact, weighted by the speed-versus-profit slider, and 20% change in late-delivery risk. Late-delivery risk is the probability that lead time exceeds the 90th percentile for its ship mode, using the model’s per-mode residual spread. An option is recommended only if it beats the current factory by at least 2 score points, keeps net profit within -3%, and reaches a scenario confidence of 40. A final capacity rule stops any one factory from carrying more than 45% of units, because the file holds no capacity data."),
  h2("6.4 KPIs"),
  table([2700, 6938], ["KPI", "Definition"], [
    ["Lead-time reduction (%)", "Volume-weighted fall in predicted lead time across recommended moves"],
    ["Profit-impact stability", "Share of recommended moves that keep net profit within -1% of baseline"],
    ["Scenario confidence (0-100)", "Evidence depth and agreement among the three models, discounted by 35% when the factory has never made the product"],
    ["Recommendation coverage", "Share of SKUs (and of sales) with a recommendation that clears the guard-rails"]], { leftAll: true }),

  h1("7. Results"),
  ...img("fig5_map.png", 440, "Figure 5. Recommended production moves (arrows) against customer demand (beige)."),
  table([2500, 1500, 1500, 1200, 1300, 1638], ["Product", "From", "To", "Lead Δ", "Profit Δ", "Confidence"], [
    ["Nutty Crunch Surprise", "Lot’s O’ Nuts", "Secret Factory", "-10.3%", "+$328", "54"],
    ["Fudge Mallows", "Lot’s O’ Nuts", "Secret Factory", "-10.5%", "+$305", "53"],
    ["Scrumdiddlyumptious", "Lot’s O’ Nuts", "The Other Factory", "-10.6%", "+$289", "53"],
    ["Milk Chocolate", "Wicked Choccy’s", "The Other Factory", "-8.4%", "+$195", "54"],
    ["Triple Dazzle Caramel", "Wicked Choccy’s", "Sugar Shack", "-2.3%", "+$91", "62"]]),
  p("", { spacing: { after: 60 } }),
  ...img("fig6_moves.png", 470, "Figure 6. Predicted lead time today and at the proposed factory."),
  p([t("Across the five moves, volume-weighted lead time falls "), b("8.2%"), t(" (from about 4.0 to 3.7 days), freight savings total "), b("$1,210"), t(" over the sample (about 1.3% of gross profit), profit-impact stability is "), b("100%"), t(", scenario confidence is "), b("55/100"), t(" and the moves cover "), b("94% of sales"), t(" while touching a third of SKUs. A sixth candidate, Kazookles to Secret Factory, passes the profit test but predicts a slightly slower delivery; we advise against it.")]),
  p("The result is stable to the priority slider: speed and profit both come from shorter distances, so they point the same way and the slider changes the ranking only at the margin. The honest consequence is that this problem has few genuine trade-offs, and the main risk is not choosing the wrong factory but overstating the benefit."),
  h2("7.1 Sensitivity"),
  ...img("fig7_sensitivity.png", 380, "Figure 7. Lead-time reduction under different transit-penalty assumptions."),
  p("The same five products move at every setting from 0 to 1.6 days per 1,000 miles. Even if distance never slows a parcel, the freight saving alone, about $1,200, justifies the moves. The speed benefit scales from 3.6% to 12.7% with the assumption. At low settings, Scrumdiddlyumptious and Nutty Crunch swap their preferred destination between The Other Factory and Secret Factory, a near-tie that a real cost comparison should settle."),

  h1("8. Risks and limitations"),
  bullet([b("Reconstructed lead time. "), t("The date-shift correction is an inference. If Ship Date is unreliable in other ways, every lead-time result inherits that.")]),
  bullet([b("No observed factory effect. "), t("The model cannot confirm the speed gain; the transit assumption supplies it. A four-to-six-week pilot would produce the missing evidence.")]),
  bullet([b("Freight is assumed. "), t("Replace the placeholder rates with carrier invoices before treating the dollar figures as a forecast.")]),
  bullet([b("No capacity, set-up or transfer cost. "), t("The 45% share cap is a proxy. Moving a product between plants has costs the file cannot show.")]),
  bullet([b("Coarse geography. "), t("State centroids understate within-state variation; Canada’s provinces are especially crude.")]),
  bullet([b("Small base. "), t("About $141,000 of sales over two years. Percentages will hold better than dollars if the sample is a slice of a larger business.")]),

  h1("9. Recommendations"),
  bullet([b("Pilot, then scale. "), t("Start with Nutty Crunch Surprise and Fudge Mallows at Secret Factory (highest score, lowest ambiguity), measure real lead time and freight for six weeks, then decide on the rest.")]),
  bullet([b("Capture the right data. "), t("Log actual dispatch and delivery dates, carrier cost per shipment and plant capacity. With these, the model’s factory coefficient becomes learnable and the assumptions can retire.")]),
  bullet([b("Look at ship mode before geography. "), t("Because Standard Class takes 5 days against 2 for First Class, the service-level mix is a larger lever on customer experience than factory choice.")]),
  bullet([b("Keep the tool live. "), t("Re-run the pipeline monthly and revisit the assumptions when new evidence arrives.")]),

  h1("10. The dashboard"),
  p("The Streamlit application reads the pipeline outputs and re-scores every scenario instantly when a control moves. It has six areas: an Overview with KPIs and a movement map; a Factory Simulator that ranks all five factories for a chosen product; a What-If page that compares current and proposed assignments by region and ship mode; a Recommendation page with ranked, downloadable moves; a Risk & Impact panel with profit alerts, concentration warnings, a sensitivity sweep and rejected options; and a Data & Models page with the data-quality note, model comparison and clusters. Region, ship mode and a speed-versus-profit slider are in the sidebar, alongside the assumption and guard-rail controls."),

  h1("11. Conclusion"),
  p("The system moves Nassau Candy from describing past shipments to testing future ones. Its most useful output may be a caution: in this history, factory location does not measurably change delivery time, so any promised speed gain is a modelled hope until a pilot confirms it. What the data does support is that central plants are closer to the customer base, that moving five Wonka Bars there should cut freight with no profit penalty, and that the case survives every assumption we tested. That is a sound reason to start a pilot and a poor reason to restructure production in one step."),

  h1("Appendix: reproducing the work"),
  p("pipeline.py cleans the data, trains and compares the models, clusters routes and writes the scenario grid to /artifacts. engine.py scores scenarios and applies guard-rails. app.py is the dashboard. reports/make_figures.py redraws every figure. Run: pip install -r requirements.txt; python pipeline.py; streamlit run app.py."),
];

// ============================================================ EXECUTIVE SUMMARY
const kp = (label, val, sub) => new TableCell({ width: { size: 2409, type: WidthType.DXA }, borders: { top: bd, bottom: bd, left: bd, right: bd },
  shading: { fill: "FBF6EE", type: ShadingType.CLEAR }, margins: { top: 100, bottom: 100, left: 120, right: 120 },
  children: [new Paragraph({ children: [new TextRun({ text: label.toUpperCase(), size: 15, bold: true, color: MUTED, characterSpacing: 20 })] }),
             new Paragraph({ children: [new TextRun({ text: val, font: "Georgia", size: 40, bold: true, color: COCOA })] }),
             new Paragraph({ children: [new TextRun({ text: sub, size: 16, color: MUTED })] })] });
const kpiRow = new Table({ width: { size: 9636, type: WidthType.DXA }, columnWidths: [2409, 2409, 2409, 2409],
  rows: [new TableRow({ children: [kp("Faster delivery", "8%", "on moved volume"), kp("Freight saved", "$1.2k", "over the 2-year sample"),
    kp("Profit impact", "0 losers", "no move cuts net profit"), kp("Confidence", "55/100", "moderate; pilot advised")] })] });

const exec = [
  new Paragraph({ spacing: { before: 200, after: 60 }, children: [new TextRun({ text: "EXECUTIVE SUMMARY", size: 18, bold: true, color: RASP, characterSpacing: 60 })] }),
  new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ text: "Moving production closer to customers: a staged plan for Nassau Candy", font: "Georgia", size: 40, bold: true, color: COCOA })] }),
  new Paragraph({ spacing: { after: 180 }, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: RASP, space: 6 } }, children: [new TextRun({ text: "Prepared for non-technical decision makers", size: 20, color: MUTED })] }),

  h2("The question"),
  p("Nassau Candy makes each product at one fixed factory, chosen under older rules. We tested whether assigning products to different factories would get candy to customers faster and cheaper, and we built a tool that shows the effect of any change before it is made."),
  h2("What we found"),
  bullet([b("Service level matters far more than location. "), t("Delivery takes about 5 days by Standard Class and 2 by First Class, almost regardless of how far the shipment travels.")]),
  bullet([b("The current plants are badly placed for the customer base. "), t("Five Wonka Bar products come from Arizona and Georgia, while most customers are on the Pacific and Atlantic coasts. Central plants are closer to nearly everyone.")]),
  bullet([b("The records have a flaw we corrected. "), t("Shipping dates in the file were shifted by several years. We repaired them; the data owner should confirm the fix.")]),
  h2("What we recommend"),
  p("Move five Wonka Bar products to more central plants, starting with a six-week pilot on two of them."),
  kpiRow,
  p("", { spacing: { after: 80 } }),
  table([2900, 2000, 2500, 2238], ["Product", "Move to", "Delivery time", "Freight saving"], [
    ["Nutty Crunch Surprise", "Secret Factory", "-10.3%", "$328"],
    ["Fudge Mallows", "Secret Factory", "-10.5%", "$305"],
    ["Scrumdiddlyumptious", "The Other Factory", "-10.6%", "$289"],
    ["Milk Chocolate", "The Other Factory", "-8.4%", "$195"],
    ["Triple Dazzle Caramel", "Sugar Shack", "-2.3%", "$91"]]),
  p("", { spacing: { after: 60 } }),
  ...img("fig5_map.png", 330, "Arrows show proposed moves; beige circles show where customers are."),
  h2("What could go wrong"),
  bullet("Speed gains rest on an assumption that longer distance means slower delivery. The records do not prove it, so a pilot is needed. The freight saving holds even without that assumption."),
  bullet("We have no data on plant capacity or cost of moving a product line. No plant is planned to carry more than 45% of volume until capacity is confirmed."),
  bullet("The figures come from a small sample (about $141,000 in sales over two years). Treat percentages as more reliable than dollar amounts."),
  h2("Decisions requested"),
  bullet("Approve a six-week pilot for Nutty Crunch Surprise and Fudge Mallows at Secret Factory."),
  bullet("Direct that actual dispatch and delivery dates, carrier cost per shipment and plant capacity be recorded from now on."),
  bullet("Ask the data owner to confirm the corrected shipping dates."),
  p([t("A live dashboard accompanies this summary so that officials can test other choices themselves, including weighting speed against profit.")], { spacing: { before: 120 } }),
];

const mk = (children, label) => new Document({ creator: "Nassau Candy analytics", title: label, styles, numbering,
  sections: [{ properties: { page }, footers: { default: footer("Nassau Candy · " + label) }, children }] });
Packer.toBuffer(mk(paper, "Factory Reallocation Research Paper")).then(buf => fs.writeFileSync("Nassau_Research_Paper.docx", buf));
Packer.toBuffer(mk(exec, "Executive Summary")).then(buf => fs.writeFileSync("Nassau_Executive_Summary.docx", buf));
console.log("built");
