// Coded by Nasib Al Habib (NAH), 10 December 2026; left panel clarified 19 December 2026
// Solution methodology flowchart (Figure 1 of Section 4), editable PowerPoint. Option B, the scenario tree, is used.
//   Option A: one flow from top to bottom (inputs, model, AUGMECON, outputs), scenarios feeding in from the side.
//   Option B: model core on the left, scenarios drawn as a tree branching from it.
const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.defineLayout({ name: "FIG", width: 7.0, height: 4.0 });
pres.layout = "FIG";
pres.author = "Nasib Al Habib";
pres.title = "Solution methodology flowchart";

const F = "Arial", INK = "222222", LINE = "404040", MUTE = "6B6B6B", ACC = "1F5F7A", ACCF = "E8F0F4";

function rect(s, x, y, w, h, runs, o = {}) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: o.fill || "FFFFFF" },
    line: { color: o.line || LINE, width: o.lw || 0.75, dashType: o.dash || "solid" } });
  s.addText(runs, { x, y, w, h, fontFace: F, fontSize: o.fs || 8, color: o.color || INK, align: o.align || "center",
    valign: "middle", margin: 4, isTextBox: true });
}
function seg(s, x1, y1, x2, y2, head = false, color = LINE) {
  s.addShape(pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1),
    flipH: x2 < x1 && y2 !== y1 ? false : false, flipV: (y2 < y1) !== (x2 < x1) && x1 !== x2 && y1 !== y2,
    line: { color, width: 0.9, endArrowType: head ? "triangle" : undefined } });
}
function label(s, x, y, w, text, o = {}) {
  s.addText(text, { x, y, w, h: o.h || 0.22, fontFace: F, fontSize: o.fs || 8, bold: o.bold !== false, color: o.color || INK,
    align: o.align || "left", valign: "middle", margin: 0, isTextBox: true });
}
const B = (t, o = {}) => ({ text: t, options: Object.assign({ bold: true }, o) });
const T = (t, o = {}) => ({ text: t, options: o });
const NL = (t, o = {}) => ({ text: t, options: Object.assign({ breakLine: true }, o) });

// ------------------------------------------------------------------ Option A: top to bottom (not used)
if (false) {
  const s = pres.addSlide();
  const L = 0.25, Wm = 4.7, XS = 5.2, WS = 1.55;
  // inputs
  label(s, L, 0.12, 2, "Inputs");
  rect(s, L, 0.36, 2.25, 0.42, [NL("Reconciled trade baseline", { bold: true }), T("HS 282540, 2022 to 2024, t Ni", { color: MUTE })]);
  rect(s, L + 2.45, 0.36, 2.25, 0.42, [NL("Parameter workbook", { bold: true }), T("capacity, cost, risk, emissions", { color: MUTE })]);
  seg(s, L + 1.125, 0.78, L + 1.125, 0.98, true); seg(s, L + 3.575, 0.78, L + 3.575, 0.98, true);
  // model
  label(s, L, 0.98, 3, "Multi period MILP");
  const objs = [["f1", "cost"], ["f2", "emissions"], ["f3", "unmet demand"], ["f4", "risk exposure"]];
  const ow = (Wm - 3 * 0.1) / 4;
  objs.forEach(([k, v], i) => rect(s, L + i * (ow + 0.1), 1.22, ow, 0.4, [B(k + "  "), T(v)],
    i === 0 ? { fill: ACCF, line: ACC, lw: 1.25 } : {}));
  label(s, L, 1.64, Wm, "f1 is minimized; f2, f3 and f4 are bounded by epsilon constraints", { bold: false, fs: 7, color: MUTE });
  seg(s, L + Wm / 2, 1.86, L + Wm / 2, 2.04, true);
  // AUGMECON chain
  label(s, L, 2.04, 3, "AUGMECON");
  const steps = [["Payoff table", "objective ranges"], ["Epsilon grid", "bounds on f2, f3, f4"],
    ["Subproblem", "min f1 with slack reward"], ["Pareto set", "and zero slack risk floor"]];
  const sw = (Wm - 3 * 0.18) / 4;
  steps.forEach(([a, b], i) => {
    rect(s, L + i * (sw + 0.18), 2.28, sw, 0.46, [NL(a, { bold: true }), T(b, { color: MUTE, fontSize: 7 })],
      i === 3 ? { line: ACC, lw: 1.25 } : {});
    if (i < 3) seg(s, L + i * (sw + 0.18) + sw, 2.51, L + (i + 1) * (sw + 0.18), 2.51, true);
  });
  // loop back: one subproblem per grid point
  seg(s, L + Wm / 2, 2.74, L + Wm / 2, 2.98, true);
  // outputs
  label(s, L, 2.98, 3, "Outputs");
  rect(s, L, 3.22, Wm, 0.5, [T("Frontiers and risk floors  ·  cost per risk tonne  ·  value of flexibility  ·  investment curve  ·  " +
    "unmet demand under disruption  ·  binding constraints")], { fs: 7.5 });
  // scenarios on the right
  label(s, XS, 0.12, WS, "Scenarios");
  rect(s, XS, 0.36, WS, 0.78, [NL("Retrospective", { bold: true }), NL("2022 to 2024", { color: MUTE, fontSize: 7 }),
    NL("S0  observed"), T("S1  reallocation")], { align: "left" });
  rect(s, XS, 1.24, WS, 1.1, [NL("Prospective", { bold: true }), NL("2025 to 2030, 3 demand paths", { color: MUTE, fontSize: 7 }),
    NL("S0F  business as usual"), NL("S1F  reallocation"), NL("S2  allied plants added"), T("S2D  allied plants and Missouri")], { align: "left" });
  rect(s, XS, 2.44, WS, 0.66, [NL("Variants", { bold: true }), T("transition costs, capture shares, ramps, delay, China supply cuts",
    { color: MUTE, fontSize: 7 })], { align: "left", dash: "dash" });
  seg(s, XS, 1.42, L + Wm, 1.42, true);       // scenarios define the instance
}

// ------------------------------------------------------------------ Option B: scenario tree
{
  const s = pres.addSlide();
  const L = 0.25, WL = 2.25;
  // model core
  label(s, L, 0.08, WL, "Model and solution method");
  rect(s, L, 0.3, WL, 0.38, [NL("Reconciled trade baseline", { bold: true }), T("and parameter workbook", { color: MUTE })]);
  seg(s, L + WL / 2, 0.68, L + WL / 2, 0.8, true);
  rect(s, L, 0.8, WL, 0.88, [NL("Multi period MILP", { bold: true }), NL("Four objectives traded off:", { color: MUTE }),
    NL("f1 cost,  f2 emissions,"), NL("f3 unmet demand,  f4 risk exposure"),
    T("subject to mass balance, capacity, switching and policy limits", { color: MUTE, fontSize: 6.5 })], { fs: 7.5 });
  seg(s, L + WL / 2, 1.68, L + WL / 2, 1.8, true);
  rect(s, L, 1.8, WL, 1.38, [NL("AUGMECON (augmented epsilon constraint)", { bold: true }),
    NL("1  Payoff table: range of each objective"), NL("2  Grid of upper limits (epsilons) on f2, f3, f4"),
    NL("3  At each grid point, minimize f1"), NL("    within those limits"),
    NL("Pareto set: least cost for each level", { color: ACC, bold: true }), NL("of emissions, shortfall and risk", { color: ACC, bold: true }),
    T("Risk floor: lowest risk the network allows", { color: ACC, bold: true })], { fs: 7, align: "left" });
  seg(s, L + WL / 2, 3.18, L + WL / 2, 3.3, true);
  rect(s, L, 3.3, WL, 0.48, [T("Frontiers, floors, cost per risk tonne, flexibility, investment curve, unmet demand")], { fs: 7 });

  // tree
  const R0 = L + WL + 0.35;
  label(s, R0, 0.12, 3.5, "Scenario protocol");
  rect(s, R0, 0.99, 0.9, 0.5, [NL("Scenario", { bold: true }), T("protocol")], { fill: ACCF, line: ACC, lw: 1.25 });
  s.addShape(pres.shapes.LINE, { x: L + WL, y: 1.24, w: R0 - L - WL, h: 0, line: { color: LINE, width: 0.9, beginArrowType: "triangle" } }); // scenarios define the model instance
  const xb = R0 + 1.0, wb = 1.0, xl = xb + wb + 0.2, wl = 1.8;
  // branches
  const branches = [
    { y: 0.42, name: "Retrospective", sub: "2022 to 2024", leaves: [["S0", "observed flows"], ["S1", "reallocation"]] },
    { y: 1.62, name: "Prospective", sub: "2025 to 2030", leaves: [["S0F", "business as usual"], ["S1F", "reallocation only"],
      ["S2", "allied plants added"], ["S2D", "allied plants and Missouri"]] }];
  const xr = R0 + 0.9;
  seg(s, xr, 1.24, xr + 0.12, 1.24, false);
  seg(s, xr + 0.12, 0.42 + 0.42, xr + 0.12, 1.62 + 0.62, false);
  branches.forEach(b => {
    const hb = b.leaves.length * 0.34 - 0.06, yb = b.y + (b.leaves.length * 0.34 - 0.06 - 0.5) / 2;
    const ym = b.y + hb / 2;
    seg(s, xr + 0.12, ym, xb, ym, true);
    rect(s, xb, ym - 0.25, wb, 0.5, [NL(b.name, { bold: true }), T(b.sub, { color: MUTE, fontSize: 7 })]);
    seg(s, xb + wb, ym, xb + wb + 0.12, ym, false);
    seg(s, xb + wb + 0.12, b.y + 0.14, xb + wb + 0.12, b.y + hb - 0.14, false);
    b.leaves.forEach(([k, v], i) => {
      const yy = b.y + i * 0.34;
      seg(s, xb + wb + 0.12, yy + 0.14, xl, yy + 0.14, true);
      rect(s, xl, yy, wl, 0.28, [B(k + "  "), T(v)], { align: "left", fs: 7.5 });
    });
  });
  rect(s, xb, 3.3, xl + wl - xb, 0.5, [B("Variants  "), T("transition costs, capture shares, ramps, two year delay, China supply cuts",
    { color: MUTE })], { fs: 7, dash: "dash" });
}

pres.writeFile({ fileName: __dirname + "/Fig_solution_methodology.pptx" }).then(f => console.log("wrote", f));
