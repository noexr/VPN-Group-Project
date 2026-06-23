const pptxgen = require("pptxgenjs");

const pptx = new pptxgen();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "Nasser Alqarni, Aseel Aldawas, Albaraa Alsaab";
pptx.company = "CCCY 221 Cybersecurity Fundamentals";
pptx.subject = "Virtual Private Networks (VPN)";
pptx.title = "Virtual Private Networks (VPN)";
pptx.lang = "en-US";
pptx.theme = {
  headFontFace: "Aptos Display",
  bodyFontFace: "Aptos",
  lang: "en-US",
};
pptx.defineLayout({ name: "CUSTOM_WIDE", width: 13.333, height: 7.5 });
pptx.layout = "CUSTOM_WIDE";

const C = {
  navy: "123A5A",
  blue: "2E74B5",
  cyan: "69B3E7",
  ink: "111827",
  muted: "4B5563",
  line: "D6DEE8",
  fill: "F4F7FB",
  white: "FFFFFF",
  green: "2F855A",
  amber: "B7791F",
  red: "B91C1C",
};

function addFooter(slide, n) {
  slide.addShape(pptx.ShapeType.line, {
    x: 0.55,
    y: 7.02,
    w: 12.25,
    h: 0,
    line: { color: C.line, width: 1 },
  });
  slide.addText("CCCY 221 Group Project | Virtual Private Networks (VPN)", {
    x: 0.62,
    y: 7.08,
    w: 8.5,
    h: 0.22,
    fontFace: "Aptos",
    fontSize: 7.5,
    color: C.muted,
  });
  slide.addText(String(n), {
    x: 12.25,
    y: 7.08,
    w: 0.45,
    h: 0.22,
    fontSize: 7.5,
    color: C.muted,
    align: "right",
  });
}

function title(slide, text, kicker) {
  if (kicker) {
    slide.addText(kicker.toUpperCase(), {
      x: 0.68,
      y: 0.34,
      w: 4.8,
      h: 0.22,
      fontSize: 8,
      bold: true,
      color: C.cyan,
      charSpace: 1,
    });
  }
  slide.addText(text, {
    x: 0.65,
    y: 0.62,
    w: 10.4,
    h: 0.55,
    fontSize: 25,
    bold: true,
    color: C.navy,
    margin: 0,
    fit: "shrink",
  });
}

function bulletList(slide, items, x, y, w, options = {}) {
  const fontSize = options.fontSize || 18;
  const gap = options.gap || 0.58;
  items.forEach((item, i) => {
    const yy = y + i * gap;
    slide.addShape(pptx.ShapeType.ellipse, {
      x,
      y: yy + 0.12,
      w: 0.12,
      h: 0.12,
      fill: { color: options.dot || C.blue },
      line: { color: options.dot || C.blue },
    });
    slide.addText(item, {
      x: x + 0.28,
      y: yy,
      w,
      h: gap,
      fontSize,
      color: C.ink,
      margin: 0,
      breakLine: false,
      fit: "shrink",
    });
  });
}

function card(slide, x, y, w, h, label, body, color = C.blue) {
  slide.addShape(pptx.ShapeType.roundRect, {
    x,
    y,
    w,
    h,
    rectRadius: 0.08,
    fill: { color: C.fill },
    line: { color: C.line, width: 1 },
  });
  slide.addShape(pptx.ShapeType.rect, {
    x,
    y,
    w: 0.08,
    h,
    fill: { color },
    line: { color },
  });
  slide.addText(label, {
    x: x + 0.25,
    y: y + 0.18,
    w: w - 0.5,
    h: 0.28,
    fontSize: 13,
    bold: true,
    color,
    margin: 0,
  });
  slide.addText(body, {
    x: x + 0.25,
    y: y + 0.58,
    w: w - 0.5,
    h: h - 0.72,
    fontSize: 14,
    color: C.ink,
    margin: 0,
    fit: "shrink",
  });
}

function speaker(slide, name) {
  slide.addText(name, {
    x: 10.55,
    y: 0.42,
    w: 2.05,
    h: 0.28,
    fontSize: 8.5,
    color: C.muted,
    align: "right",
  });
}

let n = 1;

{
  const slide = pptx.addSlide();
  slide.background = { color: C.white };
  slide.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 7.5, fill: { color: C.navy }, line: { color: C.navy } });
  slide.addShape(pptx.ShapeType.arc, { x: 8.9, y: -0.6, w: 4.6, h: 4.6, line: { color: C.cyan, transparency: 25, width: 2 }, adjustPoint: 0.3 });
  slide.addShape(pptx.ShapeType.arc, { x: 9.35, y: 3.95, w: 3.4, h: 3.4, line: { color: C.cyan, transparency: 45, width: 1.5 }, adjustPoint: 0.2 });
  slide.addText("Virtual Private Networks (VPN)", { x: 0.82, y: 1.6, w: 8.3, h: 0.8, fontSize: 33, bold: true, color: C.white, margin: 0 });
  slide.addText("Secure tunnels for communication over public networks", { x: 0.85, y: 2.52, w: 7.8, h: 0.38, fontSize: 16, color: "DCEBFA", margin: 0 });
  slide.addShape(pptx.ShapeType.line, { x: 0.85, y: 3.22, w: 3.2, h: 0, line: { color: C.cyan, width: 3 } });
  slide.addText("CCCY 221: Cybersecurity Fundamentals\nNasser Alqarni | Aseel Aldawas | Albaraa Alsaab", { x: 0.85, y: 4.85, w: 6.4, h: 0.72, fontSize: 13, color: C.white, margin: 0, breakLine: false });
  slide.addNotes("Introduce the team, topic, and thesis: VPNs protect communication, but their security depends on configuration and surrounding controls.");
  n++;
}

{
  const slide = pptx.addSlide();
  title(slide, "What a VPN Does", "Introduction");
  speaker(slide, "Nasser Alqarni");
  slide.addText("A VPN creates a protected tunnel across an untrusted network.", { x: 0.75, y: 1.45, w: 7.1, h: 0.5, fontSize: 22, bold: true, color: C.ink, margin: 0 });
  bulletList(slide, [
    "Encapsulates private traffic inside a secure channel",
    "Uses encryption to hide data from outsiders",
    "Authenticates users, devices, or gateways before access",
    "Supports safer remote work and branch connectivity",
  ], 0.82, 2.25, 7.0, { fontSize: 18, gap: 0.68 });
  card(slide, 8.65, 1.5, 3.8, 3.9, "Main thesis", "VPNs provide confidentiality, integrity, authentication, and controlled access, but they are not complete security solutions by themselves.", C.blue);
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "How the Tunnel Is Built", "Core concepts");
  speaker(slide, "Nasser Alqarni");
  const steps = [
    ["1", "Authenticate", "Client and gateway verify identities."],
    ["2", "Negotiate keys", "Protocols agree on cryptographic parameters."],
    ["3", "Protect traffic", "Traffic is encrypted, checked, and encapsulated."],
    ["4", "Forward safely", "Gateway decrypts and sends traffic to the destination."],
  ];
  steps.forEach(([num, head, body], i) => {
    const x = 0.85 + i * 3.05;
    slide.addShape(pptx.ShapeType.roundRect, { x, y: 2.0, w: 2.55, h: 2.35, rectRadius: 0.08, fill: { color: C.fill }, line: { color: C.line, width: 1 } });
    slide.addShape(pptx.ShapeType.ellipse, { x: x + 0.18, y: 2.22, w: 0.45, h: 0.45, fill: { color: C.blue }, line: { color: C.blue } });
    slide.addText(num, { x: x + 0.18, y: 2.3, w: 0.45, h: 0.22, fontSize: 11, bold: true, color: C.white, align: "center", margin: 0 });
    slide.addText(head, { x: x + 0.18, y: 2.92, w: 2.1, h: 0.28, fontSize: 16, bold: true, color: C.navy, margin: 0 });
    slide.addText(body, { x: x + 0.18, y: 3.35, w: 2.1, h: 0.55, fontSize: 12.5, color: C.ink, margin: 0, fit: "shrink" });
    if (i < 3) {
      slide.addShape(pptx.ShapeType.chevron, { x: x + 2.63, y: 2.88, w: 0.3, h: 0.55, fill: { color: C.cyan }, line: { color: C.cyan } });
    }
  });
  slide.addText("Key terms: tunnel, encryption, authentication, integrity, key exchange.", { x: 0.88, y: 5.1, w: 10.8, h: 0.35, fontSize: 15, color: C.muted, italic: true, margin: 0 });
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "Main VPN Technologies", "Types");
  speaker(slide, "Aseel Aldawas");
  card(slide, 0.8, 1.55, 3.75, 3.9, "Remote-access VPN", "Connects one user to an organization's private network from home, campus, or public Wi-Fi.", C.blue);
  card(slide, 4.82, 1.55, 3.75, 3.9, "Site-to-site VPN", "Connects two networks, such as a main office and a branch office, through an encrypted tunnel.", C.green);
  card(slide, 8.85, 1.55, 3.75, 3.9, "SSL/TLS VPN", "Often supports browser-based or lightweight-client access to selected internal applications.", C.amber);
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "Security Benefits", "Value");
  speaker(slide, "Aseel Aldawas");
  card(slide, 0.85, 1.35, 5.6, 1.1, "Confidentiality", "Encryption helps prevent outsiders from reading sensitive traffic.", C.blue);
  card(slide, 0.85, 2.72, 5.6, 1.1, "Integrity", "VPN protocols help detect unauthorized traffic changes.", C.green);
  card(slide, 0.85, 4.08, 5.6, 1.1, "Authentication", "Users, devices, or gateways prove identity before access.", C.amber);
  card(slide, 7.0, 1.35, 5.0, 3.83, "Access control", "Organizations can keep internal systems away from direct Internet exposure and allow access only through a monitored gateway.", C.navy);
  slide.addText("A VPN reduces exposure by turning open network access into controlled, authenticated access.", { x: 1.05, y: 5.88, w: 10.7, h: 0.4, fontSize: 16, bold: true, color: C.ink, align: "center", margin: 0 });
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "Risks and Limitations", "Reality check");
  speaker(slide, "Albaraa Alsaab");
  bulletList(slide, [
    "Stolen passwords can still allow VPN login if MFA is weak or missing",
    "A compromised endpoint can carry attacks through the trusted tunnel",
    "Misconfigured gateways may use weak algorithms or excessive privileges",
    "VPN logs and providers introduce privacy and trust questions",
  ], 0.85, 1.6, 8.8, { fontSize: 18, gap: 0.78, dot: C.red });
  slide.addShape(pptx.ShapeType.roundRect, { x: 9.75, y: 1.68, w: 2.55, h: 3.1, rectRadius: 0.08, fill: { color: "FFF7ED" }, line: { color: "F2D6A5", width: 1 } });
  slide.addText("Important", { x: 10.05, y: 1.95, w: 1.9, h: 0.28, fontSize: 14, bold: true, color: C.amber, margin: 0 });
  slide.addText("A VPN protects the path, not every device, user, or application behind it.", { x: 10.05, y: 2.45, w: 1.9, h: 1.25, fontSize: 15, bold: true, color: C.ink, margin: 0, fit: "shrink" });
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "Best Practices", "Secure deployment");
  speaker(slide, "Albaraa Alsaab");
  bulletList(slide, [
    "Use modern protocols and avoid weak cryptography",
    "Require multi-factor authentication",
    "Patch VPN gateways quickly",
    "Apply least privilege to VPN access",
    "Monitor logs for unusual behavior",
    "Check endpoint security before high-risk access",
  ], 0.9, 1.45, 10.2, { fontSize: 17, gap: 0.58, dot: C.green });
  slide.addText("Goal: make the VPN one controlled layer in a broader security program.", { x: 0.95, y: 5.55, w: 10.8, h: 0.42, fontSize: 18, bold: true, color: C.navy, margin: 0 });
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "10-Minute Speaking Plan", "Delivery");
  const rows = [
    ["0:00-1:00", "Nasser", "Introduction and thesis"],
    ["1:00-3:30", "Nasser", "How VPN tunnels work"],
    ["3:30-6:30", "Aseel", "Types and technologies"],
    ["6:30-8:30", "Albaraa", "Benefits, risks, and limitations"],
    ["8:30-10:00", "Albaraa", "Best practices and conclusion"],
  ];
  const tableData = [["Time", "Speaker", "Main points"], ...rows];
  slide.addTable(tableData, {
    x: 0.85,
    y: 1.55,
    w: 11.6,
    h: 3.75,
    border: { type: "solid", color: C.line, width: 1 },
    fill: { color: C.white },
    color: C.ink,
    fontFace: "Aptos",
    fontSize: 13,
    margin: 0.12,
    valign: "mid",
    fit: "shrink",
    autoFit: false,
    colW: [1.8, 2.0, 7.8],
    rowH: [0.45, 0.58, 0.58, 0.58, 0.58, 0.58],
    bold: true,
  });
  slide.addText("Keep eye contact, speak clearly, and leave a short pause for questions.", { x: 0.95, y: 5.75, w: 10.8, h: 0.35, fontSize: 15, color: C.muted, italic: true, margin: 0 });
  addFooter(slide, n++);
}

{
  const slide = pptx.addSlide();
  title(slide, "Conclusion", "Close");
  speaker(slide, "All speakers");
  slide.addText("VPNs are valuable because they protect communication over untrusted networks.", { x: 0.9, y: 1.5, w: 10.8, h: 0.55, fontSize: 23, bold: true, color: C.ink, margin: 0 });
  bulletList(slide, [
    "They support confidentiality, integrity, authentication, and controlled access",
    "They must be combined with MFA, patching, monitoring, and secure endpoints",
    "A well-managed VPN reduces risk without replacing the rest of cybersecurity",
  ], 1.0, 2.55, 10.2, { fontSize: 18, gap: 0.72 });
  slide.addText("Questions?", { x: 0.9, y: 5.55, w: 3.8, h: 0.55, fontSize: 26, bold: true, color: C.blue, margin: 0 });
  addFooter(slide, n++);
}

pptx.writeFile({ fileName: "CCCY221_VPN_Group_Project/CCCY221_VPN_Group_Project_Presentation.pptx" });
