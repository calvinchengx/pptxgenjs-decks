// Worked example for the pptxgenjs-decks skill: three real decks sharing one
// design system, with the PowerPoint-safe post-processing wired into the build.
// The whole fix is `makeSafe()` from the bundled helper — see ../pptx-safe.js
// and ../SKILL.md. Everything below the design-system header is ordinary
// pptxgenjs deck code; copy it as a scaffold for new decks.
const pptxgen = require("pptxgenjs");
const { makeSafe } = require("../pptx-safe");

// ---- shared design system ---------------------------------------------------
const W = 13.33, H = 7.5, M = 0.62;                 // wide layout, margins
const INK = "16202E", MUTED = "5C6675", WHITE = "FFFFFF";
const PANEL = "F4F6FA", BORDER = "E4E9F1";
const DARK = "0B1020", DARKPANEL = "1A2340", DARKLINE = "2C3760", DARKMUTE = "9AA6C4";
const HEAD = "Calibri", BODY = "Calibri", MONO = "Courier New";

const P = {
  entra: {
    key: "entra", glyph: "E", name: "entra-emulator",
    accent: "12B3A6", deep: "0C5C57", soft: "D3F3EF", tint: "EAFAF7",
    tag: "Microsoft Entra ID (Azure AD), local — in one Go binary.",
    role: "issues the tokens (STS)",
  },
  keyvault: {
    key: "keyvault", glyph: "K", name: "azure-keyvault-emulator",
    accent: "D99A00", deep: "7A5A00", soft: "FBEEC2", tint: "FCF6E4",
    tag: "The Azure Key Vault data plane — where the auth is the point.",
    role: "validates the tokens",
  },
  fabric: {
    key: "fabric", glyph: "F", name: "fabric-emulator",
    accent: "6D5EF0", deep: "3A2E9E", soft: "E4DFFB", tint: "F1EFFD",
    tag: "Microsoft Fabric on localhost — control plane, OneLake, real compute.",
    role: "consumes the tokens",
  },
};
const ORDER = ["entra", "keyvault", "fabric"];

// ---- primitives -------------------------------------------------------------
function bgFill(slide, color) { slide.background = { color }; }

function badge(slide, x, y, size, pj, onDark) {
  slide.addShape("roundRect", { x, y, w: size, h: size, rectRadius: size * 0.24,
    fill: { color: pj.accent }, line: { type: "none" },
    shadow: { type: "outer", color: "000000", opacity: 0.28, blur: 8, offset: 3, angle: 90 } });
  slide.addText(pj.glyph, { x, y, w: size, h: size, align: "center", valign: "middle",
    fontFace: HEAD, fontSize: size * 34, bold: true, color: onDark ? DARK : WHITE, margin: 0 });
}

function kicker(slide, text, x, y, color) {
  slide.addText(text.toUpperCase(), { x, y, w: 9, h: 0.3, fontFace: HEAD, fontSize: 12.5,
    bold: true, color, charSpacing: 3, margin: 0 });
}

function pill(slide, x, y, w, text, fill, textColor, opts = {}) {
  const h = opts.h || 0.42;
  slide.addShape("roundRect", { x, y, w, h, rectRadius: h / 2, fill: { color: fill },
    line: opts.line ? { color: opts.line, width: 1 } : { type: "none" } });
  slide.addText(text, { x, y, w, h, align: "center", valign: "middle", fontFace: opts.mono ? MONO : BODY,
    fontSize: opts.fontSize || 12, bold: opts.bold !== false, color: textColor, margin: 0 });
}

function stat(slide, x, y, w, num, label, accent, onDark) {
  slide.addText(num, { x, y, w, h: 0.9, fontFace: HEAD, fontSize: 46, bold: true,
    color: accent, align: "left", margin: 0 });
  slide.addText(label, { x, y: y + 0.92, w, h: 0.7, fontFace: BODY, fontSize: 12.5,
    color: onDark ? DARKMUTE : MUTED, align: "left", margin: 0, lineSpacingMultiple: 1.02 });
}

// a flow node (rounded rect w/ title + subtitle) for diagrams
function node(slide, x, y, w, h, title, sub, o = {}) {
  slide.addShape("roundRect", { x, y, w, h, rectRadius: 0.1,
    fill: { color: o.fill || WHITE }, line: { color: o.border || BORDER, width: o.lw || 1.25 },
    shadow: o.shadow ? { type: "outer", color: "000000", opacity: 0.1, blur: 7, offset: 2, angle: 90 } : undefined });
  const tc = o.titleColor || INK, sc = o.subColor || MUTED;
  slide.addText([
    { text: title, options: { fontFace: HEAD, fontSize: o.tsize || 14, bold: true, color: tc, breakLine: true } },
    ...(sub ? [{ text: sub, options: { fontFace: o.subMono ? MONO : BODY, fontSize: o.ssize || 10, color: sc } }] : []),
  ], { x: x + 0.12, y, w: w - 0.24, h, align: o.align || "center", valign: "middle", margin: 0, lineSpacingMultiple: 1.03 });
}

function arrow(slide, x, y, w, color, o = {}) {
  // OOXML requires non-negative a:ext (cx/cy) — pptxgenjs writes a raw negative
  // extent instead of normalizing + flipV when h/w is negative, which corrupts
  // the file. Normalize here: shift the origin and use the absolute size.
  let h = o.h || 0;
  if (h < 0) { y += h; h = -h; }
  if (w < 0) { x += w; w = -w; }
  slide.addShape("line", { x, y, w, h, line: { color, width: o.width || 2,
    endArrowType: o.end === false ? "none" : "triangle", beginArrowType: o.begin ? "triangle" : "none",
    dashType: o.dash || "solid" } });
}

// family strip: three chips, current highlighted, with role labels
function familyStrip(slide, curKey, y, onDark) {
  const cw = 3.7, gap = 0.5, total = cw * 3 + gap * 2, x0 = (W - total) / 2;
  ORDER.forEach((k, i) => {
    const pj = P[k], cur = k === curKey, x = x0 + i * (cw + gap);
    slide.addShape("roundRect", { x, y, w: cw, h: 1.15, rectRadius: 0.12,
      fill: { color: cur ? pj.accent : (onDark ? DARKPANEL : WHITE) },
      line: cur ? { type: "none" } : { color: onDark ? DARKLINE : BORDER, width: 1.25 } });
    const tc = cur ? (k === "keyvault" ? DARK : WHITE) : (onDark ? WHITE : INK);
    const sc = cur ? (k === "keyvault" ? "5A4300" : "FFFFFF") : (onDark ? DARKMUTE : MUTED);
    slide.addText([
      { text: pj.name, options: { fontFace: HEAD, fontSize: 13, bold: true, color: tc, breakLine: true } },
      { text: pj.role, options: { fontFace: BODY, fontSize: 10.5, color: sc, italic: true } },
    ], { x: x + 0.2, y, w: cw - 0.4, h: 1.15, valign: "middle", margin: 0, lineSpacingMultiple: 1.05 });
    if (i < 2) slide.addText("›", { x: x + cw, y, w: gap, h: 1.15, align: "center", valign: "middle",
      fontFace: HEAD, fontSize: 22, bold: true, color: onDark ? DARKLINE : "C4CCD8", margin: 0 });
  });
}

// section shell: kicker + title on light bg, returns content-top y
function contentHead(slide, pj, kick, title, sub) {
  bgFill(slide, WHITE);
  badge(slide, M, 0.55, 0.62, pj);
  kicker(slide, kick, M + 0.82, 0.6, pj.accent);
  slide.addText(title, { x: M + 0.8, y: 0.86, w: W - 2 * M - 0.8, h: 0.72, fontFace: HEAD,
    fontSize: 30, bold: true, color: INK, margin: 0 });
  if (sub) slide.addText(sub, { x: M, y: 1.72, w: W - 2 * M, h: 0.5, fontFace: BODY, fontSize: 14.5,
    color: MUTED, margin: 0 });
  return sub ? 2.35 : 1.95;
}

// icon-row card: colored dot + bold head + body
function iconRow(slide, x, y, w, pj, head, body, h = 1.05) {
  slide.addShape("roundRect", { x, y, w, h, rectRadius: 0.1, fill: { color: PANEL }, line: { type: "none" } });
  slide.addShape("roundRect", { x: x + 0.22, y: y + (h - 0.5) / 2, w: 0.5, h: 0.5, rectRadius: 0.14,
    fill: { color: pj.soft }, line: { type: "none" } });
  slide.addShape("ellipse", { x: x + 0.39, y: y + (h - 0.16) / 2, w: 0.16, h: 0.16, fill: { color: pj.accent }, line: { type: "none" } });
  slide.addText([
    { text: head, options: { fontFace: HEAD, fontSize: 14.5, bold: true, color: INK, breakLine: true } },
    { text: body, options: { fontFace: BODY, fontSize: 11.5, color: MUTED } },
  ], { x: x + 0.92, y, w: w - 1.1, h, valign: "middle", margin: 0, lineSpacingMultiple: 1.03 });
}

// tag chip (green REAL / amber EMULATED etc.)
function tagChip(slide, x, y, text, color, soft) {
  const w = 0.28 + text.length * 0.082;
  slide.addShape("roundRect", { x, y, w, h: 0.32, rectRadius: 0.16, fill: { color: soft }, line: { type: "none" } });
  slide.addText(text, { x, y, w, h: 0.32, align: "center", valign: "middle", fontFace: HEAD,
    fontSize: 9.5, bold: true, color, charSpacing: 1, margin: 0 });
  return w;
}

// ---- slide builders reused across decks -------------------------------------
function titleSlide(pres, pj, num) {
  const s = pres.addSlide();
  bgFill(s, DARK);
  // faint corner motif
  s.addShape("roundRect", { x: W - 3.1, y: -1.5, w: 3.4, h: 3.4, rectRadius: 0.8, fill: { color: pj.accent, transparency: 88 }, line: { type: "none" } });
  s.addShape("roundRect", { x: W - 1.9, y: 4.9, w: 3.4, h: 3.4, rectRadius: 0.8, fill: { color: pj.accent, transparency: 92 }, line: { type: "none" } });
  badge(s, M, 0.7, 0.95, pj, true);
  s.addText("THE AZURE EMULATOR FAMILY", { x: M + 1.2, y: 0.82, w: 8, h: 0.4, fontFace: HEAD,
    fontSize: 13, bold: true, color: pj.accent, charSpacing: 3, margin: 0, valign: "middle" });
  s.addText(pj.name, { x: M - 0.03, y: 2.35, w: W - 2 * M, h: 1.4, fontFace: HEAD, fontSize: 60, bold: true, color: WHITE, margin: 0 });
  s.addText(pj.tag, { x: M, y: 3.75, w: 10.4, h: 0.9, fontFace: BODY, fontSize: 20, color: DARKMUTE, margin: 0, lineSpacingMultiple: 1.08 });
  familyStrip(s, pj.key, 5.7, true);
  s.addText("Clean-room · Apache-2.0 · pure-Go · offline", { x: M, y: 6.95, w: 9, h: 0.35, fontFace: BODY, fontSize: 12, color: DARKLINE === "2C3760" ? "6E7AA8" : DARKMUTE, margin: 0 });
  s.addText(num, { x: W - 1.1, y: 6.95, w: 0.6, h: 0.35, align: "right", fontFace: BODY, fontSize: 11, color: "5B679A", margin: 0 });
  return s;
}

function familySlide(pres, pj) {
  const s = pres.addSlide();
  const top = contentHead(s, pj, "the family insight", "One STS. The same trust as production.",
    "Real Fabric layers two systems: Entra issues bearer tokens; the services validate them. The family mirrors that seam.");
  // hub-and-spoke: entra at left, kv + fabric at right, JWKS validation arrows
  const cy = 4.55;
  node(s, M + 0.1, cy - 0.75, 3.5, 1.5, "entra-emulator", "issues RSA-signed v2.0 JWTs · JWKS · MSI / client-credentials",
    { fill: P.entra.tint, border: P.entra.accent, lw: 2, titleColor: P.entra.deep, ssize: 10.5, shadow: true });
  node(s, 8.7, cy - 1.55, 4.1, 1.35, "azure-keyvault-emulator", "validates sig / iss / aud vs JWKS → serves secrets",
    { fill: P.keyvault.tint, border: P.keyvault.accent, lw: 2, titleColor: P.keyvault.deep, ssize: 10.5, shadow: true });
  node(s, 8.7, cy + 0.2, 4.1, 1.35, "fabric-emulator", "validates the same token → control plane + OneLake",
    { fill: P.fabric.tint, border: P.fabric.accent, lw: 2, titleColor: P.fabric.deep, ssize: 10.5, shadow: true });
  arrow(s, M + 3.65, cy - 0.85, 5.0, P.keyvault.accent, { h: -0.02, width: 2.25 });
  arrow(s, M + 3.65, cy + 0.85, 5.0, P.fabric.accent, { width: 2.25 });
  s.addText("token", { x: M + 4.2, y: cy - 1.2, w: 3, h: 0.3, fontFace: MONO, fontSize: 10.5, color: MUTED, italic: true, margin: 0 });
  s.addText("aud = vault.azure.net", { x: M + 4.2, y: cy - 0.62, w: 4, h: 0.3, fontFace: MONO, fontSize: 9.5, color: P.keyvault.deep, margin: 0 });
  s.addText("aud = api.fabric.microsoft.com", { x: M + 4.2, y: cy + 1.02, w: 4.4, h: 0.3, fontFace: MONO, fontSize: 9.5, color: P.fabric.deep, margin: 0 });
  s.addText("“The same trust relationships as production” — not a mock of auth, the real credential path.",
    { x: M, y: 6.7, w: W - 2 * M, h: 0.5, fontFace: BODY, fontSize: 13, italic: true, color: pj.accent, bold: true, margin: 0 });
  return s;
}

function oracleSlide(pres, pj, clients, punch) {
  const s = pres.addSlide();
  contentHead(s, pj, "how we know it's right", "Unmodified real clients are the test oracle.");
  s.addText("Every milestone is gated by a real, unmodified client succeeding against the emulator — not by asserting our own output. If Microsoft's tool can't tell the difference, it's right.",
    { x: M, y: 1.9, w: W - 2 * M, h: 0.8, fontFace: BODY, fontSize: 14.5, color: MUTED, margin: 0, lineSpacingMultiple: 1.1 });
  const cols = 2, cw = (W - 2 * M - 0.4) / cols, ch = 0.92, gap = 0.28;
  clients.forEach((c, i) => {
    const x = M + (i % cols) * (cw + 0.4), y = 3.0 + Math.floor(i / cols) * (ch + gap);
    iconRow(s, x, y, cw, pj, c[0], c[1], ch);
  });
  s.addText(punch, { x: M, y: 6.85, w: W - 2 * M, h: 0.45, fontFace: BODY, fontSize: 13, bold: true,
    italic: true, color: pj.accent, margin: 0 });
  return s;
}

function installSlide(pres, pj, cmds, chips) {
  const s = pres.addSlide();
  contentHead(s, pj, "get it", "One binary. Every channel. No cloud.");
  // left: install card (mono)
  const cardW = 6.5, cx = M, cy = 2.35;
  s.addShape("roundRect", { x: cx, y: cy, w: cardW, h: 3.9, rectRadius: 0.12, fill: { color: DARK }, line: { type: "none" },
    shadow: { type: "outer", color: "000000", opacity: 0.22, blur: 10, offset: 3, angle: 90 } });
  s.addText("terminal", { x: cx + 0.35, y: cy + 0.22, w: 3, h: 0.3, fontFace: MONO, fontSize: 10, color: "6E7AA8", margin: 0 });
  ["FF5F57", "FEBC2E", "28C840"].forEach((c, i) =>
    s.addShape("ellipse", { x: cx + cardW - 0.9 + i * 0.22, y: cy + 0.26, w: 0.14, h: 0.14, fill: { color: c }, line: { type: "none" } }));
  const lines = [];
  cmds.forEach((c) => {
    lines.push({ text: "$ ", options: { color: pj.accent, fontFace: MONO, fontSize: 12, bold: true } });
    lines.push({ text: c + "\n", options: { color: "E7ECF7", fontFace: MONO, fontSize: 12, breakLine: true } });
  });
  s.addText(lines, { x: cx + 0.35, y: cy + 0.7, w: cardW - 0.7, h: 3.0, valign: "top", margin: 0, lineSpacingMultiple: 1.5 });
  // right: capability chips + note
  const rx = M + cardW + 0.55, rw = W - rx - M;
  s.addText("Ships with", { x: rx, y: cy + 0.02, w: rw, h: 0.35, fontFace: HEAD, fontSize: 15, bold: true, color: INK, margin: 0 });
  let yy = cy + 0.55;
  chips.forEach((row) => {
    let xx = rx;
    row.forEach((t) => { const w = 0.4 + t.length * 0.095; pill(s, xx, yy, w, t, pj.soft, pj.deep, { h: 0.4, fontSize: 11 }); xx += w + 0.18; });
    yy += 0.56;
  });
  s.addText("Tagged releases publish cross-platform binaries (linux · darwin · windows × amd64 · arm64) via GoReleaser.",
    { x: rx, y: cy + 3.15, w: rw, h: 0.8, fontFace: BODY, fontSize: 12, italic: true, color: MUTED, margin: 0, lineSpacingMultiple: 1.1 });
  return s;
}

function closingSlide(pres, pj, url, oneliner, recap) {
  const s = pres.addSlide();
  bgFill(s, DARK);
  s.addShape("roundRect", { x: -1.3, y: 5.4, w: 3.6, h: 3.6, rectRadius: 0.9, fill: { color: pj.accent, transparency: 90 }, line: { type: "none" } });
  badge(s, M, 0.75, 0.9, pj, true);
  s.addText("takeaway", { x: M, y: 2.0, w: 8, h: 0.4, fontFace: HEAD, fontSize: 13, bold: true, color: pj.accent, charSpacing: 3, margin: 0 });
  s.addText(recap, { x: M - 0.02, y: 2.45, w: 11.4, h: 1.8, fontFace: HEAD, fontSize: 34, bold: true, color: WHITE, margin: 0, lineSpacingMultiple: 1.03 });
  // install one-liner
  s.addShape("roundRect", { x: M, y: 4.85, w: 10.6, h: 0.72, rectRadius: 0.1, fill: { color: DARKPANEL }, line: { color: DARKLINE, width: 1 } });
  s.addText([{ text: "$ ", options: { color: pj.accent, bold: true } }, { text: oneliner, options: { color: "E7ECF7" } }],
    { x: M + 0.3, y: 4.85, w: 10, h: 0.72, valign: "middle", fontFace: MONO, fontSize: 13, margin: 0 });
  s.addText([{ text: "Docs & source   ", options: { color: DARKMUTE, fontFace: BODY, fontSize: 14 } },
             { text: url, options: { color: pj.accent, fontFace: MONO, fontSize: 14, bold: true } }],
    { x: M, y: 6.0, w: 11.6, h: 0.4, margin: 0 });
  s.addText("Apache-2.0 · a local-dev tool, intentionally insecure — run it on localhost only.",
    { x: M, y: 6.75, w: 11.6, h: 0.4, fontFace: BODY, fontSize: 11.5, italic: true, color: "6E7AA8", margin: 0 });
  return s;
}

// acronym reference slide: three columns of key terms used in this deck
function acronymSlide(pres, pj, acronyms) {
  const s = pres.addSlide();
  contentHead(s, pj, "reference", "Key acronyms used in this deck");
  const cols = 3, colW = (W - 2 * M - 0.5) / cols, gap = 0.25, rowH = 0.75, startY = 2.1;
  acronyms.forEach((item, i) => {
    const col = i % cols, row = Math.floor(i / cols);
    const x = M + col * (colW + gap), yPos = startY + row * rowH;
    const textParts = [
      { text: item.acronym, options: { fontFace: HEAD, fontSize: 12, bold: true, color: pj.accent, breakLine: true } },
      { text: item.def, options: { fontFace: BODY, fontSize: 10, color: MUTED } }
    ];
    s.addText(textParts, {
      x, y: yPos, w: colW, h: rowH,
      align: "left", valign: "top"
    });
  });
  return s;
}

// ============================================================================
// DECK 1 — entra-emulator
// ============================================================================
function buildEntra() {
  const pres = new pptxgen();
  pres.defineLayout({ name: "W", width: W, height: H });
  pres.layout = "W";
  const pj = P.entra;

  titleSlide(pres, pj, "01")
    .addNotes("Opener. entra-emulator is a local, MSAL-compatible emulator of Microsoft Entra ID (Azure AD) in a single pure-Go binary. It is the STS the rest of the family trusts. Frame the talk: developing sign-in, token acquisition and protected-API calls today needs a real cloud tenant — this removes that.");

  acronymSlide(pres, pj, [
    { acronym: "STS", def: "Security Token Service" },
    { acronym: "MSAL", def: "Microsoft Auth Library" },
    { acronym: "OIDC", def: "OpenID Connect" },
    { acronym: "OAuth2", def: "OAuth 2.0 protocol" },
    { acronym: "JWKS", def: "JSON Web Key Set" },
    { acronym: "JWT", def: "JSON Web Token" },
    { acronym: "MSI", def: "Managed Service Identity" },
    { acronym: "API", def: "Application Programming Interface" },
  ]);

  // problem
  let s = pres.addSlide();
  contentHead(s, pj, "the problem", "You can't unit-test a login against the cloud.");
  [["A real tenant to develop against", "Sign-in, token acquisition, MSI, protected-API calls all assume a live Azure AD tenant — provisioned, online, shared."],
   ["Slow, flaky, non-deterministic", "Network round-trips and rotating keys make CI brittle; you can't freeze time or force an expiry."],
   ["Offline is impossible", "No tenant, no plane ride, no air-gapped demo. The credential path is exactly what you can't run locally."]]
    .forEach((r, i) => iconRow(s, M, 2.15 + i * 1.25, W - 2 * M, pj, r[0], r[1], 1.1));
  s.addNotes("The pain: the credential path — the thing most likely to break in production — is the one thing you cannot run locally. Existing options either mock tokens (so you never exercise validation) or need a real tenant.");

  familySlide(pres, pj).addNotes("The family insight, from entra's seat: entra is the issuer. Key Vault and Fabric both validate against entra's JWKS, exactly as the real services validate against Entra. Build the STS once; every consumer gets the real credential dance for free.");

  // what it is / architecture
  s = pres.addSlide();
  contentHead(s, pj, "what it is", "The endpoints MSAL (Microsoft Authentication Library) calls.");
  const ny = 2.55, nb = 2.6, ng = 0.47, nh = 1.25;
  const nx = (i) => M + i * (nb + ng);
  node(s, nx(0), ny, nb, nh, "MSAL", "your app, unmodified", { fill: PANEL, ssize: 10 });
  node(s, nx(1), ny, nb, nh, "OIDC (OpenID Connect)", "discovery", { fill: pj.tint, border: pj.accent, lw: 1.75, titleColor: pj.deep, ssize: 10 });
  node(s, nx(2), ny, nb, nh, "token endpoint", "client-cred · MSI", { fill: pj.tint, border: pj.accent, lw: 1.75, titleColor: pj.deep, ssize: 10 });
  node(s, nx(3), ny, nb, nh, "JWKS", "RSA public keys", { fill: pj.tint, border: pj.accent, lw: 1.75, titleColor: pj.deep, ssize: 10 });
  [0, 1, 2].forEach((i) => arrow(s, nx(i) + nb, ny + nh / 2, ng, pj.accent));
  iconRow(s, M, 4.5, W - 2 * M, pj, "Real RSA-signed v2.0 JWTs — not fakes", "Decodes to genuine Entra v2.0 claims. A minimal read-only Microsoft Graph and an unauthenticated admin REST API let tests seed apps, users and secrets deterministically.", 1.15);
  s.addText("Deterministic seed directory · persisted signing key (stable kid) · persisted self-signed wildcard TLS (stable fingerprint).",
    { x: M, y: 5.9, w: W - 2 * M, h: 0.5, fontFace: BODY, fontSize: 12.5, italic: true, color: MUTED, margin: 0 });
  s.addNotes("It implements the OAuth 2.0 / OIDC v2.0 surface MSAL talks to: discovery, token (client-credentials, auth-code, MSI), and JWKS. Tokens are real RSA-signed JWTs with a stable kid so downstream services can validate them. Plus a minimal Graph and an open admin API for deterministic seeding.");

  oracleSlide(pres, pj, [
    ["Microsoft MSAL", "the real client library acquires tokens against the local endpoints — the primary oracle."],
    ["Flutter e2e", "a real Flutter/MSAL app signs in end-to-end in CI (dedicated workflow)."],
    ["The family itself", "keyvault- and fabric-emulator validate entra's tokens against its JWKS — cross-emulator proof."],
    ["Controllable clock", "freeze time or force expiry to test token-refresh paths deterministically."],
  ], "Not “our assertions pass.” Microsoft's own client can't tell it apart.")
    .addNotes("Borrowed-oracle testing is the spine of the whole family. For entra: real MSAL and a real Flutter app are the witnesses, plus the sibling emulators validating its JWKS.");

  installSlide(pres, pj,
    ["go install github.com/calvinchengx/entra-emulator/cmd/entra-emulator@latest",
     "brew install calvinchengx/tap/entra-emulator",
     "winget install calvinchengx.entra-emulator",
     "docker run -p 8443:8443 ghcr.io/calvinchengx/entra-emulator"],
    [["OIDC/OAuth2 v2.0", "JWKS"], ["Graph (read-only)", "admin API"], ["MSI endpoint", "clock control"]])
    .addNotes("Distribution is a feature: ~13 MB distroless pure-Go image with a built-in HEALTHCHECK, plus brew, winget, go install and cross-platform release binaries. Nothing to configure — first run seeds a deterministic tenant.");

  closingSlide(pres, pj, "calvinchengx.github.io/entra-emulator",
    "go install github.com/calvinchengx/entra-emulator/cmd/entra-emulator@latest",
    "The token issuer for offline Azure development — real MSAL, real JWTs, zero cloud.")
    .addNotes("Recap: entra-emulator is the STS the family is built on. It makes the credential path — the hardest thing to test — a local, deterministic dependency.");

  return pres.writeFile({ fileName: "entra-emulator.pptx" });
}

// ============================================================================
// DECK 2 — azure-keyvault-emulator
// ============================================================================
function buildKeyVault() {
  const pres = new pptxgen();
  pres.defineLayout({ name: "W", width: W, height: H });
  pres.layout = "W";
  const pj = P.keyvault;

  titleSlide(pres, pj, "02")
    .addNotes("azure-keyvault-emulator: a clean-room emulator of the Azure Key Vault data plane. The thesis of the whole talk is one line: authentication is the point. Most KV emulators fake auth; this one makes it real.");

  acronymSlide(pres, pj, [
    { acronym: "KV", def: "Key Vault (secrets store)" },
    { acronym: "MSI", def: "Managed Service Identity" },
    { acronym: "RBAC", def: "Role-Based Access Control" },
    { acronym: "STS", def: "Security Token Service" },
    { acronym: "JWT", def: "JSON Web Token" },
    { acronym: "Azure SDK", def: "Azure client libraries" },
    { acronym: "HSM", def: "Hardware Security Module" },
  ]);

  // problem — the opposite trade
  let s = pres.addSlide();
  contentHead(s, pj, "the problem", "Most Key Vault emulators fake the auth.");
  // before / after compare
  const colW = (W - 2 * M - 0.5) / 2, cy = 2.25, chH = 3.9;
  s.addShape("roundRect", { x: M, y: cy, w: colW, h: chH, rectRadius: 0.12, fill: { color: PANEL }, line: { type: "none" } });
  s.addText("Pass-through auth (typical)", { x: M + 0.3, y: cy + 0.25, w: colW - 0.6, h: 0.4, fontFace: HEAD, fontSize: 15, bold: true, color: "9A3B2E", margin: 0 });
  [["Any token is accepted", "ValidateIssuer=false, ValidateAudience=false"], ["Signature decoded, never verified", "a fake OAuth surface satisfies the SDK dance"], ["You test storage only", "the credential path is never exercised"]]
    .forEach((r, i) => s.addText([{ text: "✕  " + r[0] + "\n", options: { bold: true, color: INK, fontSize: 13, breakLine: true } }, { text: r[1], options: { color: MUTED, fontSize: 11 } }],
      { x: M + 0.3, y: cy + 0.85 + i * 0.98, w: colW - 0.6, h: 0.9, fontFace: BODY, margin: 0, lineSpacingMultiple: 1.03 }));
  const x2 = M + colW + 0.5;
  s.addShape("roundRect", { x: x2, y: cy, w: colW, h: chH, rectRadius: 0.12, fill: { color: pj.tint }, line: { color: pj.accent, width: 1.5 } });
  s.addText("This project — auth is the point", { x: x2 + 0.3, y: cy + 0.25, w: colW - 0.6, h: 0.4, fontFace: HEAD, fontSize: 15, bold: true, color: pj.deep, margin: 0 });
  [["Tokens validated for real", "signature vs entra JWKS · iss · aud · expiry"], ["401 advertises entra's authority", "DefaultAzureCredential walks the real 2-step"], ["You test the credential path", "MSI, client-cred, workspace-identity — each as in prod"]]
    .forEach((r, i) => s.addText([{ text: "✓  " + r[0] + "\n", options: { bold: true, color: INK, fontSize: 13, breakLine: true } }, { text: r[1], options: { color: pj.deep, fontSize: 11 } }],
      { x: x2 + 0.3, y: cy + 0.85 + i * 0.98, w: colW - 0.6, h: 0.9, fontFace: BODY, margin: 0, lineSpacingMultiple: 1.03 }));
  s.addNotes("The honest contrast: james-gould's emulator is excellent and proved SDK compatibility, but its auth is deliberately pass-through — any token works. That tests storage, not the credential path. This project makes the opposite trade: authentication is the whole point.");

  // architecture — the challenge dance
  s = pres.addSlide();
  contentHead(s, pj, "how it works", "The 401 challenge dance — for real.");
  const dy = 2.6;
  node(s, M, dy + 0.6, 2.9, 1.2, "Azure SDK", "azsecrets · SecretClient", { fill: PANEL, ssize: 10 });
  node(s, M + 3.5, dy + 0.6, 3.3, 1.2, "keyvault-emulator", "401 · WWW-Authenticate", { fill: pj.tint, border: pj.accent, lw: 2, titleColor: pj.deep, ssize: 10 });
  node(s, M + 7.4, dy + 0.6, 3.3, 1.2, "entra-emulator", "mints aud = vault.azure.net", { fill: P.entra.tint, border: P.entra.accent, lw: 2, titleColor: P.entra.deep, ssize: 10 });
  arrow(s, M + 2.9, dy + 1.2, 0.6, pj.accent); s.addText("1 probe", { x: M + 2.85, y: dy + 0.25, w: 1.2, h: 0.3, fontFace: MONO, fontSize: 9.5, color: MUTED, margin: 0 });
  arrow(s, M + 6.8, dy + 1.2, 0.6, pj.accent); s.addText("2 get token", { x: M + 6.6, y: dy + 0.25, w: 1.4, h: 0.3, fontFace: MONO, fontSize: 9.5, color: MUTED, margin: 0 });
  arrow(s, M + 7.4, dy + 2.15, -3.9, pj.accent, { begin: true, end: false });
  s.addShape("line", { x: M + 3.5, y: dy + 2.15, w: 3.9, h: 0, line: { color: pj.accent, width: 2, beginArrowType: "triangle" } });
  s.addText("3 retry with token → validate sig/iss/aud → 200", { x: M + 3.4, y: dy + 2.3, w: 7, h: 0.3, fontFace: MONO, fontSize: 9.5, color: pj.deep, bold: true, margin: 0 });
  s.addText("The 401 advertises entra-emulator's authority, so a real DefaultAzureCredential performs the exact two-step it performs against production Azure.",
    { x: M, y: 5.95, w: W - 2 * M, h: 0.7, fontFace: BODY, fontSize: 13.5, italic: true, color: pj.deep, bold: true, margin: 0, lineSpacingMultiple: 1.08 });
  s.addNotes("Walk the arrows: unauthenticated probe → 401 with WWW-Authenticate pointing at entra's authority and resource=vault.azure.net → the SDK gets a token from entra → retries → we validate signature against entra's JWKS, issuer, audience, expiry on a controllable clock → 200. This is the production credential path, locally.");

  // capabilities — real crypto
  s = pres.addSlide();
  contentHead(s, pj, "what's inside", "Real crypto. Real wire fidelity.");
  [["Secrets", "versioning · soft-delete · backup / restore"],
   ["Keys — real RSA / EC", "sign · verify · wrap · unwrap with genuine key material"],
   ["Certificates", "self-signed generation + PFX / PEM import"],
   ["Per-principal permissions", "an optional operation map — authz on top of authn"]]
    .forEach((r, i) => iconRow(s, M + (i % 2) * ((W - 2 * M - 0.4) / 2 + 0.4), 2.35 + Math.floor(i / 2) * 1.15, (W - 2 * M - 0.4) / 2, pj, r[0], r[1], 1.0));
  s.addText("Served at wire fidelity for  https://{vault}.vault.azure.net  — DNS-pinned, TLS, exactly the host the SDK expects.",
    { x: M, y: 4.85, w: W - 2 * M, h: 0.5, fontFace: MONO, fontSize: 12, color: pj.deep, bold: true, margin: 0 });
  stat(s, M, 5.55, 4, "3", "SDK data planes shipped\nsecrets · keys · certificates", pj.accent);
  stat(s, M + 4.3, 5.55, 4.2, "90%+", "test coverage, enforced\nby a CI floor", pj.accent);
  stat(s, M + 8.6, 5.55, 3.5, "0", "cloud tenants required\nfully offline", pj.accent);
  s.addNotes("Not stubs: keys do real RSA/EC crypto; certificates are really generated and imported. Secrets support soft-delete, versioning, backup/restore. All verified by the real Azure SDK end-to-end. Coverage floor is 90%+.");

  oracleSlide(pres, pj, [
    ["azsecrets (Azure SDK)", "the real secrets client completes challenge-based auth against in-process entra."],
    ["azkeys (Azure SDK)", "real key operations — the crypto is genuine, verified round-trip."],
    ["azcertificates (Azure SDK)", "certificate create + import exercised by Microsoft's own client."],
    ["DefaultAzureCredential", "the production credential resolver walks the 401 → token → retry path unchanged."],
  ], "If DefaultAzureCredential is happy, your production credential path is covered.")
    .addNotes("The witnesses are Microsoft's own azsecrets / azkeys / azcertificates plus DefaultAzureCredential — each completing the real challenge dance against an in-process entra-emulator.");

  installSlide(pres, pj,
    ["go install github.com/calvinchengx/azure-keyvault-emulator/cmd/azure-keyvault-emulator@latest",
     "brew install calvinchengx/tap/azure-keyvault-emulator",
     "winget install calvinchengx.azure-keyvault-emulator"],
    [["secrets", "keys", "certificates"], ["soft-delete", "versioning"], ["backup / restore", "permissions"]])
    .addNotes("Same distribution story as the rest of the family: go install, brew, winget, container. Point DefaultAzureCredential at it and go.");

  closingSlide(pres, pj, "github.com/calvinchengx/azure-keyvault-emulator",
    "go install github.com/calvinchengx/azure-keyvault-emulator/cmd/azure-keyvault-emulator@latest",
    "Authentication is the point — test the credential path, not just the storage.")
    .addNotes("Recap: the differentiator is real token validation and the real 401 challenge, so you exercise the credential path. Real crypto underneath, verified by the real Azure SDK.");

  return pres.writeFile({ fileName: "azure-keyvault-emulator.pptx" });
}

// ============================================================================
// DECK 3 — fabric-emulator
// ============================================================================
function buildFabric() {
  const pres = new pptxgen();
  pres.defineLayout({ name: "W", width: W, height: H });
  pres.layout = "W";
  const pj = P.fabric;

  titleSlide(pres, pj, "03")
    .addNotes("fabric-emulator: the biggest of the three — a clean-room emulator of the Microsoft Fabric control plane, a OneLake data plane, and an opt-in real-compute track. Composes with entra-emulator for auth.");

  acronymSlide(pres, pj, [
    { acronym: "OneLake", def: "Unified data lake storage" },
    { acronym: "LRO", def: "Long-Running Operation" },
    { acronym: "RBAC", def: "Role-Based Access Control" },
    { acronym: "TDS", def: "Tabular Data Stream" },
    { acronym: "FedAuth", def: "Federated Authentication" },
    { acronym: "STS", def: "Security Token Service" },
    { acronym: "JWKS", def: "JSON Web Key Set" },
    { acronym: "MSI", def: "Managed Service Identity" },
  ]);

  // problem
  let s = pres.addSlide();
  contentHead(s, pj, "the problem", "Testing Fabric means paying for Fabric.");
  [["Capacity costs money", "fabric-cicd, git integration and deployment pipelines all assume a paid, provisioned tenant."],
   ["Everything is async", "every mutation is a 202 → poll /operations/{id}. You can't freeze or force an LRO against real Fabric."],
   ["Compute is heavyweight", "Spark, warehouse T-SQL, pipelines — an entire platform you can't stand up on a laptop."]]
    .forEach((r, i) => iconRow(s, M, 2.15 + i * 1.25, W - 2 * M, pj, r[0], r[1], 1.1));
  s.addNotes("Three pains: you pay for capacity to test; every operation is a long-running async poll you can't control; and the compute engines are a whole platform. The emulator answers all three — free, deterministic, and real-when-you-want-it.");

  familySlide(pres, pj).addNotes("From Fabric's seat: it validates every incoming bearer token against entra-emulator's JWKS, exactly as real Fabric validates against Entra. The workspace-identity handshake is a real round-trip through entra's admin API.");

  // architecture — two planes + opt-in engines
  s = pres.addSlide();
  contentHead(s, pj, "the design bet", "Contracts are real. Engines are opt-in.");
  s.addText("The default binary emulates the contract plane — clock-derived, milliseconds, no engines. Real compute attaches as sidecars, only when you ask.", { x: M, y: 1.95, w: W - 2 * M, h: 0.6, fontFace: BODY, fontSize: 14, color: MUTED, margin: 0, lineSpacingMultiple: 1.08 });
  // left column: always-real contract plane
  const ly = 2.75, lw = 5.9;
  s.addShape("roundRect", { x: M, y: ly, w: lw, h: 3.55, rectRadius: 0.12, fill: { color: pj.tint }, line: { color: pj.accent, width: 1.5 } });
  s.addText("Contract plane — always real", { x: M + 0.3, y: ly + 0.22, w: lw - 0.6, h: 0.35, fontFace: HEAD, fontSize: 14.5, bold: true, color: pj.deep, margin: 0 });
  [["Workspaces · items · RBAC (role-based access)", "role enforced from the validated principal"],
   ["Deterministic LROs (long-running operations)", "clock control completes or pins any 202 poll"],
   ["OneLake ADLS-Gen2 + Blob", "real bytes · Delta put-if-absent · shortcuts"],
   ["Git + fabric-cicd surface", "definitions round-trip; the real tool publishes"]]
    .forEach((r, i) => s.addText([{ text: r[0] + "\n", options: { bold: true, fontSize: 12, color: INK, breakLine: true } }, { text: r[1], options: { fontSize: 10, color: pj.deep } }],
      { x: M + 0.3, y: ly + 0.68 + i * 0.68, w: lw - 0.6, h: 0.65, fontFace: BODY, margin: 0, lineSpacingMultiple: 1.0 }));
  // right column: opt-in engines
  const rx = M + lw + 0.5, rw = W - rx - M;
  s.addShape("roundRect", { x: rx, y: ly, w: rw, h: 3.55, rectRadius: 0.12, fill: { color: PANEL }, line: { type: "none" } });
  s.addText("Real compute — opt-in sidecars", { x: rx + 0.3, y: ly + 0.22, w: rw - 0.6, h: 0.35, fontFace: HEAD, fontSize: 14.5, bold: true, color: INK, margin: 0 });
  [["Spark over a native Livy agent", "sessions · notebook cells · Delta via ABFS"],
   ["T-SQL over TDS (Tabular Data Stream) + FedAuth", "byte-spliced to a real SQL Server sidecar"],
   ["DuckDB SQL over lakehouse Delta", "cross-engine analytics agreement"],
   ["Pure-Go pipeline interpreter", "control flow + real leaf activities"]]
    .forEach((r, i) => s.addText([{ text: r[0] + "\n", options: { bold: true, fontSize: 12, color: INK, breakLine: true } }, { text: r[1], options: { fontSize: 10, color: MUTED } }],
      { x: rx + 0.3, y: ly + 0.68 + i * 0.68, w: rw - 0.6, h: 0.65, fontFace: BODY, margin: 0, lineSpacingMultiple: 1.0 }));
  s.addNotes("The core design bet, and the honesty of the parity table: the durable surface — contracts, storage, identity, orchestration — is real. The heavyweight engines attach as opt-in sidecars (Spark/Livy, T-SQL/TDS → SQL Server, DuckDB), or are honestly deferred. The default binary runs none of them: clock-derived, milliseconds.");

  // real vs emulated tag board
  s = pres.addSlide();
  contentHead(s, pj, "honest by default", "Every surface is graded — and fails loudly.");
  const rows = [
    ["OneLake storage · Delta commits", "REAL", "real bytes on disk, put-if-absent atomicity"],
    ["Control plane · RBAC · git", "REAL", "the real fabric-cicd tool publishes unmodified"],
    ["T-SQL warehouse over TDS", "REAL", "FedAuth (federated auth) terminated, spliced to SQL Server"],
    ["Spark / notebook cells", "SIDECAR", "real engine when attached via Livy"],
    ["Item jobs / LROs (long-running ops)", "EMULATED", "clock-derived status, deterministic"],
    ["Dataflow Gen2 (Power Query M)", "DEFERRED", "proprietary engine — fails with a clear 501"],
  ];
  rows.forEach((r, i) => {
    const y = 2.2 + i * 0.78, rw = W - 2 * M;
    s.addShape("roundRect", { x: M, y, w: rw, h: 0.66, rectRadius: 0.08, fill: { color: i % 2 ? WHITE : PANEL }, line: { type: "none" } });
    s.addText(r[0], { x: M + 0.25, y, w: 6.2, h: 0.66, valign: "middle", fontFace: HEAD, fontSize: 13, bold: true, color: INK, margin: 0 });
    const tagColors = { REAL: ["1B7A44", "D6F0E0"], SIDECAR: ["7A5A00", "FBEEC2"], EMULATED: ["3A2E9E", "E4DFFB"], DEFERRED: ["8A3320", "F6DCD4"] };
    const tc = tagColors[r[1]];
    tagChip(s, M + 6.5, y + 0.17, r[1], tc[0], tc[1]);
    s.addText(r[2], { x: M + 8.2, y, w: rw - 8.4, h: 0.66, valign: "middle", fontFace: BODY, fontSize: 11.5, color: MUTED, margin: 0 });
  });
  s.addText("A deferral fails with an explicit “not implemented” — never a fake success. The parity table grades every surface.",
    { x: M, y: 6.85, w: W - 2 * M, h: 0.4, fontFace: BODY, fontSize: 12.5, italic: true, bold: true, color: pj.accent, margin: 0 });
  s.addNotes("This is the credibility slide. Each surface carries a grade: real / sidecar / emulated / deferred. The rule that makes it trustworthy: nothing is faked — a deferred surface (Dataflow Gen2's proprietary M engine, arbitrary connectors) returns an explicit error, so a reader never mistakes a stub for a capability.");

  oracleSlide(pres, pj, [
    ["fabric-cicd (Microsoft)", "the real CI/CD tool publishes items unmodified — found & fixed real gaps."],
    ["dbt-fabric via ODBC 18", "Microsoft's dbt adapter runs debug→seed→run→test over the TDS warehouse."],
    ["delta-rs · Azure Blob SDK · azcopy", "real storage clients read/write OneLake — byte-identical round-trips."],
    ["PySpark · go-mssqldb", "real Spark writes Delta via ABFS; a real SQL driver drives the warehouse."],
  ], "Six real clients, three OSes, in CI — the emulator is proven, not asserted.")
    .addNotes("The borrowed-oracle roster is deepest here: fabric-cicd, dbt-fabric over ODBC Driver 18, delta-rs, the Azure Blob SDK, azcopy, PySpark, go-mssqldb — all unmodified, all in CI across Linux/macOS/Windows. Driving real clients is how the bugs got found.");

  // stats / status
  s = pres.addSlide();
  contentHead(s, pj, "status", "Shipped, and CI-verified on three OSes.");
  stat(s, M, 2.4, 3.0, "P0–P3", "contract spine\ncomplete", pj.accent);
  stat(s, M + 3.2, 2.4, 3.0, "R0–R5", "real-compute track\ncomplete", pj.accent);
  stat(s, M + 6.4, 2.4, 3.0, "~95%", "test coverage\n(90% CI floor)", pj.accent);
  stat(s, M + 9.4, 2.4, 3.0, "3×", "OS matrix\nlinux · mac · win", pj.accent);
  iconRow(s, M, 4.15, W - 2 * M, pj, "Deterministic long-running operations", "Every Fabric mutation is a 202 → poll. Clock control makes an LRO complete instantly or pin in Running — impossible against real Fabric, essential for fast, stable tests.", 1.1);
  iconRow(s, M, 5.4, W - 2 * M, pj, "The default binary runs no engines", "Clock-derived, milliseconds. Each engine is an opt-in flag or sidecar — you pay for realism only where you need it.", 1.1);
  s.addNotes("Status: the contract spine P0–P3 and the real-compute track R0–R5 are shipped and green on Linux/macOS/Windows. ~95% coverage against a 90% floor. Two ideas to leave them with: deterministic LROs via clock control, and opt-in engines so the default stays instant.");

  installSlide(pres, pj,
    ["go install github.com/calvinchengx/fabric-emulator/cmd/fabric-emulator@latest",
     "docker compose up      # the whole family: entra + keyvault + fabric",
     "fabric-emulator -sql-tds-addr :1433 -warehouse-sql-url ...  # opt-in TDS"],
    [["control plane", "OneLake", "RBAC"], ["git + fabric-cicd", "pipelines"], ["Spark / Livy", "TDS warehouse", "DuckDB"]])
    .addNotes("Getting started: go install for the pure control plane, or docker compose to bring up the whole family. Real compute is flags and sidecars — e.g. -sql-tds-addr plus a SQL Server backend for the warehouse.");

  closingSlide(pres, pj, "calvinchengx.github.io/fabric-emulator",
    "go install github.com/calvinchengx/fabric-emulator/cmd/fabric-emulator@latest",
    "Microsoft Fabric on localhost — real where it counts, honest where it can't.")
    .addNotes("Recap: a full Fabric contract plane plus opt-in real compute, all validated by unmodified Microsoft tooling. Real where it counts, and — via the parity table — honest everywhere else. Point your Fabric automation at localhost.");

  return pres.writeFile({ fileName: "fabric-emulator.pptx" });
}

Promise.all([buildEntra(), buildKeyVault(), buildFabric()])
  .then((files) => Promise.all(files.map(makeSafe))) // fix + verify every deck
  .then((f) => console.log("wrote:", f.join(", ")))
  .catch((e) => { console.error(e); process.exit(1); });
