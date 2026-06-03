const pptxgen = require('/tmp/pptx/node_modules/pptxgenjs');
const pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'Passionation';
pres.title = 'Passionation Influencer Marketing Hub — Staff Training';

// ── PALETTE ──────────────────────────────────────────────────────────────────
const C = {
  purple:   '7C3AED',
  darkPurp: '4C1D95',
  night:    '1A1A2E',
  lavender: 'EDE9FE',
  white:    'FFFFFF',
  offWhite: 'F8F7FF',
  gray:     'F3F4F6',
  muted:    '6B6B80',
  text:     '1A1A2E',
  green:    '16A34A',
  orange:   'D97706',
  red:      'DC2626',
  teal:     '0891B2',
};

const FF = { title: 'Calibri', body: 'Calibri' };
const makeShadow = () => ({ type: 'outer', color: '000000', blur: 8, offset: 2, angle: 135, opacity: 0.10 });

// ── HELPERS ───────────────────────────────────────────────────────────────────

// Dark section-break slide (full purple left panel, white right)
function addSectionSlide(num, title, subtitle) {
  const sl = pres.addSlide();
  sl.background = { color: C.offWhite };
  // Left dark panel
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 3.6, h: 5.625, fill: { color: C.night }, line: { color: C.night } });
  // Purple accent bar inside left panel
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 5.625, fill: { color: C.purple }, line: { color: C.purple } });
  // Section number
  sl.addText(`0${num}`, { x: 0.35, y: 1.2, w: 2.9, h: 1.4, fontSize: 72, bold: true, color: C.purple, fontFace: FF.title, align: 'center', margin: 0 });
  // "SECTION" label
  sl.addText('SECTION', { x: 0.35, y: 2.5, w: 2.9, h: 0.4, fontSize: 10, bold: true, color: 'A78BFA', fontFace: FF.body, align: 'center', charSpacing: 4, margin: 0 });
  // Right content
  sl.addText(title, { x: 3.9, y: 1.6, w: 5.8, h: 1.3, fontSize: 34, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
  sl.addShape(pres.shapes.RECTANGLE, { x: 3.9, y: 3.0, w: 0.55, h: 0.07, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText(subtitle, { x: 3.9, y: 3.2, w: 5.8, h: 1.1, fontSize: 14, color: C.muted, fontFace: FF.body, margin: 0 });
  return sl;
}

// Standard content slide header
function addHeader(sl, title, tag) {
  sl.background = { color: C.offWhite };
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.72, fill: { color: C.night }, line: { color: C.night } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.18, h: 0.72, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText(title, { x: 0.38, y: 0, w: 7.5, h: 0.72, fontSize: 20, bold: true, color: C.white, fontFace: FF.title, valign: 'middle', margin: 0 });
  if (tag) sl.addText(tag, { x: 8.0, y: 0, w: 1.8, h: 0.72, fontSize: 10, bold: true, color: 'A78BFA', fontFace: FF.body, valign: 'middle', align: 'right', margin: 0, charSpacing: 2 });
}

// Card with left purple accent
function addCard(sl, x, y, w, h, opts = {}) {
  sl.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: opts.bg || C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
  if (opts.accent !== false) sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h, fill: { color: opts.accentColor || C.purple }, line: { color: opts.accentColor || C.purple } });
}

// Step bubble (numbered circle)
function addStepBubble(sl, x, y, n, color) {
  sl.addShape(pres.shapes.OVAL, { x, y, w: 0.52, h: 0.52, fill: { color: color || C.purple }, line: { color: color || C.purple } });
  sl.addText(String(n), { x, y, w: 0.52, h: 0.52, fontSize: 14, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
}

// Arrow connector
function addArrow(sl, x, y) {
  sl.addShape(pres.shapes.LINE, { x, y, w: 0.38, h: 0, line: { color: C.muted, width: 1.5, endArrowType: 'open' } });
}


// ══ SLIDE 1: COVER ══════════════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  sl.background = { color: C.night };
  // Purple right accent block
  sl.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 0, w: 2.8, h: 5.625, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 0, w: 0.2, h: 5.625, fill: { color: C.darkPurp }, line: { color: C.darkPurp } });
  // Logo circle
  sl.addShape(pres.shapes.OVAL, { x: 0.6, y: 0.9, w: 0.9, h: 0.9, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText('P', { x: 0.6, y: 0.9, w: 0.9, h: 0.9, fontSize: 28, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
  sl.addText('PASSIONATION', { x: 1.65, y: 0.95, w: 4, h: 0.45, fontSize: 13, bold: true, color: C.white, fontFace: FF.title, charSpacing: 3, margin: 0 });
  sl.addText('Influencer Marketing Platform', { x: 1.65, y: 1.35, w: 4, h: 0.35, fontSize: 10, color: 'A78BFA', fontFace: FF.body, margin: 0 });
  // Main title
  sl.addText('Staff Training Guide', { x: 0.6, y: 2.1, w: 6.2, h: 1.1, fontSize: 44, bold: true, color: C.white, fontFace: FF.title, margin: 0 });
  sl.addText('End-to-End Influencer Marketing Workflow', { x: 0.6, y: 3.2, w: 6.2, h: 0.55, fontSize: 17, color: 'C4B5FD', fontFace: FF.body, margin: 0 });
  // Meta info on purple block
  sl.addText([
    { text: 'From Ad Budget', options: { breakLine: true } },
    { text: 'to Campaign Close', options: { breakLine: true } },
    { text: '', options: { breakLine: true } },
    { text: '6 Modules', options: { bold: true, breakLine: true } },
    { text: '25 Slides' },
  ], { x: 7.35, y: 1.4, w: 2.5, h: 2.5, fontSize: 12, color: C.white, fontFace: FF.body, align: 'center' });
  // Bottom bar
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.2, w: 7.2, h: 0.425, fill: { color: '111827' }, line: { color: '111827' } });
  sl.addText('INTERNAL USE ONLY  ·  Passionation 2026', { x: 0.6, y: 5.2, w: 6.4, h: 0.425, fontSize: 9, color: C.muted, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ══ SLIDE 2: AGENDA ══════════════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'What You Will Learn Today', 'AGENDA');
  sl.addText('This training covers every step of the Passionation Influencer Hub — from planning budgets to closing campaigns.', { x: 0.5, y: 0.9, w: 9, h: 0.45, fontSize: 12, color: C.muted, fontFace: FF.body, margin: 0 });

  const modules = [
    { n: '01', title: 'Budget & Ad Planning', desc: 'Set social ad budgets, write Google RSA copy, drive creator signups', color: C.purple },
    { n: '02', title: 'Creator Registration', desc: 'Google Form collection, what data we gather, where it goes', color: '2563EB' },
    { n: '03', title: 'Influencer Management', desc: 'Reviewing applications, approving KOLs, database & shortlisting', color: C.teal },
    { n: '04', title: 'Email Communication', desc: 'Invitation, briefing, follow-up — using the email generator', color: '7C3AED' },
    { n: '05', title: 'Contract Management', desc: 'Auto-drafting affiliate, collab & ambassador agreements', color: C.orange },
    { n: '06', title: 'Campaign Execution & Reporting', desc: 'Kanban pipeline, execution checklist, analytics dashboard', color: C.green },
  ];

  const cols = [[0,1,2],[3,4,5]];
  cols.forEach((grp, ci) => {
    grp.forEach((idx, ri) => {
      const m = modules[idx];
      const x = 0.5 + ci * 4.8;
      const y = 1.5 + ri * 1.2;
      sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.4, h: 1.0, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
      sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h: 1.0, fill: { color: m.color }, line: { color: m.color } });
      sl.addShape(pres.shapes.OVAL, { x: x + 0.25, y: y + 0.22, w: 0.5, h: 0.5, fill: { color: m.color }, line: { color: m.color } });
      sl.addText(m.n, { x: x + 0.25, y: y + 0.22, w: 0.5, h: 0.5, fontSize: 12, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
      sl.addText(m.title, { x: x + 0.9, y: y + 0.05, w: 3.3, h: 0.38, fontSize: 13, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
      sl.addText(m.desc, { x: x + 0.9, y: y + 0.42, w: 3.3, h: 0.48, fontSize: 10, color: C.muted, fontFace: FF.body, margin: 0 });
    });
  });
}


// ══ SLIDE 3: BIG PICTURE WORKFLOW ════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'The Complete Influencer Marketing Workflow', 'BIG PICTURE');
  sl.addText('Every team member plays a role in this pipeline. Understand where you fit.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const steps = [
    { icon: '💰', label: 'Budget\n& Ad Planning', color: C.purple },
    { icon: '📋', label: 'Creator\nSignup Form', color: '2563EB' },
    { icon: '👥', label: 'Application\nReview', color: C.teal },
    { icon: '📧', label: 'Email\nOutreach', color: '7C3AED' },
    { icon: '📄', label: 'Contract\nDraft & Sign', color: C.orange },
    { icon: '🚀', label: 'Campaign\nExecution', color: C.green },
    { icon: '📊', label: 'Reporting\n& Analytics', color: '0F766E' },
  ];

  const startX = 0.35;
  const stepW = 1.22;
  const y = 1.5;

  steps.forEach((s, i) => {
    const x = startX + i * (stepW + 0.15);
    // Box
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: stepW, h: 2.8, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: stepW, h: 0.6, fill: { color: s.color }, line: { color: s.color } });
    // Step number
    sl.addText(String(i + 1), { x, y, w: stepW, h: 0.6, fontSize: 22, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    // Icon
    sl.addText(s.icon, { x, y: y + 0.7, w: stepW, h: 0.7, fontSize: 24, align: 'center', margin: 0 });
    // Label
    sl.addText(s.label, { x: x + 0.05, y: y + 1.45, w: stepW - 0.1, h: 0.9, fontSize: 10, bold: true, color: C.text, fontFace: FF.title, align: 'center', margin: 0 });
    // Arrow between steps
    if (i < steps.length - 1) {
      const ax = x + stepW + 0.01;
      sl.addShape(pres.shapes.LINE, { x: ax, y: y + 1.3, w: 0.14, h: 0, line: { color: C.muted, width: 1.2, endArrowType: 'open' } });
    }
  });

  // Bottom tagline
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 4.85, w: 10, h: 0.775, fill: { color: C.lavender }, line: { color: C.lavender } });
  sl.addText('🎯  All steps are managed inside the Passionation Influencer Hub — one platform, zero spreadsheet chaos.', { x: 0.5, y: 4.85, w: 9, h: 0.775, fontSize: 12, bold: false, color: C.purple, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ══ SECTION 1: BUDGET & AD PLANNING ══════════════════════════════════════════
addSectionSlide(1, 'Budget &\nAd Planning', 'How to allocate social ad spend to drive creator registrations.');


// ══ SLIDE 5: BUDGET STRATEGY ══════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Social Ad Budget Strategy for Creator Recruitment', 'MODULE 01');

  // Left: budget concept cards
  const cards = [
    { icon: '🎯', title: 'Objective', body: 'Drive nano KOL & affiliate creators to sign up via the Passionation registration form.', color: C.purple },
    { icon: '📱', title: 'Platforms', body: 'Meta (Instagram/Facebook) + Google Search (RSA). Meta for discovery; Google for intent.', color: '2563EB' },
    { icon: '💡', title: 'Targeting', body: 'Interest: content creation, affiliate marketing, beauty, fashion, lifestyle. Age: 18–35.', color: C.teal },
  ];
  cards.forEach((c, i) => {
    const y = 0.9 + i * 1.35;
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.45, y, w: 5.0, h: 1.2, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.45, y, w: 0.1, h: 1.2, fill: { color: c.color }, line: { color: c.color } });
    sl.addText(c.icon + '  ' + c.title, { x: 0.7, y: y + 0.1, w: 4.6, h: 0.38, fontSize: 13, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(c.body, { x: 0.7, y: y + 0.48, w: 4.6, h: 0.6, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });
  });

  // Right: budget table
  sl.addText('Suggested Budget Split', { x: 6.1, y: 0.9, w: 3.5, h: 0.38, fontSize: 13, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
  const tRows = [
    [{ text: 'Channel', options: { bold: true, color: C.white, fill: { color: C.night } } }, { text: 'Budget %', options: { bold: true, color: C.white, fill: { color: C.night } } }],
    ['Meta (Instagram)', '50%'],
    ['Google RSA', '30%'],
    ['TikTok Ads', '15%'],
    ['Contingency', '5%'],
  ];
  sl.addTable(tRows, { x: 6.1, y: 1.35, w: 3.5, h: 1.8, fontSize: 11, fontFace: FF.body, border: { pt: 1, color: 'E8E4FF' }, fill: { color: C.white }, colW: [2.3, 1.2] });

  sl.addText('💡 Key Rule', { x: 6.1, y: 3.3, w: 3.5, h: 0.35, fontSize: 12, bold: true, color: C.purple, fontFace: FF.title, margin: 0 });
  sl.addShape(pres.shapes.RECTANGLE, { x: 6.1, y: 3.65, w: 3.5, h: 1.4, fill: { color: C.lavender }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
  sl.addText('Set a cost-per-registration (CPR) target of RM 8–15 per creator. Pause any ad set exceeding RM 25 CPR and revise the creative.', { x: 6.2, y: 3.72, w: 3.3, h: 1.2, fontSize: 11, color: C.text, fontFace: FF.body, margin: 0 });
}


// ══ SLIDE 6: GOOGLE RSA AD COPY ══════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Google RSA Ad Copy — How to Use the Ads Sheet', 'MODULE 01');
  sl.addText('The Passionation_Google_RSA_AdCopy sheet contains ready-made headlines & descriptions for 5 ad groups.', { x: 0.5, y: 0.85, w: 9, h: 0.38, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const groups = [
    { code: 'AG1', name: 'Core Service', url: 'passionation.media/influencer-marketing-agency-malaysia', color: C.purple },
    { code: 'AG2', name: 'KOL & KOC', url: 'passionation.media/kol-marketing-agency-malaysia', color: '2563EB' },
    { code: 'AG3', name: 'Competitor Conquest', url: 'passionation.media/anymind-alternative', color: C.red },
    { code: 'AG4', name: 'TikTok & Social', url: 'passionation.media/tiktok-influencer-agency-malaysia', color: '0F766E' },
    { code: 'AG5', name: 'ROI & Performance', url: 'passionation.media/performance-influencer-marketing', color: C.orange },
  ];

  groups.forEach((g, i) => {
    const col = i < 3 ? 0 : 1;
    const row = i < 3 ? i : i - 3;
    const x = 0.45 + col * 4.9;
    const y = 1.42 + row * 1.28;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.4, h: 1.12, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h: 1.12, fill: { color: g.color }, line: { color: g.color } });
    sl.addShape(pres.shapes.OVAL, { x: x + 0.22, y: y + 0.3, w: 0.5, h: 0.5, fill: { color: g.color }, line: { color: g.color } });
    sl.addText(g.code, { x: x + 0.22, y: y + 0.3, w: 0.5, h: 0.5, fontSize: 9, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    sl.addText(g.name, { x: x + 0.88, y: y + 0.08, w: 3.4, h: 0.38, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(g.url, { x: x + 0.88, y: y + 0.48, w: 3.4, h: 0.5, fontSize: 9, color: C.muted, fontFace: FF.body, margin: 0 });
  });

  sl.addShape(pres.shapes.RECTANGLE, { x: 5.35, y: 3.72, w: 4.4, h: 1.12, fill: { color: C.lavender }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 5.35, y: 3.72, w: 0.1, h: 1.12, fill: { color: C.orange }, line: { color: C.orange } });
  sl.addText('📌  Best Practice', { x: 5.55, y: 3.78, w: 4.0, h: 0.35, fontSize: 11, bold: true, color: C.orange, fontFace: FF.title, margin: 0 });
  sl.addText('Use 15 headlines + 4 descriptions per ad group. Pin H1 and H3 (CTA). Run for 2 weeks before pausing underperformers.', { x: 5.55, y: 4.1, w: 4.0, h: 0.6, fontSize: 10, color: C.text, fontFace: FF.body, margin: 0 });
}


// ══ SECTION 2: CREATOR REGISTRATION ═══════════════════════════════════════════
addSectionSlide(2, 'Creator\nRegistration', 'The Google Form that captures every creator who wants to join Passionation.');


// ══ SLIDE 8: GOOGLE FORM OVERVIEW ════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'The Creator Registration Form — Overview', 'MODULE 02');
  sl.addText('Every nano influencer or affiliate creator who clicks our ad is directed to this form.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const sections = [
    { n: 1, label: 'About You', fields: 'Name · Email · Country · Referral source', color: C.purple },
    { n: 2, label: 'Social Media', fields: 'Instagram · TikTok · YouTube · Facebook · Primary platform', color: '2563EB' },
    { n: 3, label: 'Audience & Content', fields: 'Follower count · Engagement rate · Niche · Content style', color: C.teal },
    { n: 4, label: 'Past Collabs', fields: 'Brand experience · Past brands · Portfolio / media kit link', color: '7C3AED' },
    { n: 5, label: 'Partnership Preferences', fields: 'Partnership type · Payout method · Min rate · Exclusivity', color: C.orange },
    { n: 6, label: 'Final Details', fields: 'Open notes · 18+ confirmation checkbox', color: C.green },
  ];

  sections.forEach((s, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.45 + col * 4.8;
    const y = 1.35 + row * 1.35;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.4, h: 1.18, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h: 1.18, fill: { color: s.color }, line: { color: s.color } });
    sl.addShape(pres.shapes.OVAL, { x: x + 0.22, y: y + 0.32, w: 0.52, h: 0.52, fill: { color: s.color }, line: { color: s.color } });
    sl.addText(String(s.n), { x: x + 0.22, y: y + 0.32, w: 0.52, h: 0.52, fontSize: 14, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    sl.addText(s.label, { x: x + 0.88, y: y + 0.1, w: 3.4, h: 0.4, fontSize: 13, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(s.fields, { x: x + 0.88, y: y + 0.52, w: 3.4, h: 0.55, fontSize: 10, color: C.muted, fontFace: FF.body, margin: 0 });
  });
}


// ══ SLIDE 9: FORM → GOOGLE SHEET FLOW ═══════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Where Form Responses Go — Automatic Data Flow', 'MODULE 02');

  const flow = [
    { icon: '📣', label: 'Creator sees ad', sub: 'Meta / Google' },
    { icon: '📋', label: 'Fills Google Form', sub: '24 questions, 6 sections' },
    { icon: '📊', label: 'Auto-saved to Sheet', sub: 'Google Sheets (live)' },
    { icon: '🔄', label: 'Synced to Hub', sub: 'Form Responses tab' },
    { icon: '✅', label: 'Team reviews & approves', sub: 'One-click to KOL DB' },
  ];

  flow.forEach((f, i) => {
    const x = 0.5 + i * 1.88;
    // Box
    sl.addShape(pres.shapes.RECTANGLE, { x, y: 1.3, w: 1.6, h: 2.5, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y: 1.3, w: 1.6, h: 0.55, fill: { color: C.purple }, line: { color: C.purple } });
    sl.addText(String(i + 1), { x, y: 1.3, w: 1.6, h: 0.55, fontSize: 18, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    sl.addText(f.icon, { x, y: 1.95, w: 1.6, h: 0.65, fontSize: 22, align: 'center', margin: 0 });
    sl.addText(f.label, { x: x + 0.05, y: 2.65, w: 1.5, h: 0.55, fontSize: 11, bold: true, color: C.text, fontFace: FF.title, align: 'center', margin: 0 });
    sl.addText(f.sub, { x: x + 0.05, y: 3.22, w: 1.5, h: 0.45, fontSize: 9, color: C.muted, fontFace: FF.body, align: 'center', margin: 0 });
    // Arrow
    if (i < flow.length - 1) {
      sl.addShape(pres.shapes.LINE, { x: x + 1.6, y: 2.55, w: 0.28, h: 0, line: { color: C.muted, width: 1.5, endArrowType: 'open' } });
    }
  });

  // Note box
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 4.1, w: 9, h: 0.9, fill: { color: C.lavender }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
  sl.addText('📌  Important: The Google Sheet is the source of truth. The Hub reads from it automatically. Never manually edit the Sheet to change application status — always use the Hub\'s Form Responses tab.', { x: 0.7, y: 4.15, w: 8.6, h: 0.8, fontSize: 11, color: C.purple, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ══ SECTION 3: INFLUENCER MANAGEMENT ═════════════════════════════════════════
addSectionSlide(3, 'Influencer\nManagement', 'Reviewing applications, managing the KOL database, and shortlisting talent.');


// ══ SLIDE 11: REVIEWING APPLICATIONS ════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Reviewing Form Responses in the Hub', 'MODULE 03');
  sl.addText('Navigate to: Passionation Hub → Form Responses (left sidebar under "Applications")', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  // Screen mockup
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.5, h: 3.6, fill: { color: C.night }, shadow: makeShadow(), line: { color: C.purple, width: 2 } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.25, w: 5.5, h: 0.45, fill: { color: '111827' }, line: { color: '111827' } });
  sl.addText('● ● ●', { x: 0.65, y: 1.25, w: 1, h: 0.45, fontSize: 10, color: C.muted, fontFace: FF.body, valign: 'middle', margin: 0 });
  sl.addText('Form Responses  [Pending: 1]', { x: 1.4, y: 1.25, w: 4, h: 0.45, fontSize: 10, color: C.white, fontFace: FF.body, valign: 'middle', margin: 0 });
  // Filter tabs
  const tabs = ['All  3', 'Pending  1', 'Approved  2', 'Rejected  0'];
  tabs.forEach((t, i) => {
    const active = i === 1;
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.65 + i * 1.3, y: 1.82, w: 1.2, h: 0.3, fill: { color: active ? C.purple : '374151' }, line: { color: active ? C.purple : '374151' } });
    sl.addText(t, { x: 0.65 + i * 1.3, y: 1.82, w: 1.2, h: 0.3, fontSize: 9, color: C.white, fontFace: FF.body, align: 'center', valign: 'middle', margin: 0 });
  });
  // Application card mockup
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.65, y: 2.22, w: 5.2, h: 1.5, fill: { color: '1F2937' }, line: { color: '374151', width: 1 } });
  sl.addShape(pres.shapes.OVAL, { x: 0.8, y: 2.36, w: 0.52, h: 0.52, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText('HL', { x: 0.8, y: 2.36, w: 0.52, h: 0.52, fontSize: 12, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
  sl.addText('Hong Tuan Looa', { x: 1.42, y: 2.3, w: 2.5, h: 0.3, fontSize: 11, bold: true, color: C.white, fontFace: FF.body, margin: 0 });
  sl.addText('fabianlooa@hotmail.com · Malaysia · 01/06/2026', { x: 1.42, y: 2.58, w: 3.3, h: 0.25, fontSize: 8, color: C.muted, fontFace: FF.body, margin: 0 });
  sl.addShape(pres.shapes.RECTANGLE, { x: 4.5, y: 2.3, w: 0.65, h: 0.28, fill: { color: '92400E' }, line: { color: '92400E' } });
  sl.addText('Pending', { x: 4.5, y: 2.3, w: 0.65, h: 0.28, fontSize: 8, color: 'FDE68A', fontFace: FF.body, align: 'center', valign: 'middle', margin: 0 });
  // Approve/reject buttons
  sl.addShape(pres.shapes.RECTANGLE, { x: 3.15, y: 2.62, w: 1.25, h: 0.3, fill: { color: '14532D' }, line: { color: '14532D' } });
  sl.addText('✓ Approve → Add KOL', { x: 3.15, y: 2.62, w: 1.25, h: 0.3, fontSize: 7, color: 'A7F3D0', fontFace: FF.body, align: 'center', valign: 'middle', margin: 0 });
  sl.addShape(pres.shapes.RECTANGLE, { x: 4.48, y: 2.62, w: 0.72, h: 0.3, fill: { color: '7F1D1D' }, line: { color: '7F1D1D' } });
  sl.addText('✕ Reject', { x: 4.48, y: 2.62, w: 0.72, h: 0.3, fontSize: 7, color: 'FCA5A5', fontFace: FF.body, align: 'center', valign: 'middle', margin: 0 });
  // Detail rows
  const details = ['Platform: Instagram  ·  @fabianlooa', 'Followers: 5,001–10,000  ·  Engagement: 10%+', 'Niche: Travel & Lifestyle, Finance, Education'];
  details.forEach((d, i) => sl.addText(d, { x: 0.8, y: 3.0 + i * 0.24, w: 5.0, h: 0.22, fontSize: 8, color: 'D1D5DB', fontFace: FF.body, margin: 0 }));

  // Right: step-by-step
  const steps = [
    { n: 1, text: 'Open Form Responses tab in the Hub sidebar' },
    { n: 2, text: 'Filter by "Pending" to see new applications' },
    { n: 3, text: 'Review each card: platform, followers, niche, portfolio' },
    { n: 4, text: 'Click "✓ Approve → Add KOL" to instantly add to the KOL Database with pre-filled data' },
    { n: 5, text: 'Click "✕ Reject" to decline — the record is archived, not deleted' },
  ];
  sl.addText('Step-by-Step', { x: 6.3, y: 1.25, w: 3.5, h: 0.38, fontSize: 13, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
  steps.forEach((s, i) => {
    const y = 1.72 + i * 0.78;
    sl.addShape(pres.shapes.OVAL, { x: 6.3, y: y, w: 0.4, h: 0.4, fill: { color: C.purple }, line: { color: C.purple } });
    sl.addText(String(s.n), { x: 6.3, y: y, w: 0.4, h: 0.4, fontSize: 11, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    sl.addText(s.text, { x: 6.82, y: y, w: 2.95, h: 0.4, fontSize: 10, color: C.text, fontFace: FF.body, valign: 'middle', margin: 0 });
    if (i < steps.length - 1) sl.addShape(pres.shapes.LINE, { x: 6.49, y: y + 0.4, w: 0, h: 0.38, line: { color: C.muted, width: 1 } });
  });
}


// ══ SLIDE 12: KOL DATABASE ════════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'KOL Database — Managing Your Creator List', 'MODULE 03');
  sl.addText('The KOL Database is your master list. Every approved applicant lands here automatically.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const features = [
    { icon: '🔍', title: 'Search & Filter', body: 'Filter by platform, niche, status, or search by name/handle in real time.', color: C.purple },
    { icon: '➕', title: 'Add KOL Manually', body: 'Use "Add KOL" button for direct adds. Fill name, handle, followers, niche.', color: '2563EB' },
    { icon: '⬆', title: 'Bulk Import via CSV', body: 'Import hundreds of KOLs at once using the 4-step CSV wizard.', color: C.teal },
    { icon: '📧', title: 'Bulk Email', body: 'Select multiple KOLs → "Bulk Email" → choose template → copy all emails.', color: '7C3AED' },
    { icon: '📄', title: 'Quick Contract', body: 'Click the 📄 icon next to any KOL to instantly open the Contract Drafter.', color: C.orange },
    { icon: '⬇', title: 'Export CSV', body: 'Download the full database as a CSV for external reporting or backups.', color: C.green },
  ];

  features.forEach((f, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.45 + col * 3.15;
    const y = 1.35 + row * 1.95;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.9, h: 1.75, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h: 1.75, fill: { color: f.color }, line: { color: f.color } });
    sl.addText(f.icon + '  ' + f.title, { x: x + 0.25, y: y + 0.12, w: 2.5, h: 0.42, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(f.body, { x: x + 0.25, y: y + 0.55, w: 2.5, h: 1.0, fontSize: 10, color: C.muted, fontFace: FF.body, margin: 0 });
  });
}


// ══ SLIDE 13: SOURCING PLANNER ════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Sourcing Planner — Shortlisting the Right KOLs', 'MODULE 03');
  sl.addText('Use the Sourcing Planner to match KOLs to a specific campaign brief automatically.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  // Left: form inputs mockup
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 1.3, w: 4.3, h: 3.55, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 1.3, w: 4.3, h: 0.5, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText('🎯  Campaign Brief', { x: 0.6, y: 1.3, w: 4.0, h: 0.5, fontSize: 12, bold: true, color: C.white, fontFace: FF.title, valign: 'middle', margin: 0 });

  const fields = [
    { label: 'Campaign Goal', val: 'Product Launch' },
    { label: 'Target Niche', val: 'Beauty' },
    { label: 'Min. Followers', val: '5K+' },
    { label: 'Platform', val: 'Instagram' },
    { label: 'Budget (RM)', val: '5,000' },
  ];
  fields.forEach((f, i) => {
    const y = 1.98 + i * 0.55;
    sl.addText(f.label, { x: 0.65, y, w: 1.7, h: 0.38, fontSize: 9, bold: true, color: C.muted, fontFace: FF.body, valign: 'middle', margin: 0 });
    sl.addShape(pres.shapes.RECTANGLE, { x: 2.45, y: y + 0.04, w: 2.1, h: 0.3, fill: { color: C.offWhite }, line: { color: C.border || 'E5E7EB', width: 1 } });
    sl.addText(f.val, { x: 2.55, y: y + 0.04, w: 1.9, h: 0.3, fontSize: 9, color: C.text, fontFace: FF.body, valign: 'middle', margin: 0 });
  });
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.65, y: 4.5, w: 3.9, h: 0.28, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText('Find Matching KOLs →', { x: 0.65, y: 4.5, w: 3.9, h: 0.28, fontSize: 10, bold: true, color: C.white, fontFace: FF.body, align: 'center', valign: 'middle', margin: 0 });

  // Right: results & budget
  const results = [
    { name: 'Aisha Rahman', handle: '@aishabeauty', f: '8,500', cost: 'RM 200' },
    { name: 'Nina Lau', handle: '@ninalifestyle', f: '6,200', cost: 'RM 200' },
    { name: 'Kyle Tan', handle: '@kylefitlife', f: '22,000', cost: 'RM 500' },
  ];
  sl.addText('Matching KOLs  (3 found)', { x: 5.05, y: 1.3, w: 4.5, h: 0.38, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
  results.forEach((r, i) => {
    const y = 1.78 + i * 0.72;
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.05, y, w: 4.5, h: 0.6, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x: 5.05, y, w: 0.08, h: 0.6, fill: { color: C.purple }, line: { color: C.purple } });
    sl.addText(r.name, { x: 5.22, y: y + 0.05, w: 2.2, h: 0.26, fontSize: 11, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(r.handle + '  ·  ' + r.f + ' followers', { x: 5.22, y: y + 0.3, w: 2.8, h: 0.22, fontSize: 9, color: C.muted, fontFace: FF.body, margin: 0 });
    sl.addShape(pres.shapes.RECTANGLE, { x: 8.55, y: y + 0.14, w: 0.85, h: 0.3, fill: { color: C.lavender }, line: { color: C.lavender } });
    sl.addText('~' + r.cost, { x: 8.55, y: y + 0.14, w: 0.85, h: 0.3, fontSize: 9, bold: true, color: C.purple, fontFace: FF.body, align: 'center', valign: 'middle', margin: 0 });
    sl.addShape(pres.shapes.RECTANGLE, { x: 9.45, y: y + 0.14, w: 0.0, h: 0.3, fill: { color: C.green }, line: { color: C.green } });
  });

  // Budget estimator
  sl.addShape(pres.shapes.RECTANGLE, { x: 5.05, y: 4.0, w: 4.5, h: 1.2, fill: { color: C.lavender }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
  sl.addText('💰  Budget Estimator Result', { x: 5.25, y: 4.06, w: 4.0, h: 0.35, fontSize: 11, bold: true, color: C.purple, fontFace: FF.title, margin: 0 });
  sl.addText('RM 5,000 budget covers approx. 3 KOLs within range.\nEst. total cost: RM 900  ·  Remaining: RM 4,100 for content boosting.', { x: 5.25, y: 4.4, w: 4.1, h: 0.7, fontSize: 10, color: C.text, fontFace: FF.body, margin: 0 });
}


// ══ SECTION 4: EMAIL COMMUNICATION ════════════════════════════════════════════
addSectionSlide(4, 'Email\nCommunication', 'Automated personalised emails using the built-in Email Generator.');


// ══ SLIDE 15: EMAIL GENERATOR ════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Email Generator — 6 Templates at Your Fingertips', 'MODULE 04');
  sl.addText('Navigate to: Hub → Email Generator. All templates auto-personalise with the KOL\'s name, campaign, and fee.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const templates = [
    { icon: '✉️', name: 'Collaboration Invite', when: 'First contact with a shortlisted KOL', color: C.purple },
    { icon: '📋', name: 'Campaign Brief', when: 'After KOL agrees — send full campaign details', color: '2563EB' },
    { icon: '🔔', name: 'Follow-up', when: 'No reply after 3–5 days', color: C.teal },
    { icon: '✅', name: 'Content Approval', when: 'Request draft content before posting', color: '7C3AED' },
    { icon: '💸', name: 'Payment Confirmation', when: 'After payment is processed', color: C.green },
    { icon: '🙏', name: 'Thank You', when: 'Campaign close — keep the relationship warm', color: C.orange },
  ];

  templates.forEach((t, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const x = 0.45 + col * 3.15;
    const y = 1.35 + row * 1.95;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.9, h: 1.75, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.1, h: 1.75, fill: { color: t.color }, line: { color: t.color } });
    sl.addText(t.icon, { x: x + 0.2, y: y + 0.15, w: 2.6, h: 0.5, fontSize: 20, margin: 0 });
    sl.addText(t.name, { x: x + 0.2, y: y + 0.65, w: 2.6, h: 0.42, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText('When: ' + t.when, { x: x + 0.2, y: y + 1.06, w: 2.6, h: 0.58, fontSize: 9, color: C.muted, fontFace: FF.body, margin: 0 });
  });
}


// ══ SLIDE 16: HOW TO SEND AN EMAIL ═══════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'How to Generate & Send an Email — Step by Step', 'MODULE 04');

  const steps = [
    { icon: '1', text: 'Go to Email Generator in the sidebar', detail: 'Under the "Automation" section' },
    { icon: '2', text: 'Select the template type', detail: 'e.g. "Collaboration Invite" for a new KOL' },
    { icon: '3', text: 'Fill in the fields', detail: 'KOL name, your name, brand, product, fee, date' },
    { icon: '4', text: 'Review the live preview', detail: 'The email updates in real time as you type' },
    { icon: '5', text: 'Click "Copy Email"', detail: 'Entire email is copied to your clipboard' },
    { icon: '6', text: 'Paste into Gmail / Outlook and send', detail: 'The email is already personalised and ready' },
  ];

  steps.forEach((s, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.45 + col * 4.75;
    const y = 1.05 + row * 1.38;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.4, h: 1.22, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.OVAL, { x: x + 0.2, y: y + 0.34, w: 0.52, h: 0.52, fill: { color: C.purple }, line: { color: C.purple } });
    sl.addText(s.icon, { x: x + 0.2, y: y + 0.34, w: 0.52, h: 0.52, fontSize: 13, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    sl.addText(s.text, { x: x + 0.88, y: y + 0.12, w: 3.35, h: 0.4, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(s.detail, { x: x + 0.88, y: y + 0.52, w: 3.35, h: 0.55, fontSize: 10, color: C.muted, fontFace: FF.body, margin: 0 });
  });

  // Bulk tip
  sl.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 5.0, w: 9.1, h: 0.42, fill: { color: C.lavender }, line: { color: C.lavender } });
  sl.addText('💡  Bulk Email: Select multiple KOLs in the KOL Database → "Bulk Email" → choose template → all emails are generated at once, separated by KOL name.', { x: 0.65, y: 5.0, w: 8.7, h: 0.42, fontSize: 10, color: C.purple, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ══ SECTION 5: CONTRACT MANAGEMENT ════════════════════════════════════════════
addSectionSlide(5, 'Contract\nManagement', 'Auto-drafting legal agreements for affiliates, collaborations & ambassadors.');


// ══ SLIDE 18: CONTRACT TYPES ══════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Three Contract Types — Which to Use When', 'MODULE 05');
  sl.addText('Navigate to: Hub → Contract Drafter. Select the tab that matches the partnership type.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const contracts = [
    {
      type: 'Affiliate', icon: '🔗', color: C.purple,
      when: 'KOL earns commission per sale (% of revenue). No flat fee.',
      includes: ['Unique promo / affiliate code', 'Commission % and tracking method', 'Monthly payout terms'],
      useFor: 'Nano KOLs, bloggers, micro-affiliates',
    },
    {
      type: 'Collaboration', icon: '🤝', color: '2563EB',
      when: 'One-off campaign. KOL is paid a flat fee for specific deliverables.',
      includes: ['Deliverables list (posts, reels, stories)', 'Flat fee + payment timeline', 'Content approval clause'],
      useFor: 'Product launches, event promotions',
    },
    {
      type: 'Ambassador', icon: '🌟', color: C.orange,
      when: 'Long-term partnership with exclusivity. Ongoing content commitment.',
      includes: ['Duration (e.g. 6 months)', 'Exclusivity scope (category / market)', 'Renewal and exit clauses'],
      useFor: 'Top-performing KOLs, brand faces',
    },
  ];

  contracts.forEach((c, i) => {
    const x = 0.45 + i * 3.15;
    const y = 1.3;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.9, h: 4.1, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.9, h: 0.65, fill: { color: c.color }, line: { color: c.color } });
    sl.addText(c.icon + '  ' + c.type, { x: x + 0.1, y: y, w: 2.7, h: 0.65, fontSize: 15, bold: true, color: C.white, fontFace: FF.title, valign: 'middle', margin: 0 });
    sl.addText('WHEN TO USE', { x: x + 0.15, y: y + 0.75, w: 2.6, h: 0.25, fontSize: 8, bold: true, color: C.muted, fontFace: FF.body, charSpacing: 2, margin: 0 });
    sl.addText(c.when, { x: x + 0.15, y: y + 0.98, w: 2.6, h: 0.65, fontSize: 10, color: C.text, fontFace: FF.body, margin: 0 });
    sl.addText('WHAT\'S INCLUDED', { x: x + 0.15, y: y + 1.72, w: 2.6, h: 0.25, fontSize: 8, bold: true, color: C.muted, fontFace: FF.body, charSpacing: 2, margin: 0 });
    c.includes.forEach((inc, ii) => {
      sl.addText([{ text: '•  ' + inc, options: {} }], { x: x + 0.15, y: y + 2.0 + ii * 0.38, w: 2.6, h: 0.35, fontSize: 10, color: C.text, fontFace: FF.body, margin: 0 });
    });
    sl.addShape(pres.shapes.RECTANGLE, { x: x + 0.1, y: y + 3.3, w: 2.7, h: 0.62, fill: { color: C.lavender }, line: { color: C.lavender } });
    sl.addText('Best for: ' + c.useFor, { x: x + 0.2, y: y + 3.34, w: 2.5, h: 0.54, fontSize: 9, bold: true, color: c.color, fontFace: FF.body, valign: 'middle', margin: 0 });
  });
}


// ══ SLIDE 19: DRAFTING A CONTRACT ═════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'How to Draft a Contract — Step by Step', 'MODULE 05');

  const steps = [
    { n: 1, text: 'Open Contract Drafter', sub: 'Sidebar → Contract Drafter' },
    { n: 2, text: 'Select contract type', sub: 'Tab: Affiliate / Collaboration / Ambassador' },
    { n: 3, text: 'Enter KOL details', sub: 'Name, IC/Passport, email' },
    { n: 4, text: 'Enter campaign details', sub: 'Brand, campaign name, dates, deliverables' },
    { n: 5, text: 'Set payment terms', sub: 'Flat fee / commission rate / affiliate code' },
    { n: 6, text: 'Preview live contract', sub: 'Full legal text appears on the right panel' },
    { n: 7, text: 'Click "Copy Contract"', sub: 'Paste into Word / Google Docs for final signing' },
    { n: 8, text: 'Click "Save Draft"', sub: 'Saved to your Hub for reference' },
  ];

  const left = steps.slice(0, 4);
  const right = steps.slice(4);

  [left, right].forEach((col, ci) => {
    col.forEach((s, i) => {
      const x = 0.45 + ci * 4.75;
      const y = 1.0 + i * 1.1;
      sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.4, h: 0.96, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
      sl.addShape(pres.shapes.OVAL, { x: x + 0.18, y: y + 0.22, w: 0.52, h: 0.52, fill: { color: C.purple }, line: { color: C.purple } });
      sl.addText(String(s.n), { x: x + 0.18, y: y + 0.22, w: 0.52, h: 0.52, fontSize: 13, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
      sl.addText(s.text, { x: x + 0.86, y: y + 0.08, w: 3.38, h: 0.38, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
      sl.addText(s.sub, { x: x + 0.86, y: y + 0.48, w: 3.38, h: 0.34, fontSize: 10, color: C.muted, fontFace: FF.body, margin: 0 });
    });
  });

  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.34, w: 10, h: 0.285, fill: { color: C.lavender }, line: { color: C.lavender } });
  sl.addText('⚠️  Always have the KOL sign the contract before any content goes live. Keep a signed copy in your shared drive.', { x: 0.5, y: 5.34, w: 9, h: 0.285, fontSize: 10, color: C.purple, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ══ SECTION 6: CAMPAIGN EXECUTION ════════════════════════════════════════════
addSectionSlide(6, 'Campaign Execution\n& Reporting', 'Managing live campaigns and measuring performance in the Hub.');


// ══ SLIDE 21: CAMPAIGN KANBAN ═════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Campaign Management — Kanban Board', 'MODULE 06');
  sl.addText('Navigate to: Hub → Campaigns. Each campaign moves through 4 stages.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const stages = [
    {
      name: 'Planning', color: C.purple, progress: 10,
      tasks: ['Define campaign brief', 'Set KOL target & budget', 'Shortlist KOLs from Sourcing Planner'],
    },
    {
      name: 'Active', color: C.green, progress: 40,
      tasks: ['Contracts signed', 'Briefs sent to KOLs', 'Content in creation'],
    },
    {
      name: 'Review', color: C.orange, progress: 75,
      tasks: ['Content submitted for review', 'Approve / request revisions', 'Schedule posts for go-live'],
    },
    {
      name: 'Completed', color: C.muted, progress: 100,
      tasks: ['Content live & verified', 'Performance data collected', 'Payments processed'],
    },
  ];

  stages.forEach((s, i) => {
    const x = 0.45 + i * 2.38;
    const y = 1.32;
    // Column header
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.1, h: 0.45, fill: { color: s.color }, line: { color: s.color } });
    sl.addText(s.name, { x, y, w: 2.1, h: 0.45, fontSize: 12, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
    // Tasks card
    sl.addShape(pres.shapes.RECTANGLE, { x, y: y + 0.5, w: 2.1, h: 2.8, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    s.tasks.forEach((t, ti) => {
      sl.addShape(pres.shapes.RECTANGLE, { x: x + 0.12, y: y + 0.65 + ti * 0.82, w: 1.86, h: 0.68, fill: { color: C.offWhite }, line: { color: 'E8E4FF', width: 1 } });
      sl.addShape(pres.shapes.RECTANGLE, { x: x + 0.12, y: y + 0.65 + ti * 0.82, w: 0.06, h: 0.68, fill: { color: s.color }, line: { color: s.color } });
      sl.addText(t, { x: x + 0.24, y: y + 0.68 + ti * 0.82, w: 1.7, h: 0.62, fontSize: 9, color: C.text, fontFace: FF.body, valign: 'middle', margin: 0 });
    });
    // Progress bar
    sl.addShape(pres.shapes.RECTANGLE, { x, y: y + 3.35, w: 2.1, h: 0.18, fill: { color: 'E8E4FF' }, line: { color: 'E8E4FF' } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y: y + 3.35, w: 2.1 * s.progress / 100, h: 0.18, fill: { color: s.color }, line: { color: s.color } });
    sl.addText(s.progress + '%', { x, y: y + 3.55, w: 2.1, h: 0.28, fontSize: 9, color: C.muted, fontFace: FF.body, align: 'center', margin: 0 });
  });

  sl.addShape(pres.shapes.RECTANGLE, { x: 0.45, y: 5.0, w: 9.1, h: 0.42, fill: { color: C.lavender }, line: { color: C.lavender } });
  sl.addText('💡  To move a campaign: Click the → [Stage] buttons inside any campaign card. The board updates instantly.', { x: 0.65, y: 5.0, w: 8.7, h: 0.42, fontSize: 10, color: C.purple, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ══ SLIDE 22: EXECUTION CHECKLIST ════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Campaign Execution Checklist', 'MODULE 06');
  sl.addText('Use this checklist for every campaign. Share it with your KOL as part of the briefing.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const phases = [
    {
      label: 'Pre-Campaign', color: C.purple,
      items: ['Brief signed and sent to KOL', 'Contract executed (all parties signed)', 'Affiliate code / tracking link set up', 'Content guidelines shared', 'Go-live date confirmed'],
    },
    {
      label: 'During Campaign', color: C.green,
      items: ['Draft content reviewed & approved', 'Post published on agreed date & time', 'Caption includes promo code + disclosure (#ad)', 'Post tagged @passionation', 'Screenshot / link sent to team'],
    },
    {
      label: 'Post-Campaign', color: C.orange,
      items: ['Performance data collected (reach, engagement, clicks, sales)', 'Payment processed within 14 days', 'Thank-you email sent', 'Campaign moved to "Completed" in Hub', 'KOL status updated in database'],
    },
  ];

  phases.forEach((p, i) => {
    const x = 0.45 + i * 3.15;
    const y = 1.3;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.9, h: 4.1, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.9, h: 0.5, fill: { color: p.color }, line: { color: p.color } });
    sl.addText(p.label, { x: x + 0.1, y, w: 2.7, h: 0.5, fontSize: 13, bold: true, color: C.white, fontFace: FF.title, valign: 'middle', margin: 0 });
    p.items.forEach((item, ii) => {
      sl.addShape(pres.shapes.OVAL, { x: x + 0.18, y: y + 0.65 + ii * 0.68, w: 0.32, h: 0.32, fill: { color: p.color }, line: { color: p.color } });
      sl.addText('✓', { x: x + 0.18, y: y + 0.65 + ii * 0.68, w: 0.32, h: 0.32, fontSize: 9, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });
      sl.addText(item, { x: x + 0.6, y: y + 0.65 + ii * 0.68, w: 2.2, h: 0.32, fontSize: 9.5, color: C.text, fontFace: FF.body, valign: 'middle', margin: 0 });
    });
  });
}


// ══ SLIDE 23: REPORTS ════════════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Reports & Analytics Dashboard', 'MODULE 06');
  sl.addText('Navigate to: Hub → Reports. Charts update automatically as your KOL database grows.', { x: 0.5, y: 0.85, w: 9, h: 0.35, fontSize: 11, color: C.muted, fontFace: FF.body, margin: 0 });

  const metrics = [
    { icon: '📈', label: 'Total Reach', sub: 'Combined followers across all KOLs', color: C.purple },
    { icon: '💬', label: 'Avg Engagement', sub: 'Mean engagement rate across database', color: '2563EB' },
    { icon: '🎯', label: 'Nano KOLs', sub: 'Creators with 1K–10K followers', color: C.teal },
    { icon: '🌐', label: 'Top Platform', sub: 'Most represented platform in your DB', color: C.orange },
  ];

  metrics.forEach((m, i) => {
    const x = 0.45 + i * 2.38;
    sl.addShape(pres.shapes.RECTANGLE, { x, y: 1.3, w: 2.1, h: 1.1, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y: 1.3, w: 0.08, h: 1.1, fill: { color: m.color }, line: { color: m.color } });
    sl.addText(m.icon, { x: x + 0.18, y: 1.34, w: 1.8, h: 0.45, fontSize: 18, margin: 0 });
    sl.addText(m.label, { x: x + 0.18, y: 1.78, w: 1.8, h: 0.3, fontSize: 10, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(m.sub, { x: x + 0.18, y: 2.06, w: 1.8, h: 0.27, fontSize: 8, color: C.muted, fontFace: FF.body, margin: 0 });
  });

  const charts = [
    { name: 'Platform Distribution', icon: '🍩', desc: 'Doughnut chart showing Instagram vs TikTok vs YouTube split across all KOLs.' },
    { name: 'KOL Tier Breakdown', icon: '📊', desc: 'Bar chart: Nano (1K–10K) · Micro (10K–100K) · Macro (100K–1M) · Mega (1M+).' },
    { name: 'Niche Coverage', icon: '🎨', desc: 'Which content niches are most represented — helps identify gaps for recruitment.' },
    { name: 'Status Overview', icon: '🔵', desc: 'Active vs Pending vs Invited vs Inactive KOLs at a glance.' },
  ];

  charts.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = 0.45 + col * 4.75;
    const y = 2.62 + row * 1.28;
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.4, h: 1.1, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
    sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.08, h: 1.1, fill: { color: C.purple }, line: { color: C.purple } });
    sl.addText(c.icon + '  ' + c.name, { x: x + 0.22, y: y + 0.08, w: 4.0, h: 0.38, fontSize: 12, bold: true, color: C.text, fontFace: FF.title, margin: 0 });
    sl.addText(c.desc, { x: x + 0.22, y: y + 0.48, w: 4.0, h: 0.52, fontSize: 10, color: C.muted, fontFace: FF.body, margin: 0 });
  });
}


// ══ SLIDE 24: QUICK REFERENCE ════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  addHeader(sl, 'Quick Reference — Passionation Hub Navigation', 'REFERENCE');

  const nav = [
    { section: 'Overview', items: [{ page: 'Dashboard', desc: 'Metrics, campaign pipeline, activity feed, niche chart' }] },
    { section: 'Influencers', items: [
      { page: 'KOL Database', desc: 'Full creator list · search · filter · bulk actions' },
      { page: 'Bulk Import', desc: '4-step CSV wizard to add hundreds of KOLs at once' },
      { page: 'Sourcing Planner', desc: 'Match KOLs to a campaign brief with budget estimator' },
    ]},
    { section: 'Campaigns', items: [{ page: 'Campaigns', desc: 'Kanban board · Planning → Active → Review → Completed' }] },
    { section: 'Automation', items: [
      { page: 'Email Generator', desc: '6 templates · personalised · bulk copy' },
      { page: 'Contract Drafter', desc: 'Affiliate · Collaboration · Ambassador auto-contracts' },
    ]},
    { section: 'Applications', items: [{ page: 'Form Responses', desc: 'Live Google Sheet sync · Approve / Reject applications' }] },
    { section: 'Analytics', items: [{ page: 'Reports', desc: '4 charts · platform · tier · niche · status breakdown' }] },
  ];

  let y = 1.1;
  nav.forEach(sec => {
    sl.addText(sec.section.toUpperCase(), { x: 0.5, y, w: 2.0, h: 0.28, fontSize: 8, bold: true, color: C.muted, fontFace: FF.body, charSpacing: 3, margin: 0 });
    y += 0.3;
    sec.items.forEach(item => {
      sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 9.0, h: 0.42, fill: { color: C.white }, shadow: makeShadow(), line: { color: 'E8E4FF', width: 1 } });
      sl.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 0.08, h: 0.42, fill: { color: C.purple }, line: { color: C.purple } });
      sl.addText(item.page, { x: 0.72, y, w: 2.2, h: 0.42, fontSize: 11, bold: true, color: C.text, fontFace: FF.title, valign: 'middle', margin: 0 });
      sl.addShape(pres.shapes.LINE, { x: 2.95, y: y + 0.12, w: 0, h: 0.18, line: { color: 'E8E4FF', width: 1 } });
      sl.addText(item.desc, { x: 3.1, y, w: 6.2, h: 0.42, fontSize: 10, color: C.muted, fontFace: FF.body, valign: 'middle', margin: 0 });
      y += 0.48;
    });
    y += 0.1;
  });
}


// ══ SLIDE 25: CLOSING ═════════════════════════════════════════════════════════
{
  const sl = pres.addSlide();
  sl.background = { color: C.night };
  // Right purple block
  sl.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 0, w: 2.8, h: 5.625, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addShape(pres.shapes.RECTANGLE, { x: 7.2, y: 0, w: 0.2, h: 5.625, fill: { color: C.darkPurp }, line: { color: C.darkPurp } });

  sl.addShape(pres.shapes.OVAL, { x: 0.6, y: 0.85, w: 0.9, h: 0.9, fill: { color: C.purple }, line: { color: C.purple } });
  sl.addText('P', { x: 0.6, y: 0.85, w: 0.9, h: 0.9, fontSize: 28, bold: true, color: C.white, fontFace: FF.title, align: 'center', valign: 'middle', margin: 0 });

  sl.addText('You\'re Ready to Go! 🚀', { x: 0.6, y: 2.0, w: 6.3, h: 0.9, fontSize: 38, bold: true, color: C.white, fontFace: FF.title, margin: 0 });
  sl.addText('Questions? Reach out to your team lead or revisit this deck anytime.', { x: 0.6, y: 2.95, w: 6.3, h: 0.55, fontSize: 14, color: 'C4B5FD', fontFace: FF.body, margin: 0 });

  const bullets = [
    '📊  Reports update in real time as your database grows',
    '📧  All emails are personalised — never generic',
    '📄  Contracts are legally structured — always save a signed copy',
    '🔄  Form Responses sync from Google Sheets automatically',
  ];
  bullets.forEach((b, i) => {
    sl.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 3.75 + i * 0.38, w: 6.35, h: 0.33, fill: { color: '1F2937' }, line: { color: '374151', width: 1 } });
    sl.addText(b, { x: 0.75, y: 3.75 + i * 0.38, w: 6.1, h: 0.33, fontSize: 10, color: 'D1D5DB', fontFace: FF.body, valign: 'middle', margin: 0 });
  });

  // Side panel content
  sl.addText('Hub Modules', { x: 7.35, y: 1.0, w: 2.5, h: 0.38, fontSize: 11, bold: true, color: C.white, fontFace: FF.title, align: 'center', margin: 0 });
  const mods = ['Budget & Ads', 'Creator Signup', 'KOL Database', 'Email Generator', 'Contracts', 'Campaigns', 'Reports'];
  mods.forEach((m, i) => {
    sl.addText('✓  ' + m, { x: 7.4, y: 1.5 + i * 0.48, w: 2.4, h: 0.38, fontSize: 10, color: C.white, fontFace: FF.body, valign: 'middle', margin: 0 });
  });

  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 5.2, w: 7.2, h: 0.425, fill: { color: '111827' }, line: { color: '111827' } });
  sl.addText('INTERNAL USE ONLY  ·  Passionation 2026  ·  Version 1.0', { x: 0.6, y: 5.2, w: 6.4, h: 0.425, fontSize: 9, color: C.muted, fontFace: FF.body, valign: 'middle', margin: 0 });
}


// ── WRITE FILE ────────────────────────────────────────────────────────────────
pres.writeFile({ fileName: '/sessions/great-kind-johnson/mnt/outputs/Passionation_IMM_Training_Deck.pptx' })
  .then(() => console.log('✅ Deck written successfully'))
  .catch(err => { console.error('❌ Error:', err); process.exit(1); });
