const pptxgen = require('/tmp/pptx/node_modules/pptxgenjs');
const pres = new pptxgen();
pres.layout = 'LAYOUT_16x9';
pres.author = 'Passionation';
pres.title = 'Passionation Influencer Marketing Hub — Staff Training';

const C = {
  purple:'7C3AED', darkPurp:'4C1D95', night:'1A1A2E', lavender:'EDE9FE',
  white:'FFFFFF', offWhite:'F8F7FF', muted:'6B6B80', text:'1A1A2E',
  green:'16A34A', orange:'D97706', red:'DC2626', teal:'0891B2',
  blue:'2563EB', gray:'F3F4F6',
};
const FF = 'Calibri';
const makeSh = () => ({ type:'outer', color:'000000', blur:8, offset:2, angle:135, opacity:0.09 });
const accentBar = (sl,x,y,h,color) => sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h,fill:{color:color||C.purple},line:{color:color||C.purple}});

function addHeader(sl,title,tag){
  sl.background={color:C.offWhite};
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:0,w:10,h:0.68,fill:{color:C.night},line:{color:C.night}});
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:0,w:0.18,h:0.68,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText(title,{x:0.36,y:0,w:7.6,h:0.68,fontSize:20,bold:true,color:C.white,fontFace:FF,valign:'middle',margin:0});
  if(tag) sl.addText(tag,{x:8.1,y:0,w:1.75,h:0.68,fontSize:9,bold:true,color:'A78BFA',fontFace:FF,valign:'middle',align:'right',margin:0,charSpacing:2});
}

function addSection(n,title,sub){
  const sl=pres.addSlide();
  sl.background={color:C.offWhite};
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:0,w:3.6,h:5.625,fill:{color:C.night},line:{color:C.night}});
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:0,w:0.18,h:5.625,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText('0'+n,{x:0.35,y:1.1,w:2.9,h:1.4,fontSize:72,bold:true,color:C.purple,fontFace:FF,align:'center',margin:0});
  sl.addText('SECTION',{x:0.35,y:2.45,w:2.9,h:0.4,fontSize:10,bold:true,color:'A78BFA',fontFace:FF,align:'center',charSpacing:4,margin:0});
  sl.addText(title,{x:3.9,y:1.55,w:5.8,h:1.3,fontSize:34,bold:true,color:C.text,fontFace:FF,margin:0});
  sl.addShape(pres.shapes.RECTANGLE,{x:3.9,y:2.95,w:0.55,h:0.07,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText(sub,{x:3.9,y:3.1,w:5.8,h:1.1,fontSize:14,color:C.muted,fontFace:FF,margin:0});
  return sl;
}

function card(sl,x,y,w,h,opts={}){
  sl.addShape(pres.shapes.RECTANGLE,{x,y,w,h,fill:{color:opts.bg||C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
  if(opts.accent!==false) sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h,fill:{color:opts.ac||C.purple},line:{color:opts.ac||C.purple}});
}

// ===== SLIDE 1: COVER =====
{
  const sl=pres.addSlide();
  sl.background={color:C.night};
  sl.addShape(pres.shapes.RECTANGLE,{x:7.2,y:0,w:2.8,h:5.625,fill:{color:C.purple},line:{color:C.purple}});
  sl.addShape(pres.shapes.RECTANGLE,{x:7.2,y:0,w:0.2,h:5.625,fill:{color:C.darkPurp},line:{color:C.darkPurp}});
  sl.addShape(pres.shapes.OVAL,{x:0.6,y:0.85,w:0.9,h:0.9,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText('P',{x:0.6,y:0.85,w:0.9,h:0.9,fontSize:28,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
  sl.addText('PASSIONATION',{x:1.65,y:0.92,w:4.5,h:0.42,fontSize:13,bold:true,color:C.white,fontFace:FF,charSpacing:3,margin:0});
  sl.addText('Influencer Marketing Platform',{x:1.65,y:1.32,w:4.5,h:0.35,fontSize:10,color:'A78BFA',fontFace:FF,margin:0});
  sl.addText('Staff Training Guide',{x:0.6,y:2.05,w:6.3,h:1.0,fontSize:44,bold:true,color:C.white,fontFace:FF,margin:0});
  sl.addText('End-to-End Influencer Marketing Workflow',{x:0.6,y:3.1,w:6.3,h:0.5,fontSize:17,color:'C4B5FD',fontFace:FF,margin:0});
  sl.addText([
    {text:'From Ad Budget',options:{breakLine:true}},{text:'to Campaign Close',options:{breakLine:true}},
    {text:'',options:{breakLine:true}},{text:'6 Training Modules',options:{bold:true,breakLine:true}},
    {text:'25 Slides'},
  ],{x:7.35,y:1.4,w:2.5,h:2.5,fontSize:12,color:C.white,fontFace:FF,align:'center'});
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:5.2,w:7.2,h:0.425,fill:{color:'111827'},line:{color:'111827'}});
  sl.addText('INTERNAL USE ONLY  -  Passionation 2026',{x:0.6,y:5.2,w:6.4,h:0.425,fontSize:9,color:C.muted,fontFace:FF,valign:'middle',margin:0});
}

// ===== SLIDE 2: AGENDA =====
{
  const sl=pres.addSlide();
  addHeader(sl,'What You Will Learn Today','AGENDA');
  sl.addText('This training covers every step of the Passionation Influencer Hub — from planning budgets to closing campaigns.',{x:0.5,y:0.82,w:9,h:0.38,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const mods=[
    {n:'01',title:'Budget & Ad Planning',desc:'Set social ad budgets, write Google RSA copy, drive creator signups',color:C.purple},
    {n:'02',title:'Creator Registration',desc:'Google Form collection, what data we gather, where it goes',color:C.blue},
    {n:'03',title:'Influencer Management',desc:'Reviewing applications, approving KOLs, database & shortlisting',color:C.teal},
    {n:'04',title:'Email Communication',desc:'Invitation, briefing, follow-up — using the email generator',color:'7C3AED'},
    {n:'05',title:'Contract Management',desc:'Auto-drafting affiliate, collab & ambassador agreements',color:C.orange},
    {n:'06',title:'Campaign Execution & Reporting',desc:'Kanban pipeline, execution checklist, analytics dashboard',color:C.green},
  ];
  [[0,1,2],[3,4,5]].forEach((grp,ci)=>{
    grp.forEach((idx,ri)=>{
      const m=mods[idx]; const x=0.5+ci*4.8; const y=1.42+ri*1.3;
      sl.addShape(pres.shapes.RECTANGLE,{x,y,w:4.4,h:1.15,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
      sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h:1.15,fill:{color:m.color},line:{color:m.color}});
      sl.addShape(pres.shapes.OVAL,{x:x+0.22,y:y+0.3,w:0.48,h:0.48,fill:{color:m.color},line:{color:m.color}});
      sl.addText(m.n,{x:x+0.22,y:y+0.3,w:0.48,h:0.48,fontSize:11,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
      sl.addText(m.title,{x:x+0.85,y:y+0.1,w:3.4,h:0.38,fontSize:13,bold:true,color:C.text,fontFace:FF,margin:0});
      sl.addText(m.desc,{x:x+0.85,y:y+0.5,w:3.4,h:0.52,fontSize:10,color:C.muted,fontFace:FF,margin:0});
    });
  });
}

// ===== SLIDE 3: BIG PICTURE =====
{
  const sl=pres.addSlide();
  addHeader(sl,'The Complete Influencer Marketing Workflow','BIG PICTURE');
  sl.addText('Every team member plays a role in this pipeline. Understand where you fit.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const steps=[
    {num:1,label:'Budget &\nAd Planning',desc:'Set paid social budget to drive creator registrations',color:C.purple},
    {num:2,label:'Creator\nSignup Form',desc:'Google & Meta ads funnel creators to the signup form',color:C.blue},
    {num:3,label:'Application\nReview',desc:'Approve or reject applications inside the Hub',color:C.teal},
    {num:4,label:'Email\nOutreach',desc:'Invite, brief & follow up using the email generator',color:'7C3AED'},
    {num:5,label:'Contract\nDraft & Sign',desc:'Auto-draft legally structured KOL contracts',color:C.orange},
    {num:6,label:'Campaign\nExecution',desc:'Track KOL content via Kanban board & checklist',color:C.green},
    {num:7,label:'Reporting &\nAnalytics',desc:'Measure reach, engagement & sales in the Reports tab',color:'0F766E'},
  ];
  const sw=1.19; const sx=0.35; const sy=1.28;
  steps.forEach((s,i)=>{
    const x=sx+i*(sw+0.14);
    sl.addShape(pres.shapes.RECTANGLE,{x,y:sy,w:sw,h:2.8,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y:sy,w:sw,h:0.55,fill:{color:s.color},line:{color:s.color}});
    sl.addText(String(s.num),{x,y:sy,w:sw,h:0.55,fontSize:22,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText('STEP',{x,y:sy+0.6,w:sw,h:0.28,fontSize:7,bold:true,color:C.muted,fontFace:FF,align:'center',charSpacing:2,margin:0});
    sl.addText(s.label,{x:x+0.05,y:sy+0.92,w:sw-0.1,h:0.72,fontSize:11,bold:true,color:C.text,fontFace:FF,align:'center',margin:0});
    sl.addText(s.desc,{x:x+0.05,y:sy+1.72,w:sw-0.1,h:0.9,fontSize:8,color:C.muted,fontFace:FF,align:'center',margin:0});
    if(i<steps.length-1) sl.addShape(pres.shapes.LINE,{x:x+sw,y:sy+1.2,w:0.14,h:0,line:{color:C.muted,width:1.2,endArrowType:'open'}});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:4.72,w:10,h:0.62,fill:{color:C.lavender},line:{color:C.lavender}});
  sl.addText('All 7 steps are managed inside the Passionation Influencer Hub — one platform, zero spreadsheet chaos.',{x:0.5,y:4.72,w:9,h:0.62,fontSize:12,color:C.purple,fontFace:FF,valign:'middle',margin:0});
}

// ===== SECTION 1 =====
addSection(1,'Budget &\nAd Planning','How to allocate social ad spend to drive creator registrations.');

// ===== SLIDE 5: BUDGET STRATEGY =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Social Ad Budget Strategy for Creator Recruitment','MODULE 01');
  const cards2=[
    {title:'Objective',body:'Drive nano KOL & affiliate creators to sign up via the Passionation registration form.',color:C.purple},
    {title:'Platforms',body:'Meta (Instagram / Facebook) + Google Search (RSA). Meta for discovery; Google for intent.',color:C.blue},
    {title:'Targeting',body:'Interest: content creation, affiliate marketing, beauty, fashion, lifestyle. Age: 18-35.',color:C.teal},
  ];
  cards2.forEach((c,i)=>{
    const y=0.88+i*1.36;
    sl.addShape(pres.shapes.RECTANGLE,{x:0.45,y,w:5.1,h:1.22,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x:0.45,y,w:0.09,h:1.22,fill:{color:c.color},line:{color:c.color}});
    sl.addText(c.title,{x:0.68,y:y+0.1,w:4.7,h:0.38,fontSize:13,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(c.body,{x:0.68,y:y+0.5,w:4.7,h:0.6,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  });
  sl.addText('Suggested Budget Split',{x:5.95,y:0.88,w:3.7,h:0.38,fontSize:13,bold:true,color:C.text,fontFace:FF,margin:0});
  const tRows=[
    [{text:'Channel',options:{bold:true,color:C.white,fill:{color:C.night}}},{text:'Budget %',options:{bold:true,color:C.white,fill:{color:C.night}}}],
    ['Meta (Instagram)','50%'],['Google RSA','30%'],['TikTok Ads','15%'],['Contingency','5%'],
  ];
  sl.addTable(tRows,{x:5.95,y:1.32,w:3.7,h:1.8,fontSize:11,fontFace:FF,border:{pt:1,color:'E8E4FF'},fill:{color:C.white},colW:[2.5,1.2]});
  sl.addText('Key Rule',{x:5.95,y:3.28,w:3.7,h:0.35,fontSize:12,bold:true,color:C.purple,fontFace:FF,margin:0});
  sl.addShape(pres.shapes.RECTANGLE,{x:5.95,y:3.65,w:3.7,h:1.38,fill:{color:C.lavender},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
  sl.addText('Set a cost-per-registration (CPR) target of RM 8-15 per creator. Pause any ad set exceeding RM 25 CPR and revise the creative.',{x:6.1,y:3.72,w:3.4,h:1.2,fontSize:11,color:C.text,fontFace:FF,margin:0});
}

// ===== SLIDE 6: RSA AD COPY =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Google RSA Ad Copy — How to Use the Ads Sheet','MODULE 01');
  sl.addText('The Passionation_Google_RSA_AdCopy sheet contains ready-made headlines & descriptions for 5 ad groups.',{x:0.5,y:0.82,w:9,h:0.35,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const groups=[
    {code:'AG1',name:'Core Service',url:'passionation.media/influencer-marketing-agency-malaysia',color:C.purple},
    {code:'AG2',name:'KOL & KOC',url:'passionation.media/kol-marketing-agency-malaysia',color:C.blue},
    {code:'AG3',name:'Competitor Conquest',url:'passionation.media/anymind-alternative',color:'DC2626'},
    {code:'AG4',name:'TikTok & Social',url:'passionation.media/tiktok-influencer-agency-malaysia',color:'0F766E'},
    {code:'AG5',name:'ROI & Performance',url:'passionation.media/performance-influencer-marketing',color:C.orange},
  ];
  groups.forEach((g,i)=>{
    const col=i<3?0:1; const row=i<3?i:i-3;
    const x=0.45+col*4.9; const y=1.4+row*1.28;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:4.5,h:1.12,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h:1.12,fill:{color:g.color},line:{color:g.color}});
    sl.addShape(pres.shapes.OVAL,{x:x+0.2,y:y+0.3,w:0.5,h:0.5,fill:{color:g.color},line:{color:g.color}});
    sl.addText(g.code,{x:x+0.2,y:y+0.3,w:0.5,h:0.5,fontSize:9,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText(g.name,{x:x+0.85,y:y+0.1,w:3.5,h:0.38,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(g.url,{x:x+0.85,y:y+0.5,w:3.5,h:0.5,fontSize:9,color:C.muted,fontFace:FF,margin:0});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:5.35,y:3.7,w:4.5,h:1.12,fill:{color:C.lavender},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
  sl.addShape(pres.shapes.RECTANGLE,{x:5.35,y:3.7,w:0.09,h:1.12,fill:{color:C.orange},line:{color:C.orange}});
  sl.addText('Best Practice',{x:5.55,y:3.76,w:4.1,h:0.35,fontSize:11,bold:true,color:C.orange,fontFace:FF,margin:0});
  sl.addText('Use 15 headlines + 4 descriptions per ad group. Pin H1 and H3 (CTA). Run for 2 weeks before pausing underperformers.',{x:5.55,y:4.1,w:4.1,h:0.6,fontSize:10,color:C.text,fontFace:FF,margin:0});
}

// ===== SECTION 2 =====
addSection(2,'Creator\nRegistration','The Google Form that captures every creator who wants to join Passionation.');

// ===== SLIDE 8: FORM OVERVIEW =====
{
  const sl=pres.addSlide();
  addHeader(sl,'The Creator Registration Form — Overview','MODULE 02');
  sl.addText('Every nano influencer or affiliate creator who clicks our ad is directed to this form.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const sects=[
    {n:1,label:'About You',fields:'Name - Email - Country - Referral source',color:C.purple},
    {n:2,label:'Social Media',fields:'Instagram - TikTok - YouTube - Facebook - Primary platform',color:C.blue},
    {n:3,label:'Audience & Content',fields:'Follower count - Engagement rate - Niche - Content style',color:C.teal},
    {n:4,label:'Past Collabs',fields:'Brand experience - Past brands - Portfolio / media kit link',color:'7C3AED'},
    {n:5,label:'Partnership Prefs',fields:'Partnership type - Payout method - Min rate - Exclusivity',color:C.orange},
    {n:6,label:'Final Details',fields:'Open notes - 18+ confirmation checkbox',color:C.green},
  ];
  sects.forEach((s,i)=>{
    const col=i%2; const row=Math.floor(i/2);
    const x=0.45+col*4.8; const y=1.3+row*1.38;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:4.4,h:1.22,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h:1.22,fill:{color:s.color},line:{color:s.color}});
    sl.addShape(pres.shapes.OVAL,{x:x+0.2,y:y+0.34,w:0.5,h:0.5,fill:{color:s.color},line:{color:s.color}});
    sl.addText(String(s.n),{x:x+0.2,y:y+0.34,w:0.5,h:0.5,fontSize:13,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText(s.label,{x:x+0.85,y:y+0.1,w:3.4,h:0.38,fontSize:13,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(s.fields,{x:x+0.85,y:y+0.5,w:3.4,h:0.6,fontSize:10,color:C.muted,fontFace:FF,margin:0});
  });
}

// ===== SLIDE 9: DATA FLOW =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Where Form Responses Go — Automatic Data Flow','MODULE 02');
  const flow=[
    {label:'Creator sees ad',sub:'Meta / Google'},
    {label:'Fills Google Form',sub:'24 questions, 6 sections'},
    {label:'Auto-saved to Sheet',sub:'Google Sheets (live)'},
    {label:'Synced to Hub',sub:'Form Responses tab'},
    {label:'Team reviews & approves',sub:'One-click to KOL DB'},
  ];
  flow.forEach((f,i)=>{
    const x=0.5+i*1.88;
    sl.addShape(pres.shapes.RECTANGLE,{x,y:1.3,w:1.62,h:2.55,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y:1.3,w:1.62,h:0.55,fill:{color:C.purple},line:{color:C.purple}});
    sl.addText(String(i+1),{x,y:1.3,w:1.62,h:0.55,fontSize:18,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText(f.label,{x:x+0.05,y:1.98,w:1.52,h:0.65,fontSize:11,bold:true,color:C.text,fontFace:FF,align:'center',margin:0});
    sl.addText(f.sub,{x:x+0.05,y:2.65,w:1.52,h:0.45,fontSize:9,color:C.muted,fontFace:FF,align:'center',margin:0});
    if(i<flow.length-1) sl.addShape(pres.shapes.LINE,{x:x+1.62,y:2.55,w:0.26,h:0,line:{color:C.muted,width:1.5,endArrowType:'open'}});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:0.5,y:4.08,w:9,h:0.88,fill:{color:C.lavender},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
  sl.addText('IMPORTANT: The Google Sheet is the source of truth. The Hub reads from it automatically. Never manually edit the Sheet to change application status — always use the Hub\'s Form Responses tab.',{x:0.7,y:4.12,w:8.6,h:0.78,fontSize:11,color:C.purple,fontFace:FF,valign:'middle',margin:0});
}

// ===== SECTION 3 =====
addSection(3,'Influencer\nManagement','Reviewing applications, managing the KOL database, and shortlisting talent.');

// ===== SLIDE 11: REVIEWING APPLICATIONS =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Reviewing Form Responses in the Hub','MODULE 03');
  sl.addText('Navigate to: Passionation Hub > Form Responses (left sidebar, under "Applications")',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  // Mockup
  sl.addShape(pres.shapes.RECTANGLE,{x:0.5,y:1.22,w:5.5,h:3.72,fill:{color:C.night},shadow:makeSh(),line:{color:C.purple,width:2}});
  sl.addShape(pres.shapes.RECTANGLE,{x:0.5,y:1.22,w:5.5,h:0.44,fill:{color:'111827'},line:{color:'111827'}});
  sl.addText('Form Responses  [Pending: 1]',{x:0.65,y:1.22,w:5.0,h:0.44,fontSize:10,color:C.white,fontFace:FF,valign:'middle',margin:0});
  const tabs=['All','Pending','Approved','Rejected'];
  tabs.forEach((t,i)=>{
    const active=i===1;
    sl.addShape(pres.shapes.RECTANGLE,{x:0.62+i*1.3,y:1.77,w:1.22,h:0.28,fill:{color:active?C.purple:'374151'},line:{color:active?C.purple:'374151'}});
    sl.addText(t,{x:0.62+i*1.3,y:1.77,w:1.22,h:0.28,fontSize:9,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:0.62,y:2.15,w:5.24,h:1.52,fill:{color:'1F2937'},line:{color:'374151',width:1}});
  sl.addShape(pres.shapes.OVAL,{x:0.78,y:2.3,w:0.5,h:0.5,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText('HL',{x:0.78,y:2.3,w:0.5,h:0.5,fontSize:11,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
  sl.addText('Hong Tuan Looa',{x:1.38,y:2.26,w:2.6,h:0.3,fontSize:11,bold:true,color:C.white,fontFace:FF,margin:0});
  sl.addText('Malaysia  -  01/06/2026',{x:1.38,y:2.54,w:2.8,h:0.22,fontSize:8,color:'9CA3AF',fontFace:FF,margin:0});
  sl.addShape(pres.shapes.RECTANGLE,{x:4.5,y:2.28,w:0.72,h:0.26,fill:{color:'92400E'},line:{color:'92400E'}});
  sl.addText('Pending',{x:4.5,y:2.28,w:0.72,h:0.26,fontSize:8,color:'FDE68A',fontFace:FF,align:'center',valign:'middle',margin:0});
  sl.addShape(pres.shapes.RECTANGLE,{x:3.02,y:2.58,w:1.32,h:0.28,fill:{color:'14532D'},line:{color:'14532D'}});
  sl.addText('Approve -> Add KOL',{x:3.02,y:2.58,w:1.32,h:0.28,fontSize:8,color:'A7F3D0',fontFace:FF,align:'center',valign:'middle',margin:0});
  sl.addShape(pres.shapes.RECTANGLE,{x:4.38,y:2.58,w:0.72,h:0.28,fill:{color:'7F1D1D'},line:{color:'7F1D1D'}});
  sl.addText('Reject',{x:4.38,y:2.58,w:0.72,h:0.28,fontSize:8,color:'FCA5A5',fontFace:FF,align:'center',valign:'middle',margin:0});
  const det=['Platform: Instagram  -  @fabianlooa','Followers: 5,001-10,000  -  Engagement: 10%+','Niche: Travel & Lifestyle, Finance, Education'];
  det.forEach((d,i)=>sl.addText(d,{x:0.78,y:2.95+i*0.24,w:4.9,h:0.22,fontSize:8,color:'D1D5DB',fontFace:FF,margin:0}));
  // Steps right side
  const steps=[
    {n:1,text:'Open Form Responses tab in the Hub sidebar'},
    {n:2,text:'Filter by "Pending" to see new applications'},
    {n:3,text:'Review each card: platform, followers, niche, portfolio'},
    {n:4,text:'Click "Approve" to add to KOL Database with data pre-filled'},
    {n:5,text:'Click "Reject" to decline — record archived, not deleted'},
  ];
  sl.addText('Step-by-Step',{x:6.28,y:1.22,w:3.5,h:0.38,fontSize:13,bold:true,color:C.text,fontFace:FF,margin:0});
  steps.forEach((s,i)=>{
    const y=1.68+i*0.78;
    sl.addShape(pres.shapes.OVAL,{x:6.28,y,w:0.4,h:0.4,fill:{color:C.purple},line:{color:C.purple}});
    sl.addText(String(s.n),{x:6.28,y,w:0.4,h:0.4,fontSize:11,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText(s.text,{x:6.78,y,w:2.98,h:0.4,fontSize:10,color:C.text,fontFace:FF,valign:'middle',margin:0});
    if(i<steps.length-1) sl.addShape(pres.shapes.LINE,{x:6.47,y:y+0.4,w:0,h:0.38,line:{color:C.muted,width:1}});
  });
}

// ===== SLIDE 12: KOL DATABASE =====
{
  const sl=pres.addSlide();
  addHeader(sl,'KOL Database — Managing Your Creator List','MODULE 03');
  sl.addText('The KOL Database is your master list. Every approved applicant lands here automatically.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const feats=[
    {title:'Search & Filter',body:'Filter by platform, niche, status, or search by name/handle in real time.',color:C.purple},
    {title:'Add KOL Manually',body:'Use "Add KOL" button for direct adds. Fill name, handle, followers, niche.',color:C.blue},
    {title:'Bulk Import CSV',body:'Import hundreds of KOLs at once using the 4-step CSV import wizard.',color:C.teal},
    {title:'Bulk Email',body:'Select multiple KOLs then choose "Bulk Email" to copy personalised emails for all.',color:'7C3AED'},
    {title:'Quick Contract',body:'Click the contract icon next to any KOL to open the Contract Drafter instantly.',color:C.orange},
    {title:'Export CSV',body:'Download the full database as a CSV for external reporting or backups.',color:C.green},
  ];
  feats.forEach((f,i)=>{
    const col=i%3; const row=Math.floor(i/3);
    const x=0.45+col*3.15; const y=1.3+row*2.0;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:2.9,h:1.8,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h:1.8,fill:{color:f.color},line:{color:f.color}});
    sl.addText(f.title,{x:x+0.22,y:y+0.18,w:2.55,h:0.4,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(f.body,{x:x+0.22,y:y+0.62,w:2.55,h:1.0,fontSize:10,color:C.muted,fontFace:FF,margin:0});
  });
}

// ===== SLIDE 13: SOURCING PLANNER =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Sourcing Planner — Shortlisting the Right KOLs','MODULE 03');
  sl.addText('Use the Sourcing Planner to match KOLs to a specific campaign brief automatically.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  sl.addShape(pres.shapes.RECTANGLE,{x:0.45,y:1.25,w:4.3,h:3.6,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
  sl.addShape(pres.shapes.RECTANGLE,{x:0.45,y:1.25,w:4.3,h:0.5,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText('Campaign Brief',{x:0.62,y:1.25,w:4.0,h:0.5,fontSize:13,bold:true,color:C.white,fontFace:FF,valign:'middle',margin:0});
  const fields=[{l:'Campaign Goal',v:'Product Launch'},{l:'Target Niche',v:'Beauty'},{l:'Min. Followers',v:'5K+'},{l:'Platform',v:'Instagram'},{l:'Budget (RM)',v:'5,000'}];
  fields.forEach((f,i)=>{
    const y=1.93+i*0.54;
    sl.addText(f.l,{x:0.62,y,w:1.8,h:0.36,fontSize:9,bold:true,color:C.muted,fontFace:FF,valign:'middle',margin:0});
    sl.addShape(pres.shapes.RECTANGLE,{x:2.48,y:y+0.04,w:2.1,h:0.28,fill:{color:C.offWhite},line:{color:'E5E7EB',width:1}});
    sl.addText(f.v,{x:2.56,y:y+0.04,w:1.9,h:0.28,fontSize:9,color:C.text,fontFace:FF,valign:'middle',margin:0});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:0.62,y:4.48,w:3.96,h:0.28,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText('Find Matching KOLs',{x:0.62,y:4.48,w:3.96,h:0.28,fontSize:10,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
  const results=[{name:'Aisha Rahman',h:'@aishabeauty',f:'8,500',cost:'RM 200'},{name:'Nina Lau',h:'@ninalifestyle',f:'6,200',cost:'RM 200'},{name:'Kyle Tan',h:'@kylefitlife',f:'22,000',cost:'RM 500'}];
  sl.addText('Matching KOLs  (3 found)',{x:5.05,y:1.25,w:4.5,h:0.35,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
  results.forEach((r,i)=>{
    const y=1.68+i*0.74;
    sl.addShape(pres.shapes.RECTANGLE,{x:5.05,y,w:4.5,h:0.62,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x:5.05,y,w:0.09,h:0.62,fill:{color:C.purple},line:{color:C.purple}});
    sl.addText(r.name,{x:5.22,y:y+0.06,w:2.4,h:0.26,fontSize:11,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(r.h+'  -  '+r.f+' followers',{x:5.22,y:y+0.34,w:2.8,h:0.22,fontSize:9,color:C.muted,fontFace:FF,margin:0});
    sl.addShape(pres.shapes.RECTANGLE,{x:8.6,y:y+0.16,w:0.82,h:0.28,fill:{color:C.lavender},line:{color:C.lavender}});
    sl.addText('~'+r.cost,{x:8.6,y:y+0.16,w:0.82,h:0.28,fontSize:9,bold:true,color:C.purple,fontFace:FF,align:'center',valign:'middle',margin:0});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:5.05,y:4.0,w:4.5,h:1.22,fill:{color:C.lavender},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
  sl.addText('Budget Estimator',{x:5.2,y:4.06,w:4.2,h:0.35,fontSize:11,bold:true,color:C.purple,fontFace:FF,margin:0});
  sl.addText('RM 5,000 budget covers approx. 3 KOLs.\nEst. total cost: RM 900  -  Remaining: RM 4,100 for content boosting.',{x:5.2,y:4.42,w:4.2,h:0.72,fontSize:10,color:C.text,fontFace:FF,margin:0});
}

// ===== SECTION 4 =====
addSection(4,'Email\nCommunication','Automated personalised emails using the built-in Email Generator.');

// ===== SLIDE 15: EMAIL TEMPLATES =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Email Generator — 6 Templates at Your Fingertips','MODULE 04');
  sl.addText('Navigate to: Hub > Email Generator. All templates auto-personalise with KOL name, campaign, and fee.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const templates=[
    {name:'Collaboration Invite',when:'First contact with a shortlisted KOL',color:C.purple},
    {name:'Campaign Brief',when:'After KOL agrees — send full campaign details',color:C.blue},
    {name:'Follow-up',when:'No reply after 3-5 days — gentle reminder',color:C.teal},
    {name:'Content Approval',when:'Request draft content before posting',color:'7C3AED'},
    {name:'Payment Confirmation',when:'After payment is processed',color:C.green},
    {name:'Thank You',when:'Campaign close — keep the relationship warm',color:C.orange},
  ];
  templates.forEach((t,i)=>{
    const col=i%3; const row=Math.floor(i/3);
    const x=0.45+col*3.15; const y=1.3+row*1.95;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:2.9,h:1.78,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h:1.78,fill:{color:t.color},line:{color:t.color}});
    sl.addShape(pres.shapes.OVAL,{x:x+0.2,y:y+0.2,w:0.48,h:0.48,fill:{color:t.color},line:{color:t.color}});
    sl.addText(String(i+1),{x:x+0.2,y:y+0.2,w:0.48,h:0.48,fontSize:13,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText(t.name,{x:x+0.22,y:y+0.76,w:2.55,h:0.44,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText('When: '+t.when,{x:x+0.22,y:y+1.2,w:2.55,h:0.46,fontSize:10,color:C.muted,fontFace:FF,margin:0});
  });
}

// ===== SLIDE 16: HOW TO SEND EMAIL =====
{
  const sl=pres.addSlide();
  addHeader(sl,'How to Generate & Send an Email — Step by Step','MODULE 04');
  const steps=[
    {n:1,text:'Go to Email Generator in the sidebar',detail:'Under the "Automation" section in the left nav'},
    {n:2,text:'Select the template type',detail:'e.g. "Collaboration Invite" for a new KOL'},
    {n:3,text:'Fill in the fields',detail:'KOL name, your name, brand, product, fee, go-live date'},
    {n:4,text:'Review the live preview',detail:'The email updates in real time as you type'},
    {n:5,text:'Click "Copy Email"',detail:'Entire email is copied to your clipboard instantly'},
    {n:6,text:'Paste into Gmail / Outlook and send',detail:'The email is personalised and ready — no editing needed'},
  ];
  steps.forEach((s,i)=>{
    const col=i%2; const row=Math.floor(i/2);
    const x=0.45+col*4.75; const y=1.0+row*1.38;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:4.4,h:1.22,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.OVAL,{x:x+0.2,y:y+0.35,w:0.5,h:0.5,fill:{color:C.purple},line:{color:C.purple}});
    sl.addText(String(s.n),{x:x+0.2,y:y+0.35,w:0.5,h:0.5,fontSize:13,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addText(s.text,{x:x+0.85,y:y+0.1,w:3.4,h:0.4,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(s.detail,{x:x+0.85,y:y+0.52,w:3.4,h:0.56,fontSize:10,color:C.muted,fontFace:FF,margin:0});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:5.15,w:10,h:0.38,fill:{color:C.lavender},line:{color:C.lavender}});
  sl.addText('Bulk Email: Select multiple KOLs in the KOL Database > Bulk Email > choose template > all emails are generated at once, separated by KOL name.',{x:0.5,y:5.15,w:9,h:0.38,fontSize:10,color:C.purple,fontFace:FF,valign:'middle',margin:0});
}

// ===== SECTION 5 =====
addSection(5,'Contract\nManagement','Auto-drafting legal agreements for affiliates, collaborations & ambassadors.');

// ===== SLIDE 18: CONTRACT TYPES =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Three Contract Types — Which to Use When','MODULE 05');
  sl.addText('Navigate to: Hub > Contract Drafter. Select the tab that matches the partnership type.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const cts=[
    {type:'Affiliate',color:C.purple,when:'KOL earns commission per sale (% of revenue). No flat fee.',includes:['Unique promo / affiliate code','Commission % and tracking method','Monthly payout terms'],useFor:'Nano KOLs, bloggers, micro-affiliates'},
    {type:'Collaboration',color:C.blue,when:'One-off campaign. KOL is paid a flat fee for specific deliverables.',includes:['Deliverables list (posts, reels, stories)','Flat fee + payment timeline','Content approval clause'],useFor:'Product launches, event promotions'},
    {type:'Ambassador',color:C.orange,when:'Long-term partnership with exclusivity. Ongoing content commitment.',includes:['Duration (e.g. 6 months)','Exclusivity scope (category / market)','Renewal and exit clauses'],useFor:'Top-performing KOLs, brand faces'},
  ];
  cts.forEach((c,i)=>{
    const x=0.45+i*3.15; const y=1.28;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:2.9,h:4.12,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:2.9,h:0.6,fill:{color:c.color},line:{color:c.color}});
    sl.addText(c.type,{x:x+0.12,y,w:2.7,h:0.6,fontSize:16,bold:true,color:C.white,fontFace:FF,valign:'middle',margin:0});
    sl.addText('WHEN TO USE',{x:x+0.15,y:y+0.7,w:2.62,h:0.24,fontSize:8,bold:true,color:C.muted,fontFace:FF,charSpacing:2,margin:0});
    sl.addText(c.when,{x:x+0.15,y:y+0.94,w:2.62,h:0.68,fontSize:10,color:C.text,fontFace:FF,margin:0});
    sl.addText('WHAT IS INCLUDED',{x:x+0.15,y:y+1.7,w:2.62,h:0.24,fontSize:8,bold:true,color:C.muted,fontFace:FF,charSpacing:2,margin:0});
    c.includes.forEach((inc,ii)=>sl.addText('- '+inc,{x:x+0.15,y:y+1.96+ii*0.4,w:2.62,h:0.36,fontSize:10,color:C.text,fontFace:FF,margin:0}));
    sl.addShape(pres.shapes.RECTANGLE,{x:x+0.12,y:y+3.3,w:2.68,h:0.64,fill:{color:C.lavender},line:{color:C.lavender}});
    sl.addText('Best for: '+c.useFor,{x:x+0.2,y:y+3.34,w:2.52,h:0.56,fontSize:10,bold:true,color:c.color,fontFace:FF,valign:'middle',margin:0});
  });
}

// ===== SLIDE 19: HOW TO DRAFT CONTRACT =====
{
  const sl=pres.addSlide();
  addHeader(sl,'How to Draft a Contract — Step by Step','MODULE 05');
  const steps=[
    {n:1,text:'Open Contract Drafter',sub:'Sidebar > Contract Drafter'},
    {n:2,text:'Select contract type',sub:'Tab: Affiliate / Collaboration / Ambassador'},
    {n:3,text:'Enter KOL details',sub:'Name, IC / Passport number, email address'},
    {n:4,text:'Enter campaign details',sub:'Brand name, campaign name, start and end dates'},
    {n:5,text:'Set deliverables & payment',sub:'List posts/reels; enter flat fee or commission rate'},
    {n:6,text:'Preview the live contract',sub:'Full legal text appears on the right panel in real time'},
    {n:7,text:'Click "Copy Contract"',sub:'Paste into Word or Google Docs for signing'},
    {n:8,text:'Click "Save Draft"',sub:'Saved to your Hub for future reference'},
  ];
  const left=steps.slice(0,4); const right=steps.slice(4);
  [left,right].forEach((col,ci)=>{
    col.forEach((s,i)=>{
      const x=0.45+ci*4.75; const y=0.95+i*1.06;
      sl.addShape(pres.shapes.RECTANGLE,{x,y,w:4.4,h:0.92,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
      sl.addShape(pres.shapes.OVAL,{x:x+0.18,y:y+0.2,w:0.5,h:0.5,fill:{color:C.purple},line:{color:C.purple}});
      sl.addText(String(s.n),{x:x+0.18,y:y+0.2,w:0.5,h:0.5,fontSize:13,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
      sl.addText(s.text,{x:x+0.82,y:y+0.08,w:3.42,h:0.36,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
      sl.addText(s.sub,{x:x+0.82,y:y+0.46,w:3.42,h:0.36,fontSize:10,color:C.muted,fontFace:FF,margin:0});
    });
  });
  // Footer - fixed height so it fits
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:5.26,w:10,h:0.36,fill:{color:'FFF7ED'},line:{color:'FED7AA',width:1}});
  sl.addText('Always have the KOL sign the contract BEFORE any content goes live. Keep a signed copy in your shared drive.',{x:0.5,y:5.26,w:9,h:0.36,fontSize:10,bold:true,color:'92400E',fontFace:FF,valign:'middle',margin:0});
}

// ===== SECTION 6 =====
addSection(6,'Campaign Execution\n& Reporting','Managing live campaigns and measuring performance in the Hub.');

// ===== SLIDE 21: KANBAN BOARD =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Campaign Management — Kanban Board','MODULE 06');
  sl.addText('Navigate to: Hub > Campaigns. Each campaign moves through 4 stages on the Kanban board.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const stages=[
    {name:'Planning',color:C.purple,prog:10,tasks:['Define campaign brief','Set KOL target & budget','Shortlist KOLs via Sourcing Planner']},
    {name:'Active',color:C.green,prog:40,tasks:['Contracts signed','Briefs sent to KOLs','Content in creation']},
    {name:'Review',color:C.orange,prog:75,tasks:['Content submitted for review','Approve or request revisions','Schedule posts for go-live']},
    {name:'Completed',color:C.muted,prog:100,tasks:['Content live & verified','Performance data collected','Payments processed']},
  ];
  const sy=1.22;
  stages.forEach((s,i)=>{
    const x=0.45+i*2.38;
    sl.addShape(pres.shapes.RECTANGLE,{x,y:sy,w:2.1,h:0.42,fill:{color:s.color},line:{color:s.color}});
    sl.addText(s.name,{x,y:sy,w:2.1,h:0.42,fontSize:12,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
    sl.addShape(pres.shapes.RECTANGLE,{x,y:sy+0.46,w:2.1,h:2.7,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    s.tasks.forEach((t,ti)=>{
      sl.addShape(pres.shapes.RECTANGLE,{x:x+0.1,y:sy+0.6+ti*0.8,w:1.9,h:0.65,fill:{color:C.offWhite},line:{color:'E8E4FF',width:1}});
      sl.addShape(pres.shapes.RECTANGLE,{x:x+0.1,y:sy+0.6+ti*0.8,w:0.07,h:0.65,fill:{color:s.color},line:{color:s.color}});
      sl.addText(t,{x:x+0.22,y:sy+0.62+ti*0.8,w:1.72,h:0.6,fontSize:9,color:C.text,fontFace:FF,valign:'middle',margin:0});
    });
    // Progress bar - placed safely within bounds
    const pby=sy+3.22;
    sl.addShape(pres.shapes.RECTANGLE,{x,y:pby,w:2.1,h:0.15,fill:{color:'E8E4FF'},line:{color:'E8E4FF'}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y:pby,w:2.1*s.prog/100,h:0.15,fill:{color:s.color},line:{color:s.color}});
    sl.addText(s.prog+'%  complete',{x,y:pby+0.17,w:2.1,h:0.24,fontSize:8,color:C.muted,fontFace:FF,align:'center',margin:0});
  });
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:5.18,w:10,h:0.38,fill:{color:C.lavender},line:{color:C.lavender}});
  sl.addText('To move a campaign: click the "-> Stage" buttons inside any campaign card. The board updates instantly.',{x:0.5,y:5.18,w:9,h:0.38,fontSize:10,color:C.purple,fontFace:FF,valign:'middle',margin:0});
}

// ===== SLIDE 22: CHECKLIST =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Campaign Execution Checklist','MODULE 06');
  sl.addText('Use this checklist for every campaign. Share it with your KOL as part of the briefing email.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const phases=[
    {label:'Pre-Campaign',color:C.purple,items:['Brief signed and sent to KOL','Contract executed (all parties signed)','Affiliate code / tracking link set up','Content guidelines shared','Go-live date confirmed with KOL']},
    {label:'During Campaign',color:C.green,items:['Draft content reviewed and approved','Post published on agreed date and time','Caption includes promo code + disclosure (#ad)','Post tagged @passionation','Live link / screenshot sent to team']},
    {label:'Post-Campaign',color:C.orange,items:['Performance data collected (reach, engagement, sales)','Payment processed within 14 working days','Thank-you email sent to KOL','Campaign moved to "Completed" in Hub','KOL status updated in database']},
  ];
  phases.forEach((p,i)=>{
    const x=0.45+i*3.15; const y=1.28;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:2.9,h:4.12,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:2.9,h:0.5,fill:{color:p.color},line:{color:p.color}});
    sl.addText(p.label,{x:x+0.12,y,w:2.7,h:0.5,fontSize:14,bold:true,color:C.white,fontFace:FF,valign:'middle',margin:0});
    p.items.forEach((item,ii)=>{
      sl.addShape(pres.shapes.OVAL,{x:x+0.15,y:y+0.65+ii*0.68,w:0.3,h:0.3,fill:{color:p.color},line:{color:p.color}});
      sl.addText(item,{x:x+0.56,y:y+0.65+ii*0.68,w:2.2,h:0.3,fontSize:9,color:C.text,fontFace:FF,valign:'middle',margin:0});
    });
  });
}

// ===== SLIDE 23: REPORTS =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Reports & Analytics Dashboard','MODULE 06');
  sl.addText('Navigate to: Hub > Reports. Charts update automatically as your KOL database grows.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const metrics=[
    {label:'Total Reach',sub:'Combined followers across all KOLs',color:C.purple},
    {label:'Avg Engagement',sub:'Mean engagement rate across database',color:C.blue},
    {label:'Nano KOLs',sub:'Creators with 1K-10K followers',color:C.teal},
    {label:'Top Platform',sub:'Most represented platform in your DB',color:C.orange},
  ];
  metrics.forEach((m,i)=>{
    const x=0.45+i*2.38;
    sl.addShape(pres.shapes.RECTANGLE,{x,y:1.28,w:2.1,h:1.0,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y:1.28,w:0.09,h:1.0,fill:{color:m.color},line:{color:m.color}});
    sl.addText(m.label,{x:x+0.22,y:1.34,w:1.75,h:0.38,fontSize:11,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(m.sub,{x:x+0.22,y:1.72,w:1.75,h:0.48,fontSize:9,color:C.muted,fontFace:FF,margin:0});
  });
  const charts2=[
    {name:'Platform Distribution',desc:'Doughnut chart — Instagram vs TikTok vs YouTube vs Facebook split across all KOLs.'},
    {name:'KOL Tier Breakdown',desc:'Bar chart: Nano (1K-10K) - Micro (10K-100K) - Macro (100K-1M) - Mega (1M+).'},
    {name:'Niche Coverage',desc:'Which content niches are most represented — helps identify gaps for future recruitment.'},
    {name:'Status Overview',desc:'Active vs Pending vs Invited vs Inactive KOLs at a glance across your database.'},
  ];
  charts2.forEach((c,i)=>{
    const col=i%2; const row=Math.floor(i/2);
    const x=0.45+col*4.75; const y=2.45+row*1.3;
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:4.4,h:1.12,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
    sl.addShape(pres.shapes.RECTANGLE,{x,y,w:0.09,h:1.12,fill:{color:C.purple},line:{color:C.purple}});
    sl.addText(c.name,{x:x+0.22,y:y+0.1,w:4.0,h:0.38,fontSize:12,bold:true,color:C.text,fontFace:FF,margin:0});
    sl.addText(c.desc,{x:x+0.22,y:y+0.5,w:4.0,h:0.52,fontSize:10,color:C.muted,fontFace:FF,margin:0});
  });
}

// ===== SLIDE 24: QUICK REFERENCE =====
{
  const sl=pres.addSlide();
  addHeader(sl,'Quick Reference — Hub Navigation Guide','REFERENCE');
  sl.addText('Everything you need to know about where to find each feature in the Passionation Influencer Hub.',{x:0.5,y:0.82,w:9,h:0.32,fontSize:11,color:C.muted,fontFace:FF,margin:0});
  const navCols=[
    // Left column
    [
      {section:'OVERVIEW',items:[{page:'Dashboard',desc:'Metrics, campaign pipeline, activity feed, niche chart'}]},
      {section:'INFLUENCERS',items:[
        {page:'KOL Database',desc:'Full creator list — search, filter, bulk actions, export CSV'},
        {page:'Bulk Import',desc:'4-step CSV wizard to add hundreds of KOLs at once'},
        {page:'Sourcing Planner',desc:'Match KOLs to a campaign brief with budget estimator'},
      ]},
      {section:'CAMPAIGNS',items:[{page:'Campaigns',desc:'Kanban board — Planning > Active > Review > Completed'}]},
    ],
    // Right column
    [
      {section:'AUTOMATION',items:[
        {page:'Email Generator',desc:'6 templates — personalised — bulk copy for multiple KOLs'},
        {page:'Contract Drafter',desc:'Affiliate, Collaboration & Ambassador auto-contracts'},
      ]},
      {section:'APPLICATIONS',items:[{page:'Form Responses',desc:'Live Google Sheet sync — Approve or Reject applications'}]},
      {section:'ANALYTICS',items:[{page:'Reports',desc:'4 charts — platform, tier, niche, status breakdown'}]},
    ],
  ];
  const colX=[0.45,5.15]; const colW=4.6;
  navCols.forEach((col,ci)=>{
    let y=1.22;
    const x0=colX[ci];
    col.forEach(sec=>{
      sl.addText(sec.section,{x:x0,y,w:colW,h:0.24,fontSize:8,bold:true,color:C.purple,fontFace:FF,charSpacing:2,margin:0});
      y+=0.26;
      sec.items.forEach(item=>{
        sl.addShape(pres.shapes.RECTANGLE,{x:x0,y,w:colW,h:0.36,fill:{color:C.white},shadow:makeSh(),line:{color:'E8E4FF',width:1}});
        sl.addShape(pres.shapes.RECTANGLE,{x:x0,y,w:0.09,h:0.36,fill:{color:C.purple},line:{color:C.purple}});
        sl.addText(item.page,{x:x0+0.18,y,w:1.7,h:0.36,fontSize:10,bold:true,color:C.text,fontFace:FF,valign:'middle',margin:0});
        sl.addShape(pres.shapes.LINE,{x:x0+1.9,y:y+0.08,w:0,h:0.2,line:{color:'E8E4FF',width:1}});
        sl.addText(item.desc,{x:x0+2.0,y,w:colW-2.1,h:0.36,fontSize:9,color:C.muted,fontFace:FF,valign:'middle',margin:0});
        y+=0.4;
      });
      y+=0.1;
    });
  });
}

// ===== SLIDE 25: CLOSING =====
{
  const sl=pres.addSlide();
  sl.background={color:C.night};
  sl.addShape(pres.shapes.RECTANGLE,{x:7.2,y:0,w:2.8,h:5.625,fill:{color:C.purple},line:{color:C.purple}});
  sl.addShape(pres.shapes.RECTANGLE,{x:7.2,y:0,w:0.2,h:5.625,fill:{color:C.darkPurp},line:{color:C.darkPurp}});
  sl.addShape(pres.shapes.OVAL,{x:0.6,y:0.85,w:0.9,h:0.9,fill:{color:C.purple},line:{color:C.purple}});
  sl.addText('P',{x:0.6,y:0.85,w:0.9,h:0.9,fontSize:28,bold:true,color:C.white,fontFace:FF,align:'center',valign:'middle',margin:0});
  sl.addText("You're Ready to Go!",{x:0.6,y:2.0,w:6.3,h:0.95,fontSize:42,bold:true,color:C.white,fontFace:FF,margin:0});
  sl.addText('Questions? Reach out to your team lead or revisit this deck anytime.',{x:0.6,y:2.98,w:6.3,h:0.5,fontSize:14,color:'E9D5FF',fontFace:FF,margin:0});
  const bullets=[
    'Reports update in real time as your database grows',
    'All emails are personalised — never generic or manual',
    'Contracts are legally structured — always save a signed copy',
    'Form Responses sync from Google Sheets automatically',
  ];
  bullets.forEach((b,i)=>{
    sl.addShape(pres.shapes.RECTANGLE,{x:0.6,y:3.68+i*0.36,w:6.35,h:0.31,fill:{color:'1F2937'},line:{color:'374151',width:1}});
    sl.addText(b,{x:0.75,y:3.68+i*0.36,w:6.1,h:0.31,fontSize:10,color:'D1D5DB',fontFace:FF,valign:'middle',margin:0});
  });
  sl.addText('Hub Modules Covered',{x:7.35,y:0.95,w:2.5,h:0.36,fontSize:11,bold:true,color:C.white,fontFace:FF,align:'center',margin:0});
  const mods=['Budget & Ads','Creator Signup','KOL Database','Email Generator','Contracts','Campaigns','Reports'];
  mods.forEach((m,i)=>sl.addText('- '+m,{x:7.42,y:1.42+i*0.46,w:2.35,h:0.36,fontSize:10,color:C.white,fontFace:FF,valign:'middle',margin:0}));
  sl.addShape(pres.shapes.RECTANGLE,{x:0,y:5.22,w:7.2,h:0.405,fill:{color:'111827'},line:{color:'111827'}});
  sl.addText('INTERNAL USE ONLY  -  Passionation 2026  -  Version 1.0',{x:0.6,y:5.22,w:6.4,h:0.405,fontSize:9,color:C.muted,fontFace:FF,valign:'middle',margin:0});
}

pres.writeFile({fileName:'/sessions/great-kind-johnson/mnt/outputs/Passionation_IMM_Training_Deck.pptx'})
  .then(()=>console.log('Done'))
  .catch(e=>{console.error(e);process.exit(1);});
