#!/usr/bin/env node
// generate_docx.js — Generates a Word doc matching the Endemic Environmental Services master template
// Usage: node generate_docx.js '<json_data>' output.docx

const fs = require('fs');
const path = require('path');

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  ImageRun, Header, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, UnderlineType, Tab, TabStopType,
  TabStopPosition, LevelFormat, PageBreak, ExternalHyperlink
} = require('docx');

// ── DATA ──────────────────────────────────────────────────────────────────────
const rawData = process.argv[2] || '{}';
const outputPath = process.argv[3] || 'output.docx';
let D;
try { D = JSON.parse(rawData); } catch(e) { D = {}; }

// ── LOGO ─────────────────────────────────────────────────────────────────────
const logoPath = path.join(__dirname, 'logo.png');
const logoData = fs.existsSync(logoPath) ? fs.readFileSync(logoPath) : null;

// ── CONSTANTS ─────────────────────────────────────────────────────────────────
const MAROON = '622423';
const BLACK  = '000000';
const CAMBRIA = 'Cambria';
const CALIBRI = 'Calibri';
const PAGE_W = 12240; // 8.5"
const PAGE_H = 15840; // 11"
const MARGIN = 1080;  // 0.75"
const CONTENT_W = PAGE_W - MARGIN * 2; // 10080

// ── HELPERS ───────────────────────────────────────────────────────────────────
function bold_underline(text, size = 20) {
  return new TextRun({
    text, bold: true, underline: { type: UnderlineType.SINGLE },
    font: CALIBRI, size, color: BLACK
  });
}
function normal(text, size = 20, italic = false) {
  return new TextRun({ text, font: CALIBRI, size, color: BLACK, italics: italic });
}
function italic(text, size = 20) {
  return new TextRun({ text, font: CALIBRI, size, color: BLACK, italics: true });
}
function tab() { return new TextRun({ text: '\t' }); }
function space() { return new TextRun({ text: ' ', font: CALIBRI, size: 20 }); }

// Paragraph: label (bold underline) + value (normal), same line
function labelValuePara(label, value, opts = {}) {
  const runs = [bold_underline(label + ' ')];
  if (value) runs.push(normal(value));
  return new Paragraph({
    children: runs,
    spacing: { before: 60, after: 60, line: 276, lineRule: 'auto' },
    ...opts
  });
}

// Two-column label-value on same line using tab stop
function labelValueTabPara(leftLabel, leftVal, rightLabel, rightVal) {
  return new Paragraph({
    children: [
      bold_underline(leftLabel + ' '), normal(leftVal || ''),
      tab(),
      bold_underline(rightLabel + ' '), normal(rightVal || '')
    ],
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_W }],
    spacing: { before: 60, after: 60, line: 276, lineRule: 'auto' }
  });
}

// Section heading (centered, bold, underlined, Cambria 24pt)
function sectionHeading(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, underline: { type: UnderlineType.SINGLE }, font: CAMBRIA, size: 28, color: BLACK })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 100 }
  });
}

// Body paragraph (normal text)
function bodyPara(text, opts = {}) {
  return new Paragraph({
    children: [normal(text)],
    spacing: { before: 60, after: 60, line: 276, lineRule: 'auto' },
    ...opts
  });
}

// Bullet paragraph
function bulletPara(text) {
  return new Paragraph({
    children: [normal(text)],
    numbering: { reference: 'bullets', level: 0 },
    spacing: { before: 40, after: 40, line: 276, lineRule: 'auto' }
  });
}

function emptyPara() {
  return new Paragraph({ children: [normal('')], spacing: { before: 40, after: 40 } });
}

// Split textarea value into bullet paragraphs (one per non-empty line)
function textToBullets(text) {
  if (!text) return [bulletPara('')];
  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);
  if (lines.length === 0) return [bulletPara('')];
  return lines.map(l => bulletPara(l));
}

// Figure paragraph for photos
function figurePara(num, caption) {
  return new Paragraph({
    children: [
      bold_underline(`Figure ${num}.`),
      normal(' ' + (caption || ''))
    ],
    spacing: { before: 60, after: 120 }
  });
}

// ── BUILD DOCUMENT SECTIONS ───────────────────────────────────────────────────
const children = [];

// ── TITLE ──
children.push(new Paragraph({
  children: [new TextRun({ text: 'Daily Bio-monitoring Report', bold: true, font: CAMBRIA, size: 48, color: BLACK, allCaps: true })],
  alignment: AlignmentType.CENTER,
  spacing: { before: 120, after: 0 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: MAROON, space: 4 } }
}));
children.push(emptyPara());

// ── HEADER INFO ──
children.push(labelValueTabPara('Date:', D.date || '', 'Day:', D.dayOfWeek || ''));
children.push(labelValuePara('Project Name and Number:', D.projectName || ''));
children.push(labelValuePara('Name of Bio-monitor(s):', D.biomonitor || ''));
children.push(labelValuePara('Location:', D.location || ''));
children.push(labelValuePara('Location Description:', D.locationDesc || ''));
children.push(labelValuePara('Map # (if applicable):', D.mapNum || ''));
children.push(emptyPara());

// ── BIO-MONITORING ACTIVITY ──
children.push(sectionHeading('Bio-monitoring Activity'));
children.push(labelValueTabPara('Start Time:', D.actStart || '', 'End Time:', D.actEnd || ''));
children.push(emptyPara());
children.push(new Paragraph({ children: [bold_underline('Bio-monitoring Notes:')], spacing: { before: 60, after: 40 } }));
children.push(...textToBullets(D.actNotes));
children.push(emptyPara());

// ── WEATHER ──
children.push(sectionHeading('Weather Conditions'));
children.push(labelValuePara('Conditions:', D.weatherCond || ''));
const tempStr = D.temp ? `${D.temp} °F` : '## - ## °F';
const windStr = D.wind ? `${D.wind} mph` : '## - ## mph';
children.push(labelValueTabPara('Temperature:', tempStr, 'Humidity:', D.humidity ? `${D.humidity}%` : (D.humidityChoice || '')));
children.push(labelValueTabPara('Wind:', windStr, 'Cloud Cover:', D.clouds || ''));
children.push(emptyPara());

// ── CONSTRUCTION ──
children.push(sectionHeading('Construction Activity'));
children.push(labelValuePara('Name of Contractor(s) Performing Work:', D.contractor || ''));
children.push(labelValuePara('Relevant Person(s) in Charge of Construction:', D.personInCharge || ''));
children.push(labelValueTabPara('Start Time:', D.constStart || '', 'End Time:', D.constEnd || ''));
children.push(labelValuePara('Is project work activity compliant with applicable permits?', D['yn-compliant'] || ''));
children.push(emptyPara());
children.push(new Paragraph({ children: [bold_underline('Construction Activities Conducted / Equipment Used:')], spacing: { before: 60, after: 40 } }));
children.push(...textToBullets(D.constActivities));
children.push(emptyPara());

// ── BIOLOGICAL RESOURCES ──
children.push(sectionHeading('Biological Resources'));
children.push(labelValuePara('Were any special status / regulated species observed on or near site (individuals or signs)?', D['yn-speciesObs'] || ''));
if (D.species && D.species.length > 0) {
  children.push(new Paragraph({ children: [bold_underline('If yes, then for each species detected:')], spacing: { before: 80, after: 40 } }));
  D.species.forEach((s, i) => {
    if (i > 0) children.push(new Paragraph({ children: [new TextRun({ text: '─'.repeat(40), color: 'CCCCCC', font: CALIBRI, size: 16 })], spacing: { before: 80, after: 80 } }));
    children.push(labelValuePara('Time(s) of Observation:', s.time || ''));
    children.push(labelValuePara('Were species impacted due to work?', s['impacted'] || ''));
    children.push(labelValuePara('Did any impacts occur outside of the scope of the designed project work activity?', s['outScope'] || ''));
    children.push(labelValuePara('Species Common / Scientific Name:', s.name || ''));
    children.push(labelValuePara('GPS Location (if applicable):', s.gps || ''));
    children.push(labelValuePara('Location Description:', ''));
    if (s.locDesc) children.push(bodyPara(s.locDesc));
    children.push(labelValuePara('Bio-monitor Notes:', ''));
    if (s.notes) children.push(bodyPara(s.notes));
  });
}
children.push(emptyPara());

// ── SPECIES TAKE ──
children.push(sectionHeading('Special Status / Regulated Species Take'));
children.push(labelValuePara('Did "take" of special status / regulated species occur ("take" includes to disturb, pursue, capture, kill)?', D['yn-take'] || ''));
if (D.take && D.take.length > 0) {
  children.push(new Paragraph({ children: [bold_underline('If yes, then for each take of special status / regulated species that occurred:')], spacing: { before: 80, after: 40 } }));
  D.take.forEach((t, i) => {
    if (i > 0) children.push(new Paragraph({ children: [new TextRun({ text: '─'.repeat(40), color: 'CCCCCC', font: CALIBRI, size: 16 })], spacing: { before: 80, after: 80 } }));
    children.push(labelValuePara('Species Common Name / Scientific Name:', t.name || ''));
    children.push(labelValuePara('What type of take occurred?', t.takeType || ''));
    children.push(labelValuePara('Did take occur due to project work activity?', t['dueToWork'] || ''));
    children.push(labelValuePara('Did take occur outside of the scope of the project permit(s)?', t['outScope'] || ''));
    children.push(labelValuePara('Time:', t.time || ''));
    children.push(labelValuePara('Age / Class:', t.ageClass || ''));
    children.push(labelValuePara('Sex:', t.sex || ''));
    children.push(labelValuePara('GPS Location of Take:', t.gps || ''));
    children.push(labelValuePara('Description of Location of Take:', ''));
    if (t.locDesc) children.push(bodyPara(t.locDesc));
    children.push(labelValuePara('Bio-monitor Notes:', ''));
    if (t.notes) children.push(bodyPara(t.notes));
  });
}
children.push(emptyPara());

// ── ROOSTING BATS ──
children.push(sectionHeading('Roosting Bats'));
children.push(labelValuePara('Is roosting bat habitat present within or near the project area?', D['yn-batHabitat'] || ''));
children.push(new Paragraph({
  children: [bold_underline('Project\'s typical bat maternity season:'), normal(' April 1'), new TextRun({ text: 'st', superScript: true, font: CALIBRI, size: 20 }), normal(' \u2013 August 31'), new TextRun({ text: 'st', superScript: true, font: CALIBRI, size: 20 })],
  spacing: { before: 60, after: 60 }
}));
children.push(labelValuePara('Were roosting bats or signs of roosting bats observed on or near project site?', D['yn-batsObs'] || ''));
children.push(labelValuePara('Were any bat maternity colonies present?', D['yn-maternity'] || ''));
if (D.bat && D.bat.length > 0) {
  children.push(new Paragraph({ children: [bold_underline('If roost(s) present, then for each roost site identified:')], spacing: { before: 80, after: 40 } }));
  D.bat.forEach((b, i) => {
    if (i > 0) children.push(new Paragraph({ children: [new TextRun({ text: '─'.repeat(40), color: 'CCCCCC', font: CALIBRI, size: 16 })], spacing: { before: 80, after: 80 } }));
    children.push(labelValuePara('Time(s) of Observation:', b.time || ''));
    children.push(labelValuePara('Species Common Name / Scientific Name (if identifiable):', b.name || ''));
    children.push(labelValuePara('GPS Location:', b.gps || ''));
    children.push(labelValuePara('Type of Roost (Day/Night/Maternity/Wintering):', b.roostType || ''));
    children.push(labelValuePara('Description of Roost Location:', ''));
    if (b.locDesc) children.push(bodyPara(b.locDesc));
    children.push(labelValuePara('Was roost negatively impacted by project activity?', b['impacted'] || ''));
    children.push(labelValuePara('Bio-monitor Notes:', ''));
    if (b.notes) children.push(bodyPara(b.notes));
  });
}
children.push(emptyPara());

// ── NEST FINDINGS ──
children.push(sectionHeading('Nest Findings'));
children.push(new Paragraph({
  children: [bold_underline('Project\'s active nesting bird season:'), normal(' February 1'), new TextRun({ text: 'st', superScript: true, font: CALIBRI, size: 20 }), normal(' \u2013 August 31'), new TextRun({ text: 'st', superScript: true, font: CALIBRI, size: 20 })],
  spacing: { before: 60, after: 60 }
}));
children.push(labelValuePara('Were any bird nests observed on or near site?', D['yn-nestsObs'] || ''));
children.push(labelValuePara('Were nesting behaviors observed on or near site?', D['yn-nestBehav'] || ''));
children.push(labelValuePara('Were any active native bird nests observed on or near site?', D['yn-activeNests'] || ''));
if (D.nest && D.nest.length > 0) {
  children.push(new Paragraph({ children: [bold_underline('If yes, then for each nest or nest colony identified:')], spacing: { before: 80, after: 40 } }));
  D.nest.forEach((n, i) => {
    if (i > 0) children.push(new Paragraph({ children: [new TextRun({ text: '─'.repeat(40), color: 'CCCCCC', font: CALIBRI, size: 16 })], spacing: { before: 80, after: 80 } }));
    children.push(labelValuePara('Time(s) of Observation:', n.time || ''));
    children.push(new Paragraph({ children: [bold_underline('Was nest / colony active or non-active?'), space(), normal(n.active || '')], spacing: { before: 60, after: 60 } }));
    children.push(new Paragraph({ children: [bold_underline('Nesting Status (Building/Incubating/Nestlings Present):'), space(), normal(n.status || '')], spacing: { before: 60, after: 60 } }));
    children.push(new Paragraph({ children: [bold_underline('Were species impacted due to work?'), space(), normal(n['impacted'] || '')], spacing: { before: 60, after: 60 } }));
    children.push(labelValuePara('Did any impacts occur outside of the scope of the designed project work activity?', n['outScope'] || ''));
    children.push(labelValuePara('Species Common / Scientific Name:', n.name || ''));
    children.push(labelValuePara('GPS Location (if applicable):', n.gps || ''));
    children.push(labelValuePara('Location Description:', ''));
    if (n.locDesc) children.push(bodyPara(n.locDesc));
    children.push(labelValuePara('Bio-monitor Notes:', ''));
    if (n.notes) children.push(bodyPara(n.notes));
  });
}
children.push(emptyPara());

// ── NEST REMOVALS ──
children.push(sectionHeading('Nest Removals'));
children.push(labelValuePara('Were any nests removed?', D['yn-nestsRemoved'] || ''));
if (D.removal && D.removal.length > 0) {
  children.push(new Paragraph({ children: [bold_underline('If yes, then for each nest removed:')], spacing: { before: 80, after: 40 } }));
  D.removal.forEach((r, i) => {
    if (i > 0) children.push(new Paragraph({ children: [new TextRun({ text: '─'.repeat(40), color: 'CCCCCC', font: CALIBRI, size: 16 })], spacing: { before: 80, after: 80 } }));
    children.push(labelValuePara('Species Common Name / Scientific Name:', r.name || ''));
    children.push(labelValuePara('Was nest active or non-active?', r.active || ''));
    children.push(labelValuePara('Nesting Status:', r.status || ''));
    children.push(labelValuePara('Location Description:', ''));
    if (r.locDesc) children.push(bodyPara(r.locDesc));
    children.push(labelValuePara('GPS Location:', r.gps || ''));
    children.push(labelValuePara('Bio-monitor Notes:', ''));
    if (r.notes) children.push(bodyPara(r.notes));
  });
}
children.push(labelValuePara('Additional Notes:', ''));
if (D.removalNotes) children.push(bodyPara(D.removalNotes));
children.push(emptyPara());

// ── WETLANDS ──
children.push(sectionHeading('Wetlands and Jurisdictional Waters'));
children.push(labelValuePara('Were wetlands or jurisdictional (state or federal) waters present on or near site?', D['yn-wetlands'] || ''));
children.push(new Paragraph({ children: [bold_underline('If yes, then:')], spacing: { before: 60, after: 60 } }));
children.push(labelValuePara('Water Body Name(s):', D.waterBody || ''));
children.push(labelValuePara('Name of Watershed:', D.watershed || ''));
children.push(labelValuePara('Were wetlands or jurisdictional waters impacted by project work activity?', D['yn-wetImpact'] || ''));
children.push(labelValuePara('Did any impacts occur outside of the scope of the designed project work activity?', D['yn-wetOutScope'] || ''));
children.push(labelValuePara('What type of impact(s) occurred (if applicable)?', ''));
if (D.wetImpactType) children.push(bodyPara(D.wetImpactType));
children.push(labelValuePara('Bio-monitor Notes:', ''));
if (D.wetNotes) children.push(bodyPara(D.wetNotes));
children.push(emptyPara());

// ── VEGETATION ──
children.push(sectionHeading('Vegetation Impacts'));
children.push(labelValuePara('Was vegetation impacted by project work activity?', D['yn-vegImpact'] || ''));
children.push(labelValuePara('Did any impacts occur outside of the scope of the designed project work activity?', D['yn-vegOutScope'] || ''));
if (D.veg && D.veg.length > 0) {
  children.push(new Paragraph({ children: [bold_underline('If vegetation was impacted, then for each area impacted:')], spacing: { before: 80, after: 40 } }));
  D.veg.forEach((v, i) => {
    if (i > 0) children.push(new Paragraph({ children: [new TextRun({ text: '─'.repeat(40), color: 'CCCCCC', font: CALIBRI, size: 16 })], spacing: { before: 80, after: 80 } }));
    children.push(labelValuePara('Habitat Type:', ''));
    if (v.habitatType) children.push(bodyPara(v.habitatType));
    children.push(labelValuePara('Type of Vegetation Impacted:', ''));
    if (v.vegType) children.push(bodyPara(v.vegType));
    children.push(labelValuePara('Was impact temporary or permanent?', v.tempPerm || ''));
    children.push(labelValuePara('Description of Impact(s):', ''));
    if (v.desc) children.push(bodyPara(v.desc));
    children.push(labelValuePara('Square Footage of Impacted Area:', v.sqft ? `${v.sqft} Square Feet` : ''));
    children.push(labelValuePara('GPS Location:', v.gps || ''));
    children.push(labelValuePara('Bio-monitor Notes:', ''));
    if (v.notes) children.push(bodyPara(v.notes));
  });
}
children.push(emptyPara());

// ── NON-SPECIAL STATUS SPECIES ──
children.push(sectionHeading('Non-Special Status Species'));
children.push(new Paragraph({ children: [bold_underline('Birds:')], spacing: { before: 60, after: 40 } }));
children.push(bodyPara(D.nssBirds || 'None'));
children.push(new Paragraph({ children: [bold_underline('Fish:')], spacing: { before: 60, after: 40 } }));
children.push(bodyPara(D.nssFish || 'None'));
children.push(new Paragraph({ children: [bold_underline('Herpetofauna:')], spacing: { before: 60, after: 40 } }));
children.push(bodyPara(D.nssHerp || 'None'));
children.push(new Paragraph({ children: [bold_underline('Large Invertebrates:')], spacing: { before: 60, after: 40 } }));
children.push(bodyPara(D.nssInvert || 'None'));
children.push(new Paragraph({ children: [bold_underline('Mammals:')], spacing: { before: 60, after: 40 } }));
children.push(bodyPara(D.nssMamm || 'None'));
children.push(labelValuePara('Bio-monitor Notes:', ''));
if (D.nssNotes) children.push(bodyPara(D.nssNotes));
children.push(emptyPara());

// ── PHOTOS ──
children.push(sectionHeading('Photos'));
if (D.photos && D.photos.length > 0) {
  D.photos.forEach((p, i) => {
    // Decode base64 image
    const imgData = p.src.replace(/^data:image\/\w+;base64,/, '');
    const imgBuf = Buffer.from(imgData, 'base64');
    const isJpeg = p.src.startsWith('data:image/jpeg') || p.src.startsWith('data:image/jpg');
    
    children.push(new Paragraph({
      children: [new ImageRun({
        data: imgBuf,
        transformation: { width: 456, height: 342 }, // 4:3 at ~4.75" wide
        type: isJpeg ? 'jpg' : 'png'
      })],
      spacing: { before: 120, after: 60 }
    }));
    children.push(figurePara(i + 1, p.label || p.caption || ''));
  });
} else {
  children.push(bodyPara('[No photos attached]'));
}

// ── BUILD DOC ─────────────────────────────────────────────────────────────────
const headerChildren = [];
if (logoData) {
  headerChildren.push(new Paragraph({
    children: [new ImageRun({ data: logoData, transformation: { width: 40, height: 40 }, type: 'png' })],
    alignment: AlignmentType.CENTER,
    spacing: { after: 0 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: MAROON, space: 4 } }
  }));
}
headerChildren.push(new Paragraph({
  children: [new TextRun({ text: 'Endemic Environmental Services', font: CAMBRIA, size: 32, color: BLACK })],
  alignment: AlignmentType.CENTER,
  spacing: { before: 40, after: 0 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 24, color: MAROON, space: 4 } }
}));

const doc = new Document({
  numbering: {
    config: [{
      reference: 'bullets',
      levels: [{
        level: 0,
        format: LevelFormat.BULLET,
        text: '\u2022',
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } }
      }]
    }]
  },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE_W, height: PAGE_H },
        margin: { top: 720, right: MARGIN, bottom: 720, left: MARGIN }
      }
    },
    headers: {
      default: new Header({ children: headerChildren })
    },
    children
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outputPath, buf);
  console.log('OK:' + outputPath);
}).catch(e => {
  console.error('ERROR:' + e.message);
  process.exit(1);
});
