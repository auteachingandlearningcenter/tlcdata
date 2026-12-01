/* ==========================================================================
   Faculty PD Achievement Dashboard  |  Ajman University TLC
   Vanilla JS. Libraries: Chart.js, SheetJS (XLSX), jsPDF.
   Everything runs in the browser; no data leaves the page.

   SECTIONS
   1. Configuration (themes, badge-to-theme map, tier rules)  <- edit here
   2. Utilities
   3. File reading and row normalisation
   4. Model building and tier engine
   5. Rendering helpers
   6. Individual view
   7. College view
   8. Charts
   9. Exports (PDF, Excel, print)
   10. App wiring
   ========================================================================== */
(function () {
'use strict';

/* ==========================================================================
   1. CONFIGURATION
   ========================================================================== */

const THEMES = [
  { id: 'LD', name: 'Learning Design', short: 'Learning Design' },
  { id: 'AF', name: 'Assessment & Feedback for Learning', short: 'Assessment & Feedback' },
  { id: 'IT', name: 'Inclusive Teaching & Learner Support', short: 'Inclusive Teaching' },
  { id: 'DP', name: 'Digital Pedagogy & Information Literacy in Teaching', short: 'Digital Pedagogy' },
  { id: 'RP', name: 'Reflective Practice, Innovation & Professional Growth', short: 'Reflective Practice' }
];

/* COURSE_CATALOG: generated from the TLC Course Report (Moodle course categories).
   Row = [canonical key, course name, category code, CPD points, provider, delivery].
   Category codes: LD, AF, IT, DP, RP = the five PD themes; SP Self-Paced Courses;
   AI AI Certificate; EH Evidence Hub; ST Silver Tier Recognition. */
const COURSE_CATALOG = [
  ["dec certificate in ai for higher education", "DEC Certificate in AI for Higher Education", "AI", 0, "", "Online"],
  ["dec certificate in ai for higher education - for leaders", "DEC Certificate in AI for Higher Education - For Leaders", "AI", 0, "External", "Online"],
  ["designing ai-responsive assessments: protecting judgment, strengthening learning", "Designing AI-Responsive Assessments: Protecting Judgment, Strengthening Learning", "AF", 2, "Internal", "Face to Face"],
  ["pedagogy and assessment redesign", "Pedagogy and Assessment Redesign", "AF", 3, "Internal", "Online"],
  ["the 5-phase journey of moodle workshops", "The 5-Phase Journey of Moodle Workshops", "DP", 2, "Internal", "Online"],
  ["beyond mcqs: design moodle quizzes using multimedia", "Beyond MCQs: Design Moodle Quizzes using Multimedia", "DP", 2, "Internal", "Online"],
  ["create and grade quizzes in moodle", "Create and Grade Quizzes in Moodle", "DP", 2, "Internal", "Face to Face"],
  ["digital teaching with moodle: essential skills for new faculty", "Digital Teaching with Moodle: Essential Skills for New Faculty", "DP", 0, "", ""],
  ["emc 1 - introduction to moodle", "EMC 1 - Introduction to Moodle", "DP", 0, "Internal", "Face to Face"],
  ["emc 2 - create and manage content", "EMC 2 - Create and Manage Content", "DP", 0, "Internal", "Face to Face"],
  ["emc 3 - create assessments and quizzes", "EMC 3 - Create Assessments and Quizzes", "DP", 0, "Internal", "Face to Face"],
  ["emc 4 - manage students grades and progress", "EMC 4 - Manage Students Grades and Progress", "DP", 0, "Internal", "Face to Face"],
  ["emc 5 - create interactive activities", "EMC 5 - Create Interactive Activities", "DP", 0, "Internal", "Face to Face"],
  ["essentials of moodle certification program", "Essentials of Moodle Certification Program", "DP", 0, "Internal", "Face to Face"],
  ["essentials of moodle certification - gate", "Essentials of Moodle Certification - Gate", "DP", 0, "", ""],
  ["gemini academy for educators", "Gemini Academy for Educators", "DP", 0, "External", "Face to Face"],
  ["getting started with nearpod", "Getting Started with Nearpod", "DP", 0, "Internal", "Face to Face"],
  ["imaging-based h5p interactive content in moodle", "Imaging-Based H5P Interactive Content in Moodle", "DP", 0, "Internal", "Face to Face"],
  ["manage students grades in moodle", "Manage Students Grades in Moodle", "DP", 2, "Internal", "Face to Face"],
  ["teaching better with moodle book", "Teaching Better with Moodle Book", "DP", 2, "Internal", "Face to Face"],
  ["using nearpod to strengthen engagement in live online teaching", "Using Nearpod to Strengthen Engagement in live Online Teaching", "DP", 2, "Internal", "Online"],
  ["nearpod essentials: build your first interactive lesson", "Nearpod Essentials: Build Your First Interactive Lesson", "DP", 4, "Internal", "Face to Face"],
  ["your new teaching partner: notebook lm", "Your New Teaching Partner: Notebook LM", "DP", 2, "Internal", "Face to Face"],
  ["power up your teaching: creating impactful lessons with ms - powerpoint", "Power Up Your Teaching: Creating Impactful Lessons with MS - PowerPoint", "DP", 2, "Internal", "Face to Face"],
  ["unlocking research intelligence with scopus ai", "Unlocking Research Intelligence with Scopus AI", "DP", 1, "External", "Online"],
  ["enhancing engagement with task-segmented learning via moodle database activity", "Enhancing Engagement with Task-Segmented Learning via Moodle Database Activity", "DP", 3, "Internal", "Face to Face"],
  ["teaching effectively on zoom: practical techniques for engaging online classes", "Teaching Effectively on Zoom: Practical Techniques for Engaging Online Classes", "DP", 2, "Internal", "Online"],
  ["discipline specific certificates submission", "Discipline Specific Certificates Submission", "EH", 0, "", ""],
  ["self-paced course - certificate submission", "Self-Paced Course - Certificate Submission", "EH", 0, "", ""],
  ["silver tier evidence hub - applied teaching practice", "Silver Tier Evidence Hub - Applied Teaching Practice", "EH", 0, "Internal", "Online"],
  ["enhancing academic advising for student success workshop", "Enhancing Academic Advising for Student Success Workshop", "IT", 3, "Internal", "Face to Face"],
  ["case study teaching and writing", "Case Study Teaching and Writing", "IT", 0, "Internal", "Face to Face"],
  ["the heart of teaching", "The Heart of Teaching", "IT", 10, "External", "Online"],
  ["inclusive learning with moodle tools", "Inclusive Learning with Moodle Tools", "IT", 2, "Internal", "Face to Face"],
  ["not all barriers are visible: teaching with inclusion in mind", "Not All Barriers Are Visible: Teaching with Inclusion in Mind", "IT", 3, "Internal", "Face to Face"],
  ["embedding education for sustainable development in the curriculum", "Embedding Education for Sustainable Development in the Curriculum", "LD", 2, "External", "Online"],
  ["make employability visible to your students", "Make Employability Visible to Your Students", "LD", 0, "External", "Online"],
  ["learning battle cards", "Learning Battle Cards", "LD", 0, "External", "Face to Face"],
  ["from prompt to practice: using ai to design engaging learning materials", "From Prompt to Practice: Using AI to Design Engaging Learning Materials", "LD", 0, "Internal", "Face to Face"],
  ["creating engaging learning content using pro.play", "Creating Engaging Learning Content Using Pro.Play", "LD", 3, "External", "Face to Face"],
  ["the scalable blueprint: designing engaging learning experiences at every level", "The Scalable Blueprint: Designing Engaging Learning Experiences at Every Level", "LD", 0, "Internal", "Face to Face"],
  ["ai and the future of learning at ajman university", "AI and the Future of Learning at Ajman University", "RP", 0, "External", ""],
  ["beyond good teaching: is fellowship or senior fellowship right for you?", "Beyond Good Teaching: Is Fellowship or Senior Fellowship Right for You?", "RP", 2, "Internal", "Face to Face"],
  ["automation of workflow using claude", "Automation of Workflow using Claude", "RP", 0, "", "Face to Face"],
  ["drg briefing on a few research-related matters", "DRG Briefing on a Few Research-Related Matters", "RP", 0, "Internal", "Face to Face"],
  ["fellowship focus - cohort 2", "Fellowship Focus - Cohort 2", "RP", 0, "Internal", "Face to Face"],
  ["fellowship sprint", "Fellowship Sprint", "RP", 40, "Internal", ""],
  ["innovative teaching: engaging adult learners with active learning", "Innovative Teaching: Engaging Adult Learners with Active Learning", "RP", 0, "External", "Online"],
  ["your pathway to international teaching recognition: understanding psf 2023 and advance he fellowships", "Your Pathway to International Teaching Recognition: Understanding PSF 2023 and Advance HE Fellowships", "RP", 2, "Internal", "Online"],
  ["maximizing your research visibility with pure: faculty profile management and best practices", "Maximizing Your Research Visibility with Pure: Faculty Profile Management and Best Practices", "RP", 0, "Internal", "Online"],
  ["using the pro.play for exploring the role of ai in improving the student experience", "Using the Pro.Play for Exploring the Role of AI in Improving the Student Experience", "RP", 0, "External", "Face to Face"],
  ["measuring and showcasing research impact: leveraging scopus metrics and pure", "Measuring and Showcasing Research Impact: Leveraging Scopus Metrics and Pure", "RP", 0, "", ""],
  ["essential skills for your career development", "Essential Skills for Your Career Development", "SP", 0, "External", "Online"],
  ["introduction to teaching creative writing", "Introduction to Teaching Creative Writing", "SP", 0, "External", "Online"],
  ["digital skills: enhancing digital technology", "Digital Skills: Enhancing Digital Technology", "SP", 0, "External", "Online"],
  ["measuring what matters: transforming assessment and recognition of complex learning competencies", "Measuring What Matters: Transforming Assessment and Recognition of Complex Learning Competencies", "SP", 0, "External", "Online"],
  ["the heart of teaching: reflective practice in teaching and learning", "The Heart of Teaching: Reflective Practice in Teaching and Learning", "SP", 0, "External", "Online"],
  ["au lift", "AU LIFT", "ST", 0, "Internal", "Face to Face"],
  ["au lift - cohort 1", "AU LIFT - Cohort 1", "ST", 0, "Internal", "Face to Face"],
  ["fellowship focus - cohort 1", "Fellowship Focus - Cohort 1", "ST", 0, "Internal", "Face to Face"],
  ["fellowship focus - cohort 3", "Fellowship Focus - Cohort 3", "ST", 0, "Internal", "Face to Face"],
  ["certificate in evidence-informed digital pedagogy and ai", "Certificate in Evidence-Informed Digital Pedagogy and AI", "ST", 0, "", ""]
];
/* Category code -> theme. AI Certificate counts under Digital Pedagogy (matches the Bronze rule). */
const CATEGORY_TO_THEME = { LD: 'LD', AF: 'AF', IT: 'IT', DP: 'DP', RP: 'RP', AI: 'DP' };
const COURSE_BY_KEY = {};
const SERIES_THEME_BADGES = {
  'self-paced course - learning design': 'LD',
  'self-based course - learning design - other course': 'LD',
  'self-paced courses - assessment & feedback for learning': 'AF',
  'inclusive teaching and learner support': 'IT',
  'digital pedagogy & information literacy in teaching': 'DP',
  'reflective practice, innovation and professional growth': 'RP'
};
function setCatalog(list) {
  Object.keys(COURSE_BY_KEY).forEach(k => delete COURSE_BY_KEY[k]);
  list.forEach(c => { COURSE_BY_KEY[c[0]] = { name: c[1], cat: c[2], points: c[3], provider: c[4], delivery: c[5] }; });
  const m = Object.assign({}, SERIES_THEME_BADGES);
  list.forEach(c => { if (CATEGORY_TO_THEME[c[2]]) m[c[0]] = CATEGORY_TO_THEME[c[2]]; });
  return m;
}
/* Theme map: category from the Course Report, plus the theme-level series badges that carry the theme in their name. */
const DEFAULT_THEME_MAP = setCatalog(COURSE_CATALOG);

/* Tier rules (AU Faculty PD Framework). */
const RULES = {
  bronzeThemes: 3,            // engage with at least 3 themes ...
  bronzeSessionsPerTheme: 2,  // ... with at least 2 approved sessions in each
  disciplinePointsMax: 5      // not in the badge report: shown as a placeholder
};
/* BRONZE TIER ELIGIBILITY (3 themes x 2 sessions + discipline). Badge keys are canonical names (see canon()),
   themes come from the Course Report. A badge counts once however many times it was issued. */
const BRONZE_DISCIPLINE_NAME = 'Discipline Specific Certificates Submission';
const isDisciplineKey = k => /discipline[\s-]*specific\s+certificate/.test(k);
/* Some courses issue more than one session credit. Case Study Teaching and Writing carries 2 badges' worth,
   so completing it alone completes the Inclusive Teaching & Learner Support theme (2 sessions). */
const SESSION_WEIGHT = { 'case study teaching and writing': 2 };
const sessionWeight = k => SESSION_WEIGHT[k] || 1;
const BRONZE_NEED = 7; // 2 + 2 + 2 + 1 discipline badge

/* Manual Silver awards present in the Moodle report. */
const SILVER_AWARD_KEYS = ['silver tier engagement', 'silver tier recognition'];
/* Essentials of Moodle Certificate = EMC 1-5. Completing all five awards Bronze Tier. */
const EMC_KEYS = [
  'emc 1 - introduction to moodle', 'emc 2 - create and manage content', 'emc 3 - create assessments and quizzes',
  'emc 4 - manage students grades and progress', 'emc 5 - create interactive activities'
];
const SPECIAL_BADGES = [
  { key: 'dec certificate in ai for higher education', name: 'DEC Certificate in AI for Higher Education' }
];
/* Test accounts and test badges removed on load. */
const EXCLUDE_EMAIL_DOMAINS = ['eummena.org'];
const EXCLUDE_BADGE_KEYS = ['test'];

const COLLEGE_RULES = [
  [/dentistry/i, 'College of Dentistry'],
  [/humanities/i, 'College of Humanities and Sciences'],
  [/medicine|medical/i, 'College of Medicine'],
  [/business/i, 'College of Business Administration'],
  [/engineering|eng and it|information technology/i, 'College of Engineering and Information Technology'],
  [/pharmacy/i, 'College of Pharmacy and Health Sciences'],
  [/\blaw\b/i, 'College of Law'],
  [/mass comm/i, 'College of Mass Communication'],
  [/architecture/i, 'College of Architecture, Art and Design'],
  [/research and graduate/i, 'Deanship of Research and Graduate Studies']
];
const TLC_NAME = 'Teaching & Learning Center';
const UNMAPPED_COLLEGE = 'Other (unmapped)';

const HEADER_ALIASES = {
  badge: ['name', 'badge name', 'badge'],
  email: ['email address', 'email', 'e-mail'],
  fullname: ['full name', 'fullname', 'user full name', 'faculty name'],
  date: ['date issued', 'issued', 'date'],
  criteria: ['criteria'],
  delivery: ['type of delivery', 'delivery'],
  college: ['college'],
  status: ['badge status', 'status']
};

/* ==========================================================================
   2. UTILITIES
   ========================================================================== */
const $ = (s, r) => (r || document).querySelector(s);
const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pct = x => Math.round(x * 100);
const MONTH_NAMES = ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'];
const genDate = () => new Date().toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' });
const nz = n => (n ? n : '');   // zero counts are left blank
const BRONZE_RULE_TEXT = 'Bronze Tier = 6 + 1. Six badges come from 3 different themes (at least 2 approved badges in each), plus 1 badge for the Discipline Specific Certificate submission.';
const fmtDate = d => d ? d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' }) : 'Date not recorded';
const monthKey = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
const monthLabel = k => { const [y, m] = k.split('-'); return new Date(+y, +m - 1, 1).toLocaleDateString('en-GB', { month: 'short', year: 'numeric' }); };
const plural = (n, a, b) => n + ' ' + (n === 1 ? a : b);
const latinOnly = s => String(s || '').replace(/[^\x20-\x7E]/g, '').replace(/\s+/g, ' ').trim();
const ucfirst = s => s.charAt(0).toUpperCase() + s.slice(1);
function safeStore(k, v) { try { if (v === undefined) return localStorage.getItem(k); localStorage.setItem(k, v); } catch (e) { return null; } return null; }
function mulberry32(a) { return function () { a |= 0; a = a + 0x6D2B79F5 | 0; let t = Math.imul(a ^ a >>> 15, 1 | a); t = t + Math.imul(t ^ t >>> 7, 61 | t) ^ t; return ((t ^ t >>> 14) >>> 0) / 4294967296; }; }

function tidyName(n) {
  return String(n || '').replace(/[–—]/g, '-').replace(/®/g, '').replace(/\s+/g, ' ')
    .replace(/\s*-\s*Instructor Approved$/i, '').trim();
}
const CANON_ALIASES = {
  'designing engaging moodle quizzes using multimedia': 'design moodle quizzes using multimedia',
  'beyond mcqs: designing engaging moodle quizzes using multimedia': 'beyond mcqs: design moodle quizzes using multimedia',
  'emc - 3 create assessments and quizzes': 'emc 3 - create assessments and quizzes'
};
function canon(n) {
  let k = tidyName(n).toLowerCase().replace(/\u2011|\u2010/g, '-');
  k = k.replace('designing engaging moodle quizzes using multimedia', 'design moodle quizzes using multimedia');
  return CANON_ALIASES[k] || k;
}
function cleanCollege(raw) {
  const s = String(raw || '').trim();
  if (!s) return 'Unassigned';
  if (/^teaching\s*(and|&)?\s*learning/i.test(s)) return TLC_NAME;
  for (const [re, name] of COLLEGE_RULES) if (re.test(s)) return name;
  return UNMAPPED_COLLEGE;
}

/* ==========================================================================
   3. FILE READING AND ROW NORMALISATION
   ========================================================================== */
function parseHtmlTable(text) {
  const doc = new DOMParser().parseFromString(text, 'text/html');
  const table = doc.querySelector('table');
  if (!table) throw new Error('No table found in the HTML file.');
  const trs = Array.from(table.querySelectorAll('tr'));
  const head = Array.from(trs[0].children).map(c => c.textContent.trim());
  return trs.slice(1).map(tr => {
    const o = {}; const cells = Array.from(tr.children);
    head.forEach((h, i) => { o[h] = cells[i] ? cells[i].textContent.replace(/\s+/g, ' ').trim() : ''; });
    return o;
  });
}
async function readRowsFromFile(file) {
  const buf = await file.arrayBuffer();
  const head = new TextDecoder().decode(new Uint8Array(buf.slice(0, 400))).trim().toLowerCase();
  if (head.startsWith('<')) return parseHtmlTable(new TextDecoder().decode(buf));
  if (typeof XLSX === 'undefined') throw new Error('The Excel library did not load. Check your connection and reload.');
  const wb = XLSX.read(buf, { type: 'array', cellDates: true });
  const ws = wb.Sheets[wb.SheetNames[0]];
  return XLSX.utils.sheet_to_json(ws, { defval: '', raw: true });
}
const cell = v => (v instanceof Date ? v : (v == null ? '' : String(v).trim()));

function normalizeRows(raw) {
  if (!raw.length) throw new Error('The file has no data rows.');
  const lk = {}; Object.keys(raw[0]).forEach(k => { lk[String(k).trim().toLowerCase()] = k; });
  const map = {};
  Object.keys(HEADER_ALIASES).forEach(f => { map[f] = HEADER_ALIASES[f].map(a => lk[a]).find(Boolean) || null; });
  if (!map.badge || !map.email) {
    throw new Error('Could not find the "Name" and "Email address" columns. Found: ' + Object.keys(raw[0]).join(', '));
  }
  return raw.map(r => {
    const o = {};
    Object.keys(map).forEach(f => { o[f] = map[f] ? cell(r[map[f]]) : ''; });
    return o;
  });
}
function parseDate(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  if (typeof v === 'number') return new Date(Math.round((v - 25569) * 86400000));
  const s = String(v || '').trim(); if (!s) return null;
  const m = s.match(/(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})(?:,?\s*(\d{1,2}):(\d{2})\s*(AM|PM)?)?/i);
  if (m) {
    const mi = MONTH_NAMES.findIndex(x => x.startsWith(m[2].slice(0, 3).toLowerCase()));
    if (mi >= 0) {
      let h = +m[4] || 0;
      if (m[6]) h = (h % 12) + (m[6].toUpperCase() === 'PM' ? 12 : 0);
      return new Date(+m[3], mi, +m[1], h, +(m[5] || 0));
    }
  }
  const d = new Date(s); return isNaN(d) ? null : d;
}

/* ==========================================================================
   4. MODEL BUILDING AND TIER ENGINE
   ========================================================================== */
const S = {
  rows: [], people: new Map(), catalog: new Map(), catalogList: [], notes: {},
  roster: new Map(), themeMap: Object.assign({}, DEFAULT_THEME_MAP),
  activeDays: 60, year: null, years: [],
  view: 'individual', selected: null, fileName: '', loaded: false,
  filters: { college: 'all', status: 'all' },
  analyses: [], charts: {}
};

/* Academic years. Only 2026 - 2027 for now; it has no start date so it also covers earlier badges already in the report.
   To add next year: give 2026 - 2027 an end date and append { id: '2027 - 2028', from: '2027-09-01', to: null }.
   The year selector then offers both years, and each year can be viewed (and compared) separately. */
const ACADEMIC_YEARS = [
  { id: '2026 - 2027', from: null, to: null }
];
const latestYear = () => ACADEMIC_YEARS[ACADEMIC_YEARS.length - 1].id;
function academicYear(d) {
  if (!d) return null;
  const t = d.getTime();
  const hit = ACADEMIC_YEARS.find(y => (!y.from || t >= new Date(y.from).getTime()) && (!y.to || t <= new Date(y.to + 'T23:59:59').getTime()));
  return hit ? hit.id : null;
}

function buildModel(rows) {
  const notes = { rowsRead: rows.length, definitions: 0, excluded: 0, duplicates: 0, unmappedColleges: new Map(), unmappedBadges: new Map(), undated: 0 };
  const people = new Map();
  const catalog = new Map();
  const nameVotes = new Map();

  rows.forEach(r => {
    const rawName = String(r.badge || '').trim();
    if (!rawName) return;
    const key = canon(rawName);
    if (EXCLUDE_BADGE_KEYS.includes(key)) { if (r.email) notes.excluded++; return; }
    const status = String(r.status || '');
    // catalogue entry (definitions and issuances)
    let c = catalog.get(key);
    if (!c) { c = { key, name: tidyName(rawName), count: 0, availableRow: false, theme: null }; catalog.set(key, c); }
    if (/^available/i.test(status) && !/not available/i.test(status)) c.availableRow = true;
    const vk = key + '||' + tidyName(rawName);
    nameVotes.set(vk, (nameVotes.get(vk) || 0) + 1);

    const email = String(r.email || '').trim().toLowerCase();
    if (!email) { notes.definitions++; return; }
    if (EXCLUDE_EMAIL_DOMAINS.some(d => email.endsWith('@' + d))) { notes.excluded++; return; }

    let p = people.get(email);
    if (!p) {
      p = { email, name: String(r.fullname || '').trim() || email, collegeRaw: String(r.college || '').trim(), badges: new Map() };
      p.college = cleanCollege(p.collegeRaw);
      if (p.college === UNMAPPED_COLLEGE) notes.unmappedColleges.set(p.collegeRaw, (notes.unmappedColleges.get(p.collegeRaw) || 0) + 1);
      people.set(email, p);
    }
    const date = parseDate(r.date);
    if (!date) notes.undated++;
    const prev = p.badges.get(key);
    if (prev) {
      notes.duplicates++;
      if (date && (!prev.date || date < prev.date)) { prev.date = date; }
      return;
    }
    c.count++;
    p.badges.set(key, { key, name: c.name, date, delivery: String(r.delivery || '').trim() });
  });

  // best display name per badge
  const best = new Map();
  nameVotes.forEach((n, vk) => {
    const [k, nm] = vk.split('||'); const cur = best.get(k);
    if (!cur || n > cur.n) best.set(k, { n, nm });
  });
  catalog.forEach((c, k) => { if (best.has(k)) c.name = best.get(k).nm; });
  people.forEach(p => p.badges.forEach(b => { const c = catalog.get(b.key); if (c) b.name = c.name; }));

  S.people = people; S.catalog = catalog; S.notes = notes;
  applyThemeMap(); applyRoster(); computeYears();
  S.loaded = true;
}

function applyThemeMap() {
  S.catalog.forEach(c => { c.theme = S.themeMap[c.key] || null; });
  const un = new Map();
  S.catalog.forEach(c => { if (!c.theme && c.count > 0 && !SILVER_AWARD_KEYS.includes(c.key) && !isDisciplineKey(c.key)) un.set(c.name, c.count); });
  S.notes.unmappedBadges = un;
  S.catalogList = Array.from(S.catalog.values())
    .filter(c => c.theme && c.count > 0 && c.availableRow)
    .sort((a, b) => b.count - a.count);
}
function applyRoster() {
  S.people.forEach(p => {
    const r = S.roster.get(p.email);
    p.dept = r && r.dept ? r.dept : null;
    p.rank = r && r.rank ? r.rank : null;
    p.hire = r && r.hire ? r.hire : null;
  });
}
function computeYears() {
  S.years = ACADEMIC_YEARS.map(y => y.id);
  if (!S.years.includes(S.year)) S.year = latestYear();
}

/* ---- tier evaluation for one person over a set of badges ---- */
/* Bronze (AU Faculty PD Framework): engage with at least 3 competency themes, with at least 2 approved
   sessions (unique badges) in each selected theme, plus the discipline-specific requirement (up to 5 points,
   evidenced by the Discipline Specific Certificates Submission badge). Progress = 2 + 2 + 2 + 1 = 7. */
function bronzeCheck(keys, hasDisciplineBadge) {
  const need = RULES.bronzeSessionsPerTheme;
  const themeCounts = {}; THEMES.forEach(t => { themeCounts[t.id] = 0; });
  keys.forEach(k => { const t = S.themeMap[k]; if (t && themeCounts[t] !== undefined) themeCounts[t] += sessionWeight(k); });
  let disciplineCount = 0; keys.forEach(k => { if (isDisciplineKey(k)) disciplineCount++; });
  const ranked = THEMES.map((t, i) => ({ id: t.id, name: t.name, short: t.short, count: themeCounts[t.id], i }))
    .sort((a, b) => b.count - a.count || a.i - b.i);
  const slots = ranked.slice(0, RULES.bronzeThemes);          // the three strongest themes are the "selected" ones
  const shown = ranked.filter(t => t.count > 0);               // themes with no badges are never displayed
  const themesMet = ranked.filter(t => t.count >= need).length;
  const themePts = slots.reduce((n, t) => n + Math.min(t.count, need), 0);   // out of 6
  const discPts = hasDisciplineBadge ? 1 : 0;                                   // out of 1
  const totalBronzeProgress = themePts + discPts;
  const bronzeEligible = themesMet >= RULES.bronzeThemes && hasDisciplineBadge === true;
  const missing = [];
  if (themesMet < RULES.bronzeThemes) {
    const left = RULES.bronzeThemes - themesMet;
    missing.push(themesMet ? `Themes: ${themesMet} of ${RULES.bronzeThemes} complete (${need} approved sessions each); ${left} more needed` : `Themes: complete ${need} approved sessions in each of ${RULES.bronzeThemes} different themes`);
    const partial = ranked.filter(t => t.count > 0 && t.count < need).slice(0, left);
    partial.forEach(t => missing.push(`${t.short}: ${t.count} of ${need} sessions (${need - t.count} more needed)`));
    const rest = left - partial.length;
    if (rest > 0) missing.push(`${rest} more theme${rest > 1 ? 's' : ''} with ${need} approved sessions each`);
  }
  if (!hasDisciplineBadge) missing.push(`Discipline Specific Certificate submission: 1 required (not yet submitted)`);
  return { themeCounts, ranked, slots, shown, themesMet, themePts, discPts, disciplineCount, hasDisciplineBadge, totalBronzeProgress, bronzeEligible, missing };
}

function evaluate(p, badgeList) {
  const badges = badgeList.slice().sort((a, b) => (a.date ? a.date.getTime() : 0) - (b.date ? b.date.getTime() : 0));
  const keys = new Set(badges.map(b => b.key));
  const themes = THEMES.map(t => ({ id: t.id, name: t.name, short: t.short, badges: [], count: 0, done: false }));
  const themeById = {}; themes.forEach(t => { themeById[t.id] = t; });
  const unmapped = [];
  badges.forEach(b => {
    const tid = S.themeMap[b.key];
    if (tid && themeById[tid]) themeById[tid].badges.push(b); else if (!SILVER_AWARD_KEYS.includes(b.key) && !isDisciplineKey(b.key)) unmapped.push(b);
  });
  themes.forEach(t => { t.count = t.badges.reduce((n, b) => n + sessionWeight(b.key), 0); t.done = t.count >= RULES.bronzeSessionsPerTheme; });

  // Essentials of Moodle Certificate (EMC 1-5): completing all five awards Bronze directly
  const emcHave = EMC_KEYS.filter(k => keys.has(k));
  const emcDone = emcHave.length === EMC_KEYS.length;
  const emcDate = emcDone ? badges.filter(b => EMC_KEYS.includes(b.key)).map(b => b.date).filter(Boolean).sort((a, b) => b - a)[0] || null : null;
  // Bronze: 3 themes x 2 sessions + discipline (unique badges only; keys is already de-duplicated)
  const bc = bronzeCheck(keys, badges.some(b => isDisciplineKey(b.key)));
  let bronzeDate = null;
  if (bc.bronzeEligible) { // replay in date order to find the day the last requirement was met
    const seen = new Set(); let disc = false;
    for (const b of badges) {
      seen.add(b.key); if (isDisciplineKey(b.key)) disc = true;
      if (bronzeCheck(seen, disc).bronzeEligible) { bronzeDate = b.date; break; }
    }
  }
  const bronze = Object.assign({ need: BRONZE_NEED, pts: bc.totalBronzeProgress, progress: bc.totalBronzeProgress / BRONZE_NEED, earned: bc.bronzeEligible, eligible: bc.bronzeEligible, date: bronzeDate, via: bc.bronzeEligible ? 'criteria' : null }, bc);
  if (emcDone) {   // EMC 1-5 complete = Bronze, even when the theme and discipline route is not finished
    const viaCriteria = bc.bronzeEligible;
    Object.assign(bronze, { earned: true, eligible: true, bronzeEligible: true, via: viaCriteria ? 'criteria+emc' : 'emc', pts: BRONZE_NEED, totalBronzeProgress: BRONZE_NEED, themePts: 6, discPts: 1, progress: 1, missing: [] });
    bronze.date = [bronzeDate, emcDate].filter(Boolean).sort((x, y) => x - y)[0] || null;
  }

  // Silver
  const awardBadges = badges.filter(b => SILVER_AWARD_KEYS.includes(b.key));
  const silverVia = awardBadges.length ? 'award' : null;
  const silverDates = [awardBadges.map(b => b.date).filter(Boolean).sort((a, b) => a - b)[0]].filter(Boolean).sort((a, b) => a - b);
  const silverEarned = !!silverVia;
  const silverProg = silverEarned ? 1 : bronze.progress * 0.5;
  const silver = { earned: silverEarned, via: silverVia, progress: silverProg, emcHave: emcHave.length, emcMissing: EMC_KEYS.filter(k => !keys.has(k)), date: silverDates[0] || null };

  const status = (t, lockedWhen) => t.earned ? 'earned' : (lockedWhen || t.progress <= 0 ? 'locked' : 'progress');
  bronze.status = status(bronze);
  silver.status = status(silver);

  const tier = silverEarned ? 'silver' : bronze.earned ? 'bronze' : 'none';
  const dated = badges.filter(b => b.date);
  return {
    p, badges, themes, unmapped, bronze, silver, tier,
    tierRank: { none: 0, bronze: 1, silver: 2 }[tier],
    progress: silverEarned ? 1 : bronze.progress * 0.5,
    totalCourses: badges.filter(b => !SILVER_AWARD_KEYS.includes(b.key) && !isDisciplineKey(b.key)).reduce((n, b) => n + sessionWeight(b.key), 0),
    lastDate: dated.length ? dated[dated.length - 1].date : null,
    firstDate: dated.length ? dated[0].date : null
  };
}

function runAnalyses() {
  const out = [];
  S.people.forEach(p => {
    let list = Array.from(p.badges.values());
    list = list.filter(b => b.date ? academicYear(b.date) === S.year : S.year === latestYear());   // undated badges sit in the latest year
    if (!list.length) return;
    out.push(evaluate(p, list));
  });
  S.analyses = out;
  S.maxDate = out.reduce((m, a) => (a.lastDate && (!m || a.lastDate > m) ? a.lastDate : m), null);
  out.forEach(a => {
    a.active = !!(a.lastDate && S.maxDate && (S.maxDate - a.lastDate) / 86400000 <= S.activeDays);
  });
}

/* ---- aggregations ---- */
const countTiers = list => list.reduce((c, a) => { c[a.tier]++; return c; }, { none: 0, bronze: 0, silver: 0 });
function groupBy(list, fn) {
  const m = new Map();
  list.forEach(a => { const k = fn(a); if (!m.has(k)) m.set(k, []); m.get(k).push(a); });
  return Array.from(m, ([name, items]) => {
    const t = countTiers(items); const n = items.length;
    return {
      name, items, n, tiers: t, bronzePlus: n - t.none, silverPlus: t.silver,
      rate: n ? (n - t.none) / n : 0, avgPts: n ? items.reduce((s, a) => s + a.bronze.totalBronzeProgress, 0) / n : 0, avg: n ? items.reduce((s, a) => s + a.progress, 0) / n : 0,
      active: items.filter(a => a.active).length
    };
  });
}
function monthRange(list) {
  const ds = []; list.forEach(a => a.badges.forEach(b => { if (b.date) ds.push(b.date); }));
  if (!ds.length) return [];
  let lo = new Date(Math.min.apply(null, ds)), hi = new Date(Math.max.apply(null, ds));
  const out = []; let y = lo.getFullYear(), m = lo.getMonth();
  while (y < hi.getFullYear() || (y === hi.getFullYear() && m <= hi.getMonth())) {
    out.push(y + '-' + String(m + 1).padStart(2, '0')); m++; if (m > 11) { m = 0; y++; }
  }
  return out;
}
function monthlyStats(list) {
  const months = monthRange(list); const idx = {}; months.forEach((k, i) => { idx[k] = i; });
  const issued = months.map(() => 0), faculty = months.map(() => new Set());
  list.forEach(a => a.badges.forEach(b => { if (b.date) { const i = idx[monthKey(b.date)]; issued[i]++; faculty[i].add(a.p.email); } }));
  return { months, issued, faculty: faculty.map(s => s.size) };
}
const tierName = t => ({ none: 'No tier yet', bronze: 'Bronze', silver: 'Silver' }[t]);
const hasRoster = () => S.roster.size > 0;

/* ---- individual guidance ---- */
function suggestions(a) {
  const owned = new Set(a.badges.map(b => b.key));
  const gain = 1 / BRONZE_NEED; const picks = [];
  const need = RULES.bronzeSessionsPerTheme;
  a.bronze.slots.forEach(t => {
    if (t.count >= need) return;
    const cands = Object.keys(S.themeMap).filter(k => S.themeMap[k] === t.id && !owned.has(k) && (COURSE_BY_KEY[k] || (S.catalog.get(k) || {}).count))
      .sort((x, y) => ((S.catalog.get(y) || {}).count || 0) - ((S.catalog.get(x) || {}).count || 0));
    cands.slice(0, need - t.count).forEach(k => picks.push({ badge: { key: k, name: (COURSE_BY_KEY[k] || S.catalog.get(k) || {}).name || k }, theme: { id: t.id, short: t.short }, gain }));
  });
  if (!a.bronze.hasDisciplineBadge) picks.push({ badge: { key: 'discipline', name: BRONZE_DISCIPLINE_NAME }, theme: { id: null, short: 'Discipline requirement' }, gain });
  return { picks, needs: [], remaining: a.bronze.need - a.bronze.pts };
}
function bronzeMissing(a) {
  return a.bronze.missing.map(text => ({ text }));
}
function bronzeStatusHtml(a) {
  if (a.bronze.bronzeEligible) return '<span class="chip earned"' + (a.bronze.via === 'emc' ? ' title="Earned by completing EMC 1-5"' : '') + '>Eligible \u2705</span>';
  const tip = 'Missing: ' + a.bronze.missing.join('; ');
  return `<span class="chip progress" tabindex="0" title="${esc(tip)}" aria-label="Not Yet Eligible. ${esc(tip)}">Not Yet Eligible</span>`;
}
const bronzeProgressText = a => a.bronze.totalBronzeProgress + '/' + BRONZE_NEED;
const bronzeBreakdown = a => `${a.bronze.themePts}/6 + ${a.bronze.discPts}/1`;                       // themes + discipline
const bronzeProgressFull = a => `${bronzeProgressText(a)} (${bronzeBreakdown(a)})`;
function silverMissing(a) {
  const items = [];
  if (a.silver.earned) return items;
  if (!a.bronze.earned) items.push({ text: 'Complete Bronze first (see above)' });
  items.push({ text: 'Application example and reflective statement, submitted to the TLC (awarded as the Silver Tier badge)', pending: true });
  return items;
}
/* ==========================================================================
   5. RENDERING HELPERS
   ========================================================================== */
function themeColor(id) { return `var(--theme-${THEMES.findIndex(t => t.id === id) + 1})`; }
function tierColor(t) { return `var(--tier-${t})`; }

function ring(p, color, label, text) {
  const r = 40, c = 2 * Math.PI * r, v = Math.max(0, Math.min(1, p));
  return `<svg class="ring" viewBox="0 0 100 100" role="img" aria-label="${esc(label)}${text ? ': ' + esc(text) : ''}">
    <circle class="ring-bg" cx="50" cy="50" r="${r}"></circle>
    <circle class="ring-fg" cx="50" cy="50" r="${r}" stroke="${color}" stroke-dasharray="${c.toFixed(2)}" stroke-dashoffset="${(c * (1 - v)).toFixed(2)}" transform="rotate(-90 50 50)"></circle>
    <text class="ring-text" x="50" y="57">${esc(text || '')}</text></svg>`;
}
function bar(p, color, label) {
  return `<div class="bar" role="progressbar" aria-valuemin="0" aria-valuemax="100" aria-valuetext="${esc(label)}" aria-valuenow="${pct(p)}" aria-label="${esc(label)}"><span style="width:${pct(p)}%;background:${color}"></span></div>`;
}
function medal(color, locked) {
  const c = locked ? 'var(--tier-none)' : color;
  return `<svg viewBox="0 0 64 64" aria-hidden="true" focusable="false">
    <path d="M20 4h10l4 18H24z" fill="${c}" opacity=".55"></path><path d="M44 4H34l-4 18h10z" fill="${c}" opacity=".85"></path>
    <circle cx="32" cy="40" r="19" fill="${c}"></circle><circle cx="32" cy="40" r="13" fill="none" stroke="var(--surface)" stroke-width="2.5" opacity=".8"></circle>
    ${locked ? '<rect x="26" y="38" width="12" height="9" rx="2" fill="var(--surface)"></rect><path d="M28.5 38v-3a3.5 3.5 0 0 1 7 0v3" fill="none" stroke="var(--surface)" stroke-width="2.4"></path>'
      : '<path d="M24 40l5.5 5.5L41 34" fill="none" stroke="var(--surface)" stroke-width="3.4" stroke-linecap="round" stroke-linejoin="round"></path>'}</svg>`;
}
const chip = (status, text) => `<span class="chip ${status}">${esc(text || ({ earned: 'Earned', progress: 'In progress', locked: 'Locked' }[status]))}</span>`;
const kpi = (label, value, sub, cls) => `<div class="card kpi ${cls || ''}"><span class="label">${esc(label)}</span><span class="value">${esc(value)}</span>${sub ? `<span class="sub">${esc(sub)}</span>` : ''}</div>`;
function table(cols, rows, opts) {
  opts = opts || {};
  return `<div class="table-wrap"><table class="data">${opts.caption ? `<caption>${esc(opts.caption)}</caption>` : ''}<thead><tr>${cols.map(c => `<th scope="col" class="${c.num ? 'num' : ''}">${esc(c.h)}</th>`).join('')}</tr></thead><tbody>${rows.map(r => `<tr>${r.map((v, i) => `<td class="${cols[i].num ? 'num' : ''}"${cols[i].dir ? ' dir="auto"' : ''}>${v}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`;
}
function setStatus(msg, isError) {
  const el = $('#status'); el.textContent = msg || ''; el.classList.toggle('error', !!isError);
}
function initials(name) {
  const words = latinOnly(name).replace(/^(dr|prof|professor|mr|mrs|ms|eng)\.?\s+/i, '').split(' ').filter(Boolean);
  return ((words[0] || '?')[0] + (words.length > 1 ? words[words.length - 1][0] : '')).toUpperCase();
}
function passFilter(a, college, status) {
  if (college && college !== 'all' && a.p.college !== college) return false;
  if (status === 'bronzeDone') return !!a.bronze.earned;                                     // Bronze requirements met (any tier)
  if (status === 'bronzeProgress') return !a.bronze.earned && a.bronze.totalBronzeProgress > 0;   // started Bronze, not yet met
  if (status && status !== 'all' && a.tier !== status) return false;
  return true;
}

/* ==========================================================================
   6. INDIVIDUAL VIEW
   ========================================================================== */
function renderSearchResults() {
  const q = $('#q').value.trim().toLowerCase();
  const ul = $('#results'); ul.innerHTML = '';
  if (!q || !S.loaded) return;
  const hits = Array.from(S.people.values()).filter(p => p.name.toLowerCase().includes(q) || p.email.includes(q)).slice(0, 8);
  if (!hits.length) { ul.innerHTML = '<li class="placeholder">No faculty match that name or email.</li>'; return; }
  ul.innerHTML = hits.map(p => `<li><button type="button" data-email="${esc(p.email)}"><strong dir="auto">${esc(p.name)}</strong><span class="sub">${esc(p.email)}</span><span class="sub">${esc(p.college)}</span></button></li>`).join('');
}
function selectPerson(email) {
  S.selected = email; $('#results').innerHTML = ''; renderIndividual();
  const h = $('#ind-content h2'); if (h) { h.setAttribute('tabindex', '-1'); h.focus({ preventScroll: false }); }
}

function renderIndividual() {
  const root = $('#ind-content');
  if (!S.selected) {
    root.innerHTML = `<div class="card"><h2>Find a faculty member</h2><p class="muted">Type a name or email above. ${plural(S.people.size, 'faculty member', 'faculty members')} in the loaded report.</p></div>`;
    return;
  }
  const a = S.analyses.find(x => x.p.email === S.selected);
  const person = S.people.get(S.selected);
  if (!a) {
    root.innerHTML = `<div class="card"><h2 dir="auto">${esc(person ? person.name : S.selected)}</h2><p class="muted">No badges recorded in academic year ${esc(S.year)}. Choose another academic year if more are configured.`;
    return;
  }
  const p = a.p; const sug = suggestions(a);
  const earnedTiers = ['bronze', 'silver'].filter(t => a[t].earned).length;

  const tierCard = (t, label, sub) => `
    <div class="card tier-card">${ring(a[t].progress, tierColor(t), label + ' progress', t === 'bronze' ? bronzeProgressText(a) : (a.silver.earned ? '1/1' : '0/1'))}
      <div><h3>${label} ${chip(a[t].status)}</h3>
        ${bar(a[t].progress, tierColor(t), label + ' progress')}
        <p class="small muted">${esc(sub)}</p></div></div>`;
  const bronzeSub = a.bronze.earned
    ? (a.bronze.via === 'emc' ? 'Bronze Tier earned by completing all five Essentials of Moodle Certificate courses (EMC 1-5).' : `Bronze Progress ${bronzeProgressFull(a)}. All requirements met.`)
    : `Bronze Progress ${bronzeProgressFull(a)}: 6 badges from 3 themes (${a.bronze.shown.slice(0, 3).map(t => t.short + ' ' + Math.min(t.count, 2) + '/2').join(', ') || 'none started'}) + 1 Discipline Specific Certificate submission badge (${a.bronze.hasDisciplineBadge ? 'done' : 'pending'}).`;
  const silverSub = a.silver.earned ? 'Silver Tier badge awarded.'
    : (a.bronze.earned ? 'Bronze earned. Silver needs the application example and reflective statement (not in the report).' : `Bronze first (${bronzeProgressText(a)} done), then the application example and reflective statement.`);

  // gallery
  const special = SPECIAL_BADGES.map(sb => {
    const own = a.badges.find(b => b.key === sb.key);
    return { name: sb.name, status: own ? 'earned' : 'locked', date: own && own.date };
  });
  const emcStatus = a.silver.emcHave === 5 ? 'earned' : a.silver.emcHave > 0 ? 'progress' : 'locked';
  special.push({ name: 'Essentials of Moodle Certificate', status: emcStatus, extra: a.silver.emcHave ? `${a.silver.emcHave} of 5 courses` : '' });
  const tileTier = (t, label) => `<div class="badge-tile ${a[t].status === 'locked' ? 'locked' : ''}">${medal(tierColor(t), a[t].status === 'locked')}<span class="name">${label}</span>${chip(a[t].status)}<span class="meta">${a[t].earned ? fmtDate(a[t].date) : (a[t].status === 'progress' ? (t === 'bronze' ? bronzeProgressText(a) + ' requirements' : 'Evidence pending') : 'Not started')}</span></div>`;
  const tileSpecial = s => `<div class="badge-tile ${s.status === 'locked' ? 'locked' : ''}">${medal('var(--accent)', s.status === 'locked')}<span class="name">${esc(s.name)}</span>${chip(s.status)}<span class="meta">${s.extra ? esc(s.extra) : (s.date ? fmtDate(s.date) : '')}</span></div>`;
  const tileTheme = t => {
    const st = t.done ? 'earned' : 'progress';
    return `<div class="badge-tile ${st === 'locked' ? 'locked' : ''}">${medal(themeColor(t.id), st === 'locked')}<span class="name">${esc(t.short)}</span>${chip(st)}<span class="meta">${Math.min(t.count, RULES.bronzeSessionsPerTheme)} of ${RULES.bronzeSessionsPerTheme} sessions</span></div>`;
  };

  // completed
  const completed = a.themes.filter(t => t.badges.length).map(t => `
    <div class="group-title"><span class="dot" style="background:${themeColor(t.id)}"></span>${esc(t.name)} <span class="chip ${t.done ? 'earned' : 'progress'}">${t.count}/${RULES.bronzeSessionsPerTheme}</span></div>
    <ul class="checklist">${t.badges.map(b => `<li><span class="mark done" aria-hidden="true">&#10003;</span><span>${esc(b.name)}<br><span class="small muted">${fmtDate(b.date)}${b.delivery ? ' &middot; ' + esc(b.delivery) : ''}</span></span></li>`).join('')}</ul>`).join('');
  const awards = a.badges.filter(b => SILVER_AWARD_KEYS.includes(b.key) || isDisciplineKey(b.key));
  const other = a.unmapped;
  const completedHtml = (completed || '') +
    (awards.length ? `<div class="group-title">Tier awards and discipline requirement</div><ul class="checklist">${awards.map(b => `<li><span class="mark done" aria-hidden="true">&#10003;</span><span>${esc(b.name)}<br><span class="small muted">${fmtDate(b.date)}</span></span></li>`).join('')}</ul>` : '') +
    (other.length ? `<div class="group-title">Not yet assigned to a theme</div><ul class="checklist">${other.map(b => `<li><span class="mark done" aria-hidden="true">&#10003;</span><span>${esc(b.name)}<br><span class="small muted">${fmtDate(b.date)}</span></span></li>`).join('')}</ul>` : '') || '<p class="muted">No completed activities yet.</p>';

  // missing & gap
  const mk = (label, items) => items.length ? `<div class="group-title">${label}</div><ul class="checklist">${items.map(i => `<li><span class="mark todo" aria-hidden="true">&#9675;</span><span>${esc(i.text)}${i.pending ? ' <span class="chip pending">Not in report</span>' : ''}</span></li>`).join('')}</ul>` : '';
  const bm = bronzeMissing(a);
  const sm = silverMissing(a);
  const missingHtml = mk('Bronze', bm) + mk('Silver', sm);
  const gapCard = (label, t, items, lead) => `<div class="card"><h3>${label} ${chip(a[t].status)}</h3><p class="lead" style="font-size:1.05rem;font-weight:600">${esc(lead)}</p><ul class="small" style="margin:.3rem 0 0 1.1rem;padding:0">${items.map(i => `<li>${esc(i.text)}${i.pending ? ' (not in report)' : ''}</li>`).join('') || '<li>Nothing outstanding.</li>'}</ul></div>`;
  const bLead = a.bronze.earned ? 'Bronze requirements met' : `${plural(sug.remaining, 'requirement', 'requirements')} to go (${bronzeBreakdown(a)})`;
  const sLead = a.silver.earned ? 'Awarded' : (a.bronze.earned ? 'Evidence needed' : 'Bronze + evidence needed');

  // advisor
  const adv = [];
  const names = sug.picks.slice(0, 3).map(x => x.badge.name);
  if (!a.bronze.earned) {
    adv.push(`<p class="lead">You are ${plural(sug.remaining, 'activity', 'activities')} away from achieving Bronze Tier.</p>`);
    if (names.length) {
      adv.push(`<p>${names.length > 1 ? 'Complete ' + names.slice(0, -1).map(esc).join(', ') + ' and ' + esc(names[names.length - 1]) : 'Complete ' + esc(names[0])} to close the gap.</p>`);
      adv.push(`<p class="small muted">Each item adds 1 of the ${BRONZE_NEED} Bronze requirements.</p>`);
      adv.push(`<ul>${sug.picks.slice(0, 5).map(x => `<li>${esc(x.badge.name)} <span class="chip theme"><span class="dot" style="background:var(--primary)"></span>${esc(x.theme.short)}</span> <span class="small muted">+1 requirement</span></li>`).join('')}</ul>`);
    } else {
      adv.push('<p>No outstanding Bronze items were found. Check the TLC catalogue.</p>');
    }
    if (a.silver.emcHave > 0) adv.push(`<p class="small">Another route: complete all five Essentials of Moodle courses (${a.silver.emcHave} of 5 done) to earn Bronze Tier directly.</p>`);
  } else if (!a.silver.earned) {
    adv.push('<p class="lead">Bronze Tier requirements met. Silver is next.</p>');
    adv.push('<p>Submit your application example and reflective statement to the TLC (tlc@ajman.ac.ae).</p>');
  } else {
    adv.push('<p class="lead">Silver Tier achieved. Thank you for your contribution.</p>');
  }

  // timeline
  const events = a.badges.map(b => ({ date: b.date, title: b.name, sub: (S.themeMap[b.key] ? THEMES.find(t => t.id === S.themeMap[b.key]).short : (SILVER_AWARD_KEYS.includes(b.key) ? 'Tier award' : (isDisciplineKey(b.key) ? 'Discipline requirement' : 'Unassigned theme'))) + (b.delivery ? ' · ' + b.delivery : '') }));
  if (a.bronze.earned) events.push({ date: a.bronze.date, title: 'Bronze Tier requirement met', sub: 'Milestone', ms: true });
  if (a.silver.earned) events.push({ date: a.silver.date, title: 'Silver Tier achieved', sub: 'Milestone', ms: true });
  events.sort((x, y) => (x.date ? x.date.getTime() : 0) - (y.date ? y.date.getTime() : 0) || (x.ms ? 1 : 0) - (y.ms ? 1 : 0));
  const timeline = `<ol class="timeline">${events.map(e => `<li class="${e.ms ? 'milestone' : ''}"><time datetime="${e.date ? e.date.toISOString().slice(0, 10) : ''}">${fmtDate(e.date)}</time><span class="t">${esc(e.title)}</span><span class="small muted">${esc(e.sub)}</span></li>`).join('')}</ol>`;

  root.innerHTML = `
    <div class="card profile" style="margin-bottom:16px">
      <div class="avatar" aria-hidden="true">${esc(initials(p.name))}</div>
      <div><h2 dir="auto">${esc(p.name)}</h2>
        <dl><dt>Email</dt><dd>${esc(p.email)}</dd><dt>College</dt><dd>${esc(p.college)}</dd><dt>Report generated</dt><dd>${genDate()}</dd>
        ${p.rank ? `<dt>Rank</dt><dd>${esc(p.rank)}</dd>` : ''}</dl></div>
    </div>
    <div class="actions no-print">
      <button class="btn btn-primary" type="button" data-act="ind-pdf">Export PDF</button>
      <button class="btn" type="button" data-act="ind-email" title="Prepare the email: To, Cc, Subject and the PDF report.">Email report (Outlook)</button>
      <button class="btn" type="button" data-act="print">Print dashboard</button>
      <button class="btn" type="button" data-act="ind-xlsx">Download report</button>
    </div>
    <div class="grid g4">
      ${a.totalCourses ? kpi('Total courses', a.totalCourses, 'Distinct course badges (Case Study = 2)') : ''}
      ${kpi('Discipline Specific Certificate submission', a.bronze.disciplineCount, '1 required for Bronze')}
      ${kpi('Current tier', tierName(a.tier), a.tier === 'none' ? 'Bronze not yet met' : 'Highest tier reached', a.tier === 'none' ? '' : 'tier-' + a.tier)}
    </div>
    <h2 class="section-title">Professional development progress</h2>
    <div class="grid g2">
      ${tierCard('bronze', 'Bronze', bronzeSub)}${tierCard('silver', 'Silver', silverSub)}
    </div>
    <div class="card" style="margin-bottom:16px"><h3>Progress by theme</h3>
      ${a.themes.filter(t => t.count > 0).map(t => `<div class="bar-row"><span><span class="dot" style="background:${themeColor(t.id)}"></span> ${esc(t.short)}</span>${bar(Math.min(1, t.count / RULES.bronzeSessionsPerTheme), themeColor(t.id), t.short + ' sessions')}<span>${t.count}/${RULES.bronzeSessionsPerTheme}</span></div>`).join('')}
      <p class="small muted">${esc(BRONZE_RULE_TEXT)} Themes come from the Course Report categories. Themes with no badges are not listed.</p>${a.themes.some(t => t.count > 0) ? '' : '<p class="muted">No theme sessions completed yet.</p>'}</div>
    <h2 class="section-title">Badge gallery</h2>
    <div class="card" style="margin-bottom:16px"><div class="gallery">${tileTier('bronze', 'Bronze')}${tileTier('silver', 'Silver')}${special.map(tileSpecial).join('')}</div>
      <h3 style="margin:16px 0 8px">Theme badges</h3><div class="gallery">${a.themes.filter(t => t.count > 0).map(tileTheme).join('') || '<p class="muted">No theme badges yet.</p>'}</div></div>
    <div class="grid g2">
      <div class="card"><h2>Completed requirements</h2>${completedHtml}</div>
      <div class="card"><h2>Missing requirements</h2>${missingHtml || '<p class="muted">Nothing outstanding.</p>'}</div>
    </div>
    <h2 class="section-title">Gap analysis</h2>
    <div class="grid g2">${gapCard('Bronze', 'bronze', bm, bLead)}${gapCard('Silver', 'silver', sm, sLead)}</div>
    <div class="card advisor" style="margin-bottom:16px"><h2>AI progress advisor</h2>${adv.join('')}
      <p class="small muted">Rule-based guidance computed from this report; it does not use an external AI service.</p></div>
    <div class="card"><h2>Achievement timeline</h2>${timeline}</div>`;
}

/* ==========================================================================
   7. COLLEGE VIEW
   ========================================================================== */
function collegeFiltered() {
  return S.analyses.filter(a => passFilter(a, S.filters.college, S.filters.status));
}
function fillSelect(sel, opts, value, allLabel) {
  sel.innerHTML = `<option value="all">${esc(allLabel)}</option>` + opts.map(o => `<option value="${esc(o)}">${esc(o)}</option>`).join('');
  sel.value = opts.includes(value) ? value : 'all';
  return sel.value;
}
function refreshFilters() {
  const colleges = Array.from(new Set(S.analyses.map(a => a.p.college))).sort();
  S.filters.college = fillSelect($('#f-college'), colleges, S.filters.college, 'All colleges');
  $('#f-status').value = S.filters.status;
  $$('.year-select').forEach(sel => {
    sel.innerHTML = S.years.map(y => `<option value="${esc(y)}">${esc(y)}</option>`).join('');
    sel.value = S.year;
  });
}

function chartCard(id, title, desc, heightPx) {
  return `<div class="card"><h3>${esc(title)}</h3><div class="chart-box" style="${heightPx ? 'height:' + heightPx + 'px' : ''}"><canvas id="${id}" role="img" aria-label="${esc(desc)}"></canvas></div><div id="${id}-alt"></div></div>`;
}
function leaderboardPeople(list) {
  const top = list.slice().sort((x, y) => y.tierRank - x.tierRank || y.progress - x.progress || y.totalCourses - x.totalCourses).slice(0, 10);
  return table([{ h: '#', num: 1 }, { h: 'Faculty', dir: 1 }, { h: 'College' }, { h: 'Tier' }, { h: 'Courses', num: 1 }, { h: 'Bronze Progress', num: 1 }, { h: 'Bronze Status' }],
    top.map((a, i) => [i + 1, esc(a.p.name), esc(a.p.college), `<span style="color:${tierColor(a.tier)};font-weight:700">${tierName(a.tier)}</span>`, nz(a.totalCourses), bronzeProgressText(a), bronzeStatusHtml(a)]),
    { caption: 'Top faculty (by tier, then progress, then courses)' });
}
function bronzeReportHtml(list) {
  const byName = (x, y) => String(x.p.name).localeCompare(String(y.p.name));
  const eligible = list.filter(a => a.bronze.bronzeEligible).sort(byName);
  const not = list.filter(a => !a.bronze.bronzeEligible).sort((x, y) => y.bronze.totalBronzeProgress - x.bronze.totalBronzeProgress || byName(x, y));
  const noDisc = !Array.from(S.catalog.keys()).some(isDisciplineKey);
  const cols = [{ h: '#', num: 1 }, { h: 'Faculty', dir: 1 }, { h: 'College' }, { h: 'Themes complete', num: 1 }, { h: 'Themes started' }, { h: 'Discipline Specific Certificate submissions', num: 1 }, { h: 'Bronze Progress (6 + 1)', num: 1 }, { h: 'Bronze Status' }];
  const row = (a, i) => [i + 1, esc(a.p.name), esc(a.p.college), nz(Math.min(a.bronze.themesMet, 3)), esc(a.bronze.shown.map(t => t.short + ' ' + t.count).join(', ')), a.bronze.via === 'emc' ? 'Via EMC' : a.bronze.disciplineCount, bronzeProgressFull(a), bronzeStatusHtml(a)];
  const notCols = cols.concat([{ h: 'Missing requirements' }]);
  return `<h2 class="section-title">Bronze Tier report</h2>
    <div class="card" style="margin-bottom:16px">
      <p><strong>${eligible.length} of ${list.length}</strong> faculty are Bronze eligible.</p>
      <p class="small muted">${esc(BRONZE_RULE_TEXT)} A badge earned more than once counts once. Report generated: ${genDate()}. Discipline Specific Certificate submissions recorded: ${list.reduce((n, a) => n + a.bronze.disciplineCount, 0)} (faculty: ${list.filter(a => a.bronze.disciplineCount > 0).length}).</p>
      ${noDisc ? `<p class="placeholder" style="margin:8px 0">No "${esc(BRONZE_DISCIPLINE_NAME)}" badge exists in the loaded report, so only faculty who completed EMC 1-5 can be eligible yet. It will count automatically once it appears.</p>` : ''}
      ${eligible.length ? table(cols, eligible.map(row), { caption: 'Bronze eligible faculty' }) : (S.filters.status === 'bronzeProgress' ? '' : '<p class="muted">No faculty are Bronze eligible with the current filters.</p>')}
      <details class="data-alt"${S.filters.status === 'bronzeProgress' ? ' open' : ''}><summary>Not yet eligible (${not.length})</summary>${table(notCols, not.map((a, i) => row(a, i).concat([esc(a.bronze.missing.join('; ') + (suggestions(a).picks.length ? '. Next: ' + suggestions(a).picks.slice(0, 3).map(x => x.badge.name).join('; ') : ''))])), { caption: 'Faculty not yet eligible, closest first' })}</details>
    </div>`;
}
function leaderboardGroups(groups, label) {
  const top = groups.slice().sort((x, y) => y.avgPts - x.avgPts || y.rate - x.rate).slice(0, 10);
  return table([{ h: '#', num: 1 }, { h: label }, { h: 'Faculty', num: 1 }, { h: 'Bronze or higher', num: 1 }, { h: 'Average Bronze progress', num: 1 }],
    top.map((g, i) => [i + 1, esc(g.name), g.n, Math.round(g.rate * g.n), g.avgPts.toFixed(1) + '/7']),
    { caption: 'Top ' + label.toLowerCase() + 's (by average Bronze progress)' });
}
function themeCompletion(list) {
  return THEMES.filter(t => list.some(a => a.themes.find(x => x.id === t.id).count > 0)).map(t => ({ t, rate: list.length ? list.filter(a => a.themes.find(x => x.id === t.id).done).length / list.length : 0 }));
}
function collegeInsights(list, groups, groupLabel) {
  const strengths = [], gaps = [], recs = [];
  if (!list.length) return { strengths: ['No faculty match the current filters.'], gaps: [], recs: [] };
  const tc = countTiers(list), n = list.length;
  const themeRates = themeCompletion(list).sort((a, b) => b.rate - a.rate);
  strengths.push(`${n - tc.none} of ${n} faculty have met Bronze or higher.`);
  if (themeRates[0].rate > 0) strengths.push(`Strongest theme: ${themeRates[0].t.short}, completed by ${Math.round(themeRates[0].rate * n)} of ${n} faculty.`);
  const gs = groups.filter(g => g.n >= 5).sort((a, b) => b.rate - a.rate);
  if (gs.length) strengths.push(`${groupLabel} with the highest Bronze+ rate: ${gs[0].name} (${Math.round(gs[0].rate * gs[0].n)} of ${gs[0].n} faculty).`);
  gaps.push(`${tc.none} of ${n} faculty have not yet met Bronze.`);
  const low = themeRates[themeRates.length - 1];
  gaps.push(low.rate > 0 ? `Weakest theme: ${low.t.short}, completed by only ${Math.round(low.rate * n)} of ${n} faculty.` : `Weakest theme: ${low.t.short}, not yet completed by any faculty.`);
  const close = list.filter(a => a.tier === 'none' && a.bronze.pts >= BRONZE_NEED - 2).length;
  if (close) gaps.push(`${close} faculty are within 2 requirements of Bronze.`);
  if (close) recs.push(`Send a targeted reminder to the ${close} faculty who are 1 to 2 requirements from Bronze.`);
  recs.push(`Offer an extra ${low.t.short} session: it is the least completed theme.`);
  if (tc.bronze > 0) recs.push(`Invite the ${tc.bronze} Bronze-only faculty to submit Silver evidence (application example and reflection).`);
  const quiet = gs.length ? gs[gs.length - 1] : null;
  if (quiet && quiet !== gs[0]) recs.push(`Prioritise outreach to ${quiet.name}, which has the lowest share of Bronze or higher among larger groups (${Math.round(quiet.rate * quiet.n)} of ${quiet.n} faculty).`);
  return { strengths, gaps, recs };
}
const insightCard = (cls, title, items) => `<div class="card insight ${cls}"><h3>${title}</h3><ul>${items.map(i => `<li>${esc(i)}</li>`).join('') || '<li>None identified.</li>'}</ul></div>`;

function renderCollege() {
  const list = collegeFiltered(); const root = $('#college-content');
  const tc = countTiers(list);
  const byGroup = groupBy(list, a => a.p.college);
  const groupLabel = 'College';
  const ins = collegeInsights(list, byGroup, groupLabel);
  S.collegeView = { list, tc, byGroup, groupLabel };
  root.innerHTML = `
    <p class="small muted">College report generated: ${genDate()}</p>
    <div class="actions no-print">
      <button class="btn btn-primary" type="button" data-act="college-pdf">Export PDF</button>
      <button class="btn" type="button" data-act="college-xlsx">Export Excel</button>
      <button class="btn" type="button" data-act="college-records" title="One JSON file with every faculty record, for the AWS faculty portal (each person sees only their own).">Export faculty records (AWS)</button>
      <button class="btn" type="button" data-act="print">Print</button>
    </div>
    <div class="grid g5">
      ${kpi('Total faculty', list.length, 'In the report, current filters')}
      ${tc.bronze ? kpi('Bronze achievers', tc.bronze, 'Highest tier is Bronze', 'tier-bronze') : ''}
      ${tc.silver ? kpi('Silver achievers', tc.silver, 'Highest tier is Silver', 'tier-silver') : ''}
      ${tc.none ? kpi('In progress', tc.none, 'Bronze not yet met') : ''}
      ${kpi('Discipline Specific Certificate submissions', list.filter(a => a.bronze.disciplineCount > 0).length, 'Faculty who submitted')}
    </div>
    <div class="grid g2">
      ${chartCard('ch-c-tier', 'Tier distribution', 'Doughnut chart of faculty by highest tier')}
      ${chartCard('ch-c-badge', 'Badge achievement', 'Bar chart of the most earned badges', 340)}
      ${chartCard('ch-c-part', 'Faculty participation', 'Column chart of faculty earning badges per month')}
      ${chartCard('ch-c-comp', 'Completion rates', 'Bar chart of the share of faculty who completed each theme and Bronze')}
    </div>
    <h2 class="section-title">Leaderboards</h2>
    <div class="grid g2"><div class="card">${leaderboardPeople(list)}</div><div class="card">${leaderboardGroups(byGroup, groupLabel)}</div></div>
    ${bronzeReportHtml(list)}
    <h2 class="section-title">Insights</h2>
    <div class="grid g3">${insightCard('strength', 'Strengths', ins.strengths)}${insightCard('gap', 'Gaps', ins.gaps)}${insightCard('rec', 'Recommendations', ins.recs)}</div>`;
  drawCharts('ch-c', collegeCharts(list, tc));
}

/* ==========================================================================
   9. CHARTS
   ========================================================================== */
function palette(forceLight) {
  if (forceLight) {
    return { text: '#17232e', muted: '#465868', grid: '#dfe7ee', surface: '#ffffff', primary: '#0a5c8c', accent: '#3aa8dc', none: '#8795a3', bronze: '#9a5320', silver: '#5b6773', gold: '#8a6500', themes: ['#e8731a', '#e0a800', '#14877f', '#8c2f45', '#7a5230'] };
  }
  const cs = getComputedStyle(document.documentElement); const g = n => cs.getPropertyValue(n).trim();
  return { text: g('--text'), muted: g('--muted'), grid: g('--grid'), surface: g('--surface'), primary: g('--primary'), accent: g('--accent'), none: g('--tier-none'), bronze: g('--tier-bronze'), silver: g('--tier-silver'), gold: g('--tier-gold'), themes: [1, 2, 3, 4, 5].map(i => g('--theme-' + i)) };
}
function baseOptions(P, extra) {
  const o = { responsive: true, maintainAspectRatio: false, plugins: { legend: { labels: { color: P.text, boxWidth: 14 } }, tooltip: { } }, color: P.text };
  return Object.assign(o, extra || {});
}
function axes(P, o) {
  o = o || {};
  const tick = { color: P.muted, font: { size: 11 } };
  const mk = (stacked, title, extra) => Object.assign({ stacked: !!stacked, ticks: tick, grid: { color: P.grid }, border: { color: P.grid }, title: title ? { display: true, text: title, color: P.muted } : { display: false } }, extra || {});
  return { x: mk(o.stacked, o.xTitle, o.xExtra), y: mk(o.stacked, o.yTitle, Object.assign({ beginAtZero: true }, o.yExtra)) };
}
const short = (s, n) => (s.length > n ? s.slice(0, n - 1) + '…' : s);

function collegeCharts(list, tc) {
  return P => {
    const ms = monthlyStats(list);
    const badgeCounts = new Map();
    list.forEach(a => a.badges.forEach(b => { if (!SILVER_AWARD_KEYS.includes(b.key)) badgeCounts.set(b.name, (badgeCounts.get(b.name) || 0) + 1); }));
    const top = Array.from(badgeCounts).sort((a, b) => b[1] - a[1]).slice(0, 10);
    const tr = themeCompletion(list);
    const n = list.length || 1;
    return {
      tier: { type: 'doughnut', data: (() => { const t = [['No tier yet', tc.none, P.none], ['Bronze', tc.bronze, P.bronze], ['Silver', tc.silver, P.silver]].filter(x => x[1] > 0); return { labels: t.map(x => x[0]), datasets: [{ data: t.map(x => x[1]), backgroundColor: t.map(x => x[2]), borderColor: P.surface, borderWidth: 2 }] }; })(), options: baseOptions(P, { plugins: { legend: { position: 'bottom', labels: { color: P.text } } } }) },
      badge: { type: 'bar', data: { labels: top.map(t => short(t[0], 36)), datasets: [{ label: 'Faculty who earned it', data: top.map(t => t[1]), backgroundColor: P.accent }] }, options: baseOptions(P, { indexAxis: 'y', plugins: { legend: { display: false } }, scales: axes(P, { xTitle: 'Faculty' }) }) },
      part: { type: 'bar', data: { labels: ms.months.map(monthLabel), datasets: [{ label: 'Faculty earning a badge', data: ms.faculty, backgroundColor: P.primary }] }, options: baseOptions(P, { plugins: { legend: { display: false } }, scales: axes(P, { yTitle: 'Faculty' }) }) },
      comp: { type: 'bar', data: { labels: tr.map(x => short(x.t.short, 22)).concat(['Bronze']), datasets: [{ label: '% of faculty', data: tr.map(x => Math.round(x.rate * 100)).concat([Math.round((n - tc.none) / n * 100)]), backgroundColor: tr.map(x => P.themes[THEMES.indexOf(x.t)]).concat([P.bronze]) }] }, options: baseOptions(P, { plugins: { legend: { display: false } }, scales: axes(P, { yTitle: '% of faculty', yExtra: { max: 100 } }) }) }
    };
  };
}
function finalizeCfg(cfg, exporting) {
  if (exporting) {
    cfg.options = Object.assign({}, cfg.options, { responsive: false, animation: false, devicePixelRatio: 1.5 });
  }
  return cfg;
}
function altTable(cfg) {
  const labels = cfg.data.labels; const ds = cfg.data.datasets;
  const head = ['Category'].concat(cfg.type === 'doughnut' ? ['Faculty'] : ds.map(d => d.label));
  const rows = labels.map((l, i) => [esc(l)].concat(cfg.type === 'doughnut' ? [ds[0].data[i]] : ds.map(d => d[i] !== undefined ? d[i] : d.data[i])));
  return `<details class="data-alt"><summary>View data as a table</summary>${table(head.map((h, i) => ({ h, num: i > 0 })), rows)}</details>`;
}
function drawCharts(prefix, builder) {
  if (typeof Chart === 'undefined') { $$('canvas[id^="' + prefix + '"]').forEach(c => { c.parentElement.innerHTML = '<p class="placeholder">The chart library did not load. Check your connection and reload.</p>'; }); return; }
  const cfgs = builder(palette(false));
  Object.keys(S.charts).forEach(id => { if (id.startsWith(prefix)) { S.charts[id].destroy(); delete S.charts[id]; } });
  Object.keys(cfgs).forEach(key => {
    const id = prefix + '-' + key; const el = document.getElementById(id); if (!el) return;
    S.charts[id] = new Chart(el, finalizeCfg(cfgs[key], false));
    const alt = document.getElementById(id + '-alt'); if (alt) alt.innerHTML = altTable(cfgs[key]);
  });
}
function renderToImages(builder) {
  const cfgs = builder(palette(true)); const out = {};
  Object.keys(cfgs).forEach(key => {
    const c = document.createElement('canvas'); c.width = 900; c.height = key === 'college' || key === 'badge' ? 520 : 400;
    c.style.width = c.width + 'px'; c.style.height = c.height + 'px';
    const white = { id: 'bg', beforeDraw(ch) { const x = ch.ctx; x.save(); x.fillStyle = '#fff'; x.fillRect(0, 0, ch.width, ch.height); x.restore(); } };
    const cfg = finalizeCfg(cfgs[key], true); cfg.plugins = [white];
    const ch = new Chart(c, cfg);
    out[key] = { url: c.toDataURL('image/jpeg', 0.9), w: c.width, h: c.height }; ch.destroy();
  });
  return out;
}

/* ==========================================================================
   10. EXPORTS
   ========================================================================== */
class Pdf {
  constructor(title, subtitle) {
    if (!window.jspdf) throw new Error('The PDF library did not load. Check your connection and reload.');
    this.d = new window.jspdf.jsPDF({ unit: 'pt', format: 'a4' });
    this.W = 595; this.H = 842; this.m = 40; this.y = 0; this.title = title;
    this.header(title, subtitle);
  }
  header(title, subtitle) {
    const d = this.d; d.setFillColor(10, 92, 140); d.rect(0, 0, this.W, 64, 'F');
    d.setTextColor(255); d.setFont('helvetica', 'bold'); d.setFontSize(16); d.text(title, this.m, 30);
    d.setFont('helvetica', 'normal'); d.setFontSize(9.5); d.text(subtitle, this.m, 48);
    d.setTextColor(23, 35, 46); this.y = 88;
  }
  need(h) { if (this.y + h > this.H - 50) { this.d.addPage(); this.y = 50; } }
  h2(t) { this.need(34); this.y += 6; this.d.setFont('helvetica', 'bold'); this.d.setFontSize(12.5); this.d.setTextColor(10, 92, 140); this.d.text(t, this.m, this.y); this.d.setDrawColor(211, 221, 230); this.d.line(this.m, this.y + 4, this.W - this.m, this.y + 4); this.d.setTextColor(23, 35, 46); this.y += 20; }
  p(t, o) {
    o = o || {}; const d = this.d; d.setFont('helvetica', o.bold ? 'bold' : 'normal'); d.setFontSize(o.size || 10);
    if (o.color) d.setTextColor.apply(d, o.color); else d.setTextColor(23, 35, 46);
    const lines = d.splitTextToSize(String(t), this.W - 2 * this.m - (o.indent || 0));
    lines.forEach(l => { this.need(14); d.text(l, this.m + (o.indent || 0), this.y); this.y += (o.size || 10) + 4; });
    d.setTextColor(23, 35, 46);
  }
  bullets(items, o) { items.forEach(t => this.p('• ' + t, Object.assign({ indent: 8 }, o || {}))); }
  kv(rows) { rows.forEach(([k, v]) => { this.need(14); this.d.setFont('helvetica', 'bold'); this.d.setFontSize(10); this.d.text(k, this.m, this.y); this.d.setFont('helvetica', 'normal'); this.d.text(String(v), this.m + 110, this.y); this.y += 14; }); }
  kpis(items) {
    const w = (this.W - 2 * this.m - (items.length - 1) * 8) / items.length; this.need(54);
    items.forEach((it, i) => { const x = this.m + i * (w + 8); this.d.setDrawColor(211, 221, 230); this.d.setFillColor(243, 246, 249); this.d.roundedRect(x, this.y, w, 46, 4, 4, 'FD'); this.d.setFont('helvetica', 'bold'); this.d.setFontSize(17); this.d.setTextColor(10, 92, 140); this.d.text(String(it[1]), x + 8, this.y + 22); this.d.setFont('helvetica', 'normal'); this.d.setFontSize(8); this.d.setTextColor(70, 88, 104); this.d.text(it[0], x + 8, this.y + 37); });
    this.d.setTextColor(23, 35, 46); this.y += 58;
  }
  table(cols, rows, widths) {
    const d = this.d; const tw = this.W - 2 * this.m; const tot = widths.reduce((a, b) => a + b, 0); const ws = widths.map(w => w / tot * tw);
    const row = (cells, head) => {
      d.setFont('helvetica', head ? 'bold' : 'normal'); d.setFontSize(8.5);
      const wrapped = cells.map((c, i) => d.splitTextToSize(String(c), ws[i] - 8)); const h = Math.max(...wrapped.map(w => w.length)) * 10.5 + 6;
      this.need(h + 2);
      if (head) { d.setFillColor(234, 240, 245); d.rect(this.m, this.y - 9, tw, h, 'F'); }
      let x = this.m; wrapped.forEach((w, i) => { d.text(w, x + 4, this.y); x += ws[i]; });
      d.setDrawColor(223, 231, 238); d.line(this.m, this.y - 9 + h, this.W - this.m, this.y - 9 + h); this.y += h;
    };
    row(cols, true); rows.forEach(r => row(r, false)); this.y += 6;
  }
  image(img, maxW) {
    const w = Math.min(maxW || this.W - 2 * this.m, this.W - 2 * this.m); const h = w * img.h / img.w; this.need(h + 8);
    this.d.addImage(img.url, 'JPEG', this.m, this.y, w, h); this.y += h + 10;
  }
  stampPages() {
    const n = this.d.getNumberOfPages(); const stamp = 'Generated ' + new Date().toLocaleString('en-GB');
    for (let i = 1; i <= n; i++) { this.d.setPage(i); this.d.setFont('helvetica', 'normal'); this.d.setFontSize(8); this.d.setTextColor(110); this.d.text(stamp, this.m, this.H - 24); this.d.text('Page ' + i + ' of ' + n, this.W - this.m - 50, this.H - 24); }
  }
  save(name) { this.stampPages(); this.d.save(name); }
  base64() { this.stampPages(); const u8 = new Uint8Array(this.d.output('arraybuffer')); let bin = ''; for (let i = 0; i < u8.length; i += 0x8000) bin += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(bin); }
}
/* ---- Faculty self-service records (uploaded to the private AWS data bucket) ---- */
function facultyRecord(a) {
  const b = a.bronze;
  return {
    email: a.p.email.toLowerCase(), name: a.p.name, nameLatin: latinOnly(a.p.name) || '', college: a.p.college,
    tier: a.tier, tierName: tierName(a.tier), period: yearText(),
    totalBadges: a.totalCourses, disciplineSubmissions: b.disciplineCount, generated: genDate(),
    bronze: { points: b.totalBronzeProgress, need: BRONZE_NEED, themePoints: b.themePts, disciplinePoints: b.discPts, earned: !!b.earned, via: b.via || null, themesMet: b.themesMet, discipline: !!b.hasDisciplineBadge, missing: b.missing.slice() },
    themes: a.themes.filter(t => t.count > 0).map(t => ({ name: t.name, short: t.short, count: t.count, done: t.count >= RULES.bronzeSessionsPerTheme })),
    silver: { earned: !!a.silver.earned },
    next: a.bronze.earned ? [] : suggestions(a).picks.map(x => x.badge.name),
    badges: a.badges.map(x => ({ name: x.name, date: x.date ? new Date(x.date).toISOString().slice(0, 10) : null, theme: (THEMES.find(t => t.id === S.themeMap[x.key]) || {}).short || null }))
  };
}
function exportFacultyRecords() {
  if (!S.loaded) return;
  const records = {}; S.analyses.forEach(a => { records[a.p.email.toLowerCase()] = facultyRecord(a); });
  const out = { generated: new Date().toISOString(), count: Object.keys(records).length, records };
  downloadBlob(new Blob([JSON.stringify(out)], { type: 'application/json' }), 'faculty-records.json');
  setStatus(out.count + ' faculty records exported. Upload faculty-records.json to the private data bucket (see the AWS guide).');
}
const fileStamp = () => new Date().toISOString().slice(0, 10);
const yearText = () => 'Academic year ' + S.year;

/* ---- Coloured PDF: the report is captured exactly as it looks on screen and laid out on A4 pages ---- */
const LIGHT_VARS = { '--bg': '#f3f6f9', '--surface': '#ffffff', '--surface-2': '#eaf0f5', '--text': '#17232e', '--muted': '#465868', '--border': '#d3dde6', '--grid': '#dfe7ee', '--primary': '#0a5c8c', '--primary-contrast': '#ffffff', '--accent': '#3aa8dc', '--accent-soft': '#dff1fa', '--good': '#1b7a43', '--warn': '#8a5a00', '--bad': '#b3261e', '--tier-none': '#8795a3', '--tier-bronze': '#9a5320', '--tier-silver': '#5b6773', '--theme-1': '#e8731a', '--theme-2': '#e0a800', '--theme-3': '#14877f', '--theme-4': '#8c2f45', '--theme-5': '#7a5230' };
async function captureToPdf(rootSel, title, subtitle) {
  if (!window.html2canvas || !window.jspdf) throw new Error('The PDF libraries did not load.');
  const root = $(rootSel); const SCALE = 1.5; const WIDTH = 1100; const breaks = [];
  const canvas = await window.html2canvas(root, {
    scale: SCALE, backgroundColor: '#f3f6f9', windowWidth: WIDTH, useCORS: true, logging: false,
    onclone: (doc, el) => {
      Object.keys(LIGHT_VARS).forEach(k => doc.documentElement.style.setProperty(k, LIGHT_VARS[k]));
      doc.documentElement.style.colorScheme = 'light';
      doc.querySelectorAll('.no-print, .skip, button.btn, .actions, .data-alt').forEach(n => { n.style.display = 'none'; });
      el.style.width = WIDTH + 'px'; el.style.padding = '8px';
      doc.querySelectorAll('.table-wrap').forEach(w => { w.style.overflow = 'visible'; w.style.maxWidth = '100%'; });
      doc.querySelectorAll('table.data').forEach(t => { t.style.width = '100%'; t.style.tableLayout = 'auto'; t.style.fontSize = '11px'; });
      doc.querySelectorAll('table.data th, table.data td').forEach(c => { c.style.whiteSpace = 'normal'; c.style.wordBreak = 'break-word'; c.style.padding = '5px 6px'; });
      const top = el.getBoundingClientRect().top;
      const addBlock = n => { if (/^H[1-6]$/.test(n.tagName)) return; if (n.offsetParent !== null || n === el) breaks.push(n.getBoundingClientRect().bottom - top); };
      Array.from(el.children).forEach(c => {
        if (c.classList.contains('grid') || c.querySelector(':scope > .grid')) {   // grids: break only between rows (bottom of the tallest card in a row)
          const g = c.classList.contains('grid') ? c : c.querySelector(':scope > .grid'); const rows = {};
          Array.from(g.children).forEach(k => { const r = k.getBoundingClientRect(); const key = Math.round(r.top); rows[key] = Math.max(rows[key] || 0, r.bottom - top); });
          Object.keys(rows).forEach(k => breaks.push(rows[k]));
        }
        el.querySelectorAll('table.data tbody tr').forEach(r => breaks.push(r.getBoundingClientRect().bottom - top));
        addBlock(c); Array.from(c.children).forEach(k => { if (!k.classList.contains('grid')) addBlock(k); });
      });
    }
  });
  const { jsPDF } = window.jspdf; const doc = new jsPDF({ unit: 'pt', format: 'a4' });
  const W = 595, H = 842, M = 22, TOP = 40, BOT = 30;
  const pxPerPt = (canvas.width / SCALE) / (W - 2 * M);                  // css px per pt
  const availPx = (H - TOP - BOT) * pxPerPt; const totalPx = canvas.height / SCALE;
  const pages = []; let pos = 0;
  while (pos < totalPx - 1) {
    let end = Math.min(totalPx, pos + availPx);
    if (end < totalPx) { const ok = breaks.filter(b => b > pos + availPx * 0.45 && b <= end + 0.5); if (ok.length) end = Math.max.apply(null, ok); }
    pages.push([pos, end]); pos = end;
  }
  pages.forEach(([a, b], i) => {
    if (i) doc.addPage();
    const h = Math.max(1, Math.round((b - a) * SCALE)); const tmp = document.createElement('canvas'); tmp.width = canvas.width; tmp.height = h;
    const ctx = tmp.getContext('2d'); ctx.fillStyle = '#f3f6f9'; ctx.fillRect(0, 0, tmp.width, h); ctx.drawImage(canvas, 0, Math.round(a * SCALE), canvas.width, h, 0, 0, canvas.width, h);
    doc.addImage(tmp.toDataURL('image/jpeg', 0.92), 'JPEG', M, TOP, W - 2 * M, ((b - a) / pxPerPt));
    doc.setFillColor(10, 92, 140); doc.rect(0, 0, W, 28, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(11); doc.text(title, M, 18);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8.5); doc.text(subtitle, W - M, 18, { align: 'right' });
    doc.setTextColor(90, 105, 120); doc.setFontSize(8); doc.text('Generated ' + genDate() + '  |  Ajman University Teaching & Learning Center', M, H - 14); doc.text('Page ' + (i + 1) + ' of ' + pages.length, W - M, H - 14, { align: 'right' });
  });
  return doc;
}
const docBase64 = doc => { const u8 = new Uint8Array(doc.output('arraybuffer')); let bin = ''; for (let i = 0; i < u8.length; i += 0x8000) bin += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(bin); };
async function exportIndividualPdf(mode) {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const fname = 'PD-report-' + (latinOnly(a.p.name).replace(/\s+/g, '-') || 'faculty') + '-' + fileStamp() + '.pdf';
  try {
    setStatus('Building the PDF...');
    const doc = await captureToPdf('#ind-content', 'Faculty PD Achievement Report', yearText());
    setStatus('PDF ready.');
    if (mode === 'email') return { a, fname, b64: docBase64(doc) };
    doc.save(fname); return;
  } catch (e) { console.error(e); setStatus('Colour PDF failed, using the standard layout. ' + e.message, true); }
  return exportIndividualPdfNative(mode);
}
async function exportCollegePdf() {
  const v = S.collegeView; if (!v) return;
  try {
    setStatus('Building the PDF...');
    const doc = await captureToPdf('#college-content', 'College PD Achievement Report', `${yearText()} | College: ${S.filters.college === 'all' ? 'All' : S.filters.college}`);
    setStatus('PDF ready.'); doc.save('College-PD-report-' + fileStamp() + '.pdf'); return;
  } catch (e) { console.error(e); setStatus('Colour PDF failed, using the standard layout. ' + e.message, true); }
  return exportCollegePdfNative();
}
function exportIndividualPdfNative(mode) {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const pdf = new Pdf('Faculty PD Achievement Report', 'Ajman University | Teaching & Learning Center | ' + yearText() + ' | Generated ' + genDate());
  const sug = suggestions(a);
  pdf.h2('Profile');
  pdf.kv([['Name', latinOnly(a.p.name) || '(name in Arabic only)'], ['Email', a.p.email], ['College', a.p.college], ['Current tier', tierName(a.tier)]]);
  pdf.kpis([].concat(a.totalCourses ? [['Total courses', a.totalCourses]] : []).concat([['Discipline Specific Certificate submission', a.bronze.disciplineCount], ['Tier', tierName(a.tier)]]));
  pdf.h2('Tier progress');
  pdf.table(['Tier', 'Status', 'Note'], [
    ['Bronze', ucfirst(a.bronze.status), `Bronze Progress ${bronzeProgressFull(a)}; ${a.bronze.earned ? 'Eligible' : 'Not Yet Eligible'}`],
    ['Silver', ucfirst(a.silver.status), a.silver.earned ? 'Awarded' : 'Application example and reflective statement pending']], [1, 1, 5]);
  pdf.p(BRONZE_RULE_TEXT);
  pdf.h2('Progress by theme');
  pdf.table(['Theme', 'Sessions', 'Status'], a.themes.filter(t => t.count > 0).map(t => [t.name, Math.min(t.count, RULES.bronzeSessionsPerTheme) + ' of ' + RULES.bronzeSessionsPerTheme, t.done ? 'Complete' : 'In progress']), [5, 1.2, 1.5]);
  pdf.h2('Completed requirements');
  a.themes.filter(t => t.badges.length).forEach(t => { pdf.p(t.name, { bold: true }); pdf.bullets(t.badges.map(b => `${b.name} (${fmtDate(b.date)})`)); });
  const aw = a.badges.filter(b => SILVER_AWARD_KEYS.includes(b.key)); if (aw.length) { pdf.p('Tier awards', { bold: true }); pdf.bullets(aw.map(b => `${b.name} (${fmtDate(b.date)})`)); }
  pdf.h2('Missing requirements and gap analysis');
  const bm = bronzeMissing(a);
  [['Bronze', bm], ['Silver', silverMissing(a)]].forEach(([l, items]) => { pdf.p(l, { bold: true }); pdf.bullets(items.length ? items.map(i => i.text + (i.pending ? ' (not in report)' : '')) : ['Nothing outstanding']); });
  pdf.h2('Progress advisor');
  if (!a.bronze.earned) { pdf.p(`You are ${plural(sug.remaining, 'activity', 'activities')} away from achieving Bronze Tier.`, { bold: true }); if (sug.picks.length) pdf.bullets(sug.picks.slice(0, 5).map(x => `${x.badge.name} (${x.theme.short}, +1 requirement)`)); }
  else if (!a.silver.earned) pdf.p('Bronze Tier requirements met. Submit an application example and reflective statement to the TLC for Silver.');
  else pdf.p('Silver Tier achieved. Thank you for your contribution.');
  pdf.h2('Achievement timeline');
  pdf.table(['Date', 'Achievement', 'Theme'], a.badges.map(b => [fmtDate(b.date), b.name, S.themeMap[b.key] ? THEMES.find(t => t.id === S.themeMap[b.key]).short : (SILVER_AWARD_KEYS.includes(b.key) ? 'Tier award' : '')]), [1.3, 5, 2]);
  const fname = 'PD-report-' + (latinOnly(a.p.name).replace(/\s+/g, '-') || 'faculty') + '-' + fileStamp() + '.pdf';
  if (mode === 'email') return { a, fname, b64: pdf.base64() };
  pdf.save(fname);
}

/* ---- email the individual report (opens Outlook with the PDF attached) ---- */
function emailBody(a) {
  const nm = latinOnly(a.p.name) || 'Colleague'; const b = a.bronze; const L = [];
  const done = a.themes.filter(t => t.count >= RULES.bronzeSessionsPerTheme).map(t => t.short).join(', ');
  const stats = () => ['', '- Report generated: ' + genDate()]
    .concat(a.totalCourses ? ['- Course badges earned: ' + a.totalCourses] : [])
    .concat(['- Bronze progress: ' + bronzeProgressFull(a) + ' (6 badges from 3 themes + 1 Discipline Specific Certificate submission badge)'])
    .concat(done ? ['- Themes completed: ' + done] : [])
    .concat(['- Discipline Specific Certificate submissions: ' + b.disciplineCount]);
  L.push('Dear ' + nm + ',', '');
  if (a.tier === 'silver') {
    L.push('Congratulations on reaching the Silver Tier of the AU Faculty Professional Development Framework. Thank you for your commitment to teaching and learning.');
    L.push.apply(L, stats());
    if (b.earned) L.push('', 'You have also met all Bronze Tier requirements.');
    else L.push('', 'Your Bronze record is incomplete in our data. If you have completed other activities or submitted certificates, please let us know so we can update it.');
  } else if (a.tier === 'bronze') {
    L.push('Congratulations! You have achieved the Bronze Tier of the AU Faculty Professional Development Framework' + (b.via === 'emc' ? ', by completing all five Essentials of Moodle Certificate courses (EMC 1-5)' : '') + '.');
    L.push.apply(L, stats());
    L.push('', 'Your attached report has the details. To continue towards Silver Tier, please submit an application example with a reflective statement to the TLC.');
  } else {
    L.push('Please find attached your AU Faculty Professional Development progress report.');
    L.push.apply(L, stats());
    L.push('', BRONZE_RULE_TEXT);
    const sug = suggestions(a);
    if (sug.picks.length) { L.push('', 'Suggested next activities:'); sug.picks.forEach(x => L.push('- ' + x.badge.name + ' (' + x.theme.short + ')')); }
  }
  L.push('', 'If anything looks incorrect or you have completed activities that are not shown, please reply and we will review your record.', '', 'Kind regards,', 'Teaching and Learning Center', 'Ajman University');
  return L.join('\r\n');
}
const EMAIL_CC = 'tlc@ajman.ac.ae';
const emailSubject = a => a.tier === 'bronze' ? 'Congratulations on achieving Bronze Tier - your AU Faculty PD report' : a.tier === 'silver' ? 'Your AU Faculty PD report - Silver Tier' : 'Your AU Faculty PD progress report';
function b64ToBlob(b64, type) { const bin = atob(b64); const u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i); return new Blob([u8], { type }); }
function downloadBlob(blob, name) { const l = document.createElement('a'); l.href = URL.createObjectURL(blob); l.download = name; document.body.appendChild(l); l.click(); l.remove(); }
/* Opens the mail app with the PDF attached through the system share sheet (Windows/macOS/mobile, HTTPS only).
   Where the browser cannot share files, falls back to a mailto draft and downloads the PDF to attach by hand. */
function wrap64(t) { return t.replace(/(.{76})/g, '$1\r\n'); }
function utf8b64(t) { let bin = ''; new TextEncoder().encode(t).forEach(c => { bin += String.fromCharCode(c); }); return btoa(bin); }
function emailIndividual(mode) {
  if (mode === 'dialog') return showEmailDialog();
  return sendEmail(mode);
}
async function sendEmail(mode) {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const r = await exportIndividualPdf('email'); const blob = b64ToBlob(r.b64, 'application/pdf');
  const subject = emailSubject(a), body = emailBody(a).replace(/\r\n/g, '\n');
  const q = 'subject=' + encodeURIComponent(subject) + '&cc=' + encodeURIComponent(EMAIL_CC) + '&body=' + encodeURIComponent(body);
  if (mode === 'web') {   // Outlook on the web: To, Cc, Subject and message filled in; attach the downloaded PDF
    downloadBlob(blob, r.fname);
    window.open('https://outlook.office.com/mail/deeplink/compose?to=' + encodeURIComponent(a.p.email) + '&' + q, '_blank', 'noopener');
    setStatus('Outlook on the web opened with To, Cc and Subject filled in. Attach the downloaded PDF (' + r.fname + ') and press Send.'); return;
  }
  if (mode === 'eml') {   // complete draft file: To, Cc, Subject, message and PDF attached; opens in Outlook as an unsent draft
    const bd = 'tlc-' + Date.now().toString(36);
    const eml = ['X-Unsent: 1', 'To: ' + a.p.email, 'Cc: ' + EMAIL_CC, 'Subject: ' + subject, 'MIME-Version: 1.0', 'Content-Type: multipart/mixed; boundary="' + bd + '"', '',
      '--' + bd, 'Content-Type: text/plain; charset=utf-8', 'Content-Transfer-Encoding: base64', '', wrap64(utf8b64(body.replace(/\n/g, '\r\n'))), '',
      '--' + bd, 'Content-Type: application/pdf; name="' + r.fname + '"', 'Content-Disposition: attachment; filename="' + r.fname + '"', 'Content-Transfer-Encoding: base64', '', wrap64(r.b64), '', '--' + bd + '--', ''].join('\r\n');
    downloadBlob(new Blob([eml], { type: 'message/rfc822' }), r.fname.replace(/\.pdf$/, '') + '.eml');
    setStatus('Open the downloaded draft (click it in the browser download list): Outlook shows an unsent email to ' + a.p.email + ', Cc ' + EMAIL_CC + ', PDF attached. Press Send. Tip: in the download list choose "Always open files of this type" so the next ones open straight in Outlook.'); return;
  }
  if (mode === 'mailto') {
    downloadBlob(blob, r.fname);
    location.href = 'mailto:' + encodeURIComponent(a.p.email) + '?' + q;
    setStatus('Your mail app opened with To, Cc and Subject filled in. Attach the downloaded PDF (' + r.fname + ') and press Send.'); return;
  }
  try { navigator.clipboard.writeText(a.p.email).catch(() => {}); } catch (e) { /* ignore */ }
  const file = new File([blob], r.fname, { type: 'application/pdf' });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try {
      await navigator.share({ files: [file], title: subject, text: body });
      setStatus('Pick Outlook in the share window (PDF attached). In the new email, replace To with ' + a.p.email + ' (already copied: just paste), add Cc ' + EMAIL_CC + ' and the subject, then press Send.'); return;
    } catch (e) { if (e && e.name === 'AbortError') { setStatus('Email cancelled.'); return; } }
  }
  setStatus('This browser cannot attach files from the share window. Use "Outlook on the web" or "Mail app" in the email window.', true);
}
function showEmailDialog() {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  let d = $('#email-dialog');
  if (!d) {
    d = document.createElement('dialog'); d.id = 'email-dialog'; d.className = 'email-dialog';
    document.body.appendChild(d);
    d.addEventListener('click', e => {
      const c = e.target.closest('[data-copy]'); if (c) { try { navigator.clipboard.writeText(c.dataset.copy); c.textContent = 'Copied'; } catch (x) { /* ignore */ } return; }
      const m = e.target.closest('[data-send]'); if (m) { d.close(); sendEmail(m.dataset.send); return; }
      if (e.target.closest('[data-close]')) d.close();
    });
  }
  const row = (k, v) => `<div class="erow"><span class="ek">${k}</span><span class="ev">${esc(v)}</span><button class="btn" type="button" data-copy="${esc(v)}">Copy</button></div>`;
  d.innerHTML = `<h2>Email the report</h2><p class="small muted">The PDF report is created for ${esc(latinOnly(a.p.name) || a.p.email)}. Nothing is sent until you press Send in Outlook. Open in Outlook fills in everything, including the PDF. Outlook on the web fills in To, Cc and Subject only.</p>
    ${row('To', a.p.email)}${row('Cc', EMAIL_CC)}${row('Subject', emailSubject(a))}
    <div class="actions" style="margin-top:14px">
      <button class="btn" type="button" data-send="web" title="Outlook on the web with To, Cc, Subject and message filled in. The PDF is downloaded: attach it.">Outlook on the web</button>
      <button class="btn btn-primary" type="button" data-send="eml" title="Opens in Outlook with To, Cc, Subject, message and the PDF attached.">Open in Outlook (all filled)</button>
      <button class="btn" type="button" data-send="mailto" title="Default mail app with To, Cc, Subject filled; attach the downloaded PDF.">Mail app</button>
      <button class="btn" type="button" data-send="share" title="PDF attached automatically. Outlook picks the To and Subject, so replace the To with the faculty address (copied for you).">Share window (PDF attached)</button>
      <button class="btn" type="button" data-close>Close</button>
    </div>`;
  d.showModal();
}
function exportIndividualXlsx() {
  const a = S.analyses.find(x => x.p.email === S.selected); if (!a) return;
  const wb = XLSX.utils.book_new();
  const add = (name, aoa, widths) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = widths.map(w => ({ wch: w })); XLSX.utils.book_append_sheet(wb, ws, name); };
  add('Profile', [['Field', 'Value'], ['Name', a.p.name], ['Email', a.p.email], ['College', a.p.college], ['Academic year filter', yearText()], ['Current tier', tierName(a.tier)], ['Report generated', genDate()]].concat(a.totalCourses ? [['Total courses', a.totalCourses]] : []).concat([['Discipline Specific Certificate submissions', a.bronze.disciplineCount], ['Bronze requirement', BRONZE_RULE_TEXT]]), [40, 70]);
  add('Tiers', [['Tier', 'Status', 'Note'], ['Bronze', a.bronze.status, `Bronze Progress ${bronzeProgressFull(a)}; ${a.bronze.earned ? 'Eligible' : 'Not Yet Eligible'}`], ['Silver', a.silver.status, a.silver.earned ? 'Awarded' : 'Evidence pending']], [10, 12, 70]);
  add('Themes', [['Theme', 'Sessions completed', 'Sessions needed', 'Complete']].concat(a.themes.filter(t => t.count > 0).map(t => [t.name, Math.min(t.count, RULES.bronzeSessionsPerTheme), RULES.bronzeSessionsPerTheme, t.done ? 'Yes' : 'No'])), [55, 18, 16, 10]);
  add('Badges', [['Badge', 'Theme', 'Date earned', 'Delivery']].concat(a.badges.map(b => [b.name, S.themeMap[b.key] ? THEMES.find(t => t.id === S.themeMap[b.key]).name : '', b.date ? fmtDate(b.date) : '', b.delivery])), [60, 45, 16, 14]);
  const miss = []; [['Bronze', bronzeMissing(a)], ['Silver', silverMissing(a)]].forEach(([t, items]) => items.forEach(i => miss.push([t, i.text, i.pending ? 'Not in report' : ''])));
  add('Missing', [['Tier', 'Requirement', 'Data note']].concat(miss), [10, 80, 16]);
  XLSX.writeFile(wb, 'PD-report-' + (latinOnly(a.p.name).replace(/\s+/g, '-') || 'faculty') + '-' + fileStamp() + '.xlsx');
}
function facultyRows(list) {
  return [['Name', 'Email', 'College', 'Tier', 'Bronze Progress (6 + 1)', 'Bronze Status', 'Discipline Specific Certificate submissions', 'Courses', 'Active', 'Last badge date'].concat(THEMES.map(t => t.short + ' sessions'))]
    .concat(list.map(a => [a.p.name, a.p.email, a.p.college, tierName(a.tier), bronzeProgressFull(a), a.bronze.eligible ? 'Eligible \u2705' : 'Not Yet Eligible', a.bronze.disciplineCount, a.totalCourses, a.active ? 'Yes' : 'No', a.lastDate ? fmtDate(a.lastDate) : ''].concat(a.themes.map(t => nz(t.count)))));
}
function exportCollegePdfNative() {
  const v = S.collegeView; const pdf = new Pdf('College PD Achievement Report', `Ajman University | ${yearText()} | College: ${S.filters.college === 'all' ? 'All' : S.filters.college} | Generated ${genDate()}`);
  pdf.kpis([['Total faculty', v.list.length]].concat(v.tc.bronze ? [['Bronze', v.tc.bronze]] : []).concat(v.tc.silver ? [['Silver', v.tc.silver]] : []).concat(v.tc.none ? [['In progress', v.tc.none]] : []).concat([['Discipline submissions', v.list.filter(a => a.bronze.disciplineCount > 0).length]]));
  const imgs = renderToImages(collegeCharts(v.list, v.tc));
  pdf.h2('Tier distribution and badge achievement'); pdf.image(imgs.tier, 300); pdf.image(imgs.badge);
  pdf.h2('Participation and completion rates'); pdf.image(imgs.part); pdf.image(imgs.comp);
  pdf.h2('Leaderboard: top faculty');
  pdf.table(['#', 'Faculty', 'College', 'Tier', 'Courses', 'Bronze Progress', 'Bronze Status'], v.list.slice().sort((x, y) => y.tierRank - x.tierRank || y.progress - x.progress || y.totalCourses - x.totalCourses).slice(0, 10).map((a, i) => [i + 1, latinOnly(a.p.name) || a.p.email, a.p.college, tierName(a.tier), nz(a.totalCourses), bronzeProgressText(a), a.bronze.eligible ? 'Eligible' : 'Not Yet Eligible']), [0.5, 3, 3.6, 1.2, 1, 1.3, 1.6]);
  pdf.h2('Bronze Tier report');
  const elig = v.list.filter(a => a.bronze.eligible).sort((x, y) => String(x.p.name).localeCompare(String(y.p.name)));
  pdf.p(`${elig.length} of ${v.list.length} faculty are Bronze eligible. ${BRONZE_RULE_TEXT} Report generated: ${genDate()}.`);
  if (elig.length) pdf.table(['#', 'Faculty', 'College', 'Bronze Progress'], elig.map((a, i) => [i + 1, latinOnly(a.p.name) || a.p.email, a.p.college, bronzeProgressFull(a)]), [0.5, 3.3, 3.8, 2]);
  pdf.h2('Leaderboard: top ' + v.groupLabel.toLowerCase() + 's');
  pdf.table(['#', v.groupLabel, 'Faculty', 'Bronze or higher', 'Avg Bronze progress'], v.byGroup.slice().sort((x, y) => y.avgPts - x.avgPts).slice(0, 10).map((g, i) => [i + 1, g.name, g.n, Math.round(g.rate * g.n), g.avgPts.toFixed(1) + '/7']), [0.5, 4.2, 1.2, 1.8, 2]);
  const ins = collegeInsights(v.list, v.byGroup, v.groupLabel);
  pdf.h2('Insights'); pdf.p('Strengths', { bold: true }); pdf.bullets(ins.strengths); pdf.p('Gaps', { bold: true }); pdf.bullets(ins.gaps); pdf.p('Recommendations', { bold: true }); pdf.bullets(ins.recs);
  pdf.save('College-PD-report-' + fileStamp() + '.pdf');
}
function exportCollegeXlsx() {
  const v = S.collegeView; const wb = XLSX.utils.book_new();
  const ins = collegeInsights(v.list, v.byGroup, v.groupLabel);
  const sum = [['Measure', 'Value'], ['Report generated', genDate()], ['Academic year', yearText()], ['College filter', S.filters.college], ['Total faculty', v.list.length], ['Bronze achievers', v.tc.bronze], ['Silver achievers', v.tc.silver], ['In progress', v.tc.none], ['Faculty with a Discipline Specific Certificate submission', v.list.filter(a => a.bronze.disciplineCount > 0).length], ['Bronze requirement', BRONZE_RULE_TEXT], [], ['Strengths'], ...ins.strengths.map(s => [s]), [], ['Gaps'], ...ins.gaps.map(s => [s]), [], ['Recommendations'], ...ins.recs.map(s => [s])];
  const add = (n, aoa, w) => { const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = w.map(x => ({ wch: x })); XLSX.utils.book_append_sheet(wb, ws, n); };
  add('Summary', sum, [40, 60]);
  add('Faculty', facultyRows(v.list), [34, 30, 40, 12, 22, 18, 12, 9, 8, 14, 12, 12, 12, 12, 12]);
  const byN = (x, y) => (y.bronze.eligible - x.bronze.eligible) || (y.bronze.totalBronzeProgress - x.bronze.totalBronzeProgress) || String(x.p.name).localeCompare(String(y.p.name));
  add('Bronze Tier', [['Name', 'Email', 'College', 'Themes complete', 'Themes started', 'Learning Design', 'Assessment & Feedback', 'Inclusive Teaching', 'Digital Pedagogy', 'Reflective Practice', 'Discipline Specific Certificate submissions', 'Bronze Progress (6 + 1)', 'Bronze Status', 'Missing requirements']].concat(v.list.slice().sort(byN).map(a => [a.p.name, a.p.email, a.p.college, nz(Math.min(a.bronze.themesMet, 3)), a.bronze.shown.map(t => t.short + ' ' + t.count).join(', '), nz(a.bronze.themeCounts.LD), nz(a.bronze.themeCounts.AF), nz(a.bronze.themeCounts.IT), nz(a.bronze.themeCounts.DP), nz(a.bronze.themeCounts.RP), a.bronze.via === 'emc' ? 'Via EMC' : a.bronze.disciplineCount, bronzeProgressFull(a), a.bronze.eligible ? 'Eligible \u2705' : 'Not Yet Eligible', a.bronze.missing.join('; ')])), [34, 30, 40, 16, 30, 14, 18, 16, 16, 16, 16, 15, 18, 100]);
  add(v.groupLabel + 's', [[v.groupLabel, 'Faculty', 'No tier', 'Bronze', 'Silver', 'Average Bronze progress (of 7)']].concat(v.byGroup.map(g => [g.name, g.n, nz(g.tiers.none), nz(g.tiers.bronze), nz(g.tiers.silver), +g.avgPts.toFixed(1)])), [44, 9, 9, 9, 9, 26]);
  const bc = new Map(); v.list.forEach(a => a.badges.forEach(b => bc.set(b.name, (bc.get(b.name) || 0) + 1)));
  add('Badges', [['Badge', 'Faculty']].concat(Array.from(bc).sort((a, b) => b[1] - a[1])), [70, 10]);
  XLSX.writeFile(wb, 'College-PD-report-' + fileStamp() + '.xlsx');
}
/* ==========================================================================
   11. APP WIRING
   ========================================================================== */
function showNotes() {
  const n = S.notes; const el = $('#notes'); const body = $('#notes-body');
  const items = [];
  items.push(`${n.rowsRead} rows read: ${n.definitions} badge definitions without an issue, ${n.excluded} test rows removed, ${n.duplicates} repeat issuances merged.`);
  if (n.undated) items.push(`${n.undated} issuances have no readable date and are left off the timeline.`);
  if (n.unmappedBadges.size) items.push(`${n.unmappedBadges.size} earned badges have no theme or category (they do not count toward Bronze): ${Array.from(n.unmappedBadges.keys()).slice(0, 8).join('; ')}${n.unmappedBadges.size > 8 ? '...' : ''}.`);
  items.push('Case Study Teaching and Writing counts as 2 sessions in Inclusive Teaching & Learner Support, so one completion finishes that theme.');
  if (S.courseFile) items.push(`Course report ${S.courseFile}: ${S.courseCount} courses aligned to categories. Categories ignored: ${(S.courseIgnored || []).join('; ') || 'none'}.`); else items.push('Using the built-in course list (from the supplied Course Report). Load your latest course report to re-align categories.');
  alignmentReview().forEach(t => items.push(t));
  if (n.unmappedColleges.size) items.push(`${Array.from(n.unmappedColleges.values()).reduce((a, b) => a + b, 0)} faculty have a college value that could not be matched (shown as "${UNMAPPED_COLLEGE}"): ${Array.from(n.unmappedColleges.keys()).slice(0, 6).join('; ')}.`);
  if (!Array.from(S.catalog.keys()).some(isDisciplineKey)) items.push(`No "${BRONZE_DISCIPLINE_NAME}" badge was found in this file, so only faculty who completed EMC 1-5 can be Bronze eligible until it appears.`);
  items.push('Rank and Silver evidence are not in the Moodle badge report.');
  body.innerHTML = '<ul>' + items.map(i => `<li>${esc(i)}</li>`).join('') + '</ul>';
  el.hidden = false;
}

function refreshAll() {
  if (!S.loaded) return;
  runAnalyses(); refreshFilters();
  $('#empty').hidden = true;
  showView(S.view, true);
}

function showView(v, noFocus) {
  S.view = v;
  ['individual', 'college'].forEach(id => {
    const on = id === v;
    const tab = $('#tab-' + id); tab.setAttribute('aria-selected', on); tab.tabIndex = on ? 0 : -1;
    $('#panel-' + id).hidden = !on || !S.loaded;
  });
  if (!S.loaded) { $('#empty').hidden = false; return; }
  if (v === 'individual') renderIndividual(); else renderCollege();
  try { history.replaceState(null, '', '#' + v); } catch (e) { /* ignore */ }
}

async function loadFile(file) {
  try {
    setStatus('Reading ' + file.name + '...');
    const raw = await readRowsFromFile(file);
    S.rows = normalizeRows(raw); S.fileName = file.name;
    S.selected = null; S.year = latestYear();
    buildModel(S.rows);
    if (!S.people.size) throw new Error('No badge issuances (rows with an email address) were found in this file.');
    refreshAll(); showNotes();
    setStatus(`Loaded ${file.name}: ${S.people.size} faculty, ${Array.from(S.people.values()).reduce((s, p) => s + p.badges.size, 0)} badge issuances.`);
  } catch (e) {
    console.error(e); setStatus('Could not load the file. ' + e.message, true);
  }
}

/* ---- Course Report (Moodle course categories) ---- */
function categoryCode(cat) {
  const c = String(cat || '').toLowerCase();
  if (/learning design/.test(c)) return 'LD';
  if (/assessment/.test(c)) return 'AF';
  if (/inclusive/.test(c)) return 'IT';
  if (/digital pedagogy/.test(c)) return 'DP';
  if (/reflective/.test(c)) return 'RP';
  if (/ai certificate/.test(c)) return 'AI';
  if (/evidence hub/.test(c)) return 'EH';
  if (/silver/.test(c)) return 'ST';
  if (/self-?\s?paced/.test(c)) return 'SP';
  return null;   // Course catalogue, master courses, information sessions, etc. are ignored
}
function parseCourseReport(raw) {
  if (!raw.length) throw new Error('The course report is empty.');
  const lk = {}; Object.keys(raw[0]).forEach(k => { lk[String(k).trim().toLowerCase()] = k; });
  const col = (...n) => n.map(x => lk[x]).find(Boolean);
  const cCat = col('category name', 'category'), cName = col('course full name', 'course name', 'full name'), cPts = col('cpd points', 'cpd'), cPro = col('provider type'), cDel = col('type of delivery', 'delivery');
  if (!cCat || !cName) throw new Error('The course report needs "Category name" and "Course full name" columns. Found: ' + Object.keys(raw[0]).join(', '));
  const out = new Map(); const ignored = new Set();
  raw.forEach(r => {
    const code = categoryCode(r[cCat]); const name = tidyName(r[cName]);
    if (!name) return;
    if (!code) { ignored.add(String(r[cCat]).trim()); return; }
    const key = canon(name);
    if (key === 'test' || /\btest\b|duplicate/.test(key)) return;
    let e = out.get(key); if (!e) { e = [key, name, code, 0, '', '']; out.set(key, e); }
    const pts = parseFloat(r[cPts]); if (!isNaN(pts) && pts > e[3]) e[3] = pts;
    if (cPro && r[cPro] && !e[4]) e[4] = String(r[cPro]); if (cDel && r[cDel] && !e[5]) e[5] = String(r[cDel]);
  });
  if (!out.size) throw new Error('No courses in the known PD categories were found in this file.');
  return { list: Array.from(out.values()), ignored: Array.from(ignored) };
}
/* Compare the badge report with the course report. */
function alignmentReview() {
  const items = []; if (!S.loaded) return items;
  const miss = [];
  S.catalog.forEach(c => { if (c.count > 0 && !COURSE_BY_KEY[c.key] && !SILVER_AWARD_KEYS.includes(c.key) && !isDisciplineKey(c.key) && !SERIES_THEME_BADGES[c.key]) miss.push(c.name); });
  if (miss.length) items.push(`${miss.length} earned badge(s) are not in the course report, so they have no category: ${miss.slice(0, 6).join('; ')}${miss.length > 6 ? '...' : ''}.`);
  if (!Array.from(S.catalog.values()).some(c => c.count > 0 && isDisciplineKey(c.key)) && !Object.keys(COURSE_BY_KEY).some(isDisciplineKey)) items.push('"Discipline Specific Certificates Submission" is in neither report.');
  return items;
}
async function loadCourseReport(file) {
  try {
    setStatus('Reading course report ' + file.name + '...');
    const parsed = parseCourseReport(await readRowsFromFile(file));
    S.themeMap = setCatalog(parsed.list); S.courseFile = file.name; S.courseCount = parsed.list.length; S.courseIgnored = parsed.ignored;
    if (S.loaded) { applyThemeMap(); refreshAll(); showNotes(); }
    setStatus(`Course report loaded: ${parsed.list.length} courses aligned to categories.` + (S.loaded ? '' : ' Now load the badge report.'));
    const b = $('#course-state'); if (b) b.textContent = 'Course report: ' + file.name;
  } catch (e) { console.error(e); setStatus('Could not load the course report. ' + e.message, true); }
}
/* Drop zone: decide which report a file is. */
async function routeFile(file) {
  try {
    const raw = await readRowsFromFile(file); const keys = raw.length ? Object.keys(raw[0]).map(k => String(k).trim().toLowerCase()) : [];
    if (keys.includes('category name') || keys.includes('course full name')) return loadCourseReport(file);
  } catch (e) { /* fall through to the badge loader, which reports errors */ }
  return loadFile(file);
}

async function loadSidecar(file, kind) {
  try {
    const raw = await readRowsFromFile(file); if (!raw.length) throw new Error('The file is empty.');
    const lk = {}; Object.keys(raw[0]).forEach(k => { lk[k.trim().toLowerCase()] = k; });
    const col = (...names) => names.map(n => lk[n]).find(Boolean);
    if (kind === 'roster') {
      const e = col('email', 'email address'), d = col('department', 'dept'), r = col('rank', 'academic rank'), h = col('hire date', 'hire_date', 'hired');
      if (!e) throw new Error('Roster needs an "email" column.');
      S.roster = new Map();
      raw.forEach(row => { const em = String(row[e] || '').trim().toLowerCase(); if (em) S.roster.set(em, { dept: d ? String(row[d] || '').trim() : '', rank: r ? String(row[r] || '').trim() : '', hire: h ? String(row[h] || '').trim() : '' }); });
      if (S.loaded) { applyRoster(); }
      setStatus(`Roster loaded: ${S.roster.size} people.`);
    } else {
      const b = col('badge', 'name', 'badge name'), t = col('theme');
      if (!b || !t) throw new Error('Theme map needs "badge" and "theme" columns.');
      let n = 0;
      raw.forEach(row => {
        const key = canon(row[b]); let th = String(row[t] || '').trim(); if (!key || !th) return;
        let id = THEMES.find(x => x.id.toLowerCase() === th.toLowerCase() || x.name.toLowerCase() === th.toLowerCase() || x.short.toLowerCase() === th.toLowerCase());
        if (!id && /^[1-5]$/.test(th)) id = THEMES[+th - 1];
        if (id) { S.themeMap[key] = id.id; n++; }
      });
      if (S.loaded) { applyThemeMap(); showNotes(); }
      setStatus(`Theme map loaded: ${n} badges assigned.`);
    }
    if (S.loaded) refreshAll();
  } catch (e) { console.error(e); setStatus('Could not load the file. ' + e.message, true); }
}

function downloadThemeTemplate() {
  const rows = [['badge', 'theme']];
  const cats = S.loaded ? Array.from(S.catalog.values()).filter(c => c.count > 0) : Object.keys(DEFAULT_THEME_MAP).map(k => ({ name: k, key: k }));
  cats.sort((a, b) => a.name.localeCompare(b.name)).forEach(c => rows.push([c.name, S.themeMap[c.key] || '']));
  rows.push([], ['Themes: ' + THEMES.map(t => t.id + ' = ' + t.name).join('; ')]);
  const csv = rows.map(r => r.map(v => '"' + String(v).replace(/"/g, '""') + '"').join(',')).join('\r\n');
  const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv' })); a.download = 'badge-theme-map-template.csv'; document.body.appendChild(a); a.click(); a.remove();
}

/* ---- theme (light / dark) ---- */
function effectiveDark() { const t = document.documentElement.dataset.theme; return t === 'dark' || (t === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches); }
function applyTheme(t) {
  document.documentElement.dataset.theme = t;
  const dark = effectiveDark(); const b = $('#btn-theme');
  b.setAttribute('aria-pressed', dark); $('#theme-icon').textContent = dark ? '☀' : '☾';
}

function runAction(act) {
  try {
    if (act === 'print') window.print();
    else if (act === 'ind-pdf') exportIndividualPdf().catch(e => setStatus('Could not create the PDF. ' + e.message, true));
    else if (act === 'ind-email') emailIndividual('dialog');
    else if (act === 'ind-web') emailIndividual('web');
    else if (act === 'ind-xlsx') exportIndividualXlsx();
    else if (act === 'college-pdf') exportCollegePdf().catch(e => setStatus('Could not create the PDF. ' + e.message, true));
    else if (act === 'college-xlsx') exportCollegeXlsx();
    else if (act === 'college-records') exportFacultyRecords();
  } catch (e) { console.error(e); setStatus('Export failed. ' + e.message, true); }
}

function init() {
  const stored = safeStore('au-pd-theme'); applyTheme(stored === 'light' || stored === 'dark' ? stored : 'auto');
  $('#btn-theme').addEventListener('click', () => { const next = effectiveDark() ? 'light' : 'dark'; safeStore('au-pd-theme', next); applyTheme(next); if (S.loaded) showView(S.view, true); });
  matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => { applyTheme(document.documentElement.dataset.theme); if (S.loaded) showView(S.view, true); });

  // tabs
  const tabs = $$('[role="tab"]');
  tabs.forEach((t, i) => {
    t.addEventListener('click', () => showView(t.id.replace('tab-', '')));
    t.addEventListener('keydown', e => {
      let j = null; if (e.key === 'ArrowRight') j = (i + 1) % tabs.length; else if (e.key === 'ArrowLeft') j = (i + tabs.length - 1) % tabs.length; else if (e.key === 'Home') j = 0; else if (e.key === 'End') j = tabs.length - 1;
      if (j !== null) { e.preventDefault(); tabs[j].focus(); showView(tabs[j].id.replace('tab-', '')); }
    });
  });

  // files
  $('#file-badges').addEventListener('change', e => { if (e.target.files[0]) loadFile(e.target.files[0]); e.target.value = ''; });
  $('#file-course').addEventListener('change', e => { if (e.target.files[0]) loadCourseReport(e.target.files[0]); e.target.value = ''; });
  $('#file-roster').addEventListener('change', e => { if (e.target.files[0]) loadSidecar(e.target.files[0], 'roster'); e.target.value = ''; });
  $('#file-map').addEventListener('change', e => { if (e.target.files[0]) loadSidecar(e.target.files[0], 'map'); e.target.value = ''; });
  $('#btn-map-template').addEventListener('click', downloadThemeTemplate);
  const dz = $('#dropzone');
  ['dragenter', 'dragover'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); dz.classList.add('dragging'); }));
  ['dragleave', 'drop'].forEach(ev => document.addEventListener(ev, e => { e.preventDefault(); dz.classList.remove('dragging'); }));
  document.addEventListener('drop', e => { const fs = e.dataTransfer ? Array.from(e.dataTransfer.files) : []; fs.reduce((p, f) => p.then(() => routeFile(f)), Promise.resolve()); });

  // settings
  $('#btn-settings').addEventListener('click', e => { const s = $('#settings'); const open = s.hidden; s.hidden = !open; e.currentTarget.setAttribute('aria-expanded', open); });
  $('#set-active').addEventListener('change', e => { S.activeDays = Math.max(7, Math.min(365, +e.target.value || 60)); e.target.value = S.activeDays; if (S.loaded) refreshAll(); });

  // filters
  $$('.year-select').forEach(sel => sel.addEventListener('change', e => { S.year = e.target.value; refreshAll(); }));
  $('#f-college').addEventListener('change', e => { S.filters.college = e.target.value; renderCollege(); });
  $('#f-status').addEventListener('change', e => { S.filters.status = e.target.value; renderCollege(); });

  // search
  $('#q').addEventListener('input', renderSearchResults);
  $('#q').addEventListener('keydown', e => { if (e.key === 'Enter') { const b = $('#results button'); if (b) { e.preventDefault(); selectPerson(b.dataset.email); } } });
  $('#results').addEventListener('click', e => { const b = e.target.closest('button[data-email]'); if (b) selectPerson(b.dataset.email); });

  // actions (event delegation)
  document.addEventListener('click', e => { const b = e.target.closest('[data-act]'); if (b) runAction(b.dataset.act); });

  const hash = location.hash.replace('#', '');
  S.view = ['individual', 'college'].includes(hash) ? hash : 'individual';
  showView(S.view, true);
}

if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
