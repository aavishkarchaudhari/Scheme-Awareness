/*
  Scholarship Finder (split JS)
  - Seed dataset (can be overridden by loaded Excel)
  - Client-side eligibility checks
  - Local storage of last profile
  - Export JSON / CSV
  - XLSX loader (SheetJS) to populate SCHOLARSHIPS from workbook
*/

let scholarships = [
  {
    "Scholarship Name": "Government of India Post-Matric Scholarship",
    "Department/Body": "Social Justice & Special Assistance Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "SC",
    "Gender Specific": "Both",
    "PWD Eligible": "Yes",
    "Course (Engineering/Medicine/etc)": "All",
    "Benefits": "Covers tuition, exam fees, maintenance allowance",
    "Information": "Central scheme for SC students post-matric study",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=E9... (Post Matric Scholarship)"
  },
  {
    "Scholarship Name": "Post-Matric Tuition Fee & Exam Fee (Freeship)",
    "Department/Body": "Social Justice & Special Assistance Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "SC",
    "Gender Specific": "Both",
    "PWD Eligible": "Yes",
    "Course (Engineering/Medicine/etc)": "All",
    "Benefits": "Covers tuition and exam fee entirely",
    "Information": "Full freeship for SC students post-matriculation",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=... (Freeship Scheme)"
  },
  {
    "Scholarship Name": "Maintenance Allowance for Professional Courses",
    "Department/Body": "Social Justice & Special Assistance Dept",
    "Educational Level": "UG/PG",
    "Eligible Category": "SC",
    "Gender Specific": "Both",
    "PWD Eligible": "Yes",
    "Course (Engineering/Medicine/etc)": "Professional Courses",
    "Benefits": "Hostel + living allowance for SC professional course students",
    "Information": "Support for SC students in professional courses",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=... (Maintenance Allowance)"
  },
  {
    "Scholarship Name": "Rajarshi Chhatrapati Shahu Maharaj Merit Scholarship",
    "Department/Body": "Social Justice & Special Assistance Dept",
    "Educational Level": "Class 11–12",
    "Eligible Category": "SC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Streams",
    "Benefits": "Merit-based stipend for SC students in higher secondary",
    "Information": "Encourages meritorious SC students in HSC",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=... (Merit Scholarship)"
  },
  {
    "Scholarship Name": "Post-Matric Scholarship for Persons with Disability",
    "Department/Body": "Social Justice & Special Assistance Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "Yes",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Tuition, exam, maintenance + disability allowances",
    "Information": "Support for students with disabilities post-matric",
    "Official Link": "https://socialjustice.gov.in/schemes/spmsd"
  },
  {
    "Scholarship Name": "GOI Post-Matric Scholarship (Tribal)",
    "Department/Body": "Tribal Development Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "ST",
    "Gender Specific": "Both",
    "PWD Eligible": "Yes",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Covers tuition, exam fee, maintenance",
    "Information": "Central Post-Matric scheme for ST students",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=... (Tribal Post-Matric)"
  },
  {
    "Scholarship Name": "Tuition Fee & Exam Fee (Freeship – Tribal)",
    "Department/Body": "Tribal Development Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "ST",
    "Gender Specific": "Both",
    "PWD Eligible": "Yes",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Full fee waiver for tribal students",
    "Information": "Fee waiver for ST students post-matric",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=... (Tribal Freeship)"
  },
  {
    "Scholarship Name": "Vocational Education Fee Reimbursement (Tribal)",
    "Department/Body": "Tribal Development Dept",
    "Educational Level": "Diploma/UG",
    "Eligible Category": "ST",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Vocational",
    "Benefits": "Reimburses vocational course fees for ST",
    "Information": "Tribal scholarship for vocational education",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Vocational Education Maintenance Allowance (Tribal)",
    "Department/Body": "Tribal Development Dept",
    "Educational Level": "Diploma/UG",
    "Eligible Category": "ST",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Vocational",
    "Benefits": "Living/maintenance allowance for ST vocational students",
    "Information": "Support for tribal students in vocational courses",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Post-Matric Scholarship to VJNT Students",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "VJNT",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Tuition, exam, maintenance support for VJNT",
    "Information": "Post-matric scholarship for VJNT students",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Tuition Fee & Exam Fee (Freeship – VJNT)",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "VJNT",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Full freeship for VJNT students",
    "Information": "Fee waiver for VJNT students post-matric",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Maintenance Allowance (VJNT & SBC professional)",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "UG/PG (Professional)",
    "Eligible Category": "VJNT, SBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Professional Courses",
    "Benefits": "Hostel living allowance for VJNT & SBC students",
    "Information": "Professional course support for VJNT/SBC",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Rajarshi Chhatrapati Shahu Maharaj Merit Scholarship (VJNT & SBC)",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–12",
    "Eligible Category": "VJNT, SBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Streams",
    "Benefits": "Merit-based stipend for VJNT/SBC higher secondary",
    "Information": "Merit scholarship for VJNT & SBC students",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Post-Matric Scholarship to OBC Students",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "OBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Tuition, exam & maintenance for OBC students",
    "Information": "Post-matric scheme for OBC category",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Freeship – OBC",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "OBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Full tuition & exam waiver for OBC students",
    "Information": "Fee waiver for OBC students post-matric",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Post-Matric Scholarship to SBC Students",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "SBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Tuition, exam, maintenance for SBC students",
    "Information": "Post-matric support for SBC category",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Freeship – SBC",
    "Department/Body": "VJNT & OBC Welfare Dept",
    "Educational Level": "Class 11–PG",
    "Eligible Category": "SBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Waives tuition & exam fees for SBC students",
    "Information": "Fee waiver for SBC students post-matric",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Rajarshi Chhatrapati Shahu Maharaj Shikshan Shulkh Shishyavrutti Scheme (EBC)",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG/PG",
    "Eligible Category": "EBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Fee concession for economically backward students",
    "Information": "Supports EBC students in higher education",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Assistance to Meritorious Students (Junior Level)",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "Class 11–12",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Streams",
    "Benefits": "Stipend for merit students in junior college",
    "Information": "Merit-based aid for junior college students",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Education Concession to Children of Ex-Servicemen",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG/PG",
    "Eligible Category": "Children of Ex-Servicemen",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Fee concession for wards of ex-servicemen",
    "Information": "Supports higher education of ex-servicemen’s children",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Eklavya Scholarship",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "PG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Merit scholarship for postgraduate students",
    "Information": "Eklavya PG scholarship for academic excellence",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "State Government Open Merit Scholarship",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG/PG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Streams",
    "Benefits": "Merit-based finances for high achievers",
    "Information": "Open merit scheme for high 12th scorers",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Scholarship for Meritorious Students (Mathematics/Physics)",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Science",
    "Benefits": "Scholarship for students excelling in Maths/Physics",
    "Information": "Encourages science talent at UG level",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Vidyaniketan Scholarship",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "School (5th–8th)",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Streams",
    "Benefits": "Scholarship for bright school students",
    "Information": "Encourages talented students in school",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Daxshina Adhichatra Scholarship",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG/PG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Traditional Maharashtra scholarship",
    "Information": "State legacy scholarship program",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Government Research Adhichatra",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "PhD",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Research",
    "Benefits": "Research grant for PhD students",
    "Information": "Support for doctoral research scholars",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Education Concession to Children of Freedom Fighters",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG/PG",
    "Eligible Category": "Children of Freedom Fighters",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Fee concession for children of freedom fighters",
    "Information": "Honoring freedom fighters through education aid",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Jawaharlal Nehru University Scholarship",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "PG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Support for Maharashtra students at JNU",
    "Information": "Aid for students from Maharashtra studying at JNU",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Assistance to Senior College Students",
    "Department/Body": "Directorate of Higher Education",
    "Educational Level": "UG",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Financial support for senior college students",
    "Information": "General aid for UG students",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Rajarshi Chhatrapati Shahu Maharaj Shikshan Shulkh Shishyavrutti Yojna (EBC) – Technical",
    "Department/Body": "Directorate of Technical Education",
    "Educational Level": "UG/PG (Technical)",
    "Eligible Category": "EBC",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Engineering/Technical",
    "Benefits": "Fee waiver for EBC students in technical education",
    "Information": "Technical course fee support for EBC",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Dr. Punjabrao Deshmukh Vastigruh Nirvah Bhatta Yojna",
    "Department/Body": "Directorate of Technical Education",
    "Educational Level": "UG/PG (Professional)",
    "Eligible Category": "All",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Professional Courses",
    "Benefits": "Hostel & living allowance for professional students",
    "Information": "Support for students staying in hostels during professional courses",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "State Minority Scholarship (Part II)",
    "Department/Body": "Minority Development Dept",
    "Educational Level": "UG/PG",
    "Eligible Category": "Minorities",
    "Gender Specific": "Both",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Scholarship for minority community students",
    "Information": "Aid for higher and professional studies of minority students",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=..."
  },
  {
    "Scholarship Name": "Savitribai Phule Scholarship (VJNT & SBC Girls)",
    "Department/Body": "State (Social Justice)",
    "Educational Level": "School (5th–7th)",
    "Eligible Category": "VJNT, SBC",
    "Gender Specific": "Girls Only",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Streams",
    "Benefits": "₹60/month for 10 months",
    "Information": "School-level support for VJNT & SBC girl students",
    "Official Link": "https://sjsa.maharashtra.gov.in/en/scheme-category/education-training"
  },
  {
    "Scholarship Name": "100% Tuition Fee Waiver Scheme for Girls",
    "Department/Body": "State (Social Justice)",
    "Educational Level": "UG/PG Professional",
    "Eligible Category": "All",
    "Gender Specific": "Girls Only",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Engineering, Medical, Pharmacy, Agriculture, Veterinary",
    "Benefits": "Full tuition fee waiver (income < ₹8 lakh)",
    "Information": "Supports professional education for girls in Maharashtra",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=Reimbursement-Girls"
  },
  {
    "Scholarship Name": "Pragati Scholarship (AICTE – Girls)",
    "Department/Body": "AICTE (Central)",
    "Educational Level": "Diploma/UG (Technical)",
    "Eligible Category": "All",
    "Gender Specific": "Girls Only",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "Engineering/Technical",
    "Benefits": "₹50,000/year",
    "Information": "Merit & income-based support for girl students in technical courses",
    "Official Link": "https://dte.maharashtra.gov.in/pragati-scholarship-scheme/"
  },
  {
    "Scholarship Name": "State Minority Girls’ Scholarship (Part II)",
    "Department/Body": "Minority Development Dept",
    "Educational Level": "UG/PG",
    "Eligible Category": "Minority (Girls)",
    "Gender Specific": "Girls Only",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Scholarship for minority girl students",
    "Information": "Support specifically targeting girls from minority communities",
    "Official Link": "https://mahadbt.maharashtra.gov.in/SchemeData/SchemeData?str=Minority-Girls"
  },
  {
    "Scholarship Name": "Indira Gandhi Scholarship for Single Girl Child",
    "Department/Body": "UGC (Central)",
    "Educational Level": "PG",
    "Eligible Category": "All",
    "Gender Specific": "Girls Only",
    "PWD Eligible": "No",
    "Course (Engineering/Medicine/etc)": "All Courses",
    "Benefits": "Scholarship support for PG single girl child",
    "Information": "UGC support for the only girl child in a family",
    "Official Link": "https://www.ugc.ac.in/pdfnews/8195965_IG-List.pdf"
  }
];

/* -------------------------
   2) Helper / UI wiring
   ------------------------- */
let SCHOLARSHIPS = [];
const form = document.getElementById('studentForm');
const checkBtn = document.getElementById('checkBtn');
const resetBtn = document.getElementById('resetBtn');
const loader = document.getElementById('loader');
const eligibleList = document.getElementById('eligibleList');
const notEligibleList = document.getElementById('notEligibleList');
const suggestionsList = document.getElementById('suggestionsList');
const totalCount = document.getElementById('totalCount');
const searchInput = document.getElementById('searchInput');
const filterLevel = document.getElementById('filterLevel');
const filterCourse = document.getElementById('filterCourse');
const sortBy = document.getElementById('sortBy');
const eligibleOnly = document.getElementById('eligibleOnly');
const catalogue = document.getElementById('catalogue');
const downloadSeedBtn = document.getElementById('downloadSeedBtn');
const downloadCSVBtn = document.getElementById('downloadCSVBtn');
const formMsg = document.getElementById('formMsg');
const xlsxFileInput = document.getElementById('xlsxFile');
const loadDefaultXlsxBtn = document.getElementById('loadDefaultXlsxBtn');
const quickTestBtn = document.getElementById('quickTestBtn');
const clearFiltersBtn = document.getElementById('clearFilters');

/* Persist last profile to localStorage */
const LAST_PROFILE_KEY = 'sf_last_profile';
function saveProfile(profile) { localStorage.setItem(LAST_PROFILE_KEY, JSON.stringify(profile)); }
function loadProfile() {
    try {
        const raw = localStorage.getItem(LAST_PROFILE_KEY);
        if (!raw) return null;
        return JSON.parse(raw);
    } catch (e) { return null; }
}

/* Format amount for sorting (try to extract numbers) */
function amountNumeric(amountStr) {
    if (!amountStr) return 0;
    const nums = Array.from(String(amountStr).matchAll(/\d{2,}/g)).map(m => Number(m[0]));
    if (nums.length === 0) return 0;
    return Math.max(...nums);
}

/* Download seed JSON */
if (downloadSeedBtn) downloadSeedBtn.addEventListener('click', () => {
    const blob = new Blob([JSON.stringify(SCHOLARSHIPS, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'scholarships_seed_2025_india.json';
    a.click();
    URL.revokeObjectURL(url);
});

/* Export eligible list as CSV (download) */
if (downloadCSVBtn) downloadCSVBtn.addEventListener('click', () => {
    const rows = Array.from(eligibleList.querySelectorAll('.sch-card')).map(card => {
        return {
            name: card.dataset.name,
            level: card.dataset.level,
            amount: card.dataset.amount,
            deadline: card.dataset.deadline,
            reasons: card.dataset.reasons
        };
    });
    if (rows.length === 0) { alert('No eligible scholarships to export.'); return; }
    const header = 'Name,Level,Amount,Deadline,Reasons\n';
    const csv = header + rows.map(r => `"${r.name}","${r.level}","${r.amount}","${r.deadline}","${String(r.reasons || '').replace(/"/g, '""')}"`).join('\n');
    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = 'eligible_scholarships.csv'; a.click(); URL.revokeObjectURL(url);
});

/* Render catalogue listing (compact) */
function renderCatalogue() {
    if (!catalogue) return;
    catalogue.innerHTML = '';
    SCHOLARSHIPS.forEach(s => {
        const el = document.createElement('div');
        el.className = 'p-3 rounded-md bg-white border border-slate-200 flex justify-between items-start';
        el.innerHTML = `
      <div>
        <div class="font-semibold">${escapeHtml(s.name)}</div>
        <div class="text-xs text-slate-500 mt-0.5">${escapeHtml(Array.isArray(s.level) ? s.level.join(', ') : s.level)} • ${escapeHtml(s.course)} • ${escapeHtml(s.amount)}</div>
        <div class="text-xs text-slate-400 mt-2">${escapeHtml(s.description)}</div>
      </div>
      <div class="text-xs text-right">
        <div class="text-slate-600">${escapeHtml(s.deadline ?? 'N/A')}</div>
        <a href="${s.source}" target="_blank" rel="noopener" class="text-sky-600 text-xs mt-1 inline-block">Source</a>
      </div>
    `;
        catalogue.appendChild(el);
    });
}
renderCatalogue();

/* -------------------------
   3) Eligibility logic
   ------------------------- */
function checkScholarship(student, s) {
    const reasons = [];
    const failed = [];

    const sLevels = (Array.isArray(s.level) ? s.level : [s.level]).map(normalizeLevel);
    const studentLevel = normalizeLevel(student.level);
    if (!(sLevels.includes('Any') || sLevels.includes(studentLevel))) {
        failed.push(`Required level: ${sLevels.join(', ')}`);
    } else {
        reasons.push(`Level: ${studentLevel}`);
    }

    if (s.course && s.course !== 'Any') {
        const studentCourse = String(student.course || '').toLowerCase();
        const schCourse = String(s.course || '').toLowerCase();
        const schTokens = schCourse.split(/[,/|;&]+|\s+•\s+/).map(t => t.trim()).filter(Boolean);
        const matched = schTokens.length
            ? schTokens.some(tok => studentCourse.includes(tok))
            : (studentCourse.includes(schCourse) || schCourse.includes(studentCourse));
        if (!matched) {
            failed.push(`Required course: ${s.course}`);
        } else {
            reasons.push(`Course match: ${s.course}`);
        }
    } else {
        reasons.push('Course: Any');
    }

    if (typeof s.minGpa === 'number' || typeof s.minPercent === 'number') {
        let ok = false;
        if (typeof s.minGpa === 'number' && typeof student.gpa === 'number' && !Number.isNaN(student.gpa)) {
            if (student.gpa >= s.minGpa) ok = true;
        }
        if (typeof s.minPercent === 'number' && typeof student.percent === 'number' && !Number.isNaN(student.percent)) {
            if (student.percent >= s.minPercent) ok = true;
        }
        if (!ok) {
            if (typeof s.minGpa === 'number' && typeof s.minPercent === 'number') {
                failed.push(`Minimum GPA ${s.minGpa} or ${s.minPercent}% required`);
            } else if (typeof s.minGpa === 'number') {
                failed.push(`Minimum GPA ${s.minGpa} required`);
            } else {
                failed.push(`Minimum ${s.minPercent}% required`);
            }
        } else {
            reasons.push('Academic criteria met');
        }
    }

    if (typeof s.incomeLimit === 'number') {
        if (typeof student.income !== 'number' || student.income > s.incomeLimit) {
            failed.push(`Income must be ≤ ₹${Number(s.incomeLimit).toLocaleString('en-IN')}`);
        } else {
            reasons.push(`Income ≤ ₹${Number(s.incomeLimit).toLocaleString('en-IN')}`);
        }
    }

    if (Array.isArray(s.category) && s.category.length) {
        // Handle special cases
        const studentCat = student.category;
        let categoryMatch = false;
        
        if (s.category.includes('General') && studentCat === 'General') {
            categoryMatch = true;
        } else if (s.category.includes(studentCat)) {
            categoryMatch = true;
        } else if (s.category.includes('Minorities') && ['Muslim', 'Christian', 'Sikh', 'Buddhist', 'Jain', 'Parsi'].includes(studentCat)) {
            categoryMatch = true;
        } else if (s.category.length === 5 && s.category.includes('General') && s.category.includes('OBC') && s.category.includes('SC') && s.category.includes('ST') && s.category.includes('EWS')) {
            // This means "All categories" are eligible
            categoryMatch = true;
        }
        
        if (!categoryMatch) {
            failed.push(`Eligible categories: ${s.category.join(', ')}`);
        } else {
            reasons.push(`Category: ${studentCat}`);
        }
    }

    if (s.gender && s.gender !== 'Any') {
        if (student.gender !== s.gender) {
            failed.push(`This scholarship is for ${s.gender} students`);
        } else {
            reasons.push(`Gender criteria matched`);
        }
    }

    if (s.disabled && s.disabled !== 'Any') {
        if (student.disabled !== s.disabled) {
            failed.push(`Eligibility requires differently-abled status`);
        } else {
            reasons.push(`Differently-abled criteria matched`);
        }
    }

    if (s.stateSpecific && Array.isArray(s.states) && s.states.length) {
        if (!s.states.includes(student.state) && student.state !== 'Any') {
            failed.push(`State of domicile must be: ${s.states.join(', ')}`);
        } else {
            reasons.push(`State: ${student.state}`);
        }
    }

    const eligible = failed.length === 0;
    return { eligible, reasons, failed };
}

function evaluateAll(student) {
    const eligible = [];
    const notEligible = [];
    const suggestionBuckets = { gpa: 0, income: 0, course: 0, category: 0, gender: 0, disabled: 0, state: 0 };

    for (const s of SCHOLARSHIPS) {
        const res = checkScholarship(student, s);
        if (res.eligible) {
            eligible.push({ ...s, reasons: res.reasons });
        } else {
            notEligible.push({ ...s, reasons: res.failed });
            const ftext = res.failed.join(' ').toLowerCase();
            if (ftext.includes('gpa') || ftext.includes('percent')) suggestionBuckets.gpa++;
            if (ftext.includes('income')) suggestionBuckets.income++;
            if (ftext.includes('course')) suggestionBuckets.course++;
            if (ftext.includes('category')) suggestionBuckets.category++;
            if (ftext.includes('female') || ftext.includes('gender')) suggestionBuckets.gender++;
            if (ftext.includes('differently-abled') || ftext.includes('disabled')) suggestionBuckets.disabled++;
            if (ftext.includes('state')) suggestionBuckets.state++;
        }
    }

    const suggestions = [];
    if (suggestionBuckets.gpa > 0) {
        suggestions.push('Improve your GPA/percentage where possible — many merit scholarships require high cutoffs (e.g., 75%+). Consider retaking optional papers or focusing on semester improvements.');
    }
    if (suggestionBuckets.income > 0) {
        suggestions.push('If income is above means-tested caps, look for merit-only scholarships, private foundations, corporate scholarships, or scholarships without income limits.');
    }
    if (suggestionBuckets.course > 0) {
        suggestions.push('Some scholarships are course-specific. If eligible in other ways, consider relevant certifications or applying to broader scholarships (Any course).');
    }
    if (suggestionBuckets.category > 0) {
        suggestions.push('Several scholarships are for reserved categories (SC/ST/OBC). If you belong to one, ensure you provide valid documents during application.');
    }
    if (suggestionBuckets.gender > 0) {
        suggestions.push('There are targeted scholarships for women (e.g., AICTE Pragati). Female students should prioritise such schemes.');
    }
    if (suggestionBuckets.disabled > 0) {
        suggestions.push('Special scholarships exist for differently-abled students. Ensure disability certificates are ready to apply.');
    }
    if (suggestionBuckets.state > 0) {
        suggestions.push('Check state-specific scholarships — many state governments run their own schemes (domicile-based).');
    }
    if (suggestions.length === 0) {
        suggestions.push('Great — you match many common criteria. Apply early, keep documents ready, and customise application essays where required.');
    }

    return { eligible, notEligible, suggestions };
}

/* -------------------------
   5) Render helpers
   ------------------------- */
function makeCard(s, kind = 'eligible') {
    const card = document.createElement('article');
    card.className = 'sch-card p-4 rounded-lg bg-white border border-slate-200 shadow-sm';
    card.dataset.name = s.name;
    card.dataset.level = Array.isArray(s.level) ? s.level.join(',') : s.level;
    card.dataset.amount = s.amount || '';
    card.dataset.deadline = s.deadline || '';
    card.dataset.reasons = (s.reasons || []).join('; ');

    const reasonsHtml = (s.reasons || []).map(r => `<li class="text-sm text-slate-600">${escapeHtml(r)}</li>`).join('');

    card.innerHTML = `
    <div class="flex justify-between items-start gap-3">
      <div class="flex-1">
        <div class="font-semibold">${escapeHtml(s.name)}</div>
        <div class="text-xs text-slate-500 mt-1">${escapeHtml(Array.isArray(s.level) ? s.level.join(', ') : s.level)} • ${escapeHtml(s.course)} • ${escapeHtml(s.amount)}</div>
        <div class="text-xs text-slate-400 mt-2">${escapeHtml(s.description)}</div>
      </div>
      <div class="text-right text-xs flex flex-col items-end gap-2">
        <div class="text-slate-600">${escapeHtml(s.deadline || 'N/A')}</div>
        <div>
          <a href="${s.source}" target="_blank" rel="noopener" class="bg-${kind === 'eligible' ? 'green' : 'blue'}-600 hover:bg-${kind === 'eligible' ? 'green' : 'blue'}-700 text-white text-xs px-4 py-2 rounded-lg font-medium transition-all duration-200 inline-flex items-center gap-2 shadow-md hover:shadow-lg transform hover:-translate-y-0.5">
            <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
              <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"></path>
            </svg>
            Apply Now
          </a>
        </div>
      </div>
    </div>
    <div class="mt-3 ${kind === 'eligible' ? 'bg-green-50 border-green-100' : 'bg-red-50 border-red-100'} p-3 rounded-md border">
      <div class="text-sm font-medium">${kind === 'eligible' ? 'Eligible — reasons:' : 'Not eligible — reasons:'}</div>
      <ul class="mt-2 list-disc list-inside">
        ${reasonsHtml}
      </ul>
    </div>
  `;
    return card;
}

function escapeHtml(s) { if (!s) return ''; return String(s).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;'); }

function renderResults({ eligible, notEligible, suggestions }) {
    eligibleList.innerHTML = '';
    notEligibleList.innerHTML = '';
    suggestionsList.innerHTML = '';

    eligible.forEach(s => eligibleList.appendChild(makeCard(s, 'eligible')));
    notEligible.forEach(s => notEligibleList.appendChild(makeCard(s, 'notEligible')));
    suggestions.forEach((t, index) => {
        const suggestionCard = document.createElement('div');
        suggestionCard.className = 'bg-white/80 backdrop-blur-sm border border-slate-200 rounded-lg p-4 shadow-sm hover:shadow-md transition-shadow duration-200';
        
        // Different icons for different suggestion types
        const icons = {
            gpa: `<svg class="w-5 h-5 text-orange-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M13 10V3L4 14h7v7l9-11h-7z"></path></svg>`,
            income: `<svg class="w-5 h-5 text-green-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 8c-1.657 0-3 .895-3 2s1.343 2 3 2 3 .895 3 2-1.343 2-3 2m0-8c1.11 0 2.08.402 2.599 1M12 8V7m0 1v8m0 0v1m0-1c-1.11 0-2.08-.402-2.599-1"></path></svg>`,
            course: `<svg class="w-5 h-5 text-blue-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 6.253v13m0-13C10.832 5.477 9.246 5 7.5 5S4.168 5.477 3 6.253v13C4.168 18.477 5.754 18 7.5 18s3.332.477 4.5 1.253m0-13C13.168 5.477 14.754 5 16.5 5c1.746 0 3.332.477 4.5 1.253v13C19.832 18.477 18.246 18 16.5 18c-1.746 0-3.332.477-4.5 1.253"></path></svg>`,
            category: `<svg class="w-5 h-5 text-purple-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 20h5v-2a3 3 0 00-5.356-1.857M17 20H7m10 0v-2c0-.656-.126-1.283-.356-1.857M7 20H2v-2a3 3 0 015.356-1.857M7 20v-2c0-.656.126-1.283.356-1.857m0 0a5.002 5.002 0 019.288 0M15 7a3 3 0 11-6 0 3 3 0 016 0zm6 3a2 2 0 11-4 0 2 2 0 014 0zM7 10a2 2 0 11-4 0 2 2 0 014 0z"></path></svg>`,
            gender: `<svg class="w-5 h-5 text-pink-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M16 7a4 4 0 11-8 0 4 4 0 018 0zM12 14a7 7 0 00-7 7h14a7 7 0 00-7-7z"></path></svg>`,
            disabled: `<svg class="w-5 h-5 text-indigo-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4.318 6.318a4.5 4.5 0 000 6.364L12 20.364l7.682-7.682a4.5 4.5 0 00-6.364-6.364L12 7.636l-1.318-1.318a4.5 4.5 0 00-6.364 0z"></path></svg>`,
            state: `<svg class="w-5 h-5 text-red-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17.657 16.657L13.414 20.9a1.998 1.998 0 01-2.827 0l-4.244-4.243a8 8 0 1111.314 0z"></path><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15 11a3 3 0 11-6 0 3 3 0 016 0z"></path></svg>`,
            default: `<svg class="w-5 h-5 text-blue-500" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z"></path></svg>`
        };
        
        let icon = icons.default;
        const text = t.toLowerCase();
        if (text.includes('gpa') || text.includes('percentage')) icon = icons.gpa;
        else if (text.includes('income')) icon = icons.income;
        else if (text.includes('course') || text.includes('certification')) icon = icons.course;
        else if (text.includes('category') || text.includes('sc/st/obc')) icon = icons.category;
        else if (text.includes('women') || text.includes('female') || text.includes('girl')) icon = icons.gender;
        else if (text.includes('differently-abled') || text.includes('disability')) icon = icons.disabled;
        else if (text.includes('state') || text.includes('domicile')) icon = icons.state;
        
        suggestionCard.innerHTML = `
            <div class="flex items-start gap-3">
                <div class="flex-shrink-0 mt-0.5">${icon}</div>
                <div class="flex-1">
                    <p class="text-sm font-medium text-slate-800 leading-relaxed">${escapeHtml(t)}</p>
                </div>
                <div class="flex-shrink-0">
                    <span class="inline-flex items-center px-2.5 py-0.5 rounded-full text-xs font-medium bg-blue-100 text-blue-800">
                        Tip ${index + 1}
                    </span>
                </div>
            </div>
        `;
        suggestionsList.appendChild(suggestionCard);
    });
    
    // Add a call-to-action if there are suggestions
    if (suggestions.length > 0) {
        const ctaCard = document.createElement('div');
        ctaCard.className = 'bg-gradient-to-r from-indigo-500 to-purple-600 text-white rounded-lg p-4 mt-4';
        ctaCard.innerHTML = `
            <div class="flex items-center justify-between">
                <div>
                    <h4 class="font-semibold text-lg">Ready to improve your chances?</h4>
                    <p class="text-indigo-100 text-sm mt-1">Follow these suggestions and recheck your eligibility</p>
                </div>
                <button id="recheckNowBtn" class="bg-white/20 hover:bg-white/30 text-white font-medium px-4 py-2 rounded-lg transition-colors duration-200 flex items-center gap-2">
                    <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15"></path>
                    </svg>
                    Recheck Now
                </button>
            </div>
        `;
        suggestionsList.appendChild(ctaCard);
    }

    // Add event listener to the recheck button if it exists
    const recheckNowBtn = document.getElementById('recheckNowBtn');
    if (recheckNowBtn) {
        recheckNowBtn.addEventListener('click', () => {
            // Use the same functionality as the Test Eligibility button
            form.scrollIntoView({ behavior: 'smooth', block: 'start' });
            setTimeout(() => {
                const firstInput = form.querySelector('input[name="name"]');
                if (firstInput) firstInput.focus();
            }, 500);
        });
    }

    // Update counts
    totalCount.textContent = SCHOLARSHIPS.length;
    const eligibleCount = document.getElementById('eligibleCount');
    const notEligibleCount = document.getElementById('notEligibleCount');
    if (eligibleCount) eligibleCount.textContent = eligible.length;
    if (notEligibleCount) notEligibleCount.textContent = notEligible.length;
}

/* -------------------------
   6) Wiring: form submit & filters
   ------------------------- */
function getFormProfile() {
    const fd = new FormData(form);
    return {
        name: fd.get('name') || '',
        email: fd.get('email') || '',
        age: Number(fd.get('age') || 0),
        gpa: fd.get('gpa') ? Number(fd.get('gpa')) : null,
        percent: fd.get('percent') ? Number(fd.get('percent')) : null,
        level: fd.get('level'),
        course: fd.get('course') || '',
        income: Number(fd.get('income') || 0),
        category: fd.get('category') || 'General',
        gender: fd.get('gender') || 'Any',
        disabled: fd.get('disabled') || 'No',
        state: fd.get('state') || 'Any'
    };
}

function setLoading(on = true) {
    loader.classList.toggle('hidden', !on);
    if (on) {
        eligibleList.innerHTML = '';
        notEligibleList.innerHTML = '';
        suggestionsList.innerHTML = '';
        formMsg.textContent = '';
        checkBtn.disabled = true;
    } else {
        checkBtn.disabled = false;
    }
}

function applyFrontendFilters(arr) {
    const q = (searchInput.value || '').toLowerCase().trim();
    const lvl = filterLevel.value;
    const course = filterCourse.value;
    const sort = sortBy.value;

    let filtered = arr.filter(s => {
        if (q) {
            const hay = (s.name + ' ' + s.description + ' ' + s.course + ' ' + (s.level.join ? s.level.join(' ') : s.level)).toLowerCase();
            if (!hay.includes(q)) return false;
        }
        if (lvl !== 'Any') {
            const levels = (Array.isArray(s.level) ? s.level : [s.level]).map(normalizeLevel);
            if (!levels.includes(normalizeLevel(lvl))) return false;
        }
        if (course !== 'Any' && s.course !== 'Any') {
            const schCourse = String(s.course).toLowerCase();
            const c = course.toLowerCase();
            if (!(schCourse.includes(c) || c.includes(schCourse))) return false;
        }
        return true;
    });

    if (sort === 'amountDesc') {
        filtered.sort((a, b) => amountNumeric(b.amount) - amountNumeric(a.amount));
    } else if (sort === 'deadlineSoon') {
        filtered.sort((a, b) => {
            const da = a.deadline ? new Date(a.deadline).getTime() : 1e18;
            const db = b.deadline ? new Date(b.deadline).getTime() : 1e18;
            return da - db;
        });
    }

    return filtered;
}

async function handleCheck(e) {
    if (e) e.preventDefault();
    setLoading(true);
    await new Promise(r => setTimeout(r, 350));

    const profile = getFormProfile();

    if (!profile.name || !profile.level || !profile.course || !profile.income) {
        formMsg.textContent = 'Please fill required fields (name, level, course, income).';
        setLoading(false);
        return;
    }

    saveProfile(profile);

    const { eligible, notEligible, suggestions } = evaluateAll(profile);

    const filteredEligible = applyFrontendFilters(eligible);
    const filteredNotEligible = applyFrontendFilters(notEligible);

    renderResults({ eligible: filteredEligible, notEligible: filteredNotEligible, suggestions });

    document.getElementById('notEligibleList').parentElement.style.display = eligibleOnly.checked ? 'none' : 'block';

    setLoading(false);
}

function prefill() {
    const p = loadProfile();
    if (!p) return;
    form.elements['name'].value = p.name || '';
    form.elements['email'].value = p.email || '';
    form.elements['age'].value = p.age || '';
    if (p.gpa !== null) form.elements['gpa'].value = p.gpa;
    if (p.percent !== null) form.elements['percent'].value = p.percent;
    form.elements['level'].value = p.level || 'UG';
    form.elements['course'].value = p.course || '';
    form.elements['income'].value = p.income || '';
    form.elements['category'].value = p.category || 'General';
    form.elements['gender'].value = p.gender || 'Any';
    form.elements['disabled'].value = p.disabled || 'No';
    form.elements['state'].value = p.state || 'Any';
}

form.addEventListener('submit', handleCheck);
resetBtn.addEventListener('click', () => {
    form.reset();
    localStorage.removeItem(LAST_PROFILE_KEY);
    eligibleList.innerHTML = ''; notEligibleList.innerHTML = ''; suggestionsList.innerHTML = '';
    totalCount.textContent = SCHOLARSHIPS.length;
});
searchInput.addEventListener('input', () => handleCheck());
filterLevel.addEventListener('change', () => handleCheck());
filterCourse.addEventListener('change', () => handleCheck());
sortBy.addEventListener('change', () => handleCheck());
eligibleOnly.addEventListener('change', () => handleCheck());

// Floating button functionality
if (quickTestBtn) {
    quickTestBtn.addEventListener('click', () => {
        // Scroll to form and trigger focus
        form.scrollIntoView({ behavior: 'smooth', block: 'start' });
        setTimeout(() => {
            const firstInput = form.querySelector('input[name="name"]');
            if (firstInput) firstInput.focus();
        }, 500);
    });
}

// Clear all filters functionality
if (clearFiltersBtn) {
    clearFiltersBtn.addEventListener('click', () => {
        // Reset all filter controls
        searchInput.value = '';
        filterLevel.value = 'Any';
        filterCourse.value = 'Any';
        sortBy.value = 'relevance';
        eligibleOnly.checked = false;
        
        // Trigger handleCheck to refresh results
        handleCheck();
    });
}

// Convert hardcoded scholarships to proper format
function initializeScholarships() {
    SCHOLARSHIPS = scholarships.map(s => {
        // Map Excel format to expected format
        const levelMapping = {
            'Class 11–PG': ['School', 'UG', 'PG'],
            'Class 11–12': ['School'],
            'UG/PG': ['UG', 'PG'],
            'UG': ['UG'],
            'PG': ['PG'],
            'PhD': ['PhD'],
            'Diploma/UG': ['UG'],
            'UG/PG (Professional)': ['UG', 'PG'],
            'UG/PG (Technical)': ['UG', 'PG'],
            'School (5th–8th)': ['School'],
            'School (5th–7th)': ['School'],
            'Diploma/UG': ['UG']
        };
        
        const categoryMapping = {
            'SC': ['SC'],
            'ST': ['ST'],
            'OBC': ['OBC'],
            'VJNT': ['VJNT'],
            'VJNT, SBC': ['VJNT', 'SBC'],
            'SBC': ['SBC'],
            'EBC': ['EWS'],
            'All': ['General', 'OBC', 'SC', 'ST', 'EWS'],
            'Minorities': ['Minorities'],
            'Minority (Girls)': ['Minorities'],
            'Children of Ex-Servicemen': ['General'],
            'Children of Freedom Fighters': ['General']
        };
        
        const courseMapping = {
            'All': 'Any',
            'All Courses': 'Any',
            'All Streams': 'Any',
            'Professional Courses': 'Engineering',
            'Engineering/Technical': 'Engineering',
            'Vocational': 'Engineering',
            'Science': 'Science',
            'Research': 'Science'
        };
        
        const level = levelMapping[s['Educational Level']] || ['Any'];
        const category = categoryMapping[s['Eligible Category']] || ['General'];
        const course = courseMapping[s['Course (Engineering/Medicine/etc)']] || s['Course (Engineering/Medicine/etc)'] || 'Any';
        
        // Determine gender
        let gender = 'Any';
        if (s['Gender Specific'] === 'Girls Only') {
            gender = 'Female';
        } else if (s['Gender Specific'] === 'Both') {
            gender = 'Any';
        }
        
        // Determine disability eligibility
        const disabled = s['PWD Eligible'] === 'Yes' ? 'Yes' : 'Any';
        
        return {
            id: s['Scholarship Name'].toLowerCase().replace(/[^a-z0-9]+/g, '-').slice(0, 60),
            name: s['Scholarship Name'],
            level: level,
            course: course,
            minGpa: null, // Not specified in current data
            minPercent: null, // Not specified in current data
            incomeLimit: null, // Not specified in current data
            category: category,
            gender: gender,
            disabled: disabled,
            stateSpecific: false, // Can be updated based on scholarship
            states: undefined,
            amount: s['Benefits'] || '',
            deadline: '', // Not specified in current data
            description: s['Information'] || '',
            source: s['Official Link'] || ''
        };
    });
}

// Initialize scholarships on load
initializeScholarships();

totalCount.textContent = SCHOLARSHIPS.length;
prefill();

window.addEventListener('load', async () => {
    // Attempt to auto-load default Excel (works when served via HTTP)
    try {
        const res = await fetch('./Maharashtra_Scholarships.xlsx');
        if (res && res.ok) {
            const buf = await res.arrayBuffer();
            const wb = XLSX.read(buf, { type: 'array' });
            await parseWorkbookToScholarships(wb);
            if (formMsg) formMsg.textContent = 'Loaded default Excel dataset.';
        } else {
            if (formMsg) formMsg.textContent = 'Tip: Upload the Excel file or click "Load default XLSX".';
        }
    } catch (e) {
        if (formMsg) formMsg.textContent = 'Tip: Upload the Excel file or click "Load default XLSX".';
    }

    const p = loadProfile();
    if (p) handleCheck();
});

/* -------------------------
   7) XLSX loader (SheetJS)
   ------------------------- */
function normalizeHeader(h) {
    if (!h) return '';
    return String(h).toLowerCase().trim()
        .replace(/\s+/g, ' ')
        .replace(/\s*\(.*?\)\s*/g, '')
        .replace(/[^a-z0-9 ]/g, '')
        .trim();
}

function mapRowToScholarship(row) {
    const map = {};
    for (const key of Object.keys(row)) {
        map[normalizeHeader(key)] = row[key];
    }
    function pick(...alts) {
        for (const a of alts) {
            if (map[a] !== undefined && map[a] !== null && map[a] !== '') return map[a];
        }
        return undefined;
    }

    const name = pick('name', 'scholarship name', 'scheme name', 'title');
    const level = pick('level', 'education level', 'study level', 'class');
    const course = pick('course', 'stream', 'discipline', 'branch', 'field');
    const minGpa = pick('mingpa', 'min gpa', 'gpa');
    const minPercent = pick('minpercent', 'min percentage', 'percentage cutoff', 'cutoff');
    const incomeLimit = pick('incomelimit', 'income limit', 'annual family income', 'income cap');
    const category = pick('category', 'caste');
    const gender = pick('gender');
    const disabled = pick('disabled', 'differently abled', 'disability');
    const stateSpecific = pick('statespecific', 'state specific', 'domicile required');
    const states = pick('states', 'eligible states');
    const amount = pick('amount', 'benefit', 'award');
    const deadline = pick('deadline', 'last date', 'closing date');
    const description = pick('description', 'details', 'about');
    const source = pick('source', 'link', 'url', 'website');

    if (!name) return null;

    function parseBool(v) {
        const t = String(v).toLowerCase();
        return t === 'yes' || t === 'true' || t === 'y';
    }

    function parseNum(v) {
        if (v === undefined || v === null || v === '') return null;
        const n = Number(String(v).replace(/[^0-9.]/g, ''));
        return Number.isFinite(n) ? n : null;
    }

    let levelsArr = level ? String(level).split(/[,\/]|\s+/).map(s => s.trim()).filter(Boolean) : ['Any'];
    levelsArr = levelsArr.map(normalizeLevel);
    if (levelsArr.length === 0) levelsArr = ['Any'];
    let catsArr = category ? String(category).split(/[,\/]/).map(s => s.trim()).filter(Boolean) : [];
    if (catsArr.length === 0) catsArr = ['General', 'OBC', 'SC', 'ST', 'EWS'];

    const statesArr = states ? String(states).split(/[,\/]/).map(s => s.trim()).filter(Boolean) : undefined;

    return {
        id: (String(name).toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/(^-|-$)/g, '').slice(0, 60)),
        name: String(name),
        level: levelsArr,
        course: course ? String(course) : 'Any',
        minGpa: parseNum(minGpa),
        minPercent: parseNum(minPercent),
        incomeLimit: parseNum(incomeLimit),
        category: catsArr,
        gender: gender ? String(gender) : 'Any',
        disabled: disabled ? (/yes|true/i.test(String(disabled)) ? 'Yes' : 'Any') : 'Any',
        stateSpecific: stateSpecific ? parseBool(stateSpecific) : (statesArr && statesArr.length ? true : false),
        states: statesArr,
        amount: amount ? String(amount) : '',
        deadline: deadline ? String(deadline) : '',
        description: description ? String(description) : '',
        source: source ? String(source) : ''
    };
}

function normalizeLevel(v) {
    const t = String(v || '').toLowerCase().trim();
    if (!t || t === 'any' || t === 'all') return 'Any';
    if (['ug','undergrad','undergraduate','bachelor','bachelors','btech','be'].includes(t)) return 'UG';
    if (['pg','postgrad','postgraduate','masters','mtech','mba','msc','ma'].includes(t)) return 'PG';
    if (['phd','doctorate','doctoral'].includes(t)) return 'PhD';
    if (['school','class','class10','class12','10','12'].includes(t)) return 'School';
    // fallback: uppercase common tokens
    return t.toUpperCase();
}
async function parseWorkbookToScholarships(wb) {
    const firstSheetName = wb.SheetNames[0];
    const ws = wb.Sheets[firstSheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
    const parsed = rows.map(mapRowToScholarship).filter(Boolean);
    if (parsed.length > 0) {
        SCHOLARSHIPS = parsed;
        totalCount.textContent = SCHOLARSHIPS.length;
        renderCatalogue();
        handleCheck();
    } else {
        alert('No valid scholarship rows found in the Excel file.');
    }
}

async function loadDefaultWorkbook() {
    try {
        const res = await fetch('./Maharashtra_Scholarships.xlsx');
        if (!res.ok) throw new Error('Fetch failed');
        const buf = await res.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        await parseWorkbookToScholarships(wb);
        if (formMsg) formMsg.textContent = 'Loaded default Excel dataset.';
    } catch (e) {
        if (formMsg) formMsg.textContent = 'Unable to auto-load default XLSX. Use Upload XLSX instead.';
    }
}

if (loadDefaultXlsxBtn) loadDefaultXlsxBtn.addEventListener('click', loadDefaultWorkbook);

if (xlsxFileInput) xlsxFileInput.addEventListener('change', async (e) => {
    const file = e.target.files && e.target.files[0];
    if (!file) return;
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    await parseWorkbookToScholarships(wb);
});
