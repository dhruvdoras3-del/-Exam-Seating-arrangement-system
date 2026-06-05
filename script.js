// Extract hooks from global React object loaded via CDN
const { useState, useRef, useCallback, useEffect } = React;

const API_BASE = localStorage.getItem('EXAMSEAT_API_BASE') || 
  (window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1' ? '' : 'http://localhost:3000');

// Inline color constants used for inline styles in JS components
const COLORS = {
  primary: "var(--primary)",
  accent: "var(--accent)",
  success: "var(--success)",
  danger: "var(--danger)",
  info: "var(--info)",
  bg: "var(--bg)",
  card: "var(--card)",
  border: "var(--border)",
  muted: "var(--muted)",
  dark: "var(--dark)",
};

// ─── Utility Helpers ────────────────────────────────────────────────────────

function parseCSV(text) {
  const lines = [];
  let currentLine = [];
  let currentVal = '';
  let inQuotes = false;
  
  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    const nextChar = text[i+1];
    
    if (char === '"') {
      if (inQuotes && nextChar === '"') {
        currentVal += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      currentLine.push(currentVal.trim());
      currentVal = '';
    } else if ((char === '\n' || char === '\r') && !inQuotes) {
      if (char === '\r' && nextChar === '\n') {
        i++;
      }
      currentLine.push(currentVal.trim());
      if (currentLine.length > 0 && currentLine.some(val => val !== '')) {
        lines.push(currentLine);
      }
      currentLine = [];
      currentVal = '';
    } else {
      currentVal += char;
    }
  }
  
  if (currentVal || currentLine.length > 0) {
    currentLine.push(currentVal.trim());
    if (currentLine.some(val => val !== '')) {
      lines.push(currentLine);
    }
  }

  if (lines.length === 0) return [];
  
  const headers = lines[0].map(h => h.toLowerCase().replace(/\s+/g, "_").replace(/"/g, ""));
  
  return lines.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      obj[h] = row[i] || "";
    });
    return obj;
  });
}

function normalizeStudent(row) {
  const keys = Object.keys(row);
  const find = (...candidates) => {
    for (const c of candidates) {
      const k = keys.find(k => {
        const normalizedKey = k.toLowerCase().replace(/[^a-z0-9]/g, "");
        const normalizedCand = c.toLowerCase().replace(/[^a-z0-9]/g, "");
        return normalizedKey.includes(normalizedCand) || normalizedCand.includes(normalizedKey);
      });
      if (k) return row[k] || "";
    }
    return "";
  };
  return {
    bt_id: find("bt_id", "btid", "roll", "enroll", "id", "reg", "urn", "usn", "code", "student_id", "number", "no"),
    name: find("name", "full_name", "fullname", "student_name", "sname", "candidate"),
    email: find("email", "mail", "email_id"),
    branch: find("branch", "dept", "department", "stream", "field", "major"),
    semester: find("sem", "semester", "year", "term"),
    subject: find("subject", "course", "paper", "class"),
    phone: find("phone", "mobile", "contact", "tel"),
  };
}

function normalizeInvigilator(row) {
  const keys = Object.keys(row);
  const find = (...candidates) => {
    for (const c of candidates) {
      const k = keys.find(k => {
        const normalizedKey = k.toLowerCase().replace(/[^a-z0-9]/g, "");
        const normalizedCand = c.toLowerCase().replace(/[^a-z0-9]/g, "");
        return normalizedKey.includes(normalizedCand) || normalizedCand.includes(normalizedKey);
      });
      if (k) return row[k] || "";
    }
    return "";
  };
  return {
    id: find("id", "emp", "fac", "code", "staff", "invigilator_id", "number", "no"),
    name: find("name", "faculty", "invigilator", "teacher", "full_name", "fullname", "staff_name"),
    department: find("dept", "department", "branch", "stream"),
    email: find("email", "mail", "email_id"),
    phone: find("phone", "mobile", "contact", "tel"),
    designation: find("designation", "rank", "post", "position", "role"),
  };
}

async function parseFile(file) {
  return new Promise((resolve, reject) => {
    const name = file.name.toLowerCase();
    const reader = new FileReader();

    if (name.endsWith(".csv")) {
      reader.onload = e => {
        try {
          const rows = parseCSV(e.target.result);
          resolve(rows);
        } catch (err) { reject(err); }
      };
      reader.readAsText(file);
    } else if (name.endsWith(".json")) {
      reader.onload = e => {
        try {
          let data = JSON.parse(e.target.result);
          if (!Array.isArray(data)) data = [data];
          resolve(data);
        } catch (err) { reject(err); }
      };
      reader.readAsText(file);
    } else if (name.endsWith(".txt")) {
      reader.onload = e => {
        try {
          const text = e.target.result;
          const rows = parseCSV(text.replace(/\t/g, ","));
          resolve(rows);
        } catch (err) { reject(err); }
      };
      reader.readAsText(file);
    } else if (name.endsWith(".xlsx") || name.endsWith(".xls")) {
      reader.onload = e => {
        try {
          const XLSX = window.XLSX;
          if (!XLSX) { reject(new Error("Excel library loading...")); return; }
          const wb = XLSX.read(e.target.result, { type: "array" });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
          const normalized = rows.map(r => {
            const obj = {};
            Object.keys(r).forEach(k => { obj[k.toLowerCase().replace(/\s+/g, "_")] = String(r[k]); });
            return obj;
          });
          resolve(normalized);
        } catch (err) { reject(err); }
      };
      reader.readAsArrayBuffer(file);
    } else if (name.endsWith(".pdf")) {
      reject(new Error("PDF parsing: Please convert your PDF to CSV/Excel format first, or use the demo data below."));
    } else if (name.endsWith(".docx") || name.endsWith(".doc")) {
      reject(new Error("Word documents: Please save as CSV/Excel format, or use the demo data below."));
    } else {
      reader.onload = e => {
        try {
          const rows = parseCSV(e.target.result.replace(/\t/g, ","));
          resolve(rows);
        } catch (err) { reject(err); }
      };
      reader.readAsText(file);
    }
  });
}

function generateSeatingArrangement(students, halls, exam) {
  let idx = 0;
  const allocation = [];
  for (const hall of halls) {
    const hallStudents = [];
    for (let row = 1; row <= hall.rows && idx < students.length; row++) {
      for (let col = 1; col <= hall.cols && idx < students.length; col++) {
        const seat = `${String.fromCharCode(64 + row)}${col}`;
        hallStudents.push({
          ...students[idx],
          hall: hall.name,
          hallId: hall.id,
          building: hall.building,
          seat,
          row,
          col,
          examDate: exam?.date || "",
          subject: exam?.subject || students[idx].subject || "",
          time: exam?.time || "10:00 AM",
        });
        idx++;
      }
    }
    allocation.push({ hall, students: hallStudents });
    if (idx >= students.length) break;
  }
  return allocation;
}

const DEMO_STUDENTS = [
  { bt_id: "BT21CS001", name: "Aditi Sharma", email: "aditi@college.edu", branch: "CSE", semester: "5", subject: "Data Structures", phone: "9876543210" },
  { bt_id: "BT21CS002", name: "Rohit Verma", email: "rohit@college.edu", branch: "CSE", semester: "5", subject: "Data Structures", phone: "9876543211" },
  { bt_id: "BT21CS003", name: "Priya Patel", email: "priya@college.edu", branch: "CSE", semester: "5", subject: "Data Structures", phone: "9876543212" },
  { bt_id: "BT21ME001", name: "Arjun Nair", email: "arjun@college.edu", branch: "ME", semester: "5", subject: "Thermodynamics", phone: "9876543213" },
  { bt_id: "BT21ME002", name: "Sneha Gupta", email: "sneha@college.edu", branch: "ME", semester: "5", subject: "Thermodynamics", phone: "9876543214" },
  { bt_id: "BT21EC001", name: "Kiran Reddy", email: "kiran@college.edu", branch: "ECE", semester: "5", subject: "Signals & Systems", phone: "9876543215" },
  { bt_id: "BT21EC002", name: "Deepak Singh", email: "deepak@college.edu", branch: "ECE", semester: "5", subject: "Signals & Systems", phone: "9876543216" },
  { bt_id: "BT21CS004", name: "Ananya Iyer", email: "ananya@college.edu", branch: "CSE", semester: "5", subject: "Data Structures", phone: "9876543217" },
  { bt_id: "BT21CS005", name: "Vikram Mehta", email: "vikram@college.edu", branch: "CSE", semester: "5", subject: "Data Structures", phone: "9876543218" },
  { bt_id: "BT21ME003", name: "Lakshmi Nair", email: "lakshmi@college.edu", branch: "ME", semester: "5", subject: "Thermodynamics", phone: "9876543219" },
  { bt_id: "BT21EC003", name: "Suresh Kumar", email: "suresh@college.edu", branch: "ECE", semester: "5", subject: "Signals & Systems", phone: "9876543220" },
  { bt_id: "BT21CS006", name: "Meera Joshi", email: "meera@college.edu", branch: "CSE", semester: "5", subject: "Data Structures", phone: "9876543221" },
];

const DEMO_INVIGILATORS = [
  { id: "FAC001", name: "Dr. Raghavendra Rao", department: "CSE", email: "rao@college.edu", phone: "9811111111", designation: "Professor" },
  { id: "FAC002", name: "Prof. Sunita Mishra", department: "ME", email: "mishra@college.edu", phone: "9811111112", designation: "Associate Professor" },
  { id: "FAC003", name: "Dr. Anil Kumar", department: "ECE", email: "anil@college.edu", phone: "9811111113", designation: "Assistant Professor" },
  { id: "FAC004", name: "Prof. Kavita Sharma", department: "MATH", email: "kavita@college.edu", phone: "9811111114", designation: "Professor" },
];

const DEMO_HALLS = [
  { id: "H1", name: "Hall A", building: "Block 1", rows: 4, cols: 4, capacity: 16, floor: "Ground Floor" },
  { id: "H2", name: "Hall B", building: "Block 1", rows: 3, cols: 4, capacity: 12, floor: "First Floor" },
  { id: "H3", name: "Hall C", building: "Block 2", rows: 3, cols: 3, capacity: 9, floor: "Ground Floor" },
];

const DEMO_EXAMS = [
  { id: "E1", subject: "Data Structures", date: "2024-12-10", time: "10:00 AM", duration: "3 Hours", branch: "CSE", semester: "5" },
  { id: "E2", subject: "Thermodynamics", date: "2024-12-12", time: "10:00 AM", duration: "3 Hours", branch: "ME", semester: "5" },
  { id: "E3", subject: "Signals & Systems", date: "2024-12-14", time: "02:00 PM", duration: "3 Hours", branch: "ECE", semester: "5" },
];

// ─── Toast Component ─────────────────────────────────────────────────────────

function Toast({ msg, type, onClose }) {
  useEffect(() => { const t = setTimeout(onClose, 3200); return () => clearTimeout(t); }, []);
  return <div className={`toast ${type}`}>{msg}</div>;
}

// ─── File Upload Component ───────────────────────────────────────────────────

function FileUploader({ onUpload, label, hint, type = "student" }) {
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const inputRef = useRef();

  const handleFile = async (file) => {
    setLoading(true); setError("");
    try {
      const rows = await parseFile(file);
      if (!rows.length) throw new Error("No data found in file. Please check the format.");
      const normalized = type === "student"
        ? rows.map(normalizeStudent).filter(s => s.bt_id)
        : rows.map(normalizeInvigilator).filter(i => i.name);
      if (!normalized.length) throw new Error("Could not read student/invigilator data. Ensure columns like name, bt_id/id, branch are present.");
      onUpload(normalized, file.name);
    } catch (e) {
      setError(e.message);
    }
    setLoading(false);
  };

  const handleDrop = (e) => {
    e.preventDefault(); setDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  };

  return (
    <div>
      <div
        className={`drop-zone${dragging ? " dragging" : ""}`}
        onDragOver={e => { e.preventDefault(); setDragging(true); }}
        onDragLeave={() => setDragging(false)}
        onDrop={handleDrop}
        onClick={() => inputRef.current.click()}
      >
        <div className="dz-icon">📁</div>
        <div style={{ fontWeight: 600, fontSize: 15, marginBottom: 6, color: COLORS.dark }}>{label}</div>
        <div className="dz-text">Drag & drop your file here, or click to browse</div>
        <div className="dz-hint">Supports: CSV, Excel (.xlsx/.xls), JSON, TXT — {hint}</div>
        <input
          ref={inputRef} type="file" style={{ display: "none" }}
          accept=".csv,.xlsx,.xls,.json,.txt,.tsv"
          onChange={e => e.target.files[0] && handleFile(e.target.files[0])}
        />
      </div>
      {loading && (
        <div style={{ textAlign: "center", marginTop: 12, color: COLORS.primary, fontWeight: 500 }}>
          ⏳ Parsing file...
        </div>
      )}
      {error && (
        <div style={{ background: "#fee2e2", border: "1px solid #fca5a5", borderRadius: 8, padding: "12px 16px", marginTop: 12, fontSize: 13, color: COLORS.danger }}>
          ⚠️ {error}
          <div style={{ marginTop: 8, fontSize: 12, color: "#6b1a1a" }}>
            <strong>Tip:</strong> Use CSV format with headers: {type === "student" ? "bt_id, name, email, branch, semester, subject" : "id, name, department, email, designation"}
          </div>
        </div>
      )}
    </div>
  );
}

// ─── Hall Ticket ──────────────────────────────────────────────────────────────

function HallTicket({ student, exams, onClose }) {
  const myExams = exams.filter(e => !e.branch || e.branch === student.branch || e.subject === student.subject);
  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 20 }}>
      <div style={{ maxWidth: 720, width: "100%", maxHeight: "90vh", overflowY: "auto" }}>
        <div className="hall-ticket fade-in">
          <div className="ht-header">
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
              <div>
                <div style={{ fontSize: 20, fontFamily: "'Playfair Display', serif", fontWeight: 700, marginBottom: 4 }}>🎓 Examination Hall Ticket</div>
                <div style={{ fontSize: 13, opacity: 0.85 }}>Government Engineering College — Autumn Semester 2024</div>
              </div>
              <div style={{ textAlign: "right" }}>
                <div style={{ fontSize: 11, opacity: 0.7, marginBottom: 4 }}>HALL TICKET NO.</div>
                <div style={{ fontSize: 18, fontWeight: 700, fontFamily: "'Playfair Display', serif" }}>{student.bt_id}</div>
              </div>
            </div>
          </div>
          <div className="ht-body">
            <div style={{ display: "grid", gridTemplateColumns: "1fr auto", gap: 24, marginBottom: 20 }}>
              <div>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 0 }}>
                  {[
                    ["Student Name", student.name],
                    ["BT ID / Roll No.", student.bt_id],
                    ["Branch / Department", student.branch || "—"],
                    ["Semester", student.semester || "—"],
                    ["Exam Hall", student.hall || "Hall A"],
                    ["Seat Number", student.seat || "A1"],
                    ["Building", student.building || "Block 1"],
                    ["Email", student.email || "—"],
                  ].map(([label, value]) => (
                    <div key={label} className="ht-field" style={{ gridColumn: label === "Email" ? "1 / -1" : "auto" }}>
                      <span className="ht-label">{label}</span>
                      <span className="ht-value">{value}</span>
                    </div>
                  ))}
                </div>
              </div>
              <div style={{ display: "flex", flexDirection: "column", alignItems: "center", gap: 8 }}>
                <div style={{ width: 80, height: 100, border: "2px dashed " + COLORS.border, borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center", fontSize: 11, color: COLORS.muted, textAlign: "center", padding: 8 }}>
                  Photo
                </div>
                <div style={{ width: 80, height: 80, background: COLORS.primary, borderRadius: 6, display: "flex", alignItems: "center", justifyContent: "center" }}>
                  <div style={{ textAlign: "center" }}>
                    <div style={{ color: "#fff", fontSize: 9, fontWeight: 700, letterSpacing: 1 }}>QR CODE</div>
                    <div style={{ color: COLORS.accent, fontSize: 22 }}>▦</div>
                    <div style={{ color: "#fff", fontSize: 8 }}>{student.bt_id}</div>
                  </div>
                </div>
              </div>
            </div>

            <div style={{ background: "#f8f5ef", borderRadius: 8, padding: 16, marginBottom: 16 }}>
              <div style={{ fontWeight: 700, fontSize: 13, marginBottom: 12, color: COLORS.primary, textTransform: "uppercase", letterSpacing: 0.5 }}>📅 Examination Schedule</div>
              {myExams.length ? myExams.map(exam => (
                <div key={exam.id} style={{ display: "flex", justifyContent: "space-between", padding: "8px 0", borderBottom: "1px solid " + COLORS.border, fontSize: 13 }}>
                  <div>
                    <span style={{ fontWeight: 600 }}>{exam.subject}</span>
                    <span className="badge badge-blue" style={{ marginLeft: 8 }}>{exam.branch || student.branch}</span>
                  </div>
                  <div style={{ textAlign: "right", color: COLORS.muted }}>
                    <div>{exam.date}</div>
                    <div style={{ fontSize: 12 }}>{exam.time} · {exam.duration}</div>
                  </div>
                </div>
              )) : (
                <div style={{ fontSize: 13, color: COLORS.muted }}>No exams scheduled yet.</div>
              )}
            </div>

            <div style={{ background: "#fff8e1", border: "1px solid #f9c74f", borderRadius: 8, padding: 12, fontSize: 12, color: "#5d4200" }}>
              ⚠️ <strong>Important Instructions:</strong> Carry this hall ticket to every examination. Reach the hall 15 minutes before exam time. No electronic devices allowed. This ticket is non-transferable.
            </div>

            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: 20, paddingTop: 16, borderTop: "1px solid " + COLORS.border }}>
              <div style={{ fontSize: 11, color: COLORS.muted }}>Generated: {new Date().toLocaleDateString()}</div>
              <div style={{ display: "flex", gap: 10 }}>
                <button className="btn btn-primary btn-sm no-print" onClick={() => window.print()}>🖨️ Print</button>
                <button className="btn btn-ghost btn-sm no-print" onClick={onClose}>✕ Close</button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Seating Chart Modal ─────────────────────────────────────────────────────

function SeatingChartModal({ allocation, onClose, absentees }) {
  const [selectedHall, setSelectedHall] = useState(0);
  const hall = allocation[selectedHall];
  if (!hall) return null;

  return (
    <div style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", zIndex: 1000, padding: 20 }}>
      <div style={{ background: "#fff", borderRadius: 16, maxWidth: 860, width: "100%", maxHeight: "90vh", overflowY: "auto" }} className="fade-in">
        <div style={{ padding: "20px 24px", borderBottom: "1px solid " + COLORS.border, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
          <div>
            <h2 style={{ fontSize: 18, color: COLORS.primary }}>Seating Chart</h2>
            <div style={{ fontSize: 13, color: COLORS.muted, marginTop: 2 }}>Full hall-wise seat allocation</div>
          </div>
          <button className="btn btn-ghost btn-sm" onClick={onClose}>✕ Close</button>
        </div>
        <div style={{ padding: 24 }}>
          <div style={{ display: "flex", gap: 8, marginBottom: 20, flexWrap: "wrap" }}>
            {allocation.map((a, i) => (
              <button key={i} className={`btn btn-sm ${selectedHall === i ? "btn-primary" : "btn-ghost"}`} onClick={() => setSelectedHall(i)}>
                {a.hall.name} ({a.students.length}/{a.hall.capacity})
              </button>
            ))}
          </div>

          <div style={{ background: "#f8f5ef", borderRadius: 10, padding: 16, marginBottom: 20 }}>
            <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 12, marginBottom: 12 }}>
              {[["Hall", hall.hall.name], ["Building", hall.hall.building + ", " + (hall.hall.floor || "")], ["Capacity", `${hall.students.length}/${hall.hall.capacity}`]].map(([l, v]) => (
                <div key={l}><div style={{ fontSize: 11, color: COLORS.muted, fontWeight: 600, textTransform: "uppercase" }}>{l}</div><div style={{ fontWeight: 600, fontSize: 14 }}>{v}</div></div>
              ))}
            </div>
            <div style={{ display: "flex", gap: 16, fontSize: 12 }}>
              {[["occupied", COLORS.primary, "#fff", "Occupied"], ["available", "#2e7d32", "#e8f5e9", "Empty"], ["absent", COLORS.danger, "#fee2e2", "Absent"]].map(([cls, tc, bg, label]) => (
                <div key={cls} style={{ display: "flex", alignItems: "center", gap: 6 }}>
                  <div style={{ width: 16, height: 16, background: bg, border: `1.5px solid ${tc}`, borderRadius: 3 }}></div>
                  <span style={{ color: COLORS.muted }}>{label}</span>
                </div>
              ))}
            </div>
          </div>

          <div style={{ display: "flex", alignItems: "center", justifyContent: "center", marginBottom: 12 }}>
            <div style={{ background: COLORS.primary, color: "#fff", padding: "6px 40px", borderRadius: 6, fontSize: 13, fontWeight: 600 }}>INVIGILATOR DESK</div>
          </div>

          <div style={{ display: "grid", gridTemplateColumns: `repeat(${hall.hall.cols}, 1fr)`, gap: 8 }}>
            {Array.from({ length: hall.hall.rows * hall.hall.cols }).map((_, idx) => {
              const row = Math.floor(idx / hall.hall.cols) + 1;
              const col = (idx % hall.hall.cols) + 1;
              const seat = `${String.fromCharCode(64 + row)}${col}`;
              const student = hall.students.find(s => s.seat === seat);
              const isAbsent = student && absentees.includes(student.bt_id);
              return (
                <div
                  key={seat}
                  title={student ? `${student.name}\n${student.bt_id}\n${student.branch}` : "Empty"}
                  style={{
                    padding: "8px 4px", borderRadius: 8, textAlign: "center", fontSize: 11,
                    border: "1.5px solid",
                    borderColor: isAbsent ? COLORS.danger : student ? COLORS.primary : "#c8e6c9",
                    background: isAbsent ? "#fee2e2" : student ? "#e8eef5" : "#e8f5e9",
                    color: isAbsent ? COLORS.danger : student ? COLORS.primary : "#2e7d32",
                    cursor: student ? "pointer" : "default",
                  }}
                >
                  <div style={{ fontWeight: 700, fontSize: 10 }}>{seat}</div>
                  {student && <div style={{ fontWeight: 600, fontSize: 9, marginTop: 2, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{student.name.split(" ")[0]}</div>}
                  {student && <div style={{ fontSize: 8, opacity: 0.8 }}>{student.bt_id.slice(-4)}</div>}
                </div>
              );
            })}
          </div>

          <div style={{ marginTop: 24 }}>
            <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 10, color: COLORS.primary }}>Student List — {hall.hall.name}</div>
            <div className="table-wrap">
              <table>
                <thead><tr><th>Seat</th><th>BT ID</th><th>Name</th><th>Branch</th><th>Subject</th><th>Status</th></tr></thead>
                <tbody>
                  {hall.students.map(s => (
                    <tr key={s.bt_id}>
                      <td><span className="badge badge-blue">{s.seat}</span></td>
                      <td style={{ fontWeight: 600 }}>{s.bt_id}</td>
                      <td>{s.name}</td>
                      <td><span className="badge badge-gray">{s.branch}</span></td>
                      <td>{s.subject}</td>
                      <td>
                        {absentees.includes(s.bt_id)
                          ? <span className="badge badge-red">Absent</span>
                          : <span className="badge badge-green">Present</span>}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ─── Admin Dashboard ─────────────────────────────────────────────────────────

function AdminDashboard({ data, onLogout }) {
  const [tab, setTab] = useState("overview");
  const [students, setStudents] = data.students;
  const [invigilators, setInvigilators] = data.invigilators;
  const [halls, setHalls] = data.halls;
  const [exams, setExams] = data.exams;
  const [allocation, setAllocation] = data.allocation;
  const [absentees, setAbsentees] = data.absentees;
  const [toast, setToast] = useState(null);
  const [showSeating, setShowSeating] = useState(false);
  const [selectedExam, setSelectedExam] = useState("");

  // Set selected exam when exams list loads
  useEffect(() => {
    if (exams && exams.length > 0 && !selectedExam) {
      setSelectedExam(exams[0].id);
    }
  }, [exams]);

  const [newHall, setNewHall] = useState({ name: "", building: "", rows: 4, cols: 6, floor: "Ground Floor" });
  const [newExam, setNewExam] = useState({ subject: "", date: "", time: "10:00 AM", duration: "3 Hours", branch: "", semester: "" });

  const showToast = (msg, type = "success") => setToast({ msg, type });

  const runAllocation = async () => {
    if (!students.length) { showToast("No students loaded yet.", "error"); return; }
    const exam = exams.find(e => e.id === selectedExam);
    const relevant = exam ? students.filter(s => !s.branch || !exam.branch || s.branch === exam.branch) : students;
    const alloc = generateSeatingArrangement(relevant, halls, exam);
    
    try {
      const res = await fetch(`${API_BASE}/api/allocation`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ allocation: alloc, examId: selectedExam })
      });
      const resData = await res.json();
      if (resData.success) {
        setAllocation(alloc);
        showToast(`✅ Allocated and saved ${relevant.length} students across ${alloc.length} halls`);
      } else {
        showToast(`❌ Error saving allocation: ${resData.message}`, 'error');
      }
    } catch (err) {
      showToast(`❌ Connection error saving allocation`, 'error');
    }
  };

  const exportCSV = (rows, filename) => {
    if (!rows.length) return;
    const keys = Object.keys(rows[0]);
    const csv = [keys.join(","), ...rows.map(r => keys.map(k => `"${r[k] || ""}"`).join(","))].join("\n");
    const a = document.createElement("a");
    a.href = "data:text/csv;charset=utf-8," + encodeURIComponent(csv);
    a.download = filename;
    a.click();
    showToast("📥 Exported " + filename);
  };

  const addHall = async () => {
    if (!newHall.name || !newHall.building) { showToast("Fill hall name & building.", "error"); return; }
    const h = { ...newHall, id: "H" + Date.now(), capacity: newHall.rows * newHall.cols };
    try {
      const res = await fetch(`${API_BASE}/api/halls`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(h)
      });
      const resData = await res.json();
      if (resData.success) {
        setHalls(prev => [...prev, resData.hall]);
        setNewHall({ name: "", building: "", rows: 4, cols: 6, floor: "Ground Floor" });
        showToast("Hall added to database: " + resData.hall.name);
      } else {
        showToast(`❌ Error adding hall: ${resData.message}`, 'error');
      }
    } catch (err) {
      showToast(`❌ Connection error adding hall`, 'error');
    }
  };

  const addExam = async () => {
    if (!newExam.subject || !newExam.date) { showToast("Fill subject & date.", "error"); return; }
    const e = { ...newExam, id: "E" + Date.now() };
    try {
      const res = await fetch(`${API_BASE}/api/exams`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(e)
      });
      const resData = await res.json();
      if (resData.success) {
        setExams(prev => [...prev, resData.exam]);
        setNewExam({ subject: "", date: "", time: "10:00 AM", duration: "3 Hours", branch: "", semester: "" });
        showToast("Exam scheduled and saved: " + resData.exam.subject);
      } else {
        showToast(`❌ Error scheduling exam: ${resData.message}`, 'error');
      }
    } catch (err) {
      showToast(`❌ Connection error scheduling exam`, 'error');
    }
  };

  const resetDatabase = async () => {
    if (!confirm("Are you sure you want to reset the database to demo data? This will overwrite all current changes.")) return;
    try {
      const res = await fetch(`${API_BASE}/api/reset`, { method: 'POST' });
      const resData = await res.json();
      if (resData.success) {
        const refreshRes = await fetch(`${API_BASE}/api/data`);
        const refreshData = await refreshRes.json();
        if (refreshData.success) {
          setStudents(refreshData.students || []);
          setInvigilators(refreshData.invigilators || []);
          setHalls(refreshData.halls || []);
          setExams(refreshData.exams || []);
          setAllocation(refreshData.allocation || []);
          setAbsentees(refreshData.absentees || []);
          showToast("✅ Database reset to default demo data");
        }
      } else {
        showToast(`❌ Error resetting database: ${resData.message}`, 'error');
      }
    } catch (err) {
      showToast("❌ Connection error resetting database", "error");
    }
  };

  const toggleAbsentee = async (studentId) => {
    try {
      const res = await fetch(`${API_BASE}/api/absentees/toggle`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ student_id: studentId })
      });
      const resData = await res.json();
      if (resData.success) {
        setAbsentees(resData.absentees);
        const absent = resData.absentees.includes(studentId);
        showToast(absent ? `❌ Marked student ${studentId} as Absent` : `✓ Marked student ${studentId} as Present`);
      } else {
        showToast(`❌ Error updating absentee status: ${resData.message}`, 'error');
      }
    } catch (err) {
      showToast(`❌ Connection error updating absentee status`, 'error');
    }
  };

  const allStudentsFlat = allocation.flatMap(a => a.students);
  const totalSeats = halls.reduce((a, h) => a + h.capacity, 0);

  const sidebarItems = [
    { key: "overview", icon: "📊", label: "Overview" },
    { key: "students", icon: "👥", label: "Students" },
    { key: "upload", icon: "📤", label: "Upload Data" },
    { key: "halls", icon: "🏛️", label: "Halls & Capacity" },
    { key: "exams", icon: "📅", label: "Exam Schedule" },
    { key: "seating", icon: "🪑", label: "Seating Allocation" },
    { key: "invigilators", icon: "👤", label: "Invigilator Duty" },
    { key: "absentee", icon: "❌", label: "Absentee Report" },
    { key: "reports", icon: "📜", label: "Reports & Export" },
  ];

  return (
    <div style={{ display: "flex", minHeight: "100vh", background: COLORS.bg }}>
      <div style={{ width: 240, background: COLORS.card, borderRight: "1px solid " + COLORS.border, display: "flex", flexDirection: "column", position: "sticky", top: 0, height: "100vh", overflowY: "auto" }}>
        <div style={{ padding: "24px 20px 20px", borderBottom: "1px solid " + COLORS.border }}>
          <div style={{ fontFamily: "'Playfair Display', serif", fontSize: 17, fontWeight: 700, color: COLORS.primary, lineHeight: 1.3 }}>ExamSeat</div>
          <div style={{ fontSize: 11, color: COLORS.muted, marginTop: 2, fontWeight: 500, textTransform: "uppercase", letterSpacing: 0.5 }}>Admin Portal</div>
        </div>
        <nav style={{ padding: "12px 12px", flex: 1 }}>
          {sidebarItems.map(item => (
            <div key={item.key} className={`sidebar-item${tab === item.key ? " active" : ""}`} onClick={() => setTab(item.key)}>
              <span className="icon">{item.icon}</span>
              <span>{item.label}</span>
            </div>
          ))}
        </nav>
        <div style={{ padding: "12px 16px", borderTop: "1px solid " + COLORS.border }}>
          <div style={{ fontSize: 12, color: COLORS.muted, marginBottom: 8 }}>Logged in as <strong>Admin</strong></div>
          <button className="btn btn-ghost btn-sm" style={{ width: "100%" }} onClick={onLogout}>↩ Logout</button>
        </div>
      </div>

      <div style={{ flex: 1, overflow: "auto" }}>
        <div style={{ padding: "28px 32px" }}>

          {tab === "overview" && (
            <div className="fade-in">
              <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Dashboard Overview</h1>
              <p style={{ color: COLORS.muted, marginBottom: 28, fontSize: 14 }}>Real-time exam management summary</p>

              <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 16, marginBottom: 28 }}>
                {[
                  { label: "Total Students", value: students.length, sub: "Registered for exam", icon: "👥" },
                  { label: "Exam Halls", value: halls.length, sub: `${totalSeats} total seats`, icon: "🏛️" },
                  { label: "Subjects / Exams", value: exams.length, sub: "Scheduled", icon: "📅" },
                  { label: "Invigilators", value: invigilators.length, sub: "Assigned", icon: "👤" },
                ].map(({ label, value, sub, icon }) => (
                  <div key={label} className="stat-card">
                    <div style={{ fontSize: 24, marginBottom: 8 }}>{icon}</div>
                    <div className="stat-label">{label}</div>
                    <div className="stat-value">{value}</div>
                    <div className="stat-sub">{sub}</div>
                  </div>
                ))}
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20, marginBottom: 20 }}>
                <div className="card">
                  <h3 style={{ fontSize: 15, marginBottom: 14, color: COLORS.primary }}>📅 Upcoming Exams</h3>
                  {exams.length ? exams.map(e => (
                    <div key={e.id} style={{ display: "flex", justifyContent: "space-between", padding: "10px 0", borderBottom: "1px solid " + COLORS.border, fontSize: 13 }}>
                      <div>
                        <div style={{ fontWeight: 600 }}>{e.subject}</div>
                        <div style={{ color: COLORS.muted, fontSize: 12 }}>{e.branch} · Sem {e.semester}</div>
                      </div>
                      <div style={{ textAlign: "right" }}>
                        <div style={{ fontWeight: 500 }}>{e.date}</div>
                        <div style={{ color: COLORS.muted, fontSize: 12 }}>{e.time}</div>
                      </div>
                    </div>
                  )) : <div style={{ color: COLORS.muted, fontSize: 13 }}>No exams scheduled yet.</div>}
                </div>

                <div className="card">
                  <h3 style={{ fontSize: 15, marginBottom: 14, color: COLORS.primary }}>🏛️ Hall Occupancy</h3>
                  {halls.map(h => {
                    const used = allStudentsFlat.filter(s => s.hallId === h.id).length;
                    const pct = Math.round((used / h.capacity) * 100);
                    return (
                      <div key={h.id} style={{ marginBottom: 14 }}>
                        <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13, marginBottom: 4 }}>
                          <span style={{ fontWeight: 600 }}>{h.name}</span>
                          <span style={{ color: COLORS.muted }}>{used}/{h.capacity} seats</span>
                        </div>
                        <div style={{ background: "#ebe7e0", borderRadius: 99, height: 8, overflow: "hidden" }}>
                          <div style={{ width: pct + "%", background: pct > 90 ? COLORS.danger : pct > 60 ? COLORS.accent : COLORS.success, height: "100%", borderRadius: 99, transition: "width 0.5s" }}></div>
                        </div>
                        <div style={{ fontSize: 11, color: COLORS.muted, marginTop: 2 }}>{pct}% occupied · {h.building}</div>
                      </div>
                    );
                  })}
                </div>
              </div>

              <div className="card">
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
                  <h3 style={{ fontSize: 15, color: COLORS.primary }}>🪑 Quick Seating Allocation</h3>
                  <button className="btn btn-primary btn-sm" onClick={runAllocation}>⚡ Run Allocation</button>
                </div>
                <div style={{ display: "flex", gap: 12, alignItems: "center" }}>
                  <select className="form-input" style={{ flex: 1 }} value={selectedExam} onChange={e => setSelectedExam(e.target.value)}>
                    <option value="">All Exams (combined)</option>
                    {exams.map(e => <option key={e.id} value={e.id}>{e.subject} — {e.date}</option>)}
                  </select>
                  {allocation.length > 0 && (
                    <button className="btn btn-outline btn-sm" onClick={() => setShowSeating(true)}>👁 View Chart</button>
                  )}
                </div>
                {allocation.length > 0 && (
                  <div style={{ marginTop: 12, display: "flex", gap: 8, flexWrap: "wrap" }}>
                    {allocation.map(a => (
                      <span key={a.hall.id} className="badge badge-blue">{a.hall.name}: {a.students.length} students</span>
                    ))}
                  </div>
                )}
              </div>
            </div>
          )}

          {tab === "upload" && (
            <div className="fade-in">
              <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Upload Data</h1>
              <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Import student and invigilator data from CSV, Excel, JSON or TXT files</p>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 24 }}>
                <div className="card">
                  <h3 style={{ fontSize: 16, marginBottom: 6, color: COLORS.primary }}>👥 Student Data</h3>
                  <p style={{ fontSize: 13, color: COLORS.muted, marginBottom: 16 }}>Upload file with student details. Required columns: <code>bt_id, name, branch, semester</code></p>
                  <FileUploader
                    label="Upload Student File"
                    hint="columns: bt_id, name, email, branch, semester"
                    type="student"
                    onUpload={async (rows, fname) => {
                      try {
                        const res = await fetch(`${API_BASE}/api/students`, {
                          method: 'POST',
                          headers: { 'Content-Type': 'application/json' },
                          body: JSON.stringify(rows)
                        });
                        const resData = await res.json();
                        if (resData.success) {
                          setStudents(rows);
                          setAllocation([]);
                          setAbsentees([]);
                          showToast(`✅ Loaded ${rows.length} students and synced to database!`);
                        } else {
                          showToast(`❌ Error saving students: ${resData.message}`, 'error');
                        }
                      } catch (err) {
                        showToast(`❌ Connection error saving students`, 'error');
                      }
                    }}
                  />
                  {students.length > 0 && (
                    <div style={{ marginTop: 16 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
                        <span className="badge badge-green">✓ {students.length} students loaded</span>
                        <button className="btn btn-ghost btn-sm" onClick={resetDatabase}>Reset DB to Demo</button>
                      </div>
                      <div className="table-wrap" style={{ maxHeight: 200, overflowY: "auto" }}>
                        <table>
                          <thead><tr><th>BT ID</th><th>Name</th><th>Branch</th><th>Semester</th></tr></thead>
                          <tbody>
                            {students.slice(0, 8).map(s => (
                              <tr key={s.bt_id}><td>{s.bt_id}</td><td>{s.name}</td><td>{s.branch}</td><td>{s.semester}</td></tr>
                            ))}
                            {students.length > 8 && <tr><td colSpan={4} style={{ color: COLORS.muted, textAlign: "center" }}>+{students.length - 8} more...</td></tr>}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                  <div style={{ marginTop: 14, padding: 12, background: "#faf8f4", borderRadius: 8, fontSize: 12, color: COLORS.muted }}>
                    <strong>Sample CSV format:</strong><br />
                    <code>bt_id,name,email,branch,semester,subject<br />BT21CS001,Aditi Sharma,aditi@col.edu,CSE,5,Data Structures</code>
                  </div>
                </div>

                <div className="card">
                  <h3 style={{ fontSize: 16, marginBottom: 6, color: COLORS.primary }}>👤 Invigilator Data</h3>
                  <p style={{ fontSize: 13, color: COLORS.muted, marginBottom: 16 }}>Upload file with faculty/invigilator details. Required columns: <code>id, name, department</code></p>
                  <FileUploader
                    label="Upload Invigilator File"
                    hint="columns: id, name, department, designation, email"
                    type="invigilator"
                    onUpload={async (rows, fname) => {
                      try {
                        const res = await fetch(`${API_BASE}/api/invigilators`, {
                          method: 'POST',
                          headers: { 'Content-Type': 'application/json' },
                          body: JSON.stringify(rows)
                        });
                        const resData = await res.json();
                        if (resData.success) {
                          setInvigilators(rows);
                          showToast(`✅ Loaded ${rows.length} invigilators and synced to database!`);
                        } else {
                          showToast(`❌ Error saving invigilators: ${resData.message}`, 'error');
                        }
                      } catch (err) {
                        showToast(`❌ Connection error saving invigilators`, 'error');
                      }
                    }}
                  />
                  {invigilators.length > 0 && (
                    <div style={{ marginTop: 16 }}>
                      <span className="badge badge-green">✓ {invigilators.length} invigilators loaded</span>
                      <div className="table-wrap" style={{ maxHeight: 200, overflowY: "auto", marginTop: 8 }}>
                        <table>
                          <thead><tr><th>ID</th><th>Name</th><th>Department</th><th>Designation</th></tr></thead>
                          <tbody>
                            {invigilators.map(i => (
                              <tr key={i.id}><td>{i.id}</td><td>{i.name}</td><td>{i.department}</td><td>{i.designation}</td></tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  )}
                  <div style={{ marginTop: 14, padding: 12, background: "#faf8f4", borderRadius: 8, fontSize: 12, color: COLORS.muted }}>
                    <strong>Sample CSV format:</strong><br />
                    <code>id,name,department,designation,email<br />FAC001,Dr. Rao,CSE,Professor,rao@col.edu</code>
                  </div>
                </div>
              </div>
            </div>
          )}

          {tab === "students" && (
            <div className="fade-in">
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-end", marginBottom: 24 }}>
                <div>
                  <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Student Registry</h1>
                  <p style={{ color: COLORS.muted, fontSize: 14 }}>{students.length} students registered</p>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <button className="btn btn-ghost btn-sm" onClick={() => exportCSV(students, "students.csv")}>📥 Export CSV</button>
                  <button className="btn btn-primary btn-sm" onClick={() => setTab("upload")}>📤 Upload More</button>
                </div>
              </div>
              <div className="card">
                <div className="table-wrap">
                  <table>
                    <thead><tr><th>#</th><th>BT ID</th><th>Name</th><th>Email</th><th>Branch</th><th>Semester</th><th>Subject</th></tr></thead>
                    <tbody>
                      {students.map((s, i) => (
                        <tr key={s.bt_id}>
                          <td style={{ color: COLORS.muted }}>{i + 1}</td>
                          <td style={{ fontWeight: 700 }}>{s.bt_id}</td>
                          <td>{s.name}</td>
                          <td style={{ color: COLORS.info }}>{s.email}</td>
                          <td><span className="badge badge-blue">{s.branch}</span></td>
                          <td>{s.semester}</td>
                          <td style={{ fontSize: 12, color: COLORS.muted }}>{s.subject}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {tab === "halls" && (
            <div className="fade-in">
              <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Halls & Capacity</h1>
              <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Manage examination halls and their configurations</p>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 16, marginBottom: 24 }}>
                {halls.map(h => {
                  const used = allStudentsFlat.filter(s => s.hallId === h.id).length;
                  return (
                    <div key={h.id} className="card" style={{ borderTop: `4px solid ${COLORS.primary}` }}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", marginBottom: 12 }}>
                        <div>
                          <div style={{ fontWeight: 700, fontSize: 16 }}>{h.name}</div>
                          <div style={{ fontSize: 12, color: COLORS.muted }}>{h.building} · {h.floor}</div>
                        </div>
                        <span className="badge badge-blue">{h.rows}×{h.cols}</span>
                      </div>
                      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 8, fontSize: 13 }}>
                        <div><div style={{ fontSize: 10, color: COLORS.muted, textTransform: "uppercase", fontWeight: 700 }}>Capacity</div><div style={{ fontWeight: 700, fontSize: 18, color: COLORS.primary }}>{h.capacity}</div></div>
                        <div><div style={{ fontSize: 10, color: COLORS.muted, textTransform: "uppercase", fontWeight: 700 }}>Allocated</div><div style={{ fontWeight: 700, fontSize: 18, color: used > 0 ? COLORS.success : COLORS.muted }}>{used}</div></div>
                      </div>
                      <div style={{ marginTop: 10, background: "#ebe7e0", borderRadius: 99, height: 6 }}>
                        <div style={{ width: Math.round((used / h.capacity) * 100) + "%", background: COLORS.accent, height: "100%", borderRadius: 99 }}></div>
                      </div>
                      <button className="btn btn-ghost btn-sm" style={{ width: "100%", marginTop: 12 }} onClick={async () => {
                        try {
                          const res = await fetch(`${API_BASE}/api/halls/${h.id}`, { method: 'DELETE' });
                          const resData = await res.json();
                          if (resData.success) {
                            setHalls(prev => prev.filter(x => x.id !== h.id));
                            setAllocation(prev => prev.filter(a => a.hall.id !== h.id));
                            showToast("Hall removed: " + h.name);
                          } else {
                            showToast(`❌ Error removing hall: ${resData.message}`, 'error');
                          }
                        } catch (err) {
                          showToast(`❌ Connection error removing hall`, 'error');
                        }
                      }}>
                        🗑️ Remove Hall
                      </button>
                    </div>
                  );
                })}
              </div>

              <div className="card">
                <h3 style={{ fontSize: 15, marginBottom: 16, color: COLORS.primary }}>➕ Add New Hall</h3>
                <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr 1fr 1fr auto", gap: 12, alignItems: "flex-end" }}>
                  {[
                    ["Hall Name", "name", "text", "e.g. Hall D"],
                    ["Building", "building", "text", "e.g. Block 3"],
                    ["Floor", "floor", "text", "e.g. Ground Floor"],
                  ].map(([label, key, type, placeholder]) => (
                    <div key={key}>
                      <label className="form-label">{label}</label>
                      <input className="form-input" type={type} placeholder={placeholder} value={newHall[key]} onChange={e => setNewHall(p => ({ ...p, [key]: e.target.value }))} />
                    </div>
                  ))}
                  <div>
                    <label className="form-label">Rows</label>
                    <input className="form-input" type="number" min={1} max={20} value={newHall.rows} onChange={e => setNewHall(p => ({ ...p, rows: +e.target.value }))} />
                  </div>
                  <div>
                    <label className="form-label">Cols</label>
                    <input className="form-input" type="number" min={1} max={20} value={newHall.cols} onChange={e => setNewHall(p => ({ ...p, cols: +e.target.value }))} />
                  </div>
                  <button className="btn btn-primary" onClick={addHall}>Add Hall</button>
                </div>
                {newHall.rows && newHall.cols && <div style={{ marginTop: 8, fontSize: 12, color: COLORS.muted }}>Capacity: {newHall.rows * newHall.cols} seats</div>}
              </div>
            </div>
          )}

          {tab === "exams" && (
            <div className="fade-in">
              <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Exam Timetable</h1>
              <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Schedule and manage all examinations</p>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 12, marginBottom: 24 }}>
                {exams.map(e => (
                  <div key={e.id} className="card" style={{ borderLeft: `4px solid ${COLORS.accent}` }}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start" }}>
                      <div>
                        <div style={{ fontWeight: 700, fontSize: 15 }}>{e.subject}</div>
                        <div style={{ fontSize: 12, color: COLORS.muted, marginTop: 3 }}>{e.branch} · Semester {e.semester}</div>
                      </div>
                      <button style={{ background: "none", border: "none", color: COLORS.danger, cursor: "pointer", fontSize: 16 }} onClick={async () => {
                        try {
                          const res = await fetch(`${API_BASE}/api/exams/${e.id}`, { method: 'DELETE' });
                          const resData = await res.json();
                          if (resData.success) {
                            setExams(prev => prev.filter(x => x.id !== e.id));
                            setAllocation(prev => prev.filter(a => a.students.every(s => s.examId !== e.id)));
                            showToast("Exam removed: " + e.subject);
                          } else {
                            showToast(`❌ Error removing exam: ${resData.message}`, 'error');
                          }
                        } catch (err) {
                          showToast(`❌ Connection error removing exam`, 'error');
                        }
                      }}>✕</button>
                    </div>
                    <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: 10, marginTop: 12, fontSize: 12 }}>
                      <div><div style={{ color: COLORS.muted, fontSize: 10, textTransform: "uppercase", fontWeight: 700 }}>Date</div><div style={{ fontWeight: 600 }}>{e.date}</div></div>
                      <div><div style={{ color: COLORS.muted, fontSize: 10, textTransform: "uppercase", fontWeight: 700 }}>Time</div><div style={{ fontWeight: 600 }}>{e.time}</div></div>
                      <div><div style={{ color: COLORS.muted, fontSize: 10, textTransform: "uppercase", fontWeight: 700 }}>Duration</div><div style={{ fontWeight: 600 }}>{e.duration}</div></div>
                    </div>
                  </div>
                ))}
              </div>

              <div className="card">
                <h3 style={{ fontSize: 15, marginBottom: 16, color: COLORS.primary }}>➕ Schedule New Exam</h3>
                <div style={{ display: "grid", gridTemplateColumns: "2fr 1fr 1fr 1fr 1fr 1fr auto", gap: 12, alignItems: "flex-end" }}>
                  {[
                    ["Subject", "subject", "text", "e.g. Data Structures"],
                    ["Date", "date", "date", ""],
                    ["Time", "time", "text", "10:00 AM"],
                    ["Duration", "duration", "text", "3 Hours"],
                    ["Branch", "branch", "text", "CSE"],
                    ["Semester", "semester", "text", "5"],
                  ].map(([label, key, type, placeholder]) => (
                    <div key={key}>
                      <label className="form-label">{label}</label>
                      <input className="form-input" type={type} placeholder={placeholder} value={newExam[key]} onChange={e => setNewExam(p => ({ ...p, [key]: e.target.value }))} />
                    </div>
                  ))}
                  <button className="btn btn-primary" onClick={addExam}>Add</button>
                </div>
              </div>
            </div>
          )}

          {tab === "seating" && (
            <div className="fade-in">
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-end", marginBottom: 24 }}>
                <div>
                  <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Seating Allocation</h1>
                  <p style={{ color: COLORS.muted, fontSize: 14 }}>Manage hall-wise student seat assignment</p>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <select className="form-input" style={{ width: 220 }} value={selectedExam} onChange={e => setSelectedExam(e.target.value)}>
                    <option value="">All Students</option>
                    {exams.map(e => <option key={e.id} value={e.id}>{e.subject} — {e.date}</option>)}
                  </select>
                  <button className="btn btn-accent" onClick={runAllocation}>⚡ Generate Seating</button>
                  {allocation.length > 0 && <button className="btn btn-outline" onClick={() => setShowSeating(true)}>📊 View Chart</button>}
                </div>
              </div>

              {allocation.length === 0 ? (
                <div className="card" style={{ textAlign: "center", padding: "3rem" }}>
                  <div style={{ fontSize: 48, marginBottom: 16 }}>🪑</div>
                  <h3 style={{ color: COLORS.primary, marginBottom: 8 }}>No Allocation Generated Yet</h3>
                  <p style={{ color: COLORS.muted, fontSize: 14, marginBottom: 20 }}>Select an exam (optional) and click "Generate Seating" to allocate students to halls automatically.</p>
                  <button className="btn btn-primary" onClick={runAllocation}>⚡ Generate Now</button>
                </div>
              ) : (
                allocation.map(a => (
                  <div key={a.hall.id} className="card" style={{ marginBottom: 20 }}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 16 }}>
                      <div>
                        <h3 style={{ fontSize: 16, color: COLORS.primary }}>{a.hall.name} — {a.hall.building}</h3>
                        <div style={{ fontSize: 13, color: COLORS.muted }}>{a.students.length} students · {a.hall.capacity} capacity</div>
                      </div>
                      <div style={{ display: "flex", gap: 8 }}>
                        <button className="btn btn-ghost btn-sm" onClick={() => exportCSV(a.students.map(s => ({ hall: s.hall, seat: s.seat, bt_id: s.bt_id, name: s.name, branch: s.branch, subject: s.subject })), `${a.hall.name}_seating.csv`)}>
                          📥 Export
                        </button>
                      </div>
                    </div>
                    <div className="table-wrap">
                      <table>
                        <thead><tr><th>Seat</th><th>BT ID</th><th>Name</th><th>Branch</th><th>Subject</th><th>Exam Date</th></tr></thead>
                        <tbody>
                          {a.students.map(s => (
                            <tr key={s.bt_id}>
                              <td><span className="badge badge-blue">{s.seat}</span></td>
                              <td style={{ fontWeight: 700 }}>{s.bt_id}</td>
                              <td>{s.name}</td>
                              <td><span className="badge badge-gray">{s.branch}</span></td>
                              <td style={{ fontSize: 12 }}>{s.subject}</td>
                              <td style={{ fontSize: 12, color: COLORS.muted }}>{s.examDate}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                ))
              )}
            </div>
          )}

          {tab === "invigilators" && (
            <div className="fade-in">
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-end", marginBottom: 24 }}>
                <div>
                  <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Invigilator Duty</h1>
                  <p style={{ color: COLORS.muted, fontSize: 14 }}>Hall assignments and duty roster</p>
                </div>
                <div style={{ display: "flex", gap: 10 }}>
                  <button className="btn btn-ghost btn-sm" onClick={() => exportCSV(invigilators, "invigilators.csv")}>📥 Export</button>
                  <button className="btn btn-primary btn-sm" onClick={() => setTab("upload")}>📤 Upload</button>
                </div>
              </div>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 24 }}>
                {halls.map((hall, hi) => {
                  const assigned = invigilators[hi % invigilators.length];
                  return (
                    <div key={hall.id} className="card" style={{ borderTop: `3px solid ${COLORS.accent}` }}>
                      <div style={{ fontWeight: 700, fontSize: 15, marginBottom: 4 }}>🏛️ {hall.name}</div>
                      <div style={{ fontSize: 12, color: COLORS.muted, marginBottom: 12 }}>{hall.building} · {hall.floor}</div>
                      {assigned ? (
                        <div style={{ background: "#f8f5ef", borderRadius: 8, padding: 12 }}>
                          <div style={{ fontWeight: 600, fontSize: 14 }}>👤 {assigned.name}</div>
                          <div style={{ fontSize: 12, color: COLORS.muted, marginTop: 4 }}>{assigned.designation} · {assigned.department}</div>
                          <div style={{ fontSize: 12, color: COLORS.info, marginTop: 4 }}>📧 {assigned.email}</div>
                        </div>
                      ) : (
                        <div style={{ color: COLORS.muted, fontSize: 13 }}>No invigilator assigned yet.</div>
                      )}
                    </div>
                  );
                })}
              </div>

              <div className="card">
                <h3 style={{ fontSize: 15, marginBottom: 14, color: COLORS.primary }}>Full Duty Roster</h3>
                <div className="table-wrap">
                  <table>
                    <thead><tr><th>ID</th><th>Name</th><th>Designation</th><th>Department</th><th>Assigned Hall</th><th>Email</th></tr></thead>
                    <tbody>
                      {invigilators.map((inv, i) => (
                        <tr key={inv.id}>
                          <td style={{ fontWeight: 600 }}>{inv.id}</td>
                          <td>{inv.name}</td>
                          <td><span className="badge badge-amber">{inv.designation}</span></td>
                          <td>{inv.department}</td>
                          <td><span className="badge badge-blue">{halls[i % halls.length]?.name || "TBD"}</span></td>
                          <td style={{ color: COLORS.info, fontSize: 12 }}>{inv.email}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}

          {tab === "absentee" && (
            <div className="fade-in">
              <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Absentee Report</h1>
              <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Mark and track absent students per exam</p>

              {allStudentsFlat.length === 0 ? (
                <div className="card" style={{ textAlign: "center", padding: "3rem" }}>
                  <div style={{ fontSize: 40, marginBottom: 12 }}>❌</div>
                  <p style={{ color: COLORS.muted }}>Generate seating allocation first to mark absentees.</p>
                  <button className="btn btn-primary" style={{ marginTop: 16 }} onClick={() => setTab("seating")}>Go to Seating</button>
                </div>
              ) : (
                <div className="card">
                  <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 14 }}>
                    <div style={{ fontSize: 13, color: COLORS.muted }}>Click a student to mark/unmark as absent</div>
                    <div style={{ display: "flex", gap: 10 }}>
                      <span className="badge badge-red">Absent: {absentees.length}</span>
                      <span className="badge badge-green">Present: {allStudentsFlat.length - absentees.length}</span>
                      <button className="btn btn-ghost btn-sm" onClick={() => exportCSV(allStudentsFlat.filter(s => absentees.includes(s.bt_id)), "absentees.csv")}>📥 Export Absent</button>
                    </div>
                  </div>
                  <div className="table-wrap">
                    <table>
                      <thead><tr><th>Hall</th><th>Seat</th><th>BT ID</th><th>Name</th><th>Branch</th><th>Subject</th><th>Status</th></tr></thead>
                      <tbody>
                        {allStudentsFlat.map(s => {
                          const absent = absentees.includes(s.bt_id);
                          return (
                            <tr key={s.bt_id} style={{ cursor: "pointer" }} onClick={() => toggleAbsentee(s.bt_id)}>
                              <td>{s.hall}</td>
                              <td><span className="badge badge-blue">{s.seat}</span></td>
                              <td style={{ fontWeight: 700 }}>{s.bt_id}</td>
                              <td>{s.name}</td>
                              <td>{s.branch}</td>
                              <td style={{ fontSize: 12 }}>{s.subject}</td>
                              <td>{absent ? <span className="badge badge-red">❌ Absent</span> : <span className="badge badge-green">✓ Present</span>}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}
            </div>
          )}

          {tab === "reports" && (
            <div className="fade-in">
              <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Reports & Export</h1>
              <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Generate and download all exam reports</p>

              <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
                {[
                  { icon: "🪑", title: "Seating Chart", desc: "Hall-wise full seat allocation with student details", action: () => { if (allocation.length) setShowSeating(true); else showToast("Run allocation first", "error"); } },
                  { icon: "📜", title: "Roll Number List", desc: "Subject-wise sorted roll numbers with seat info", action: () => exportCSV(allStudentsFlat.sort((a, b) => a.bt_id.localeCompare(b.bt_id)).map(s => ({ roll: s.bt_id, name: s.name, branch: s.branch, subject: s.subject, hall: s.hall, seat: s.seat })), "roll_numbers.csv") },
                  { icon: "👤", title: "Invigilator Duty", desc: "Duty roster and hall assignments PDF/CSV", action: () => exportCSV(invigilators.map((inv, i) => ({ ...inv, assigned_hall: halls[i % halls.length]?.name || "TBD" })), "invigilator_duty.csv") },
                  { icon: "❌", title: "Absentee Report", desc: "Mark and export list of absent students", action: () => exportCSV(allStudentsFlat.filter(s => absentees.includes(s.bt_id)), "absentees.csv") },
                  { icon: "📊", title: "Summary Report", desc: "Hall-wise occupancy stats and exam summary", action: () => exportCSV(halls.map(h => { const used = allStudentsFlat.filter(s => s.hallId === h.id).length; return { hall: h.name, building: h.building, capacity: h.capacity, allocated: used, vacant: h.capacity - used, occupancy_pct: Math.round((used / h.capacity) * 100) + "%" }; }), "summary_report.csv") },
                  { icon: "📅", title: "Timetable Export", desc: "Full exam schedule with all subjects and dates", action: () => exportCSV(exams, "timetable.csv") },
                  { icon: "👥", title: "All Students", desc: "Complete student database export", action: () => exportCSV(students, "all_students.csv") },
                  { icon: "🎫", title: "Admit Cards", desc: "View individual admit cards for students", action: () => setTab("students") },
                ].map(({ icon, title, desc, action }) => (
                  <div key={title} className="card" style={{ cursor: "pointer", transition: "box-shadow 0.2s" }} onClick={action}
                    onMouseEnter={e => e.currentTarget.style.boxShadow = "0 4px 16px rgba(26,58,92,0.12)"}
                    onMouseLeave={e => e.currentTarget.style.boxShadow = ""}>
                    <div style={{ fontSize: 28, marginBottom: 10 }}>{icon}</div>
                    <div style={{ fontWeight: 700, fontSize: 15, color: COLORS.primary, marginBottom: 4 }}>{title}</div>
                    <div style={{ fontSize: 13, color: COLORS.muted }}>{desc}</div>
                    <div style={{ marginTop: 12, fontSize: 13, color: COLORS.accent, fontWeight: 600 }}>↓ Download / View →</div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      </div>

      {showSeating && allocation.length > 0 && (
        <SeatingChartModal allocation={allocation} absentees={absentees} onClose={() => setShowSeating(false)} />
      )}
      {toast && <Toast msg={toast.msg} type={toast.type} onClose={() => setToast(null)} />}
    </div>
  );
}

// ─── Student Dashboard ────────────────────────────────────────────────────────

function StudentDashboard({ student, exams, allocation, onLogout }) {
  const [showTicket, setShowTicket] = useState(false);
  const [tab, setTab] = useState("dashboard");

  const mySeat = allocation.flatMap(a => a.students).find(s => s.bt_id === student.bt_id);
  const myExams = exams.filter(e => !e.branch || e.branch === student.branch);

  const sidebarItems = [
    { key: "dashboard", icon: "🏠", label: "My Dashboard" },
    { key: "timetable", icon: "📅", label: "Exam Timetable" },
    { key: "hallticket", icon: "🎫", label: "Hall Ticket" },
    { key: "seating", icon: "🪑", label: "My Seat Info" },
  ];

  return (
    <div style={{ display: "flex", minHeight: "100vh", background: COLORS.bg }}>
      <div style={{ width: 220, background: COLORS.card, borderRight: "1px solid " + COLORS.border, display: "flex", flexDirection: "column", position: "sticky", top: 0, height: "100vh" }}>
        <div style={{ padding: "24px 20px 20px", borderBottom: "1px solid " + COLORS.border }}>
          <div style={{ fontFamily: "'Playfair Display', serif", fontSize: 17, fontWeight: 700, color: COLORS.primary }}>ExamSeat</div>
          <div style={{ fontSize: 11, color: COLORS.muted, marginTop: 2, fontWeight: 500, textTransform: "uppercase", letterSpacing: 0.5 }}>Student Portal</div>
        </div>
        <div style={{ padding: "16px 12px", borderBottom: "1px solid " + COLORS.border }}>
          <div style={{ width: 44, height: 44, borderRadius: "50%", background: COLORS.primary, color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: 16, marginBottom: 8 }}>
            {(student.name || "S").charAt(0).toUpperCase()}
          </div>
          <div style={{ fontWeight: 600, fontSize: 14, color: COLORS.dark }}>{student.name}</div>
          <div style={{ fontSize: 12, color: COLORS.muted }}>{student.bt_id}</div>
          <div style={{ fontSize: 12, color: COLORS.muted }}>{student.branch} · Sem {student.semester}</div>
        </div>
        <nav style={{ padding: "12px", flex: 1 }}>
          {sidebarItems.map(item => (
            <div key={item.key} className={`sidebar-item${tab === item.key ? " active" : ""}`} onClick={() => setTab(item.key)}>
              <span className="icon">{item.icon}</span>
              <span>{item.label}</span>
            </div>
          ))}
        </nav>
        <div style={{ padding: "12px 16px", borderTop: "1px solid " + COLORS.border }}>
          <button className="btn btn-ghost btn-sm" style={{ width: "100%" }} onClick={onLogout}>↩ Logout</button>
        </div>
      </div>

      <div style={{ flex: 1, overflow: "auto", padding: "28px 32px" }}>
        {tab === "dashboard" && (
          <div className="fade-in">
            <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Welcome, {student.name?.split(" ")[0]}! 👋</h1>
            <p style={{ color: COLORS.muted, marginBottom: 28, fontSize: 14 }}>Here's your exam summary for this semester</p>

            <div style={{ display: "grid", gridTemplateColumns: "repeat(3, 1fr)", gap: 16, marginBottom: 28 }}>
              <div className="stat-card">
                <div style={{ fontSize: 22, marginBottom: 8 }}>🏛️</div>
                <div className="stat-label">Exam Hall</div>
                <div className="stat-value" style={{ fontSize: 20 }}>{mySeat?.hall || "Pending"}</div>
                <div className="stat-sub">{mySeat?.building || "—"}</div>
              </div>
              <div className="stat-card">
                <div style={{ fontSize: 22, marginBottom: 8 }}>🪑</div>
                <div className="stat-label">Seat Number</div>
                <div className="stat-value" style={{ fontSize: 20 }}>{mySeat?.seat || "TBD"}</div>
                <div className="stat-sub">Row {mySeat?.row || "—"}, Col {mySeat?.col || "—"}</div>
              </div>
              <div className="stat-card">
                <div style={{ fontSize: 22, marginBottom: 8 }}>📅</div>
                <div className="stat-label">Upcoming Exams</div>
                <div className="stat-value" style={{ fontSize: 20 }}>{myExams.length}</div>
                <div className="stat-sub">Scheduled</div>
              </div>
            </div>

            <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 20 }}>
              <div className="card">
                <h3 style={{ fontSize: 15, marginBottom: 14, color: COLORS.primary }}>📅 My Exam Schedule</h3>
                {myExams.length ? myExams.map(e => (
                  <div key={e.id} style={{ padding: "10px 0", borderBottom: "1px solid " + COLORS.border, fontSize: 13 }}>
                    <div style={{ fontWeight: 600 }}>{e.subject}</div>
                    <div style={{ color: COLORS.muted, marginTop: 3 }}>{e.date} · {e.time} · {e.duration}</div>
                  </div>
                )) : <div style={{ color: COLORS.muted, fontSize: 13 }}>No exams scheduled yet.</div>}
              </div>

              <div className="card">
                <h3 style={{ fontSize: 15, marginBottom: 14, color: COLORS.primary }}>🪑 Seat Information</h3>
                {mySeat ? (
                  <>
                    {[["Hall", mySeat.hall], ["Building", mySeat.building], ["Seat", mySeat.seat], ["Subject", mySeat.subject], ["Exam Date", mySeat.examDate], ["Exam Time", mySeat.time]].map(([l, v]) => (
                      <div key={l} style={{ display: "flex", justifyContent: "space-between", padding: "8px 0", borderBottom: "1px solid #f0ede6", fontSize: 13 }}>
                        <span style={{ color: COLORS.muted, fontWeight: 600, fontSize: 11, textTransform: "uppercase" }}>{l}</span>
                        <span style={{ fontWeight: 600 }}>{v || "—"}</span>
                      </div>
                    ))}
                  </>
                ) : (
                  <div style={{ textAlign: "center", padding: "2rem 0" }}>
                    <div style={{ fontSize: 32, marginBottom: 10 }}>⏳</div>
                    <p style={{ color: COLORS.muted, fontSize: 13 }}>Seating not yet allocated. Check back after the admin publishes the arrangement.</p>
                  </div>
                )}
              </div>
            </div>

            <div style={{ marginTop: 20, display: "flex", gap: 12 }}>
              <button className="btn btn-primary" onClick={() => setShowTicket(true)}>🎫 View Hall Ticket</button>
              <button className="btn btn-outline" onClick={() => setTab("timetable")}>📅 View Timetable</button>
            </div>
          </div>
        )}

        {tab === "timetable" && (
          <div className="fade-in">
            <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Exam Timetable</h1>
            <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Your complete examination schedule</p>
            {myExams.length ? (
              <div style={{ display: "grid", gap: 12 }}>
                {myExams.sort((a, b) => a.date.localeCompare(b.date)).map((e, i) => (
                  <div key={e.id} className="card" style={{ borderLeft: `4px solid ${i % 2 === 0 ? COLORS.primary : COLORS.accent}`, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                    <div>
                      <div style={{ fontWeight: 700, fontSize: 16 }}>{e.subject}</div>
                      <div style={{ fontSize: 13, color: COLORS.muted, marginTop: 3 }}>{e.branch} · Semester {e.semester}</div>
                    </div>
                    <div style={{ textAlign: "right" }}>
                      <div style={{ fontWeight: 600, fontSize: 15 }}>{e.date}</div>
                      <div style={{ fontSize: 13, color: COLORS.muted }}>{e.time} · {e.duration}</div>
                    </div>
                  </div>
                ))}
              </div>
            ) : <div className="card" style={{ textAlign: "center", padding: "3rem", color: COLORS.muted }}>No exams scheduled.</div>}
          </div>
        )}

        {tab === "hallticket" && (
          <div className="fade-in">
            <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>Hall Ticket</h1>
            <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Your official examination hall ticket</p>
            <div style={{ maxWidth: 700 }}>
              <HallTicketInline student={{ ...student, ...(mySeat || {}) }} exams={myExams} />
              <div style={{ marginTop: 16 }}>
                <button className="btn btn-primary" onClick={() => window.print()}>🖨️ Print Hall Ticket</button>
              </div>
            </div>
          </div>
        )}

        {tab === "seating" && (
          <div className="fade-in">
            <h1 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 6 }}>My Seat Details</h1>
            <p style={{ color: COLORS.muted, marginBottom: 24, fontSize: 14 }}>Your allocated examination seat</p>
            {mySeat ? (
              <div className="card" style={{ maxWidth: 500 }}>
                <div style={{ textAlign: "center", marginBottom: 24 }}>
                  <div style={{ width: 80, height: 80, borderRadius: 12, background: COLORS.primary, color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 28, fontWeight: 700, margin: "0 auto 12px", fontFamily: "'Playfair Display', serif" }}>
                    {mySeat.seat}
                  </div>
                  <div style={{ fontWeight: 700, fontSize: 18, color: COLORS.primary }}>Seat {mySeat.seat}</div>
                  <div style={{ fontSize: 14, color: COLORS.muted }}>{mySeat.hall} · {mySeat.building}</div>
                </div>
                {[["BT ID", mySeat.bt_id], ["Name", mySeat.name], ["Hall", mySeat.hall], ["Building", mySeat.building], ["Subject", mySeat.subject], ["Exam Date", mySeat.examDate], ["Exam Time", mySeat.time]].map(([l, v]) => (
                  <div key={l} style={{ display: "flex", justifyContent: "space-between", padding: "10px 0", borderBottom: "1px solid #f0ede6", fontSize: 14 }}>
                    <span style={{ color: COLORS.muted, fontWeight: 600, fontSize: 12, textTransform: "uppercase" }}>{l}</span>
                    <span style={{ fontWeight: 600 }}>{v || "—"}</span>
                  </div>
                ))}
              </div>
            ) : (
              <div className="card" style={{ textAlign: "center", padding: "3rem" }}>
                <div style={{ fontSize: 40, marginBottom: 12 }}>⏳</div>
                <p style={{ color: COLORS.muted }}>Seat not yet allocated. Please check back after the admin publishes the seating arrangement.</p>
              </div>
            )}
          </div>
        )}
      </div>

      {showTicket && <HallTicket student={{ ...student, ...(mySeat || {}) }} exams={myExams} onClose={() => setShowTicket(false)} />}
    </div>
  );
}

function HallTicketInline({ student, exams }) {
  return (
    <div className="hall-ticket">
      <div className="ht-header">
        <div style={{ fontFamily: "'Playfair Display', serif", fontWeight: 700, fontSize: 20, marginBottom: 4 }}>🎓 Examination Hall Ticket</div>
        <div style={{ fontSize: 13, opacity: 0.85 }}>Government Engineering College — Autumn Semester 2024</div>
      </div>
      <div className="ht-body">
        {[["Student Name", student.name], ["BT ID / Roll No.", student.bt_id], ["Branch", student.branch], ["Semester", student.semester], ["Exam Hall", student.hall || "To be announced"], ["Seat Number", student.seat || "To be announced"], ["Building", student.building || "—"]].map(([l, v]) => (
          <div key={l} className="ht-field">
            <span className="ht-label">{l}</span>
            <span className="ht-value">{v || "—"}</span>
          </div>
        ))}
        {exams.length > 0 && (
          <div style={{ marginTop: 16 }}>
            <div style={{ fontWeight: 700, fontSize: 12, color: COLORS.primary, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 10 }}>📅 Exam Schedule</div>
            {exams.map(e => (
              <div key={e.id} style={{ display: "flex", justifyContent: "space-between", padding: "7px 0", borderBottom: "1px solid #f0ede6", fontSize: 13 }}>
                <span style={{ fontWeight: 600 }}>{e.subject}</span>
                <span style={{ color: COLORS.muted }}>{e.date} · {e.time}</span>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

// ─── Login Page ───────────────────────────────────────────────────────────────

function LoginPage({ onLogin, students }) {
  const [mode, setMode] = useState("choose");
  const [btId, setBtId] = useState("");
  const [adminPass, setAdminPass] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);

  const loginStudent = () => {
    setError("");
    if (!btId.trim()) { setError("Please enter your BT ID / Roll Number."); return; }
    setLoading(true);
    setTimeout(() => {
      const student = students.find(s => s.bt_id.toLowerCase() === btId.trim().toLowerCase());
      if (student) {
        onLogin("student", student);
      } else {
        setError(`No student found with BT ID "${btId}". Please check with your admin if student data has been uploaded.`);
      }
      setLoading(false);
    }, 500);
  };

  const loginAdmin = () => {
    setError("");
    if (adminPass === "admin123" || adminPass === "admin") {
      onLogin("admin", null);
    } else {
      setError("Incorrect password. (Hint: try 'admin123')");
    }
  };

  return (
    <div style={{ minHeight: "100vh", background: COLORS.bg, display: "flex", alignItems: "stretch" }}>
      <div style={{ width: "45%", background: COLORS.primary, padding: "60px 56px", display: "flex", flexDirection: "column", justifyContent: "center" }}>
        <div style={{ fontFamily: "'Playfair Display', serif", fontSize: 42, fontWeight: 700, color: "#fff", lineHeight: 1.1, marginBottom: 20 }}>
          ExamSeat
        </div>
        <div style={{ fontFamily: "'Playfair Display', serif", fontSize: 22, color: "rgba(255,255,255,0.7)", marginBottom: 32 }}>
          Examination Seating Management System
        </div>
        <div style={{ color: "rgba(255,255,255,0.6)", fontSize: 14, lineHeight: 1.9 }}>
          ✦ Automated seat allocation across halls<br />
          ✦ Student & admin portals<br />
          ✦ Hall ticket generation & printing<br />
          ✦ Absentee tracking & reports<br />
          ✦ Import via CSV, Excel, JSON & more<br />
          ✦ Invigilator duty roster
        </div>
        <div style={{ marginTop: 48, padding: 20, background: "rgba(255,255,255,0.08)", borderRadius: 12, color: "rgba(255,255,255,0.7)", fontSize: 13, lineHeight: 1.8 }}>
          <div style={{ fontWeight: 700, color: "#fff", marginBottom: 6 }}>🧪 Demo Credentials</div>
          <div><strong style={{ color: COLORS.accent }}>Admin:</strong> password = <code>admin123</code></div>
          <div><strong style={{ color: COLORS.accent }}>Student:</strong> BT ID = <code>BT21CS001</code></div>
          <div style={{ fontSize: 11, marginTop: 8, opacity: 0.7 }}>(or upload your own student file in Admin → Upload)</div>
        </div>
      </div>

      <div style={{ flex: 1, display: "flex", alignItems: "center", justifyContent: "center", padding: 48 }}>
        <div style={{ width: "100%", maxWidth: 420 }}>
          {mode === "choose" && (
            <div className="fade-in">
              <h2 style={{ fontSize: 26, color: COLORS.primary, marginBottom: 8, fontFamily: "'Playfair Display', serif" }}>Sign In</h2>
              <p style={{ color: COLORS.muted, fontSize: 14, marginBottom: 32 }}>Choose your login type to continue</p>
              <div style={{ display: "grid", gap: 16 }}>
                <button className="card" style={{ cursor: "pointer", border: `1.5px solid ${COLORS.border}`, textAlign: "left", padding: "20px 24px", transition: "all 0.2s" }}
                  onClick={() => setMode("student")}
                  onMouseEnter={e => { e.currentTarget.style.borderColor = COLORS.primary; e.currentTarget.style.boxShadow = "0 4px 16px rgba(26,58,92,0.12)"; }}
                  onMouseLeave={e => { e.currentTarget.style.borderColor = COLORS.border; e.currentTarget.style.boxShadow = ""; }}>
                  <div style={{ fontSize: 28, marginBottom: 10 }}>🎓</div>
                  <div style={{ fontWeight: 700, fontSize: 16, color: COLORS.primary, marginBottom: 4 }}>Student Login</div>
                  <div style={{ fontSize: 13, color: COLORS.muted }}>View your seat, hall ticket, and exam timetable using your BT ID</div>
                </button>
                <button className="card" style={{ cursor: "pointer", border: `1.5px solid ${COLORS.border}`, textAlign: "left", padding: "20px 24px", transition: "all 0.2s" }}
                  onClick={() => setMode("admin")}
                  onMouseEnter={e => { e.currentTarget.style.borderColor = COLORS.accent; e.currentTarget.style.boxShadow = "0 4px 16px rgba(200,146,42,0.12)"; }}
                  onMouseLeave={e => { e.currentTarget.style.borderColor = COLORS.border; e.currentTarget.style.boxShadow = ""; }}>
                  <div style={{ fontSize: 28, marginBottom: 10 }}>⚙️</div>
                  <div style={{ fontWeight: 700, fontSize: 16, color: COLORS.primary, marginBottom: 4 }}>Admin Login</div>
                  <div style={{ fontSize: 13, color: COLORS.muted }}>Manage students, halls, seating allocations, and generate reports</div>
                </button>
              </div>
            </div>
          )}

          {mode === "student" && (
            <div className="fade-in">
              <button style={{ background: "none", border: "none", color: COLORS.muted, cursor: "pointer", fontSize: 13, marginBottom: 20 }} onClick={() => { setMode("choose"); setError(""); }}>← Back</button>
              <div style={{ fontSize: 28, marginBottom: 12 }}>🎓</div>
              <h2 style={{ fontSize: 24, color: COLORS.primary, marginBottom: 4, fontFamily: "'Playfair Display', serif" }}>Student Login</h2>
              <p style={{ color: COLORS.muted, fontSize: 14, marginBottom: 28 }}>Enter your BT ID or Roll Number to sign in</p>
              <div style={{ marginBottom: 16 }}>
                <label className="form-label">BT ID / Roll Number</label>
                <input className="form-input" placeholder="e.g. BT21CS001" value={btId} onChange={e => setBtId(e.target.value)} onKeyDown={e => e.key === "Enter" && loginStudent()} style={{ fontSize: 16 }} />
              </div>
              {error && <div style={{ background: "#fee2e2", border: "1px solid #fca5a5", borderRadius: 8, padding: 12, fontSize: 13, color: COLORS.danger, marginBottom: 16 }}>{error}</div>}
              <button className="btn btn-primary" style={{ width: "100%", padding: "13px", fontSize: 15 }} onClick={loginStudent} disabled={loading}>
                {loading ? "Signing in..." : "Sign In as Student →"}
              </button>
              <div style={{ marginTop: 14, fontSize: 12, color: COLORS.muted, textAlign: "center" }}>Student data must be uploaded by admin first.</div>
            </div>
          )}

          {mode === "admin" && (
            <div className="fade-in">
              <button style={{ background: "none", border: "none", color: COLORS.muted, cursor: "pointer", fontSize: 13, marginBottom: 20 }} onClick={() => { setMode("choose"); setError(""); }}>← Back</button>
              <div style={{ fontSize: 28, marginBottom: 12 }}>⚙️</div>
              <h2 style={{ fontSize: 24, color: COLORS.primary, marginBottom: 4, fontFamily: "'Playfair Display', serif" }}>Admin Login</h2>
              <p style={{ color: COLORS.muted, fontSize: 14, marginBottom: 28 }}>Enter admin password to access the management portal</p>
              <div style={{ marginBottom: 16 }}>
                <label className="form-label">Admin Password</label>
                <input className="form-input" type="password" placeholder="Enter password" value={adminPass} onChange={e => setAdminPass(e.target.value)} onKeyDown={e => e.key === "Enter" && loginAdmin()} style={{ fontSize: 16 }} />
              </div>
              {error && <div style={{ background: "#fee2e2", border: "1px solid #fca5a5", borderRadius: 8, padding: 12, fontSize: 13, color: COLORS.danger, marginBottom: 16 }}>{error}</div>}
              <button className="btn btn-accent" style={{ width: "100%", padding: "13px", fontSize: 15 }} onClick={loginAdmin}>
                Sign In as Admin →
              </button>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

// ─── Root App ─────────────────────────────────────────────────────────────────

function App() {
  const [loggedIn, setLoggedIn] = useState(null);
  const [currentUser, setCurrentUser] = useState(null);

  const [students, setStudents] = useState(DEMO_STUDENTS);
  const [invigilators, setInvigilators] = useState(DEMO_INVIGILATORS);
  const [halls, setHalls] = useState(DEMO_HALLS);
  const [exams, setExams] = useState(DEMO_EXAMS);
  const [allocation, setAllocation] = useState([]);
  const [absentees, setAbsentees] = useState([]);
  const [dbLoading, setDbLoading] = useState(true);
  const [dbError, setDbError] = useState(null);

  useEffect(() => {
    fetch(`${API_BASE}/api/data`)
      .then(res => res.json())
      .then(data => {
        if (data.success) {
          setStudents(data.students || []);
          setInvigilators(data.invigilators || []);
          setHalls(data.halls || []);
          setExams(data.exams || []);
          setAllocation(data.allocation || []);
          setAbsentees(data.absentees || []);
        } else {
          setDbError(data.message || "Failed to load database data");
        }
        setDbLoading(false);
      })
      .catch(err => {
        console.error("Database connection error:", err);
        setDbError("Unable to connect to the backend database. Running in offline preview mode (changes will not be saved).");
        setDbLoading(false);
      });
  }, []);

  const data = {
    students: [students, setStudents],
    invigilators: [invigilators, setInvigilators],
    halls: [halls, setHalls],
    exams: [exams, setExams],
    allocation: [allocation, setAllocation],
    absentees: [absentees, setAbsentees],
  };

  const handleLogin = (role, user) => {
    setLoggedIn(role);
    setCurrentUser(user);
  };

  const handleLogout = () => {
    setLoggedIn(null);
    setCurrentUser(null);
  };

  if (dbLoading) {
    return (
      <div style={{
        minHeight: "100vh",
        background: "var(--bg)",
        display: "flex",
        flexDirection: "column",
        alignItems: "center",
        justifyContent: "center",
        color: "var(--primary)"
      }}>
        <div style={{
          fontSize: 40,
          animation: "spin 2s linear infinite",
          marginBottom: 16
        }}>⏳</div>
        <h2 style={{ fontFamily: "'Playfair Display', serif" }}>Connecting to ExamSeat Database...</h2>
        <p style={{ color: "var(--muted)", marginTop: 8 }}>Preparing modern exam seating portal</p>
        <style dangerouslySetInnerHTML={{__html: `
          @keyframes spin { 0% { transform: rotate(0deg); } 100% { transform: rotate(360deg); } }
        `}} />
      </div>
    );
  }

  return (
    <React.Fragment>
      {dbError && (
        <div style={{
          background: "#fee2e2",
          color: "var(--danger)",
          textAlign: "center",
          padding: "12px 16px",
          fontSize: 13,
          fontWeight: 600,
          borderBottom: "1px solid #fca5a5",
          display: "flex",
          flexDirection: "column",
          alignItems: "center",
          gap: "8px"
        }}>
          <div>⚠️ {dbError}</div>
          <div style={{ display: "flex", gap: "8px", alignItems: "center", flexWrap: "wrap", justifyContent: "center" }}>
            <span style={{ fontSize: "11px", color: "var(--muted)", fontWeight: "bold", textTransform: "uppercase" }}>Backend Server URL:</span>
            <input 
              id="backend-url-input"
              className="form-input" 
              style={{ width: "240px", padding: "4px 8px", fontSize: "12px", height: "26px", display: "inline-block", background: "#fff", border: "1.5px solid var(--border)" }} 
              defaultValue={localStorage.getItem('EXAMSEAT_API_BASE') || (window.location.protocol === 'file:' ? 'http://localhost:3000' : window.location.origin)} 
            />
            <button 
              className="btn btn-primary btn-sm" 
              style={{ padding: "4px 10px", height: "26px", fontSize: "11px", display: "inline-flex", alignItems: "center" }}
              onClick={() => {
                const val = document.getElementById('backend-url-input').value;
                localStorage.setItem('EXAMSEAT_API_BASE', val.trim());
                window.location.reload();
              }}
            >
              Connect & Retry
            </button>
            {localStorage.getItem('EXAMSEAT_API_BASE') && (
              <button 
                className="btn btn-ghost btn-sm" 
                style={{ padding: "4px 10px", height: "26px", fontSize: "11px", display: "inline-flex", alignItems: "center", background: "#fff" }}
                onClick={() => {
                  localStorage.removeItem('EXAMSEAT_API_BASE');
                  window.location.reload();
                }}
              >
                Reset to Default
              </button>
            )}
          </div>
        </div>
      )}
      {!loggedIn && <LoginPage onLogin={handleLogin} students={students} />}
      {loggedIn === "admin" && <AdminDashboard data={data} onLogout={handleLogout} />}
      {loggedIn === "student" && <StudentDashboard student={currentUser} exams={exams} allocation={allocation} onLogout={handleLogout} />}
    </React.Fragment>
  );
}

// Mount the App
const root = ReactDOM.createRoot(document.getElementById('root'));
root.render(<App />);