const express = require('express');
const cors = require('cors');
const path = require('path');
const fs = require('fs');
const sqlite3 = require('sqlite3').verbose();

const app = express();
const PORT = process.env.PORT || 3000;

// Middleware
app.use(cors());
app.use(express.json({ limit: '50mb' }));
app.use(express.urlencoded({ limit: '50mb', extended: true }));

// Serve static files from root directory
app.use(express.static(__dirname));

// Database path
const dbPath = path.join(__dirname, 'exam_database.db');
const db = new sqlite3.Database(dbPath);

// Wrapped db operations for clean async/await
const dbRun = (query, params = []) => {
  return new Promise((resolve, reject) => {
    db.run(query, params, function (err) {
      if (err) reject(err);
      else resolve(this);
    });
  });
};

const dbAll = (query, params = []) => {
  return new Promise((resolve, reject) => {
    db.all(query, params, (err, rows) => {
      if (err) reject(err);
      else resolve(rows);
    });
  });
};

const dbGet = (query, params = []) => {
  return new Promise((resolve, reject) => {
    db.get(query, params, (err, row) => {
      if (err) reject(err);
      else resolve(row);
    });
  });
};

// Demo datasets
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

// Initialize Database Schema
async function initDb() {
  try {
    await dbRun(`CREATE TABLE IF NOT EXISTS students (
      bt_id TEXT PRIMARY KEY,
      name TEXT,
      email TEXT,
      branch TEXT,
      semester TEXT,
      subject TEXT,
      phone TEXT
    )`);

    await dbRun(`CREATE TABLE IF NOT EXISTS invigilators (
      id TEXT PRIMARY KEY,
      name TEXT,
      department TEXT,
      email TEXT,
      phone TEXT,
      designation TEXT
    )`);

    await dbRun(`CREATE TABLE IF NOT EXISTS halls (
      id TEXT PRIMARY KEY,
      name TEXT,
      building TEXT,
      floor TEXT,
      rows INTEGER,
      cols INTEGER,
      capacity INTEGER
    )`);

    await dbRun(`CREATE TABLE IF NOT EXISTS exams (
      id TEXT PRIMARY KEY,
      subject TEXT,
      date TEXT,
      time TEXT,
      duration TEXT,
      branch TEXT,
      semester TEXT
    )`);

    await dbRun(`CREATE TABLE IF NOT EXISTS allocations (
      student_id TEXT,
      hall_id TEXT,
      seat TEXT,
      row INTEGER,
      col INTEGER,
      exam_id TEXT,
      subject TEXT,
      exam_date TEXT,
      time TEXT,
      PRIMARY KEY (student_id, exam_id)
    )`);

    await dbRun(`CREATE TABLE IF NOT EXISTS absentees (
      student_id TEXT PRIMARY KEY
    )`);

    // Check if students table is empty, if so populate default demo data
    const studentCount = await dbGet(`SELECT COUNT(*) as count FROM students`);
    if (studentCount.count === 0) {
      console.log('Database empty. Initializing with default demo data...');
      await resetToDemoData();
    } else {
      console.log('Database already initialized.');
    }
  } catch (err) {
    console.error('Database initialization error:', err);
  }
}

// Helper to reset to demo data
async function resetToDemoData() {
  // Clear tables
  await dbRun(`DELETE FROM students`);
  await dbRun(`DELETE FROM invigilators`);
  await dbRun(`DELETE FROM halls`);
  await dbRun(`DELETE FROM exams`);
  await dbRun(`DELETE FROM allocations`);
  await dbRun(`DELETE FROM absentees`);

  // Insert students
  for (const s of DEMO_STUDENTS) {
    await dbRun(
      `INSERT INTO students (bt_id, name, email, branch, semester, subject, phone) VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [s.bt_id, s.name, s.email, s.branch, s.semester, s.subject, s.phone]
    );
  }

  // Insert invigilators
  for (const i of DEMO_INVIGILATORS) {
    await dbRun(
      `INSERT INTO invigilators (id, name, department, email, phone, designation) VALUES (?, ?, ?, ?, ?, ?)`,
      [i.id, i.name, i.department, i.email, i.phone, i.designation]
    );
  }

  // Insert halls
  for (const h of DEMO_HALLS) {
    await dbRun(
      `INSERT INTO halls (id, name, building, floor, rows, cols, capacity) VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [h.id, h.name, h.building, h.floor, h.rows, h.cols, h.capacity]
    );
  }

  // Insert exams
  for (const e of DEMO_EXAMS) {
    await dbRun(
      `INSERT INTO exams (id, subject, date, time, duration, branch, semester) VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [e.id, e.subject, e.date, e.time, e.duration, e.branch, e.semester]
    );
  }
}

// API Endpoints

// 1. GET /api/data - Get all datasets grouped for initial frontend render
app.get('/api/data', async (req, res) => {
  try {
    const students = await dbAll(`SELECT * FROM students`);
    const invigilators = await dbAll(`SELECT * FROM invigilators`);
    const halls = await dbAll(`SELECT * FROM halls`);
    const exams = await dbAll(`SELECT * FROM exams`);
    const absData = await dbAll(`SELECT student_id FROM absentees`);
    const absentees = absData.map(a => a.student_id);

    const allocs = await dbAll(`
      SELECT a.*, s.name, s.email, s.branch, s.semester, s.phone
      FROM allocations a
      JOIN students s ON a.student_id = s.bt_id
    `);

    // Group allocations by hall
    const allocation = [];
    for (const hall of halls) {
      const hallStudents = allocs
        .filter(a => a.hall_id === hall.id)
        .map(a => ({
          bt_id: a.student_id,
          name: a.name,
          email: a.email,
          branch: a.branch,
          semester: a.semester,
          subject: a.subject, // Seating-specific subject (exam subject)
          phone: a.phone,
          hall: hall.name,
          hallId: hall.id,
          building: hall.building,
          seat: a.seat,
          row: a.row,
          col: a.col,
          examDate: a.exam_date,
          time: a.time,
          examId: a.exam_id
        }));
      allocation.push({ hall, students: hallStudents });
    }

    res.json({
      success: true,
      students,
      invigilators,
      halls,
      exams,
      allocation,
      absentees
    });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 2. POST /api/students - Bulk save/upload students
app.post('/api/students', async (req, res) => {
  try {
    const studentsList = Array.isArray(req.body) ? req.body : req.body.students;
    if (!studentsList || !Array.isArray(studentsList)) {
      return res.status(400).json({ success: false, message: 'Invalid students data format. Expected array.' });
    }

    // Begin database transaction for speed and safety
    await dbRun('BEGIN TRANSACTION');
    try {
      await dbRun(`DELETE FROM students`);
      // Also clear allocations/absentees as student set changed
      await dbRun(`DELETE FROM allocations`);
      await dbRun(`DELETE FROM absentees`);

      for (const s of studentsList) {
        if (!s.bt_id) continue;
        await dbRun(
          `INSERT INTO students (bt_id, name, email, branch, semester, subject, phone) VALUES (?, ?, ?, ?, ?, ?, ?)`,
          [s.bt_id, s.name || '', s.email || '', s.branch || '', s.semester || '', s.subject || '', s.phone || '']
        );
      }
      await dbRun('COMMIT');
      res.json({ success: true, message: `Successfully imported ${studentsList.length} students` });
    } catch (transactionErr) {
      await dbRun('ROLLBACK');
      throw transactionErr;
    }
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 3. POST /api/invigilators - Bulk save/upload invigilators
app.post('/api/invigilators', async (req, res) => {
  try {
    const invList = Array.isArray(req.body) ? req.body : req.body.invigilators;
    if (!invList || !Array.isArray(invList)) {
      return res.status(400).json({ success: false, message: 'Invalid invigilator data format. Expected array.' });
    }

    await dbRun('BEGIN TRANSACTION');
    try {
      await dbRun(`DELETE FROM invigilators`);
      for (const i of invList) {
        if (!i.name) continue;
        const id = i.id || 'FAC' + Math.random().toString(36).substring(2, 9).toUpperCase();
        await dbRun(
          `INSERT INTO invigilators (id, name, department, email, phone, designation) VALUES (?, ?, ?, ?, ?, ?)`,
          [id, i.name, i.department || '', i.email || '', i.phone || '', i.designation || '']
        );
      }
      await dbRun('COMMIT');
      res.json({ success: true, message: `Successfully imported ${invList.length} invigilators` });
    } catch (transactionErr) {
      await dbRun('ROLLBACK');
      throw transactionErr;
    }
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 4. POST /api/halls - Add new hall
app.post('/api/halls', async (req, res) => {
  try {
    const h = req.body;
    if (!h.name || !h.building) {
      return res.status(400).json({ success: false, message: 'Hall name and building are required.' });
    }
    const id = h.id || 'H' + Date.now();
    const rows = h.rows || 4;
    const cols = h.cols || 6;
    const capacity = h.capacity || (rows * cols);
    const floor = h.floor || 'Ground Floor';

    await dbRun(
      `INSERT INTO halls (id, name, building, floor, rows, cols, capacity) VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [id, h.name, h.building, floor, rows, cols, capacity]
    );

    const savedHall = await dbGet(`SELECT * FROM halls WHERE id = ?`, [id]);
    res.json({ success: true, hall: savedHall });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 5. DELETE /api/halls/:id - Remove a hall
app.delete('/api/halls/:id', async (req, res) => {
  try {
    const { id } = req.params;
    await dbRun(`DELETE FROM halls WHERE id = ?`, [id]);
    await dbRun(`DELETE FROM allocations WHERE hall_id = ?`, [id]);
    res.json({ success: true, message: `Hall ${id} and its allocations deleted` });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 6. POST /api/exams - Add new exam
app.post('/api/exams', async (req, res) => {
  try {
    const e = req.body;
    if (!e.subject || !e.date) {
      return res.status(400).json({ success: false, message: 'Exam subject and date are required.' });
    }
    const id = e.id || 'E' + Date.now();
    const time = e.time || '10:00 AM';
    const duration = e.duration || '3 Hours';
    const branch = e.branch || '';
    const semester = e.semester || '';

    await dbRun(
      `INSERT INTO exams (id, subject, date, time, duration, branch, semester) VALUES (?, ?, ?, ?, ?, ?, ?)`,
      [id, e.subject, e.date, time, duration, branch, semester]
    );

    const savedExam = await dbGet(`SELECT * FROM exams WHERE id = ?`, [id]);
    res.json({ success: true, exam: savedExam });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 7. DELETE /api/exams/:id - Delete an exam
app.delete('/api/exams/:id', async (req, res) => {
  try {
    const { id } = req.params;
    await dbRun(`DELETE FROM exams WHERE id = ?`, [id]);
    // Optionally delete allocations tied to this exam
    await dbRun(`DELETE FROM allocations WHERE exam_id = ?`, [id]);
    res.json({ success: true, message: `Exam ${id} deleted` });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 8. POST /api/allocation - Save generated seating allocation
app.post('/api/allocation', async (req, res) => {
  try {
    const { allocation, examId } = req.body;
    if (!allocation || !Array.isArray(allocation)) {
      return res.status(400).json({ success: false, message: 'Invalid allocation data. Expected array.' });
    }

    await dbRun('BEGIN TRANSACTION');
    try {
      if (examId) {
        // If an exam ID was passed, clear allocations only for that exam
        await dbRun(`DELETE FROM allocations WHERE exam_id = ?`, [examId]);
      } else {
        // Otherwise, clear all allocations
        await dbRun(`DELETE FROM allocations`);
      }

      for (const group of allocation) {
        const hallId = group.hall.id;
        for (const s of group.students) {
          await dbRun(
            `INSERT OR REPLACE INTO allocations (student_id, hall_id, seat, row, col, exam_id, subject, exam_date, time) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
            [
              s.bt_id,
              hallId,
              s.seat,
              s.row,
              s.col,
              s.examId || examId || 'all',
              s.subject || '',
              s.examDate || '',
              s.time || '10:00 AM'
            ]
          );
        }
      }

      await dbRun('COMMIT');
      res.json({ success: true, message: 'Seating allocation saved successfully' });
    } catch (transactionErr) {
      await dbRun('ROLLBACK');
      throw transactionErr;
    }
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 9. POST /api/absentees/toggle - Toggle absentee status
app.post('/api/absentees/toggle', async (req, res) => {
  try {
    const { student_id } = req.body;
    if (!student_id) {
      return res.status(400).json({ success: false, message: 'student_id is required' });
    }

    const exists = await dbGet(`SELECT 1 FROM absentees WHERE student_id = ?`, [student_id]);
    if (exists) {
      await dbRun(`DELETE FROM absentees WHERE student_id = ?`, [student_id]);
    } else {
      await dbRun(`INSERT INTO absentees (student_id) VALUES (?)`, [student_id]);
    }

    const updatedData = await dbAll(`SELECT student_id FROM absentees`);
    const absentees = updatedData.map(a => a.student_id);
    res.json({ success: true, absentees });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// 10. POST /api/reset - Reset Database to original demo data
app.post('/api/reset', async (req, res) => {
  try {
    await resetToDemoData();
    res.json({ success: true, message: 'Database successfully reset to demo data.' });
  } catch (err) {
    res.status(500).json({ success: false, message: err.message });
  }
});

// Start Express App
initDb().then(() => {
  app.listen(PORT, () => {
    console.log(`Server is running at http://localhost:${PORT}`);
  });
});
