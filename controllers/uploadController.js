const Student = require("../models/Student");
const Classroom = require("../models/Classroom");
const XLSX = require("xlsx");

exports.uploadStudentExcel = async (req, res) => {
  try {
    if (!req.files || !req.files.students) {
      return res.status(400).send("No file uploaded.");
    }
    const file = req.files.students;
    const workbook = XLSX.read(file.data, { type: "buffer" });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const students = XLSX.utils.sheet_to_json(sheet);

    // Save each student to MongoDB
    for (const s of students) {
      await Student.create({
        rollNo: s.rollNo,
        name: s.name,
        subjectCode: s.subjectCode,
        course: s.course
      });
    }
    res.send("Students uploaded!");
  } catch (err) {
    console.error("Student Excel upload error:", err);
    res.status(500).send("Error uploading students");
  }
};

exports.uploadClassroomExcel = async (req, res) => {
  try {
    if (!req.files || !req.files.classrooms) {
      return res.status(400).send("No file uploaded.");
    }
    const file = req.files.classrooms;
    const workbook = XLSX.read(file.data, { type: "buffer" });
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const classrooms = XLSX.utils.sheet_to_json(sheet);

    // Save each classroom to MongoDB
    for (const c of classrooms) {
      await Classroom.create({
        name: c.name,
        rows: c.rows,
        cols: c.cols,
        type: c.type
      });
    }
    res.send("Classrooms uploaded!");
  } catch (err) {
    console.error("Classroom Excel upload error:", err);
    res.status(500).send("Error uploading classrooms");
  }
};