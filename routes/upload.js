const express = require("express");
const router = express.Router();
const path = require("path");
const xlsx = require("xlsx");
const Student = require("../models/Student");
const Classroom = require("../models/Classroom");

router.post("/", async (req, res) => {
  try {
    // 🧠 Check if files exist
    if (!req.files || !req.files.studentsFile || !req.files.classroomsFile) {
      return res.status(400).send("No file uploaded. Please upload both Excel files.");
    }

    const studentsFile = req.files.studentsFile;
    const classroomsFile = req.files.classroomsFile;

    // 🗂 Save temp files
    const uploadPathStudents = path.join(__dirname, "../uploads", studentsFile.name);
    const uploadPathClassrooms = path.join(__dirname, "../uploads", classroomsFile.name);

    await studentsFile.mv(uploadPathStudents);
    await classroomsFile.mv(uploadPathClassrooms);

    // 🧮 Read Excel
    const wbStudents = xlsx.readFile(uploadPathStudents);
    const wbClassrooms = xlsx.readFile(uploadPathClassrooms);

    // Read Excel data
    const studentData = xlsx.utils.sheet_to_json(wbStudents.Sheets[wbStudents.SheetNames[0]]);
    const classroomData = xlsx.utils.sheet_to_json(wbClassrooms.Sheets[wbClassrooms.SheetNames[0]]);

    // Map fields to match your schema
    const mappedStudentData = studentData.map(s => ({
      rollNo: s.Roll_No || "",
      name: s.Name || "",
      subjectCode: s.Subject_Code || "",
      course: s.Course || ""
    }));

    const mappedClassroomData = classroomData.map(c => ({
      name: c.Room_Name || "",
      rows: Number(c.Rows || 0),
      cols: Number(c.Columns || 0),
      type: c.Type || ""
    }));

    // Clear old data and save new
    await Student.deleteMany({});
    await Classroom.deleteMany({});
    await Student.insertMany(mappedStudentData);
    await Classroom.insertMany(mappedClassroomData);

    // Redirect to generate seating plan
    res.redirect("/seating/generate");
  } catch (err) {
    res.status(500).send("Error uploading files");
  }
});

module.exports = router;
