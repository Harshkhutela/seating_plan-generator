const mongoose = require("mongoose");

const studentSchema = new mongoose.Schema({
  rollNo: String,
  name: String,
  subjectCode: String,
  course: String,
});

module.exports = mongoose.model("Student", studentSchema);
