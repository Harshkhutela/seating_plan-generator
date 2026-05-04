const mongoose = require("mongoose");

const classroomSchema = new mongoose.Schema({
  name: String,       // e.g. Seminar Hall, Room 101
  rows: Number,
  cols: Number,
  type: String,       // seminar, normal, small
});

module.exports = mongoose.model("Classroom", classroomSchema);
