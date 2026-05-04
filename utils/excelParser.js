const xlsx = require("xlsx");

module.exports = async function (file) {
  const workbook = xlsx.read(file.data, { type: "buffer" });
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const jsonData = xlsx.utils.sheet_to_json(sheet);

  // Expect Excel format: RollNo, Name, SubjectCode, Course
  return jsonData.map(row => ({
    rollNo: row.RollNo,
    name: row.Name,
    subjectCode: row.SubjectCode,
    course: row.Course,
  }));
};
