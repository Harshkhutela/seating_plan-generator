const Student = require("../models/Student");
const excel = require('exceljs');

exports.showAttendanceSheet = async (req, res) => {
  try {
    const seatingPlan = req.session.seatingPlan || {};
    const students = req.session.students || await Student.find({});
    const selectedCourse = req.query.course || null;

    if (!seatingPlan || Object.keys(seatingPlan).length === 0) {
      return res.redirect('/');
    }

    // Get all unique courses
    const allCourses = [...new Set(students.map(s => s.course).filter(c => c))];

    // Organize students by classroom and course
    const classroomStudents = {};
    
    Object.entries(seatingPlan).forEach(([roomName, grid]) => {
      // Get unique students in this classroom
      const studentsInRoom = new Set();
      grid.forEach(row => {
        row.forEach(seat => {
          if (seat) studentsInRoom.add(seat);
        });
      });

      // Get student details, optionally filter by course
      let classroomList = students
        .filter(s => studentsInRoom.has(s.rollNo))
        .sort((a, b) => a.rollNo.localeCompare(b.rollNo));
      
      // Filter by selected course if specified
      if (selectedCourse) {
        classroomList = classroomList.filter(s => s.course === selectedCourse);
      }
      
      classroomStudents[roomName] = classroomList;
    });

    res.render("attendanceSheet", { seatingPlan, classroomStudents, students, allCourses, selectedCourse });
  } catch (err) {
    console.error("Error showing attendance sheet:", err);
    res.status(500).send("Error loading attendance sheet: " + err.message);
  }
};

exports.exportAttendanceSheet = async (req, res) => {
  try {
    const seatingPlan = req.session.seatingPlan;
    const students = req.session.students || await Student.find({});
    const selectedCourse = req.query.course || null;

    if (!seatingPlan || Object.keys(seatingPlan).length === 0) {
      return res.status(400).send("No seating plan available.");
    }

    const workbook = new excel.Workbook();

    // Add summary sheet first
    const summarySheet = workbook.addWorksheet('Attendance Summary', { tabColor: 'FF0000' });
    summarySheet.columns = [
      { header: 'Classroom', key: 'classroom', width: 25 },
      { header: 'Total Students', key: 'total', width: 18 }
    ];

    let rowIdx = 1;

    // Add course header if filtered
    if (selectedCourse) {
      summarySheet.mergeCells(`A${rowIdx}:B${rowIdx}`);
      const titleCell = summarySheet.getCell(`A${rowIdx}`);
      titleCell.value = 'Course: ' + selectedCourse;
      titleCell.font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
      titleCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF764BA2' }
      };
      titleCell.alignment = { horizontal: 'center', vertical: 'center' };
      summarySheet.getRow(rowIdx).height = 20;
      rowIdx++;
      rowIdx++; // Skip blank row
    }

    // Add headers
    summarySheet.getRow(rowIdx).values = ['Classroom', 'Total Students'];
    summarySheet.getRow(rowIdx).font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
    summarySheet.getRow(rowIdx).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF667EEA' }
    };
    summarySheet.getRow(rowIdx).alignment = { horizontal: 'center', vertical: 'center' };
    rowIdx++;

    let totalAllStudents = 0;

    // Add summary data for each classroom
    for (const [roomName, grid] of Object.entries(seatingPlan)) {
      const studentsInRoom = new Set();
      grid.forEach(row => {
        row.forEach(seat => {
          if (seat) studentsInRoom.add(seat);
        });
      });

      let filteredStudents = students.filter(s => studentsInRoom.has(s.rollNo));
      
      // Filter by course if specified
      if (selectedCourse) {
        filteredStudents = filteredStudents.filter(s => s.course === selectedCourse);
      }
      
      const totalStudents = filteredStudents.length;
      totalAllStudents += totalStudents;

      summarySheet.getRow(rowIdx).values = [roomName, totalStudents];
      summarySheet.getRow(rowIdx).alignment = { horizontal: 'center', vertical: 'center' };
      summarySheet.getRow(rowIdx).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFF5F5FA' }
      };
      rowIdx++;
    }

    // Add total row
    summarySheet.mergeCells(`A${rowIdx}:A${rowIdx}`);
    summarySheet.getRow(rowIdx).values = ['TOTAL', totalAllStudents];
    summarySheet.getRow(rowIdx).font = { bold: true, size: 12 };
    summarySheet.getRow(rowIdx).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE8E8E8' }
    };
    summarySheet.getRow(rowIdx).alignment = { horizontal: 'center', vertical: 'center' };

    // Add detailed sheets for each classroom
    for (const [roomName, grid] of Object.entries(seatingPlan)) {
      const worksheet = workbook.addWorksheet(roomName.substring(0, 31));

      // Add title
      worksheet.mergeCells('A1:D1');
      const titleCell = worksheet.getCell('A1');
      titleCell.value = roomName + ' - Attendance Sheet';
      titleCell.font = { bold: true, size: 14, color: { argb: 'FFFFFFFF' } };
      titleCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF667EEA' }
      };
      titleCell.alignment = { horizontal: 'center', vertical: 'center' };
      worksheet.getRow(1).height = 25;

      worksheet.addRow([]);

      // Headers
      worksheet.addRow(['S.No', 'Roll No', 'Name', 'Course']);
      const headerRow = worksheet.getRow(3);
      headerRow.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
      headerRow.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF667EEA' }
      };
      headerRow.alignment = { horizontal: 'center', vertical: 'center' };

      // Get students in this classroom
      const studentsInRoom = new Set();
      grid.forEach(row => {
        row.forEach(seat => {
          if (seat) studentsInRoom.add(seat);
        });
      });

      let dataRowIdx = 4;
      let serNo = 1;

      let studentsArray = students
        .filter(s => studentsInRoom.has(s.rollNo))
        .sort((a, b) => a.rollNo.localeCompare(b.rollNo));
      
      // Filter by selected course if specified
      if (selectedCourse) {
        studentsArray = studentsArray.filter(s => s.course === selectedCourse);
      }

      studentsArray.forEach(student => {
        worksheet.addRow([
          serNo,
          student.rollNo,
          student.name,
          student.course
        ]);

        const dataRow = worksheet.getRow(dataRowIdx);
        dataRow.alignment = { horizontal: 'center', vertical: 'center' };
        dataRow.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFFFFFF' }
        };

        // Alternate row colors
        if (serNo % 2 === 0) {
          dataRow.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: 'FFF5F5FA' }
          };
        }

        dataRowIdx++;
        serNo++;
      });

      // Set column widths
      worksheet.columns.forEach((col, idx) => {
        if (idx === 0) col.width = 8;
        else if (idx === 1) col.width = 15;
        else if (idx === 2) col.width = 25;
        else col.width = 20;
      });

      // Add blank row for writing attendance
      worksheet.addRow([]);
      worksheet.addRow(['Checked By:', '_______________', 'Date:', '_______________']);
    }

    // Set filename based on course filter
    let filename = 'attendance-sheet.xlsx';
    if (selectedCourse) {
      filename = `attendance-sheet-${selectedCourse.replace(/\s+/g, '-')}.xlsx`;
    }

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=${filename}`);

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error("Export error:", err);
    res.status(500).send("Error exporting attendance sheet: " + err.message);
  }
};
