const Student = require("../models/Student");
const Classroom = require("../models/Classroom");
const excel = require('exceljs'); // Add this package

exports.generatePlan = async (req, res) => {
  try {
    const students = await Student.find({});
    const classrooms = await Classroom.find({});

    if (!students.length) return res.status(400).send("No students found.");
    if (!classrooms.length) return res.status(400).send("No classrooms found.");

    // Group students by course and track subject codes
    const courseGroups = {};
    const subjectCodes = {};
    const courseCounts = {};

    students.forEach((s) => {
      if (!courseGroups[s.course]) {
        courseGroups[s.course] = [];
        courseCounts[s.course] = 0;
      }
      courseGroups[s.course].push(s);
      courseCounts[s.course]++;
      
      // Extract subject code (assuming format like "CS101", "CS102")
      const subjectCode = s.course.match(/[A-Z]+/)[0];
      if (!subjectCodes[s.course]) subjectCodes[s.course] = subjectCode;
    });

    Object.keys(courseGroups).forEach((c) => {
      courseGroups[c].sort((a, b) => a.rollNo.localeCompare(b.rollNo));
    });

    const courseList = Object.keys(courseGroups);
    let seatingPlan = {};

    // Create buckets for each course with students (to carry over between classrooms)
    let courseBuckets = {};
    courseList.forEach(course => {
      courseBuckets[course] = [...courseGroups[course]];
    });

    let currentCourseIdx = 0;

    // Process each classroom
    classrooms.forEach((room) => {
      const rows = room.rows;
      const cols = room.cols;
      let grid = Array.from({ length: rows }, () => Array(cols).fill(""));

      let rowIdx = 0;
      let colIdx = 0;

      // Fill grid with students - fill by rows, move to next column if row is full
      while (rowIdx < rows) {
        // Get current course
        const currentCourse = courseList[currentCourseIdx];
        const studentsInCourse = courseBuckets[currentCourse];

        // If this course is empty, move to next course
        if (studentsInCourse.length === 0) {
          currentCourseIdx = (currentCourseIdx + 1) % courseList.length;
          
          // Check if all courses are empty
          const allEmpty = courseList.every(c => courseBuckets[c].length === 0);
          if (allEmpty) break;
          
          continue;
        }

        // Check how many courses still have students
        const coursesWithStudents = courseList.filter(c => courseBuckets[c].length > 0);
        const isLastCourse = coursesWithStudents.length === 1;

        // Fill current row
        for (let c = 0; c < cols && studentsInCourse.length > 0; c++) {
          const student = studentsInCourse.shift();
          grid[rowIdx][c] = student.rollNo;
        }

        // If last course and still has students, skip a column (leave gap in middle)
        if (isLastCourse && studentsInCourse.length > 0) {
          colIdx = 0; // Reset column
          rowIdx++; // Move to next row
          // Skip one entire row for spacing
          if (rowIdx < rows) {
            rowIdx++; // Leave this row empty
          }
        } else {
          colIdx = 0;
          rowIdx++;
        }

        // Move to next course for next row (rotation)
        currentCourseIdx = (currentCourseIdx + 1) % courseList.length;
      }

      seatingPlan[room.name] = grid;
    });

    req.session.seatingPlan = seatingPlan;
    req.session.courseCounts = courseCounts;
    req.session.students = students; // Store students in session
    res.redirect("/seating");
  } catch (err) {
    console.error("Error generating seating plan:", err);
    res.status(500).send("Error generating seating plan: " + err.message);
  }
};

exports.showPlan = async (req, res) => {
  try {
    const seatingPlan = req.session.seatingPlan || {};
    const courseCounts = req.session.courseCounts || {};
    const students = req.session.students || await Student.find({});
    res.render("seating", { seatingPlan, students, courseCounts });
  } catch (err) {
    res.status(500).send("Error displaying seating plan: " + err.message);
  }
};

exports.exportToExcel = async (req, res) => {
  try {
    const seatingPlan = req.session.seatingPlan;
    const students = req.session.students || await Student.find({});

    if (!seatingPlan || Object.keys(seatingPlan).length === 0) {
      return res.status(400).send("No seating plan available. Please generate one first.");
    }

    const workbook = new excel.Workbook();

    // Define color mapping for courses
    const courseColors = {
      'B.TECH-CE(3RD)': 'FFCCCC', // Light pink
      'B.TECH-CE(5TH)': 'CCFFAA', // Light green
      'B.TECH-CE(1ST)': 'AACCFF'  // Light blue
    };

    // Add summary worksheet first
    const summarySheet = workbook.addWorksheet('Summary', { tabColor: 'FF0000' });
    summarySheet.columns = [
      { header: 'Classroom', key: 'classroom', width: 25 },
      { header: 'Total Students', key: 'total', width: 18 }
    ];

    // Style summary header
    summarySheet.getRow(1).font = { bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
    summarySheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF667EEA' }
    };
    summarySheet.getRow(1).alignment = { horizontal: 'center', vertical: 'center' };

    // Add summary data
    let summaryRowIdx = 2;
    for (const [roomName, grid] of Object.entries(seatingPlan)) {
      let totalStudents = 0;
      grid.forEach(row => {
        row.forEach(seat => {
          if (seat) totalStudents++;
        });
      });
      summarySheet.addRow({
        classroom: roomName,
        total: totalStudents
      });
      const summaryRow = summarySheet.getRow(summaryRowIdx);
      summaryRow.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFF5F5FA' }
      };
      summaryRow.alignment = { horizontal: 'center', vertical: 'center' };
      summaryRowIdx++;
    }

    // Add detailed worksheets for each classroom
    for (const [roomName, grid] of Object.entries(seatingPlan)) {
      const worksheet = workbook.addWorksheet(roomName.substring(0, 31)); // Excel sheet name limit

      // Add title
      worksheet.mergeCells('A1:H1');
      const titleCell = worksheet.getCell('A1');
      titleCell.value = roomName + ' - Seating Plan';
      titleCell.font = { bold: true, size: 14, color: { argb: 'FFFFFFFF' } };
      titleCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF667EEA' }
      };
      titleCell.alignment = { horizontal: 'center', vertical: 'center' };
      worksheet.getRow(1).height = 25;

      // Add empty row for spacing
      worksheet.addRow([]);

      // Create table with headers
      const headers = ['Seat'];
      for (let i = 0; i < grid.length; i++) {
        headers.push(`Row ${i + 1}`);
      }

      worksheet.addRow(headers);
      const headerRow = worksheet.getRow(3);
      headerRow.font = { bold: true, size: 11, color: { argb: 'FFFFFFFF' } };
      headerRow.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FF667EEA' }
      };
      headerRow.alignment = { horizontal: 'center', vertical: 'center' };

      // Determine max columns (seats per row)
      let maxCols = 0;
      grid.forEach(row => {
        if (row.length > maxCols) maxCols = row.length;
      });

      // Add seating data
      let dataRowIdx = 4;
      for (let colIdx = 0; colIdx < maxCols; colIdx++) {
        const rowData = [`Seat ${colIdx + 1}`];
        
        for (let rowIdx = 0; rowIdx < grid.length; rowIdx++) {
          const seat = grid[rowIdx][colIdx] || '';
          rowData.push(seat);
        }

        worksheet.addRow(rowData);
        const dataRow = worksheet.getRow(dataRowIdx);
        dataRow.alignment = { horizontal: 'center', vertical: 'center' };
        dataRow.height = 20;

        // Color code based on course
        for (let c = 1; c <= rowData.length; c++) {
          const cell = dataRow.getCell(c);
          const value = rowData[c - 1];
          
          if (c === 1) {
            // Seat column styling
            cell.value = value;
            cell.font = { bold: true, color: { argb: 'FF667EEA' } };
            cell.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: 'FFF5F5F5' }
            };
          } else if (value) {
            // Find student and apply course color
            cell.value = value;
            const student = students.find(s => s.rollNo === value);
            if (student && courseColors[student.course]) {
              cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FF' + courseColors[student.course] }
              };
              cell.font = { bold: true, size: 10 };
            } else {
              cell.fill = {
                type: 'pattern',
                pattern: 'solid',
                fgColor: { argb: 'FFFFFFFF' }
              };
              cell.font = { bold: true };
            }
          } else {
            // Empty seat
            cell.value = '—';
            cell.fill = {
              type: 'pattern',
              pattern: 'solid',
              fgColor: { argb: 'FFF0F0F0' }
            };
            cell.font = { italic: true, color: { argb: 'FFCCCCCC' } };
          }
        }

        dataRowIdx++;
      }

      // Set column widths
      worksheet.columns.forEach((col, idx) => {
        if (idx === 0) {
          col.width = 15;
        } else {
          col.width = 16;
        }
      });

      // Add legend at the bottom
      const legendRowIdx = dataRowIdx + 2;
      worksheet.mergeCells(`A${legendRowIdx}:B${legendRowIdx}`);
      const legendTitle = worksheet.getCell(`A${legendRowIdx}`);
      legendTitle.value = 'Legend';
      legendTitle.font = { bold: true, size: 11, color: { argb: 'FF667EEA' } };

      let legendIdx = legendRowIdx + 1;
      for (const [course, color] of Object.entries(courseColors)) {
        worksheet.mergeCells(`A${legendIdx}:B${legendIdx}`);
        const cell = worksheet.getCell(`A${legendIdx}`);
        cell.value = course;
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FF' + color }
        };
        cell.font = { bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'center' };
        legendIdx++;
      }
    }

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename=seating-plan.xlsx');

    await workbook.xlsx.write(res);
    res.end();
  } catch (err) {
    console.error("Export error:", err);
    res.status(500).send("Error exporting to Excel: " + err.message);
  }
};