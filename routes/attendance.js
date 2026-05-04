const express = require("express");
const router = express.Router();
const attendanceController = require("../controllers/attendanceController");

// Show attendance sheet
router.get("/", attendanceController.showAttendanceSheet);

// Export attendance sheet to Excel
router.get("/export", attendanceController.exportAttendanceSheet);

module.exports = router;
