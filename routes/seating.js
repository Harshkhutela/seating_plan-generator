const express = require("express");
const router = express.Router();
const seatingController = require("../controllers/seatingController");

// Show the seating plan (GET /seating)
router.get("/", seatingController.showPlan);

// Generate the seating plan (GET /seating/generate)
router.get("/generate", seatingController.generatePlan);

// Export seating plan to Excel (GET /seating/export)
router.get("/export", seatingController.exportToExcel);

module.exports = router;
