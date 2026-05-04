const express = require("express");
const mongoose = require("mongoose");
const path = require("path");
const bodyParser = require("body-parser");
const fileUpload = require("express-fileupload");
const expressLayouts = require("express-ejs-layouts");
const session = require("express-session");
require("dotenv").config(); // <-- Load .env first

console.log("Starting server from:", __dirname);

// Initialize express
const app = express();

// 🔹 MongoDB Connection
mongoose.connect(process.env.MONGO_URI)
  .then(() => console.log("✅ MongoDB connected"))
  .catch(err => console.log("❌ DB Error:", err));

// Middleware
app.use(bodyParser.urlencoded({ extended: true }));
app.use(fileUpload());
app.use(express.static(path.join(__dirname, "public")));

// Session middleware
app.use(session({
  secret: "your_secret_key",
  resave: false,
  saveUninitialized: true
}));

// 🔹 EJS + Layout Setup
app.use(expressLayouts);
app.set("view engine", "ejs");
app.set("views", path.join(__dirname, "views"));
app.set("layout", "layouts/boilerplate");

// 🔹 Routes
const indexRoutes = require("./routes/index");
const uploadRoutes = require("./routes/upload");
const seatingRoutes = require("./routes/seating");
const attendanceRoutes = require("./routes/attendance");

app.use("/", indexRoutes);
app.use("/upload", uploadRoutes);
app.use("/seating", seatingRoutes);
app.use("/attendance", attendanceRoutes);

// 🔹 Start Server
const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`🚀 Server running on port ${PORT}`));
