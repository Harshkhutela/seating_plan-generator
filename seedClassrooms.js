const mongoose = require("mongoose");
const Classroom = require("./models/Classroom");
require("dotenv").config();

mongoose.connect(process.env.MONGO_URI)
  .then(async () => {
    await Classroom.deleteMany({});
    await Classroom.insertMany([
      { name: "Seminar Hall", rows: 10, cols: 12, type: "seminar" },
      { name: "Room 101", rows: 6, cols: 8, type: "normal" },
      { name: "Small Room", rows: 4, cols: 5, type: "small" }
    ]);
    console.log("✅ Classrooms seeded successfully!");
    mongoose.connection.close();
  })
  .catch(err => console.log("❌ DB Error:", err));
