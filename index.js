import express from "express";
import multer from "multer";
import kpiRoutes from "./routes/kpiRoutes.js";

const app = express();
const port = 3000;

app.use(express.json());
app.use(express.urlencoded({ extended: true }));

// ✅ Mount router KPI
app.use("/api/kpi", kpiRoutes);

// ✅ Mặc định
app.get("/", (req, res) => {
  res.send("Server đang chạy 🚀");
});

// ✅ Xử lý route không tồn tại
app.use((req, res) => {
  res.status(404).send(`❌ Không tìm thấy route: ${req.method} ${req.originalUrl}`);
});

app.listen(port, () => console.log(`✅ Server đang chạy tại http://localhost:${port}`));
