import express from "express";
import multer from "multer";
import { calculateServiceStaffKPI1 } from "../controllers/kpiController.js";

const router = express.Router();
const upload = multer({ dest: "uploads/" });

router.post(
  "/service-staff-kpi1",
  upload.fields([
    { name: "profitFile", maxCount: 1 },
    { name: "targetFile", maxCount: 1 },
  ]),
  calculateServiceStaffKPI1
);

export default router;
