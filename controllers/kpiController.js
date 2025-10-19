export const calculateServiceStaffKPI1 = async (req, res) => {
  try {
    const { profitFile, targetFile } = req.files || {};

    if (!profitFile || !targetFile)
      return res.status(400).json({ message: "Thiếu file profit hoặc target" });

    // --- 1️⃣ Lấy tổng Profit ---
    const { readAndSumGrossProfit } = await import("../utils/excelHelper.js");
    const profitResult = readAndSumGrossProfit(profitFile[0].path);
    const totalProfit = profitResult.lastProfit;

    // --- 2️⃣ Lấy Target ---
    const { readKpiTarget } = await import("../utils/kpiTargetReader.js");
    const totalTarget = readKpiTarget(targetFile[0].path, "Service Staff");

    // --- 3️⃣ Tính KPI ---
    const kpi1 = totalTarget > 0 ? (totalProfit / totalTarget) * 0.5 : 0;
    console.log(`💰 Total Profit: ${totalProfit}, 🎯 Total Target: ${totalTarget}, 📊 KPI 1: ${kpi1}`);

    res.json({
      message: "✅ Đã tính KPI 1 thành công",
      data: {
        totalProfit,
        totalTarget,
        kpi1: Number(kpi1.toFixed(4)),
      },
    });
  } catch (error) {
    console.error(error);
    res.status(500).json({ message: "Lỗi khi tính KPI 1", error: error.message });
  }
};
