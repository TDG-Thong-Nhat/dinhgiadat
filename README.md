# dinhgiadat
npm init -y
npm install express cors exceljs
// server.js
const express = require('express');
const cors = require('cors');
const ExcelJS = require('exceljs');
const app = express();
app.use(cors());
app.use(express.json());

app.post('/calculate', (req, res) => {
  const { thuaDat, tsssList } = req.body;

  const results = tsssList.map(t => {
    const adjustedPrice = t.donGia * (1 - t.dieuChinh / 100);
    return {
      ...t,
      donGiaSauDieuChinh: Math.round(adjustedPrice),
    };
  });

  const avgPrice = Math.round(
    results.reduce((sum, r) => sum + r.donGiaSauDieuChinh, 0) / results.length
  );

  res.json({ thuaDat, results, avgPrice });
});

app.post('/export', async (req, res) => {
  const { thuaDat, results, avgPrice } = req.body;

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet('KetQuaDinhGia');

  sheet.addRow(['Thửa đất cần định giá']);
  sheet.addRow(['Diện tích (m²)', thuaDat.dienTich]);
  sheet.addRow(['Vị trí', thuaDat.viTri]);
  sheet.addRow([]);

  sheet.addRow(['Tài sản so sánh', 'Diện tích', 'Đơn giá gốc', 'Điều chỉnh (%)', 'Đơn giá sau điều chỉnh']);
  results.forEach(r => {
    sheet.addRow([r.ten, r.dienTich, r.donGia, r.dieuChinh, r.donGiaSauDieuChinh]);
  });

  sheet.addRow([]);
  sheet.addRow(['Giá đất trung bình sau điều chỉnh', avgPrice]);

  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', 'attachment; filename=ket_qua_dinh_gia.xlsx');
  await workbook.xlsx.write(res);
  res.end();
});

app.listen(3000, () => console.log('Server running on http://localhost:3000'));
