function validateRate(value, name) {
  if (value === "" || isNaN(value)) {
    alert(`${name} zorunludur`);
    return false;
  }
  if (value < 0 || value > 100) {
    alert(`${name} 0 ile 100 arasında olmalıdır`);
    return false;
  }
  return true;
}

/* ===== Otomatik Dosya No ===== */
function generateFileNumber() {
  const today = new Date();
  const dateStr =
    today.getFullYear().toString() +
    String(today.getMonth() + 1).padStart(2, "0") +
    String(today.getDate()).padStart(2, "0");

  let counter = localStorage.getItem("kiviFileCounter");
  counter = counter ? parseInt(counter) + 1 : 1;
  localStorage.setItem("kiviFileCounter", counter);

  return `KIVI-IMP-${dateStr}-${String(counter).padStart(3, "0")}`;
}

/* ===== تخزين آخر حساب للتصدير ===== */
let lastCalculation = null;

function calculate() {
  const currency = document.getElementById("currency").value;
  const symbol = currency === "USD" ? "$" : "₺";

  const malBedeli = Number(document.getElementById("malBedeli").value || 0);
  const navlun = Number(document.getElementById("navlun").value || 0);
  const sigorta = Number(document.getElementById("sigorta").value || 0);
  const cif = malBedeli + navlun + sigorta;

  const gumrukRateVal = document.getElementById("gumrukRate").value;
  const ilaveRateVal = document.getElementById("ilaveRate").value;
  const otvRateVal = document.getElementById("otvRate").value;
  const kdvRateVal = document.getElementById("kdvRate").value;
  const kkdfRateVal = document.getElementById("kkdfRate").value;

  if (
    !validateRate(gumrukRateVal, "Gümrük Vergisi") ||
    !validateRate(ilaveRateVal, "İlave Vergi") ||
    !validateRate(otvRateVal, "ÖTV") ||
    !validateRate(kdvRateVal, "KDV") ||
    !validateRate(kkdfRateVal, "KKDF")
  ) {
    return;
  }

  const gumrukVergisi = cif * (gumrukRateVal / 100);
  const ilaveVergi = cif * (ilaveRateVal / 100);

  const otvMatrahi = cif + gumrukVergisi + ilaveVergi;
  const otv = otvMatrahi * (otvRateVal / 100);

  const kdvMatrahi = otvMatrahi + otv;
  const kdv = kdvMatrahi * (kdvRateVal / 100);

  const kkdf = cif * (kkdfRateVal / 100);

  const fixedFees =
    Number(document.getElementById("ordino").value || 0) +
    Number(document.getElementById("ardiye").value || 0) +
    Number(document.getElementById("tse").value || 0) +
    Number(document.getElementById("clearing").value || 0) +
    Number(document.getElementById("localTransport").value || 0);

  const totalTaxes = gumrukVergisi + ilaveVergi + otv + kdv + kkdf;
  const grandTotal = cif + totalTaxes + fixedFees;

  const today = new Date().toLocaleDateString("tr-TR");
  const fileNo = generateFileNumber();

  document.getElementById("result").innerHTML = `
    <h3>Hesaplama Sonucu</h3>
    CIF: ${cif.toFixed(2)} ${symbol}<br>
    Gümrük Vergisi: ${gumrukVergisi.toFixed(2)} ${symbol}<br>
    İlave Vergi: ${ilaveVergi.toFixed(2)} ${symbol}<br>
    ÖTV: ${otv.toFixed(2)} ${symbol}<br>
    KDV: ${kdv.toFixed(2)} ${symbol}<br>
    KKDF: ${kkdf.toFixed(2)} ${symbol}<br>
    <hr>
    <strong>GENEL TOPLAM: ${grandTotal.toFixed(2)} ${symbol}</strong>
  `;

  /* ===== حفظ البيانات للتصدير ===== */
  lastCalculation = {
    company: "KIVI INTERNATIONAL",
    date: today,
    fileNo: fileNo,
    currency: symbol,
    cif: cif.toFixed(2),
    gumrukVergisi: gumrukVergisi.toFixed(2),
    ilaveVergi: ilaveVergi.toFixed(2),
    otv: otv.toFixed(2),
    kdv: kdv.toFixed(2),
    kkdf: kkdf.toFixed(2),
    totalTaxes: totalTaxes.toFixed(2),
    fixedFees: fixedFees.toFixed(2),
    grandTotal: grandTotal.toFixed(2)
  };
}

/* ===== Excel Export ===== */
function exportExcel() {
  if (!lastCalculation) {
    alert("Önce hesaplama yapmalısınız.");
    return;
  }

  const d = lastCalculation;

  const data = [
    ["KIVI INTERNATIONAL"],
    ["İthalat Maliyet Hesaplama"],
    [""],
    ["Tarih", d.date],
    ["Dosya No", d.fileNo],
    [""],
    ["CIF", d.cif],
    ["Gümrük Vergisi", d.gumrukVergisi],
    ["İlave Vergi", d.ilaveVergi],
    ["ÖTV", d.otv],
    ["KDV", d.kdv],
    ["KKDF", d.kkdf],
    [""],
    ["Toplam Vergiler", d.totalTaxes],
    ["Sabit Masraflar", d.fixedFees],
    ["GENEL TOPLAM", d.grandTotal]
  ];

  const ws = XLSX.utils.aoa_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Ithalat_Maliyet");

  XLSX.writeFile(
    wb,
    `KIVI_ITHALAT_MALIYET_${d.fileNo}.xlsx`
  );
}
