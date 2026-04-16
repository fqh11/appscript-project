function myFunc3() {
  const ss = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DAFTAR BERKAS SUBS. KONVENSIONAL')
  const sheetKonv = ss.getRange(10, 1, ss.getLastRow() - 9, ss.getLastColumn()).getValues()

  const dataArrayofObj = sheetKonv.map(row =>{
    return {
      namaPerusahaan : row[3],
      jumlahItem : row[7]
    };
  });
  return dataArrayofObj
}

function myFunc4() {
  const ss = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DAFTAR BERKAS SUBS. KONVENSIONAL')
  const sheetKonv = ss.getRange(10, 1, ss.getLastRow() - 9, ss.getLastColumn()).getValues()

  const dataMapp = sheetKonv.map((row, i) => {
    let index = i + 1
    let namaPerusahaan = row[3]

    return [index, namaPerusahaan]
  })
  return dataMapp
}

function myFunc5() {
  const tampil = myFunc3().slice(0,5)
  console.log(tampil)

  tampil.forEach(data => {
    console.log(data.namaPerusahaan) 
  })

  const tampilMap = tampil.map(data => {
    return [data.namaPerusahaan, data.jumlahItem]
  })
  console.log(tampilMap)
}

// function kirimKeEmail() {
//   const data = myFunc3().slice(0,5); // Mengambil data yang sama
  
//   // Merakit teks daftar dari array
//   const daftarTeks = data.map(item => {
//     return `- ${item.namaPerusahaan}: ${item.jumlahItem} berkas`;
//   }).join("\n");

//   const subjek = "Rekap Harian Berkas Konvensional";
//   const body = "Halo Tim,\n\nBerikut rekap data hari ini:\n\n" + daftarTeks;

//   // Kirim ke email sendiri (atau ganti dengan email tujuan)
//   const emailTujuan = 'fiqhi29@gmail.com'
  
//   GmailApp.sendEmail(emailTujuan, subjek, body);
//   console.log("Email berhasil dikirim ke " + emailTujuan);
// }

function conditionalIF() {
  const data = myFunc3()
  const mepp = []

  for (let i = 0; i < data.length; i++) { 
    const perusSa = data[i]['jumlahItem']
    if (perusSa == '1'){
      mepp.push([data[i]['namaPerusahaan'],data[i]['jumlahItem']])
    }
  }
  
  // data.forEach(row => {
  //   if (row.jumlahItem == '1') {
  //     mepp.push([row.namaPerusahaan, row.jumlahItem])
  //   }
  // })

  console.log(mepp.slice(0,5))
}

function conditionalIF_Modern() {
  const data = myFunc3()
  const mepp = data
    .filter(row => row.jumlahItem === 1)                // 1. Tahan hanya data yang jumlah itemnya 1
    .map(row => [row.namaPerusahaan, row.jumlahItem]);  // 2. Ubah data yang lolos menjadi Array 2D

  const header = ["nama perusahaan", "jumlah berkas"]

  const hasilNya = [header, ...mepp] // spread operator
  
  console.log(mepp.slice(0,5))
  console.log(mepp.length)

  console.log(hasilNya.slice(0,5))
}