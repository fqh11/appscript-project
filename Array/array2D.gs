function tesFunc3() {
  const ss = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('DAFTAR BERKAS SUBS. KONVENSIONAL')
  const sheetKonv = ss.getRange(10, 1, ss.getLastRow() - 9, ss.getLastColumn()).getValues()

  const arrayOf2D = sheetKonv.map(row =>{
    const namaPerusahaan = row[3]
    const jumlahItem = row[7]

    return [namaPerusahaan, jumlahItem];
  })

  return arrayOf2D
}

function tesFunccc() {
  const datas = tesFunc3()
  const mepp = datas
    .filter(row => row[1] === 1)       // 1. Tahan hanya data yang jumlah itemnya 1
    .map(row => {return {namaPerusahaan : row[0]}});         // 2. Ubah data yang lolos menjadi Array of obj

  console.log(mepp.slice(0,5))
  console.log(mepp.length)
}

function ttess() {
  const datas = tesFunc3()
  const map = []

  for (let i = 0; i < datas.length; i++) {
    if (datas[i][1] == '1' ) {
      map.push([datas[i][0]])
    }
  }

  console.log(map.slice(0,5))
}
