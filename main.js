'use strict'

let order = ''
const pallets = {}
let currentPallet = ""
                                      // ЗАГРУЗКА EXCEL
async function handleFileAsync(e) {
  const file = e.target.files[0];
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data);
  const a = workbook.Sheets[workbook.SheetNames[0]];
  order = a['A1']['w']
  if (order.toLowerCase().includes('вб')) {
      Object.entries(a).forEach((i, c) => {
        if (i[0].includes("B")) {
          if (isNaN(i[1]["w"])) return
          let currentAdress = i[0].match( /\d+/g )[0]
          if (a['A' + currentAdress]["w"].includes('палет')) {
            pallets[a['A' + currentAdress]["w"]] = [[],[],[]]
            currentPallet = a['A' + currentAdress]["w"]
            return
          }
          pallets[currentPallet][getPath(a['A' + currentAdress]["w"],"04.07.2025")].push([a['A' + currentAdress]["w"], "-", +i[1]["w"], +i[1]["w"], "-", +getCount(a['A' + currentAdress]["w"]) * +i[1]["w"]])
        }  
      });
  } else {
      Object.entries(a).forEach((i, c) => {
    if (i[0].includes("C")) {
      let currentAdress = i[0].match( /\d+/g )[0]
      if (!a['A'+ currentAdress]?.["w"]) return
      if (isNaN(a['A'+ currentAdress]["w"])) return
      let c = a['C' + currentAdress]["w"]
      let d = a['D' + currentAdress]["w"]
      let f = a['F' + currentAdress]["w"]
      let g = a['G' + currentAdress]["w"]
      let h = a['H' + currentAdress] ? a['H' + currentAdress]["w"] : 0
      let rowI = a['I' + currentAdress] ? a['I' + currentAdress]["w"] : ''
      if (pallets[f]) {
        pallets[f][getPath(c, d)].push([c, d, +g, +h, rowI, +getCount(c)*h])
      } else {
        pallets[f] = [[],[],[]]
        pallets[f][getPath(c, d)].push([c, d, +g, +h, rowI, +getCount(c)*h])
      }
    }
  });
  console.log(pallets)
  }
}

function getPath(position, date) {
  if (position.includes('МИКС')) return 1
  const [day, month, year] = date.split('.')
  if (month < 3) return 2
  if (year < 25) return 2
  return 0
}

function getCount(position) {
  const index = position.lastIndexOf('шт')
  const digit = position.substring(index - 4, index)
  if (digit) return digit.match( /\d+/g )[0]
  return 0
}

function sum(arr, element) {
  return arr.reduce((p,i)=>p+i[element],0)
}

                                      // СКАЧИВАНИЕ EXCEL

const te2 = document.querySelector(".test");
te2.addEventListener("change", handleFileAsync, false);

const downloadEx = document.querySelector(".downloadEx");

downloadEx.addEventListener("click", () => {

  var workbook = XLSX.utils.book_new();

    for (let key in pallets) {
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet([[order, "серия", "количество", "", "", "макри, шт."], [key, "", "шт", "уп", "ост"], ...pallets[key][0], [],...pallets[key][1], [], ...pallets[key][2], [], ['', 'количество', 'МОНО', 'МИКС', 'БЕЗ ЧЗ', 'ВСЕГО'], ['', 'коробки', sum(pallets[key][0], 3), sum(pallets[key][1], 3), sum(pallets[key][2], 3), sum(pallets[key][0], 3) + sum(pallets[key][1], 3) + sum(pallets[key][2], 3)], ['', 'марки', sum(pallets[key][0], 5), sum(pallets[key][1], 5)]]), key);
  }

  XLSX.writeFile(workbook, "Report.xlsx");
});

const downloadJSON = (obj, name) => {
  const dataUri = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(obj));
  const anchorElement = document.createElement('a');
  anchorElement.href = dataUri;
  anchorElement.download = `${name}.json`;
  document.body.appendChild(anchorElement);
  anchorElement.click();
  document.body.removeChild(anchorElement);
}
