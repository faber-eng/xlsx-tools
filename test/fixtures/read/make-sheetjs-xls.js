const path = require('path')
const XLSX = require('../../../bench/compare/node_modules/xlsx')

const FIRST_DAY_SERIAL = 44197
const rows = [['ID', 'Name', 'Amount', 'Paid', 'Date']]
for (let index = 1; index <= 40; index++) {
    rows.push([index, `Customer ${index}`, index * 13.37, index % 2 === 0, { t: 'n', v: FIRST_DAY_SERIAL + index - 1, z: 'yyyy-mm-dd' }])
}
rows.push(['text with café and 日本', 'plain', -0.5, true, null])

const sheet = XLSX.utils.aoa_to_sheet(rows)
const book = XLSX.utils.book_new()
XLSX.utils.book_append_sheet(book, sheet, 'Sheet1')
XLSX.writeFile(book, path.join(__dirname, 'sheetjs.xls'), { bookType: 'biff8', bookSST: true })
