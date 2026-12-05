export interface TableFixture {
    name: string
    html: string
}

const blueHeader = 'background-color: #007bff; color: white; font-weight: bold;'

export const tableFixtures: TableFixture[] = [
    {
        name: 'flat',
        html: `<table>
            <thead><tr><th>ID</th><th>Name</th><th>Amount</th></tr></thead>
            <tbody>
                <tr><td>1</td><td>Alpha</td><td>10.50</td></tr>
                <tr><td>2</td><td>Bravo</td><td>20.00</td></tr>
                <tr><td>3</td><td>Charlie &amp; Co &lt;ltd&gt;</td><td>30.25</td></tr>
            </tbody>
        </table>`
    },
    {
        name: 'multi-level-header',
        html: `<table>
            <thead>
                <tr><th colspan="4" style="${blueHeader} font-size: 16px;">Sales Report</th></tr>
                <tr><th rowspan="2" style="${blueHeader}">Region</th><th colspan="3" style="${blueHeader}">Quarter</th></tr>
                <tr><th style="${blueHeader}">Q1</th><th style="${blueHeader}">Q2</th><th style="${blueHeader}">Q3</th></tr>
            </thead>
            <tbody>
                <tr><td>North</td><td>100</td><td>110</td><td>120</td></tr>
                <tr><td>South</td><td>200</td><td>210</td><td>220</td></tr>
            </tbody>
        </table>`
    },
    {
        name: 'body-colspan',
        html: `<table>
            <thead><tr><th>A</th><th>B</th><th>C</th><th>D</th></tr></thead>
            <tbody>
                <tr><td>1</td><td colspan="2" style="background-color: #FF9E54;">wide</td><td style="color: red;">after</td></tr>
                <tr><td style="text-align: right;">2</td><td>b</td><td>c</td><td class="text-left font-bold">d</td></tr>
                <tr><td colspan="4" style="text-align: right; font-weight: bold;">Total: 3</td></tr>
            </tbody>
        </table>`
    },
    {
        name: 'grouped-rowspan',
        html: `<table>
            <thead><tr><th>Order</th><th>Item</th><th>Qty</th></tr></thead>
            <tbody>
                <tr><td rowspan="3" style="background-color: #e8f0fe;">ORD-1</td><td>Pen</td><td>2</td></tr>
                <tr><td>Paper</td><td>5</td></tr>
                <tr><td>Ink</td><td>1</td></tr>
                <tr><td rowspan="2" style="background-color: #e8f0fe;">ORD-2</td><td>Stapler</td><td>1</td></tr>
                <tr><td>Clips</td><td>100</td></tr>
            </tbody>
        </table>`
    },
    {
        name: 'styles',
        html: `<table>
            <thead><tr><th style="border: 2px solid #333333;">Medium border</th><th style="border: none;">No border</th><th class="border-none text-right">Class no border</th></tr></thead>
            <tbody>
                <tr>
                    <td style="font-size: 14px; color: #1a7f37;">Green 14</td>
                    <td style="border-style: thick; border-color: #ff0000;">Thick red</td>
                    <td style="background-color: yellow; font-weight: 700;">Yellow bold</td>
                </tr>
                <tr>
                    <td>A long text value that is longer than thirty characters for wrap height</td>
                    <td style="color: rgb(10, 20, 30);">rgb color</td>
                    <td class="text-center font-normal">center</td>
                </tr>
            </tbody>
        </table>`
    }
]
