import { ChartLegend, DataReference, EXCEL_MAX_ROWS, ResolvedChart, ResolvedSeries } from './chart-types'
import { columnName, escapeExcelText, escapeXml } from './xml'

const TITLE_SIZE = 1400
const AXIS_TITLE_SIZE = 1000
const GRIDLINES = '<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>'
const CATEGORY_AXIS_ID = 111111111
const VALUE_AXIS_ID = 222222222
const xmlDeclaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const chartHeader = xmlDeclaration
    + '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    + ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
const LEGEND_POSITIONS: Record<Exclude<ChartLegend, 'none'>, string> = { right: 'r', bottom: 'b', top: 't', left: 'l' }

/** What a chart needs to know about its data sheet when the sheet of the chart closes. */
export interface ChartDataSheet {
    name: string
    rows: number
    headerRows: number
}

function quotedSheet(name: string): string {
    return `'${name.replace(/'/g, "''")}'`
}

function absoluteCell(column: number, row: number): string {
    return `$${columnName(column)}$${row}`
}

function referenceFormula(reference: DataReference, data: ChartDataSheet): string {
    const sheet = quotedSheet(data.name)
    if (reference.kind === 'column') {
        const firstRow = Math.min(data.headerRows + 1, EXCEL_MAX_ROWS)
        const lastRow = Math.max(data.rows, firstRow)
        return `${sheet}!${absoluteCell(reference.column, firstRow)}:${absoluteCell(reference.column, lastRow)}`
    }
    const first = absoluteCell(reference.firstColumn, reference.firstRow + 1)
    if (reference.firstColumn === reference.lastColumn && reference.firstRow === reference.lastRow) return `${sheet}!${first}`
    return `${sheet}!${first}:${absoluteCell(reference.lastColumn, reference.lastRow + 1)}`
}

function formulaElement(reference: DataReference, data: ChartDataSheet): string {
    return `<c:f>${escapeXml(referenceFormula(reference, data))}</c:f>`
}

function titleXml(text: string, size: number): string {
    const font = `sz="${size}" b="0"`
    return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>'
        + `<a:pPr><a:defRPr ${font}/></a:pPr><a:r><a:rPr lang="en-US" ${font}/><a:t>${escapeXml(text)}</a:t></a:r>`
        + '</a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
}

function seriesNameXml(series: ResolvedSeries, data: ChartDataSheet): string {
    if (series.name !== undefined) return `<c:tx><c:v>${escapeExcelText(series.name)}</c:v></c:tx>`
    if (series.values.kind === 'column' && data.headerRows > 0) {
        const cell = `${quotedSheet(data.name)}!${absoluteCell(series.values.column, data.headerRows)}`
        return `<c:tx><c:strRef><c:f>${escapeXml(cell)}</c:f></c:strRef></c:tx>`
    }
    return ''
}

function fillXml(color: string): string {
    return `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`
}

function labelsXml(chart: ResolvedChart): string {
    if (chart.dataLabels === 'none') return ''
    const format = chart.type === 'pie' && chart.numberFormat !== undefined ? `<c:numFmt formatCode="${escapeExcelText(chart.numberFormat)}" sourceLinked="0"/>` : ''
    const value = chart.dataLabels === 'value' ? 1 : 0
    const percent = chart.dataLabels === 'percent' ? 1 : 0
    return `<c:dLbls>${format}<c:showLegendKey val="0"/><c:showVal val="${value}"/><c:showCatName val="0"/><c:showSerName val="0"/>`
        + `<c:showPercent val="${percent}"/><c:showBubbleSize val="0"/></c:dLbls>`
}

function seriesShapeXml(chart: ResolvedChart, color: string | undefined): string {
    if (color === undefined) return ''
    if (chart.type === 'line') return `<c:spPr><a:ln w="28575" cap="rnd">${fillXml(color)}<a:round/></a:ln></c:spPr>`
    return `<c:spPr>${fillXml(color)}</c:spPr>`
}

function markerXml(chart: ResolvedChart, color: string | undefined): string {
    if (!chart.markers || color === undefined) return '<c:marker><c:symbol val="none"/></c:marker>'
    return `<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr>${fillXml(color)}<a:ln w="9525">${fillXml(color)}</a:ln></c:spPr></c:marker>`
}

function seriesXml(chart: ResolvedChart, index: number, data: ChartDataSheet): string {
    const series = chart.series[index]
    let xml = `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>` + seriesNameXml(series, data) + seriesShapeXml(chart, series.color)
    if (chart.type === 'line') xml += markerXml(chart, series.color)
    else if (chart.type !== 'pie') xml += '<c:invertIfNegative val="0"/>'
    xml += labelsXml(chart)
    if (chart.categories !== undefined) xml += `<c:cat><c:strRef>${formulaElement(chart.categories, data)}</c:strRef></c:cat>`
    xml += `<c:val><c:numRef>${formulaElement(series.values, data)}</c:numRef></c:val>`
    if (chart.type === 'line') xml += '<c:smooth val="0"/>'
    return xml + '</c:ser>'
}

function allSeriesXml(chart: ResolvedChart, data: ChartDataSheet): string {
    let xml = ''
    for (let index = 0; index < chart.series.length; index++) xml += seriesXml(chart, index, data)
    return xml
}

function axisIds(): string {
    return `<c:axId val="${CATEGORY_AXIS_ID}"/><c:axId val="${VALUE_AXIS_ID}"/>`
}

function plotXml(chart: ResolvedChart, data: ChartDataSheet): string {
    const series = allSeriesXml(chart, data)
    if (chart.type === 'pie') return `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`
    if (chart.type === 'line') {
        return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:marker val="${chart.markers ? 1 : 0}"/>${axisIds()}</c:lineChart>`
    }
    const overlap = chart.grouping === 'stacked' ? '<c:overlap val="100"/>' : ''
    return `<c:barChart><c:barDir val="${chart.type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${chart.grouping}"/><c:varyColors val="0"/>`
        + `${series}<c:gapWidth val="150"/>${overlap}${axisIds()}</c:barChart>`
}

function axesXml(chart: ResolvedChart): string {
    if (chart.type === 'pie') return ''
    const horizontalBars = chart.type === 'bar'
    const categoryTitle = chart.xAxisTitle === undefined ? '' : titleXml(chart.xAxisTitle, AXIS_TITLE_SIZE)
    const valueTitle = chart.yAxisTitle === undefined ? '' : titleXml(chart.yAxisTitle, AXIS_TITLE_SIZE)
    const format = chart.numberFormat === undefined ? '' : `<c:numFmt formatCode="${escapeExcelText(chart.numberFormat)}" sourceLinked="0"/>`
    const gridlines = chart.gridlines ? GRIDLINES : ''
    return `<c:catAx><c:axId val="${CATEGORY_AXIS_ID}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>`
        + `<c:axPos val="${horizontalBars ? 'l' : 'b'}"/>${categoryTitle}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>`
        + `<c:crossAx val="${VALUE_AXIS_ID}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`
        + `<c:valAx><c:axId val="${VALUE_AXIS_ID}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>`
        + `<c:axPos val="${horizontalBars ? 'b' : 'l'}"/>${gridlines}${valueTitle}${format}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>`
        + `<c:crossAx val="${CATEGORY_AXIS_ID}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`
}

/** The `chartN.xml` part. The part has no cached values, so Excel reads the cells when it opens the file. */
export function chartPartXml(chart: ResolvedChart, data: ChartDataSheet): string {
    const title = chart.title === undefined ? '<c:autoTitleDeleted val="1"/>' : titleXml(chart.title, TITLE_SIZE) + '<c:autoTitleDeleted val="0"/>'
    const legend = chart.legend === 'none' ? '' : `<c:legend><c:legendPos val="${LEGEND_POSITIONS[chart.legend]}"/><c:overlay val="0"/></c:legend>`
    return chartHeader + '<c:roundedCorners val="0"/><c:chart>' + title
        + `<c:plotArea><c:layout/>${plotXml(chart, data)}${axesXml(chart)}</c:plotArea>`
        + legend + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>'
}
