import { readFile } from 'node:fs/promises';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip, type ZipEntry } from '../helpers/zip.js';

/** The settings that tell the chart types of one plot element apart. Axes are left out. */
const PLOT_SETTING =
  /<c:(barDir|grouping|overlap|shape|scatterStyle|radarStyle|ofPieType|holeSize|wireframe|bubble3D) val="([^"]*)"/g;

/** Describes each plot element of a chart part as its name and settings, in document order. */
function plotsOf(chartXml: string): string[] {
  return [...chartXml.matchAll(/<c:(\w+Chart)>(.*?)<\/c:\1>/gs)].map(([, element, content]) => {
    const settings = [...content.matchAll(PLOT_SETTING)].map(
      ([, name, value]) => `${name}=${value}`,
    );

    return [element, ...settings].join(' ');
  });
}

/** The value formulas of every series of a chart part, in document order. */
function valueFormulasOf(chartXml: string): string[] {
  return [...chartXml.matchAll(/<c:(?:val|yVal)><c:numRef><c:f>([^<]*)</g)].map(
    (match) => match[1],
  );
}

/** `count` series over the columns B, C and so on. */
function seriesOf(count: number) {
  return ['B', 'C', 'D', 'E', 'F'].slice(0, count).map((column) => ({
    name: `Series ${column}`,
    categories: 'Sheet1!$A$1:$A$3',
    values: `Sheet1!$${column}$1:$${column}$3`,
  }));
}

/** Chart type, number of series, and the plot elements it is saved as. */
const CHART_TYPES: ReadonlyArray<readonly [string, number, readonly string[]]> = [
  ['col', 1, ['barChart barDir=col grouping=clustered']],
  ['colStacked', 1, ['barChart barDir=col grouping=stacked overlap=100']],
  ['colPercentStacked', 1, ['barChart barDir=col grouping=percentStacked overlap=100']],
  ['col3D', 1, ['bar3DChart barDir=col grouping=clustered']],
  ['col3DStacked', 1, ['bar3DChart barDir=col grouping=stacked']],
  ['col3DPercentStacked', 1, ['bar3DChart barDir=col grouping=percentStacked']],
  ['bar', 1, ['barChart barDir=bar grouping=clustered']],
  ['barStacked', 1, ['barChart barDir=bar grouping=stacked overlap=100']],
  ['barPercentStacked', 1, ['barChart barDir=bar grouping=percentStacked overlap=100']],
  ['bar3D', 1, ['bar3DChart barDir=bar grouping=clustered']],
  ['bar3DStacked', 1, ['bar3DChart barDir=bar grouping=stacked']],
  ['bar3DPercentStacked', 1, ['bar3DChart barDir=bar grouping=percentStacked']],
  ['col3DCone', 1, ['bar3DChart barDir=col grouping=clustered shape=cone']],
  ['col3DConeStacked', 1, ['bar3DChart barDir=col grouping=stacked shape=cone']],
  ['col3DConePercentStacked', 1, ['bar3DChart barDir=col grouping=percentStacked shape=cone']],
  ['col3DPyramid', 1, ['bar3DChart barDir=col grouping=clustered shape=pyramid']],
  ['col3DPyramidStacked', 1, ['bar3DChart barDir=col grouping=stacked shape=pyramid']],
  [
    'col3DPyramidPercentStacked',
    1,
    ['bar3DChart barDir=col grouping=percentStacked shape=pyramid'],
  ],
  ['col3DCylinder', 1, ['bar3DChart barDir=col grouping=clustered shape=cylinder']],
  ['col3DCylinderStacked', 1, ['bar3DChart barDir=col grouping=stacked shape=cylinder']],
  [
    'col3DCylinderPercentStacked',
    1,
    ['bar3DChart barDir=col grouping=percentStacked shape=cylinder'],
  ],
  ['line', 1, ['lineChart grouping=standard']],
  ['lineStacked', 1, ['lineChart grouping=stacked']],
  ['linePercentStacked', 1, ['lineChart grouping=percentStacked']],
  ['line3D', 1, ['line3DChart grouping=standard']],
  ['area', 1, ['areaChart grouping=standard']],
  ['areaStacked', 1, ['areaChart grouping=stacked']],
  ['areaPercentStacked', 1, ['areaChart grouping=percentStacked']],
  ['area3D', 1, ['area3DChart grouping=standard']],
  ['area3DStacked', 1, ['area3DChart grouping=stacked']],
  ['area3DPercentStacked', 1, ['area3DChart grouping=percentStacked']],
  ['pie', 1, ['pieChart']],
  ['pie3D', 1, ['pie3DChart']],
  ['pieOfPie', 1, ['ofPieChart ofPieType=pie']],
  ['barOfPie', 1, ['ofPieChart ofPieType=bar']],
  ['doughnut', 1, ['doughnutChart holeSize=50']],
  ['scatter', 1, ['scatterChart scatterStyle=lineMarker']],
  ['scatterSmooth', 1, ['scatterChart scatterStyle=smoothMarker']],
  ['scatterStraight', 1, ['scatterChart scatterStyle=line']],
  ['scatterLine', 1, ['scatterChart scatterStyle=line']],
  ['bubble', 1, ['bubbleChart']],
  ['bubble3D', 1, ['bubbleChart bubble3D=true']],
  ['radar', 1, ['radarChart radarStyle=standard']],
  ['radarMarker', 1, ['radarChart radarStyle=marker']],
  ['radarFilled', 1, ['radarChart radarStyle=filled']],
  ['stockHLC', 3, ['stockChart']],
  ['stockOHLC', 4, ['stockChart']],
  ['stockVHLC', 4, ['barChart barDir=col grouping=clustered', 'stockChart']],
  ['stockVOHLC', 5, ['barChart barDir=col grouping=clustered', 'stockChart']],
  ['surface', 1, ['surface3DChart wireframe=false']],
  ['surfaceTop', 1, ['surfaceChart wireframe=false']],
  ['surface3D', 1, ['surface3DChart wireframe=false']],
  ['surfaceWireframe', 1, ['surface3DChart wireframe=true']],
  ['surfaceTopWireframe', 1, ['surfaceChart wireframe=true']],
  ['surfaceWireframe3D', 1, ['surface3DChart wireframe=true']],
  ['contour', 1, ['surfaceChart wireframe=false']],
  ['wireframeContour', 1, ['surfaceChart wireframe=true']],
  ['colLine', 2, ['barChart barDir=col grouping=clustered', 'lineChart grouping=standard']],
  [
    'colLineStacked',
    2,
    ['barChart barDir=col grouping=stacked overlap=100', 'lineChart grouping=standard'],
  ],
  [
    'colLinePercentStacked',
    2,
    ['barChart barDir=col grouping=percentStacked overlap=100', 'lineChart grouping=standard'],
  ],
];

describe('Chart types', () => {
  it.each(CHART_TYPES)('should save a %s chart as its plot element', (chartType, count, plots) => {
    const wb = new Workbook();
    wb.addChart('Sheet1', 'D1', 'J10', { chartType, series: seriesOf(count) });

    const chartXml = entryText(readZip(wb.writeBufferSync()), 'xl/charts/chart1.xml');
    expect(plotsOf(chartXml)).toEqual(plots);
    expect(valueFormulasOf(chartXml)).toEqual(seriesOf(count).map((series) => series.values));
    // Only the 3-D plot elements and the surface seen from above need a view.
    expect(chartXml.includes('<c:view3D>')).toBe(
      plots.some((plot) => /^(?:\w+3D|surface)Chart/.test(plot)),
    );
  });

  it('should anchor a chart between its two cells and link it to its part', () => {
    const wb = new Workbook();
    wb.addChart('Sheet1', 'D2', 'J10', { chartType: 'col', series: seriesOf(1) });

    const entries = readZip(wb.writeBufferSync());
    const drawing = entryText(entries, 'xl/drawings/drawing1.xml');
    expect(drawing).toMatch(/<xdr:from><xdr:col>3<\/xdr:col>.*?<xdr:row>1<\/xdr:row>/s);
    expect(drawing).toMatch(/<xdr:to><xdr:col>9<\/xdr:col>.*?<xdr:row>9<\/xdr:row>/s);
    expect(entryText(entries, 'xl/drawings/_rels/drawing1.xml.rels')).toContain(
      'Target="../charts/chart1.xml"',
    );
    expect(entryText(entries, '[Content_Types].xml')).toContain('PartName="/xl/charts/chart1.xml"');
  });
});

/** Every trace of a chart in a package: chart parts, frames, links and content types. */
function chartTraces(entries: ZipEntry[]): string[] {
  return entries.flatMap(({ name, data }) => {
    if (name.startsWith('xl/charts/')) return [name];

    if (!/^(?:\[Content_Types\]|xl\/drawings\/.*)\.xml(?:\.rels)?$/.test(name)) return [];

    return [...data.toString('utf8').matchAll(/<xdr:graphicFrame|charts\/chart\d+\.xml/g)].map(
      (match) => `${name}: ${match[0]}`,
    );
  });
}

describe('Chart deletion', () => {
  const out = tmpFile('test-crud-chart-pic.xlsx');
  afterEach(async () => cleanup(out));

  it('should delete a chart', () => {
    const wb = new Workbook();
    wb.addChart('Sheet1', 'D1', 'J10', { chartType: 'col', series: seriesOf(1) });
    expect(chartTraces(readZip(wb.writeBufferSync()))).toHaveLength(4);

    wb.deleteChart('Sheet1', 'D1');
    expect(chartTraces(readZip(wb.writeBufferSync()))).toEqual([]);
    expect(() => wb.deleteChart('Sheet1', 'D1')).toThrow('no chart found');
  });

  it('should throw when deleting a chart at empty cell', () => {
    const wb = new Workbook();
    expect(() => wb.deleteChart('Sheet1', 'A1')).toThrow(
      "no chart found at cell 'A1' on sheet 'Sheet1'",
    );
  });

  it('should add chart, delete chart, save, and open', async () => {
    const wb = new Workbook();
    wb.addChart('Sheet1', 'E1', 'L10', { chartType: 'bar', series: seriesOf(1) });
    wb.deleteChart('Sheet1', 'E1');
    await wb.save(out);
    expect(chartTraces(readZip(await readFile(out)))).toEqual([]);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it.each(['lazy', 'eager'] as const)(
    'should delete only the chart at the given cell of an opened file (%s)',
    (readMode) => {
      const source = new Workbook();
      source.addChart('Sheet1', 'D1', 'J10', { chartType: 'col', series: seriesOf(1) });
      source.addChart('Sheet1', 'D20', 'J30', { chartType: 'pie', series: seriesOf(1) });

      const wb = Workbook.openBufferSync(source.writeBufferSync(), { readMode });
      wb.deleteChart('Sheet1', 'D20');

      const entries = readZip(wb.writeBufferSync());
      const charts = entries.filter((entry) => entry.name.startsWith('xl/charts/'));
      expect(charts.map((entry) => plotsOf(entry.data.toString('utf8')))).toEqual([
        ['barChart barDir=col grouping=clustered'],
      ]);
      expect(chartTraces(entries)).toHaveLength(4);
    },
  );
});

describe('Chart type errors', () => {
  it('should reject unknown chart type', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addChart('Sheet1', 'D1', 'J10', { chartType: 'unknownType', series: seriesOf(1) }),
    ).toThrow('unknown chart type: unknownType');
  });

  it('should throw on unknown chart type', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addChart('Sheet1', 'A1', 'D10', {
        chartType: 'unknown-chart',
        series: [{ name: 'S1', categories: 'Sheet1!$A$1:$A$1', values: 'Sheet1!$B$1:$B$1' }],
      }),
    ).toThrow('unknown chart type: unknown-chart');
  });
});
