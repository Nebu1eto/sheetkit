import { readFile } from 'node:fs/promises';
import { afterEach, describe, expect, it } from 'vitest';
import { Workbook } from '../../index.js';
import { captureError } from '../helpers/errors.js';
import { cleanup, tmpFile } from '../helpers/files.js';
import { entryText, readZip } from '../helpers/zip.js';

/** Shape type argument and the preset geometry it is saved as; the last nine are aliases. */
const SHAPE_TYPES: ReadonlyArray<readonly [string, string]> = [
  ['rect', 'rect'],
  ['roundRect', 'roundRect'],
  ['ellipse', 'ellipse'],
  ['triangle', 'triangle'],
  ['diamond', 'diamond'],
  ['pentagon', 'pentagon'],
  ['hexagon', 'hexagon'],
  ['octagon', 'octagon'],
  ['rightArrow', 'rightArrow'],
  ['leftArrow', 'leftArrow'],
  ['upArrow', 'upArrow'],
  ['downArrow', 'downArrow'],
  ['leftRightArrow', 'leftRightArrow'],
  ['upDownArrow', 'upDownArrow'],
  ['star4', 'star4'],
  ['star5', 'star5'],
  ['star6', 'star6'],
  ['flowchartProcess', 'flowChartProcess'],
  ['flowchartDecision', 'flowChartDecision'],
  ['flowchartTerminator', 'flowChartTerminator'],
  ['flowchartData', 'flowChartInputOutput'],
  ['heart', 'heart'],
  ['lightning', 'lightningBolt'],
  ['plus', 'mathPlus'],
  ['minus', 'mathMinus'],
  ['cloud', 'cloud'],
  ['callout1', 'wedgeRectCallout'],
  ['callout2', 'wedgeRoundRectCallout'],
  ['rectangle', 'rect'],
  ['roundedRectangle', 'roundRect'],
  ['circle', 'ellipse'],
  ['oval', 'ellipse'],
  ['lightningBolt', 'lightningBolt'],
  ['mathPlus', 'mathPlus'],
  ['mathMinus', 'mathMinus'],
  ['wedgeRectCallout', 'wedgeRectCallout'],
  ['wedgeRoundRectCallout', 'wedgeRoundRectCallout'],
];

/** What a drawing part says about one shape. Colours and text are null when it has none. */
interface SavedShape {
  geometry: string | null;
  fill: string | null;
  line: string | null;
  text: string | null;
}

function savedShapes(buffer: Buffer, drawing = 'xl/drawings/drawing1.xml'): SavedShape[] {
  const xml = entryText(readZip(buffer), drawing);

  return [...xml.matchAll(/<xdr:sp>.*?<\/xdr:sp>/gs)].map(([shape]) => {
    const first = (pattern: RegExp): string | null => pattern.exec(shape)?.[1] ?? null;

    return {
      geometry: first(/<a:prstGeom prst="([^"]*)"/),
      // The shape's own fill follows its geometry; the fill of the line is inside `a:ln`.
      fill: first(/<a:prstGeom [^>]*\/><a:solidFill><a:srgbClr val="([^"]*)"/),
      line: first(/(<a:ln\b.*?<\/a:ln>)/s),
      text: first(/<a:t>([^<]*)<\/a:t>/),
    };
  });
}

describe('Shape types', () => {
  it.each(SHAPE_TYPES)('should save the %s shape with the geometry %s', (shapeType, geometry) => {
    const wb = new Workbook();
    wb.addShape('Sheet1', { shapeType, fromCell: 'B2', toCell: 'F10', fillColor: '4472C4' });
    expect(savedShapes(wb.writeBufferSync())).toEqual([
      { geometry, fill: '4472C4', line: null, text: null },
    ]);
  });
});

describe('Shapes', () => {
  const out = tmpFile('test-shape.xlsx');
  afterEach(async () => cleanup(out));

  it('should add a basic rectangle shape', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'B2',
      toCell: 'F10',
    });
    await wb.save(out);
    const saved = await readFile(out);
    expect(savedShapes(saved)).toEqual([{ geometry: 'rect', fill: null, line: null, text: null }]);
    // B2 to F10, counted from zero.
    expect(entryText(readZip(saved), 'xl/drawings/drawing1.xml')).toMatch(
      /<xdr:col>1<.*?<xdr:row>1<.*?<xdr:to><xdr:col>5<.*?<xdr:row>9</s,
    );
  });

  it('should add a shape with text', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'ellipse',
      fromCell: 'A1',
      toCell: 'D5',
      text: 'Hello World',
    });
    await wb.save(out);
    expect(savedShapes(await readFile(out))).toEqual([
      { geometry: 'ellipse', fill: null, line: null, text: 'Hello World' },
    ]);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toEqual(['Sheet1']);
  });

  it('should add a shape with fill and line styling', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'roundRect',
      fromCell: 'B2',
      toCell: 'H12',
      text: 'Styled Shape',
      fillColor: '4472C4',
      lineColor: '2F528F',
      lineWidth: 2.0,
    });
    await wb.save(out);
    expect(savedShapes(await readFile(out))).toEqual([
      {
        geometry: 'roundRect',
        fill: '4472C4',
        line: '<a:ln w="25400"><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill></a:ln>',
        text: 'Styled Shape',
      },
    ]);
  });

  it('should add multiple shapes on one sheet', async () => {
    const wb = new Workbook();
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'A1',
      toCell: 'C3',
    });
    wb.addShape('Sheet1', {
      shapeType: 'diamond',
      fromCell: 'E1',
      toCell: 'H5',
      fillColor: 'FF0000',
    });
    wb.addShape('Sheet1', {
      shapeType: 'star5',
      fromCell: 'A6',
      toCell: 'D10',
      text: 'Star',
    });
    await wb.save(out);
    expect(savedShapes(await readFile(out))).toEqual([
      { geometry: 'rect', fill: null, line: null, text: null },
      { geometry: 'diamond', fill: 'FF0000', line: null, text: null },
      { geometry: 'star5', fill: null, line: null, text: 'Star' },
    ]);
  });

  it('should add shapes on different sheets', async () => {
    const wb = new Workbook();
    wb.newSheet('Sheet2');
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'A1',
      toCell: 'C3',
      text: 'Sheet1 Shape',
    });
    wb.addShape('Sheet2', {
      shapeType: 'ellipse',
      fromCell: 'B2',
      toCell: 'E6',
      text: 'Sheet2 Shape',
      fillColor: '00FF00',
    });
    await wb.save(out);
    expect(savedShapes(await readFile(out))).toEqual([
      { geometry: 'rect', fill: null, line: null, text: 'Sheet1 Shape' },
    ]);
    expect(savedShapes(await readFile(out), 'xl/drawings/drawing2.xml')).toEqual([
      { geometry: 'ellipse', fill: '00FF00', line: null, text: 'Sheet2 Shape' },
    ]);
    const wb2 = await Workbook.open(out);
    expect(wb2.sheetNames).toContain('Sheet1');
    expect(wb2.sheetNames).toContain('Sheet2');
  });

  it('should throw for unknown shape type', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addShape('Sheet1', {
        shapeType: 'nonexistent',
        fromCell: 'A1',
        toCell: 'C3',
      }),
    ).toThrow('unknown shape type: nonexistent');
  });

  it('should throw for nonexistent sheet', () => {
    const wb = new Workbook();
    expect(() =>
      wb.addShape('NoSheet', {
        shapeType: 'rect',
        fromCell: 'A1',
        toCell: 'C3',
      }),
    ).toThrow("sheet 'NoSheet' does not exist");
  });

  it('should coexist with charts on the same sheet', async () => {
    const wb = new Workbook();
    wb.setCellValue('Sheet1', 'A1', 'Category');
    wb.setCellValue('Sheet1', 'B1', 'Value');
    wb.setCellValue('Sheet1', 'A2', 'A');
    wb.setCellValue('Sheet1', 'B2', 10);
    wb.addChart('Sheet1', 'E1', 'L10', {
      chartType: 'col',
      series: [{ name: 'S1', categories: 'Sheet1!$A$2:$A$2', values: 'Sheet1!$B$2:$B$2' }],
    });
    wb.addShape('Sheet1', {
      shapeType: 'rect',
      fromCell: 'A12',
      toCell: 'D16',
      text: 'Annotation',
    });
    await wb.save(out);
    expect(savedShapes(await readFile(out))).toEqual([
      { geometry: 'rect', fill: null, line: null, text: 'Annotation' },
    ]);
    const entries = readZip(await readFile(out));
    expect(entryText(entries, 'xl/drawings/drawing1.xml')).toContain('<xdr:graphicFrame');
    expect(entryText(entries, 'xl/charts/chart1.xml')).toContain('<c:barChart>');
  });
});

/** Color argument and the `a:srgbClr` element it is saved as. */
const SHAPE_COLORS: ReadonlyArray<readonly [string, string]> = [
  ['4472C4', '<a:srgbClr val="4472C4"/>'],
  ['#4472c4', '<a:srgbClr val="4472C4"/>'],
  ['FF4472C4', '<a:srgbClr val="4472C4"/>'],
  ['804472C4', '<a:srgbClr val="4472C4"><a:alpha val="50196"/></a:srgbClr>'],
  ['#014472c4', '<a:srgbClr val="4472C4"><a:alpha val="392"/></a:srgbClr>'],
  ['004472C4', '<a:srgbClr val="4472C4"><a:alpha val="0"/></a:srgbClr>'],
];

describe('Shape colors', () => {
  const area = { shapeType: 'rect', fromCell: 'B2', toCell: 'D4' };

  it.each(SHAPE_COLORS)('should save the fill and line color %s as %s', (color, element) => {
    const wb = new Workbook();
    wb.addShape('Sheet1', { ...area, fillColor: color });
    wb.addShape('Sheet1', { ...area, lineColor: color });

    const drawing = entryText(readZip(wb.writeBufferSync()), 'xl/drawings/drawing1.xml');
    const [fill, line] = [...drawing.matchAll(/<a:prstGeom [^>]*\/>(.*?)<\/xdr:spPr>/gs)];
    expect(fill[1]).toBe(`<a:solidFill>${element}</a:solidFill>`);
    expect(line[1]).toBe(`<a:ln><a:solidFill>${element}</a:solidFill></a:ln>`);
  });

  it.each([
    ['fill', { fillColor: 'red' }, 'red'],
    ['line', { fillColor: '4472C4', lineColor: '#4472C' }, '#4472C'],
    ['fill', { fillColor: '' }, ''],
    ['line', { lineColor: 'theme:4' }, 'theme:4'],
  ])('should reject the invalid %s color of %j and change nothing', (part, colors, text) => {
    const wb = new Workbook();
    wb.addShape('Sheet1', { ...area, text: 'kept' });
    const before = readZip(wb.writeBufferSync());

    const { message } = captureError(() => wb.addShape('Sheet1', { ...area, ...colors }));
    expect(message).toBe(
      `invalid argument: shape ${part}: invalid colour '${text}': expected RRGGBB or AARRGGBB hex`,
    );
    expect(readZip(wb.writeBufferSync())).toEqual(before);
  });
});
