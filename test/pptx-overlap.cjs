'use strict';
// Exercise DrawingML geometry independently of the sidebar, and optionally write a visual test deck.
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const path = require('node:path');
const pptx = require('../node/lib/pptx.cjs');
const zip = require('../node/lib/zip.cjs');

function transform(box, attributes = '', child) {
  const [x, y, w, h] = box;
  const children = child ? `<a:chOff x="${child[0]}" y="${child[1]}"/><a:chExt cx="${child[2]}" cy="${child[3]}"/>` : '';
  return `<a:xfrm ${attributes}><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>${children}</a:xfrm>`;
}

function shape(id, name, text, color, position) {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr>${position}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></p:spPr>` +
    `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>` +
    `<a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

function group(id, position, contents) {
  return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr>${position}</p:grpSpPr>${contents}</p:grpSp>`;
}

function checkGeometry() {
  const rotated = shape(2, 'Rotated', 'rotated', '304080', transform([20, 20, 20, 10], 'rot="2700000"'));
  const nested = group(3, transform([50, 10, 40, 40], 'rot="5400000" flipH="1"', [0, 0, 40, 20]),
    group(4, transform([5, 1, 20, 10], 'flipV="true"', [10, 20, 10, 10]),
      shape(5, 'Nested', 'nested', '304080', transform([12, 21, 4, 2]))));
  const scaled = group(7, transform([0, 0, 50, 50], '', [0, 0, 25, 50]),
    shape(8, 'Scaled', 'scaled', '304080', transform([5, 10, 10, 20], 'rot="2700000"')));
  const front = shape(6, 'Front', 'front', '304080', transform([10, 10, 50, 50]));
  const slide = { part: 'slide.xml' };
  const contents = `<p:sld><p:cSld><p:spTree>${rotated}${nested}${scaled}${front}</p:spTree></p:cSld></p:sld>`;
  const model = pptx.slideModel(new Map([[slide.part, contents]]), { width: 100, height: 100 }, slide);
  assert.deepEqual(model.shapes.map(({ id }) => id), ['2', '5', '8', '6'], 'shape tree order is the paint order');
  assert.deepEqual(model.shapes[0].quad, [[0.264645, 0.143934], [0.406066, 0.285355], [0.335355, 0.356066], [0.193934, 0.214645]]);
  assert.deepEqual(model.shapes[1].box, { x: 0.7, y: 0.33, w: 0.04, h: 0.08 }, 'nested translate, scale, rotate and flips compose');
  assert.equal(model.shapes[1].quad, undefined, 'no extra coordinates for axis-aligned boxes');
  assert.deepEqual(model.shapes[2].quad, [[0.2, 0.058579], [0.341421, 0.2], [0.2, 0.341421], [0.058579, 0.2]], 'a rotated child scales along its own axes');
}

async function writeFixture(output) {
  const base = await pptx.load(path.join(__dirname, 'fixtures', 'deck.pptx'));
  const slide = pptx.deckInfo(base.files).slides[3];
  const part = base.files.get(slide.part);
  const back = shape(21, 'Back box', 'Back text', '147D61', transform([1300000, 1300000, 2800000, 2200000]));
  const front = shape(22, 'Front box', 'Front text', 'C04F3B', transform([2500000, 1500000, 3500000, 2600000], 'rot="1080000"'));
  const nested = group(23, transform([7300000, 1100000, 3400000, 4000000], 'rot="1200000" flipH="1"', [100000, 150000, 3400000, 3000000]),
    group(24, transform([800000, 550000, 2000000, 1500000], 'rot="-1980000" flipV="1"', [400000, 300000, 1800000, 1700000]),
      shape(25, 'Nested box', 'Nested group', '326EC8', transform([650000, 600000, 1250000, 520000], 'rot="2040000"'))));
  const revised = part.replace(/(<p:spTree>[\s\S]*?<\/p:grpSpPr>)[\s\S]*?<\/p:spTree>/, `$1${back}${front}${nested}</p:spTree>`);
  assert.notEqual(revised, part, 'found template shape tree');
  await fs.writeFile(output, zip.build(base.entries, new Map([[slide.part, Buffer.from(revised)]])));
}

async function main() {
  checkGeometry();
  if (process.argv[2]) await writeFixture(process.argv[2]);
  console.log('PPTX paint order, rotated bounds, scaled nested group and both flips passed');
}

if (require.main === module) main().catch((error) => { console.error(error); process.exitCode = 1; });
module.exports = { writeFixture };
