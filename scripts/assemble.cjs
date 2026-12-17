const fs = require('node:fs/promises');
const path = require('node:path');
const PptxGenJS = require('pptxgenjs');
const sharp = require('sharp');

const px = (value) => value / 96;
function position(box) {
  const [x, y, w, h] = box.map(px);
  return { x, y, w, h };
}

function presentation(canvas) {
  const deck = new PptxGenJS();
  deck.defineLayout({ name: 'PROJECT', width: px(canvas.width), height: px(canvas.height) });
  deck.layout = 'PROJECT';
  deck.lang = 'zh-CN';
  return deck;
}

function textRun({text, subscript, superscript, bold, color, fontFace}) {
  return { text, options: { subscript, superscript, bold, color, fontFace } };
}

function contain(bounds, [width, height]) {
  const scale = Math.min(bounds.w / width, bounds.h / height);
  const w = width * scale;
  const h = height * scale;
  return { x: bounds.x + (bounds.w - w) / 2, y: bounds.y + (bounds.h - h) / 2, w, h };
}

function addLayer(deck, slide, layer) {
  const bounds = position(layer.box);
  const options = { ...bounds, objectName: layer.id };
  switch (layer.type) {
    case 'background':
      slide.addImage({ ...options, path: layer.file });
      break;
    case 'svg':
    case 'image':
      slide.addImage({ ...options, ...contain(bounds, layer.dimensions),
        path: layer.file, altText: layer.type === 'svg' && layer.role === 'art-text' ? layer.text : layer.id });
      break;
    case 'shape': {
      const fill = layer.fill ? { color: layer.fill, transparency: layer.transparency ?? 0 }
        : { color: 'FFFFFF', transparency: 100 };
      const line = layer.stroke ? { color: layer.stroke, width: layer.strokeWidth ?? 1 }
        : { color: 'FFFFFF', transparency: 100 };
      slide.addShape(deck.ShapeType[layer.geometry], { ...options, fill, line });
      break;
    }
    case 'text':
      slide.addText(layer.runs ? layer.runs.map(textRun) : layer.text, {
        ...options, margin: 0, breakLine: false, valign: layer.valign || 'mid',
        align: layer.align || 'left', fontFace: layer.fontFace || 'Microsoft YaHei',
        fontSize: layer.fontSize ?? 22, color: layer.color || '132743',
        bold: layer.bold ?? false,
      });
      break;
    default:
      throw new Error(`Unsupported layer ${layer.type}`);
  }
}

async function save(deck, file) {
  const pending = `${file}.tmp.pptx`;
  await deck.writeFile({ fileName: pending, compression: true });
  await fs.rename(pending, file);
  process.stdout.write(`${file}\n`);
}

async function main() {
  const [jobFile, output] = process.argv.slice(2);
  const job = JSON.parse(await fs.readFile(jobFile, 'utf8'));
  const slidesDir = path.join(output, job.mode === 'draft' ? 'drafts' : 'editable');
  await fs.mkdir(slidesDir, { recursive: true });
  const combined = job.combined ? presentation(job.canvas) : null;
  const fallbackDir = path.join(output, '.svg-preview');
  if (job.mode === 'final') {
    await fs.mkdir(fallbackDir, { recursive: true });
    const vectors = new Map(job.slides.flatMap(page => page.layers).filter(layer => layer.type === 'svg')
      .map(layer => [layer.previewKey, layer.file]));
    for (const [key, file] of vectors) {
      await sharp(file).resize({ width: 1200, height: 1200, fit: 'inside' }).png()
        .toFile(path.join(fallbackDir, `${key}.png`));
    }
  }
  for (const page of job.slides) {
    const single = presentation(job.canvas);
    const slide = single.addSlide();
    if (job.mode === 'draft') {
      slide.addImage({ ...position([0, 0, job.canvas.width, job.canvas.height]), path: page.design, objectName: 'visual-reference' });
    } else {
      for (const layer of page.layers) addLayer(single, slide, layer);
      if (combined) {
        const combinedSlide = combined.addSlide();
        for (const layer of page.layers) addLayer(combined, combinedSlide, layer);
      }
    }
    await save(single, path.join(slidesDir, `${page.id}.pptx`));
  }
  if (combined) await save(combined, path.join(output, 'deck.pptx'));
}

main().catch((error) => {
  process.stderr.write(`${error.message}\n`);
  process.exitCode = 1;
});
