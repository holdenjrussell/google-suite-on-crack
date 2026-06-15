const fs = require("fs");
const path = require("path");
const PptxGenJS = require("../rich-slide-builder/node_modules/pptxgenjs");

function usage() {
  console.error("Usage: node index.js --images-dir DIR --output deck.pptx [--title TITLE]");
}

const args = process.argv.slice(2);
let imagesDir = "";
let output = "";
let title = "HTML Rendered Deck";

for (let i = 0; i < args.length; i += 1) {
  const arg = args[i];
  if (arg === "--images-dir") {
    imagesDir = args[++i] || "";
  } else if (arg === "--output") {
    output = args[++i] || "";
  } else if (arg === "--title") {
    title = args[++i] || title;
  } else {
    usage();
    process.exit(2);
  }
}

if (!imagesDir || !output) {
  usage();
  process.exit(2);
}

const images = fs.readdirSync(imagesDir)
  .filter((name) => {
    const lower = name.toLowerCase();
    return /^slide-\d+\.png$/.test(lower);
  })
  .sort()
  .map((name) => path.join(imagesDir, name));

if (!images.length) {
  console.error(`No slide PNG images found in ${imagesDir}`);
  process.exit(1);
}

const pptx = new PptxGenJS();
pptx.layout = "LAYOUT_WIDE";
pptx.author = "Google Workspace HTML renderer";
pptx.subject = "Pixel-faithful HTML-rendered deck";
pptx.title = title;
pptx.company = "";
pptx.lang = "en-US";
pptx.theme = {
  headFontFace: "Aptos Display",
  bodyFontFace: "Aptos",
  lang: "en-US",
};

for (const image of images) {
  const slide = pptx.addSlide();
  slide.background = { color: "FFFFFF" };
  slide.addImage({ path: image, x: 0, y: 0, w: 13.333333, h: 7.5 });
}

pptx.writeFile({ fileName: output });
