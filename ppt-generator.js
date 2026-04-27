const pptxgen = require("pptxgenjs");

const colors = {
  primary: "1E3A5F",
  secondary: "3B82F6",
  accent: "10B981",
  accent2: "F59E0B",
  dark: "0F172A",
  card: "1E293B",
  light: "F1F5F9",
  white: "FFFFFF",
  muted: "94A3B8"
};

const basePath = "/Users/sam/Documents/MyProject/";
const makeShadow = () => ({ type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.2 });

function createPresentation(spec) {
  let pres = new pptxgen();
  pres.layout = 'LAYOUT_16x9';
  pres.title = spec.title || 'AI Generated Report';
  pres.author = spec.author || 'Claude AI';

  // Apply custom colors
  const customColors = spec.colors || {};
  const theme = { ...colors, ...customColors };

  spec.slides.forEach((slideSpec, idx) => {
    let slide = pres.addSlide();

    // Background
    if (slideSpec.background) {
      if (slideSpec.background.startsWith('http')) {
        slide.background = { url: slideSpec.background };
      } else if (slideSpec.background.startsWith('/')) {
        slide.background = { path: slideSpec.background };
      } else {
        slide.background = { color: slideSpec.background };
      }
    } else {
      slide.background = { color: theme.dark };
    }

    // Header bar
    if (slideSpec.header) {
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 0.9,
        fill: { color: theme.primary }
      });
      slide.addText(slideSpec.header, {
        x: 0.5, y: 0.2, w: 9, h: 0.5,
        fontSize: 28, fontFace: "Arial Black", color: "FFFFFF", bold: true, margin: 0
      });
    }

    // Overlay for image backgrounds
    if (slideSpec.background && !slideSpec.background.startsWith('#')) {
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0, w: 10, h: 5.625,
        fill: { color: theme.dark, transparency: 65 }
      });
      if (slideSpec.header) {
        slide.addShape(pres.shapes.RECTANGLE, {
          x: 0, y: 0, w: 10, h: 0.9,
          fill: { color: theme.primary }
        });
      }
    }

    // Content elements
    if (slideSpec.elements) {
      slideSpec.elements.forEach(elem => {
        if (elem.type === 'title') {
          slide.addText(elem.text, {
            x: elem.x || 0.5, y: elem.y || 0.5, w: elem.w || 9, h: elem.h || 1,
            fontSize: elem.fontSize || 36,
            fontFace: elem.fontFace || "Arial Black",
            color: elem.color || "FFFFFF",
            bold: elem.bold !== false,
            align: elem.align || "left",
            valign: elem.valign || "top"
          });
        }
        else if (elem.type === 'text') {
          slide.addText(elem.text, {
            x: elem.x || 0.5, y: elem.y || 1.5, w: elem.w || 9, h: elem.h || 1,
            fontSize: elem.fontSize || 14,
            fontFace: elem.fontFace || "Arial",
            color: elem.color || theme.light,
            align: elem.align || "left"
          });
        }
        else if (elem.type === 'bullets') {
          const items = elem.items.map((item, i) => ({
            text: item,
            options: { bullet: true, breakLine: i < elem.items.length - 1 }
          }));
          slide.addText(items, {
            x: elem.x || 0.5, y: elem.y || 1.5, w: elem.w || 9, h: elem.h || 3,
            fontSize: elem.fontSize || 13,
            color: elem.color || theme.light,
            paraSpaceAfter: elem.spaceAfter || 8
          });
        }
        else if (elem.type === 'card') {
          slide.addShape(pres.shapes.RECTANGLE, {
            x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 4, h: elem.h || 2,
            fill: { color: elem.fill || theme.card },
            shadow: elem.shadow !== false ? makeShadow() : null
          });
          if (elem.accentColor) {
            slide.addShape(pres.shapes.RECTANGLE, {
              x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 4, h: 0.06,
              fill: { color: elem.accentColor }
            });
          }
          if (elem.title) {
            slide.addText(elem.title, {
              x: (elem.x || 0.5) + 0.15, y: (elem.y || 1.2) + 0.15, w: (elem.w || 4) - 0.3, h: 0.4,
              fontSize: elem.titleSize || 14, fontFace: "Arial", color: elem.titleColor || "FFFFFF",
              bold: true, margin: 0
            });
          }
          if (elem.content) {
            const contentItems = elem.content.map((c, i) => ({
              text: c,
              options: { bullet: true, breakLine: i < elem.content.length - 1 }
            }));
            slide.addText(contentItems, {
              x: (elem.x || 0.5) + 0.15, y: (elem.y || 1.2) + 0.6, w: (elem.w || 4) - 0.3, h: elem.h - 0.8,
              fontSize: elem.contentSize || 11, color: elem.contentColor || theme.light,
              paraSpaceAfter: 6
            });
          }
        }
        else if (elem.type === 'stat') {
          slide.addShape(pres.shapes.RECTANGLE, {
            x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 2.2, h: elem.h || 1.4,
            fill: { color: theme.card },
            shadow: makeShadow()
          });
          slide.addShape(pres.shapes.RECTANGLE, {
            x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 2.2, h: 0.08,
            fill: { color: elem.valueColor || theme.secondary }
          });
          slide.addText(elem.value || '', {
            x: elem.x || 0.5, y: (elem.y || 1.2) + 0.3, w: elem.w || 2.2, h: 0.7,
            fontSize: 32, fontFace: "Arial Black", color: elem.valueColor || theme.secondary,
            bold: true, align: "center"
          });
          slide.addText(elem.label || '', {
            x: elem.x || 0.5, y: (elem.y || 1.2) + 1.0, w: elem.w || 2.2, h: 0.35,
            fontSize: 12, fontFace: "Arial", color: theme.muted, align: "center"
          });
        }
        else if (elem.type === 'table') {
          // Header row
          const colWidth = (elem.w || 9) / elem.headers.length;
          elem.headers.forEach((h, i) => {
            slide.addShape(pres.shapes.RECTANGLE, {
              x: (elem.x || 0.5) + i * colWidth, y: elem.y || 1.2, w: colWidth, h: 0.5,
              fill: { color: theme.card }
            });
            slide.addText(h, {
              x: (elem.x || 0.5) + i * colWidth, y: elem.y || 1.2, w: colWidth, h: 0.5,
              fontSize: 11, fontFace: "Arial", color: theme.secondary, bold: true,
              align: "center", valign: "middle"
            });
          });
          // Data rows
          elem.rows.forEach((row, ri) => {
            const y = (elem.y || 1.2) + 0.5 + ri * 0.6;
            const fillColor = ri % 2 === 0 ? theme.card : "293548";
            row.forEach((cell, ci) => {
              slide.addShape(pres.shapes.RECTANGLE, {
                x: (elem.x || 0.5) + ci * colWidth, y: y, w: colWidth, h: 0.6,
                fill: { color: fillColor }
              });
              slide.addText(cell, {
                x: (elem.x || 0.5) + ci * colWidth, y: y, w: colWidth, h: 0.6,
                fontSize: 10, fontFace: "Arial", color: theme.light,
                align: "center", valign: "middle"
              });
            });
          });
        }
        else if (elem.type === 'image_card') {
          if (elem.src) {
            slide.addShape(pres.shapes.RECTANGLE, {
              x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 3, h: elem.h || 4,
              fill: { color: theme.card }
            });
            slide.addImage(elem.src, {
              x: elem.x || 0.5, y: elem.y || 1.2, w: elem.w || 3, h: elem.h || 4
            });
          }
        }
        else if (elem.type === 'progress_bar') {
          slide.addShape(pres.shapes.RECTANGLE, {
            x: elem.x || 0.5, y: elem.y || 1.5, w: elem.w || 9, h: 0.3,
            fill: { color: theme.card }
          });
          slide.addShape(pres.shapes.RECTANGLE, {
            x: elem.x || 0.5, y: elem.y || 1.5, w: (elem.w || 9) * (elem.value / 100), h: 0.3,
            fill: { color: elem.color || theme.secondary }
          });
        }
      });
    }

    // Footer bar
    if (slideSpec.footer) {
      slide.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 5.35, w: 10, h: 0.275,
        fill: { color: theme.secondary }
      });
      slide.addText(slideSpec.footer, {
        x: 0.5, y: 5.0, w: 9, h: 0.3,
        fontSize: 12, fontFace: "Arial", color: theme.muted, align: "center"
      });
    }
  });

  return pres;
}

// Run from command line
const args = process.argv.slice(2);
if (args.length > 0) {
  const specPath = args[0];
  const outputPath = args[1] || `/tmp/ppt_${Date.now()}.pptx`;

  try {
    const spec = JSON.parse(require('fs').readFileSync(specPath, 'utf8'));
    const pres = createPresentation(spec);
    pres.writeFile({ fileName: outputPath })
      .then(() => console.log(`SUCCESS:${outputPath}`))
      .catch(err => console.error(`ERROR:${err.message}`));
  } catch (e) {
    console.error(`ERROR:${e.message}`);
  }
}

module.exports = { createPresentation };