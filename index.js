const JSZip = require("jszip");
const fs = require("fs");
const path = require("path");

// --- Normas URBE ---
const RULES = {
  paragraph: {
    lineSpacing: 480, // Doble espacio: 480/240 = 2.0
    firstLineIndent: 567, // Sangría primera línea: 5 espacios ≈ 1 cm ≈ 567 twips
    minLines: 4,
    maxLines: 10,
  },
  heading: {
    // El título en sí puede tener interlineado 1.5
    lineSpacingMin: 240, // Mínimo 1.0
    lineSpacingMax: 360, // Máximo 1.5
    // 3 espacios sencillos antes/después = 3 líneas × 12pt = 36pt = 720 twips
    spacingBefore: 720,
    spacingAfter: 720,
  },
  blockQuote: {
    lineSpacing: 240, // Interlineado sencillo
    minWords: 40, // Citas de 40+ palabras
  },
  margins: {
    // En twips (1 cm = 567 twips)
    left: 2268, // 4 cm
    right: 1701, // 3 cm
    top: 1701, // 3 cm
    bottom: 1701, // 3 cm
  },
  pageSize: {
    // Carta en twips
    width: 12240, // 21.59 cm
    height: 15840, // 27.94 cm
  },
  fontName: "Arial",
  fontSize: 24, // 12pt en half-points
  charsPerLine: 80,
};

const TOLERANCE = 0.05;

function inRange(value, expected) {
  const low = expected * (1 - TOLERANCE);
  const high = expected * (1 + TOLERANCE);
  return value >= low && value <= high;
}

function inRangeBetween(value, min, max) {
  return value >= min * (1 - TOLERANCE) && value <= max * (1 + TOLERANCE);
}

async function parseDocx(filePath) {
  const data = fs.readFileSync(filePath);
  const zip = await JSZip.loadAsync(data);

  const documentXml = await zip.file("word/document.xml").async("string");
  const stylesFile = zip.file("word/styles.xml");
  const stylesXml = stylesFile ? await stylesFile.async("string") : null;

  let themeMinorFont = null;
  let themeMajorFont = null;
  const themeFile = zip.file("word/theme/theme1.xml");
  if (themeFile) {
    const themeXml = await themeFile.async("string");
    const minorMatch = themeXml.match(
      /<a:minorFont>[\s\S]*?<a:latin typeface="([^"]*)"/,
    );
    if (minorMatch) themeMinorFont = minorMatch[1];
    const majorMatch = themeXml.match(
      /<a:majorFont>[\s\S]*?<a:latin typeface="([^"]*)"/,
    );
    if (majorMatch) themeMajorFont = majorMatch[1];
  }

  return { documentXml, stylesXml, themeMinorFont, themeMajorFont };
}

function getAttr(tag, attr) {
  const regex = new RegExp(`${attr}="([^"]*)"`, "i");
  const match = tag.match(regex);
  return match ? match[1] : null;
}

function findTags(xml, tagName) {
  const regex = new RegExp(`<${tagName}(\\s[^>]*)?\\/?>`, "gi");
  const matches = [];
  let m;
  while ((m = regex.exec(xml)) !== null) {
    matches.push(m[0]);
  }
  return matches;
}

function extractBlock(xml, tagName) {
  const blocks = [];
  const closeTag = `</${tagName}>`;
  const regex = new RegExp(`<${tagName}(>|\\s|/)`, "g");
  let match;

  while ((match = regex.exec(xml)) !== null) {
    const start = match.index;
    const charAfterName = match[1];
    if (charAfterName === "/") continue;

    const end = xml.indexOf(closeTag, start);
    if (end === -1) break;
    blocks.push(xml.substring(start, end + closeTag.length));
    regex.lastIndex = end + closeTag.length;
  }
  return blocks;
}

function parseStyles(stylesXml) {
  const styles = {};
  let defaults = { pPr: {}, rPr: {} };
  let defaultParagraphStyleId = null;

  if (!stylesXml) return { styles, defaults, defaultParagraphStyleId };

  const docDefaults = extractBlock(stylesXml, "w:docDefaults");
  if (docDefaults.length > 0) {
    const dd = docDefaults[0];
    const rPrDefault = extractBlock(dd, "w:rPrDefault");
    if (rPrDefault.length > 0) {
      defaults.rPr = parseRunProps(rPrDefault[0]);
    }
    const pPrDefault = extractBlock(dd, "w:pPrDefault");
    if (pPrDefault.length > 0) {
      defaults.pPr = parseParagraphProps(pPrDefault[0]);
    }
  }

  const styleBlocks = extractBlock(stylesXml, "w:style");
  for (const block of styleBlocks) {
    const styleTag = block.match(/<w:style[^>]*>/);
    if (!styleTag) continue;
    const styleId = getAttr(styleTag[0], "w:styleId");
    if (!styleId) continue;

    const styleType = getAttr(styleTag[0], "w:type");
    const isDefault = getAttr(styleTag[0], "w:default");
    if (styleType === "paragraph" && isDefault === "1") {
      defaultParagraphStyleId = styleId;
    }

    const basedOnTags = findTags(block, "w:basedOn");
    const basedOn =
      basedOnTags.length > 0 ? getAttr(basedOnTags[0], "w:val") : null;

    styles[styleId] = {
      basedOn,
      pPr: parseParagraphProps(block),
      rPr: parseRunProps(block),
    };
  }

  return { styles, defaults, defaultParagraphStyleId };
}

function parseParagraphProps(xml) {
  const props = {};

  const spacingTags = findTags(xml, "w:spacing");
  if (spacingTags.length > 0) {
    const tag = spacingTags[0];
    const line = getAttr(tag, "w:line");
    const lineRule = getAttr(tag, "w:lineRule");
    const before = getAttr(tag, "w:before");
    const after = getAttr(tag, "w:after");
    if (line) props.lineSpacing = parseInt(line, 10);
    if (lineRule) props.lineRule = lineRule;
    if (before) props.spacingBefore = parseInt(before, 10);
    if (after) props.spacingAfter = parseInt(after, 10);
  }

  const indTags = findTags(xml, "w:ind");
  if (indTags.length > 0) {
    const tag = indTags[0];
    const firstLine = getAttr(tag, "w:firstLine");
    const left = getAttr(tag, "w:left");
    const right = getAttr(tag, "w:right");
    if (firstLine) props.firstLineIndent = parseInt(firstLine, 10);
    if (left) props.indentLeft = parseInt(left, 10);
    if (right) props.indentRight = parseInt(right, 10);
  }

  return props;
}

function parseRunProps(xml) {
  const props = {};

  const fontTags = findTags(xml, "w:rFonts");
  if (fontTags.length > 0) {
    const tag = fontTags[0];
    const ascii = getAttr(tag, "w:ascii");
    const asciiTheme = getAttr(tag, "w:asciiTheme");
    if (ascii) props.fontName = ascii;
    if (asciiTheme) props.fontTheme = asciiTheme;
  }

  const szTags = findTags(xml, "w:sz");
  if (szTags.length > 0) {
    const val = getAttr(szTags[0], "w:val");
    if (val) props.fontSize = parseInt(val, 10);
  }

  const boldTags = findTags(xml, "w:b");
  if (boldTags.length > 0) {
    const val = getAttr(boldTags[0], "w:val");
    props.bold = val === null || val === "1" || val === "true";
  }

  return props;
}

function resolveFont(props, themeMinorFont, themeMajorFont) {
  if (props.fontName) return props.fontName;
  if (props.fontTheme) {
    if (props.fontTheme === "minorHAnsi" || props.fontTheme === "minorAscii")
      return themeMinorFont || null;
    if (props.fontTheme === "majorHAnsi" || props.fontTheme === "majorAscii")
      return themeMajorFont || null;
  }
  return null;
}

function resolveStyle(styleId, stylesMap, defaults) {
  const resolved = { pPr: { ...defaults.pPr }, rPr: { ...defaults.rPr } };
  if (!styleId || !stylesMap[styleId]) return resolved;

  const chain = [];
  let current = styleId;
  const visited = new Set();
  while (current && stylesMap[current] && !visited.has(current)) {
    visited.add(current);
    chain.unshift(current);
    current = stylesMap[current].basedOn;
  }

  for (const id of chain) {
    const style = stylesMap[id];
    Object.assign(resolved.pPr, style.pPr);
    Object.assign(resolved.rPr, style.rPr);
  }

  return resolved;
}

function getTextContent(paragraphXml) {
  const textMatches = paragraphXml.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) || [];
  return textMatches
    .map((t) => {
      const m = t.match(/<w:t[^>]*>([^<]*)<\/w:t>/);
      return m ? m[1] : "";
    })
    .join("");
}

function hasPageBreak(paragraphXml) {
  return (
    paragraphXml.includes("<w:lastRenderedPageBreak") ||
    paragraphXml.includes('w:type="page"')
  );
}

function isHeadingByFormat(text, runPropsArray) {
  if (text.length > 120 || text.length === 0) return false;
  const allBold =
    runPropsArray.length > 0 && runPropsArray.every((rp) => rp.bold);
  if (!allBold) return false;
  const letters = text.replace(/[^a-záéíóúñüA-ZÁÉÍÓÚÑÜ]/g, "");
  if (letters.length === 0) return false;
  const upperLetters = letters.replace(/[^A-ZÁÉÍÓÚÑÜ]/g, "");
  return upperLetters.length / letters.length > 0.7;
}

function isHeadingStyle(styleId, stylesMap) {
  if (!styleId) return false;
  if (/^(Heading|Titulo|Ttulo)\d+$/i.test(styleId)) return true;
  const style = stylesMap[styleId];
  if (!style) return false;
  const visited = new Set();
  let current = style.basedOn;
  while (current && !visited.has(current)) {
    visited.add(current);
    if (/^(Heading|Titulo|Ttulo)\d+$/i.test(current)) return true;
    current = stylesMap[current] ? stylesMap[current].basedOn : null;
  }
  return false;
}

// Detect block quote: single spacing + indented both sides + 40+ words
function isBlockQuote(effectivePPr, lineSpacing, lineRule, text) {
  const wordCount = text.split(/\s+/).filter((w) => w.length > 0).length;
  if (wordCount < RULES.blockQuote.minWords) return false;
  // Block quotes have left+right indent and single spacing
  if (effectivePPr.indentLeft > 0 && effectivePPr.indentRight > 0) return true;
  // Also detect by single spacing + indent on a long paragraph
  if (
    lineRule === "auto" &&
    lineSpacing &&
    inRange(lineSpacing, RULES.blockQuote.lineSpacing) &&
    effectivePPr.indentLeft > 0
  )
    return true;
  return false;
}

// Detect chapter cover pages: large font titles like "CAPÍTULO II" (36pt) or "MARCO TEÓRICO" (18pt)
// These are decorative and don't follow normal heading rules
function isChapterCover(text, runPropsArray) {
  if (text.length > 80 || text.length === 0) return false;
  // Must be mostly uppercase
  const letters = text.replace(/[^a-záéíóúñüA-ZÁÉÍÓÚÑÜ]/g, "");
  if (letters.length === 0) return false;
  const upperLetters = letters.replace(/[^A-ZÁÉÍÓÚÑÜ]/g, "");
  if (upperLetters.length / letters.length < 0.7) return false;
  // Must have a font size larger than 12pt (>24 half-points)
  for (const rp of runPropsArray) {
    if (rp.fontSize && rp.fontSize > RULES.fontSize) return true;
  }
  return false;
}

function estimateLines(text, charsPerLine) {
  return Math.ceil(text.length / charsPerLine);
}

// --- Validate page margins and size from sectPr ---
function validatePageSetup(documentXml) {
  const errors = [];

  const sectPrBlocks =
    documentXml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g) || [];

  for (let i = 0; i < sectPrBlocks.length; i++) {
    const sect = sectPrBlocks[i];
    const sectionLabel = sectPrBlocks.length > 1 ? ` (seccion ${i + 1})` : "";

    // Page size
    const pgSzTags = findTags(sect, "w:pgSz");
    if (pgSzTags.length > 0) {
      const w = parseInt(getAttr(pgSzTags[0], "w:w") || "0", 10);
      const h = parseInt(getAttr(pgSzTags[0], "w:h") || "0", 10);
      if (
        !inRange(w, RULES.pageSize.width) ||
        !inRange(h, RULES.pageSize.height)
      ) {
        const actualW = (w / 567).toFixed(1);
        const actualH = (h / 567).toFixed(1);
        errors.push(
          `Tamano de pagina${sectionLabel}: ${actualW}cm x ${actualH}cm, se requiere Carta (21.6cm x 27.9cm)`,
        );
      }
    }

    // Margins
    const pgMarTags = findTags(sect, "w:pgMar");
    if (pgMarTags.length > 0) {
      const tag = pgMarTags[0];
      const left = parseInt(getAttr(tag, "w:left") || "0", 10);
      const right = parseInt(getAttr(tag, "w:right") || "0", 10);
      const top = parseInt(getAttr(tag, "w:top") || "0", 10);
      const bottom = parseInt(getAttr(tag, "w:bottom") || "0", 10);

      if (!inRange(left, RULES.margins.left)) {
        errors.push(
          `Margen izquierdo${sectionLabel}: ${(left / 567).toFixed(1)}cm, se requiere 4cm`,
        );
      }
      if (!inRange(right, RULES.margins.right)) {
        errors.push(
          `Margen derecho${sectionLabel}: ${(right / 567).toFixed(1)}cm, se requiere 3cm`,
        );
      }
      if (!inRange(top, RULES.margins.top)) {
        errors.push(
          `Margen superior${sectionLabel}: ${(top / 567).toFixed(1)}cm, se requiere 3cm`,
        );
      }
      if (!inRange(bottom, RULES.margins.bottom)) {
        errors.push(
          `Margen inferior${sectionLabel}: ${(bottom / 567).toFixed(1)}cm, se requiere 3cm`,
        );
      }
    }
  }

  return errors;
}

async function validateDocument(filePath) {
  const { documentXml, stylesXml, themeMinorFont, themeMajorFont } =
    await parseDocx(filePath);
  const { styles, defaults, defaultParagraphStyleId } = parseStyles(stylesXml);

  const paragraphs = extractBlock(documentXml, "w:p");

  console.log(`\nArchivo: ${path.basename(filePath)}`);
  console.log("=".repeat(60));

  // --- 1. Validar configuración de página ---
  const pageErrors = validatePageSetup(documentXml);
  if (pageErrors.length > 0) {
    console.log("\n  CONFIGURACION DE PAGINA:\n");
    for (const err of pageErrors) {
      console.log(`    - ${err}`);
    }
    console.log();
  }

  // --- 2. Validar párrafos ---
  const errors = [];
  let paragraphIndex = 0;

  for (const pXml of paragraphs) {
    const text = getTextContent(pXml).trim();
    if (!text) continue;
    if (hasPageBreak(pXml)) continue;

    paragraphIndex++;
    const paragraphErrors = [];

    const pStyleTags = findTags(pXml, "w:pStyle");
    const explicitStyleId =
      pStyleTags.length > 0 ? getAttr(pStyleTags[0], "w:val") : null;
    const styleId = explicitStyleId || defaultParagraphStyleId;
    const inherited = resolveStyle(styleId, styles, defaults);

    const directPPr = parseParagraphProps(pXml);
    const effectivePPr = { ...inherited.pPr, ...directPPr };

    const runs = extractBlock(pXml, "w:r");
    const runPropsArray = runs
      .filter((r) => getTextContent(r).trim().length > 0)
      .map((r) => {
        const direct = parseRunProps(r);
        const merged = { ...inherited.rPr };
        for (const [key, value] of Object.entries(direct)) {
          if (value !== undefined && value !== null) {
            merged[key] = value;
          }
        }
        return merged;
      });

    // Skip chapter cover pages (decorative titles with large fonts)
    if (isChapterCover(text, runPropsArray)) continue;

    const lineSpacing = effectivePPr.lineSpacing;
    const lineRule = effectivePPr.lineRule || "auto";

    // Detect heading: by style OR by format, but NOT if it has double spacing
    // (double spacing = subpoint/subpunto, not a heading)
    const hasDoubleSpacing =
      lineSpacing && lineRule === "auto" && inRange(lineSpacing, RULES.paragraph.lineSpacing);
    const isHeading =
      isHeadingStyle(styleId, styles) ||
      (isHeadingByFormat(text, runPropsArray) && !hasDoubleSpacing);

    const blockQuote =
      !isHeading && isBlockQuote(effectivePPr, lineSpacing, lineRule, text);

    if (isHeading) {
      // --- VALIDACIONES PARA TITULOS ---

      // Interlineado del título: permitido entre 1.0 y 1.5
      if (
        !lineSpacing ||
        lineRule !== "auto" ||
        !inRangeBetween(
          lineSpacing,
          RULES.heading.lineSpacingMin,
          RULES.heading.lineSpacingMax,
        )
      ) {
        const actual = lineSpacing
          ? `${(lineSpacing / 240).toFixed(1)}`
          : "no definido";
        paragraphErrors.push(
          `Interlineado titulo: ${actual}, se requiere entre 1.0 y 1.5`,
        );
      }

      // Espacio antes: 3 espacios sencillos = 36pt = 720 twips
      const spacingBefore = effectivePPr.spacingBefore;
      if (
        !spacingBefore ||
        !inRange(spacingBefore, RULES.heading.spacingBefore)
      ) {
        const actualPt = spacingBefore
          ? spacingBefore / 20 + "pt"
          : "no definido";
        /*  paragraphErrors.push(
          `Espacio antes del titulo: ${actualPt}, se requiere 36pt (3 espacios sencillos)`
        );*/
      }

      // TODO: Espacio después del título (ignorado por ahora)
    } else if (blockQuote) {
      // --- VALIDACIONES PARA CITAS LARGAS (40+ palabras) ---

      // Interlineado sencillo
      if (
        !lineSpacing ||
        lineRule !== "auto" ||
        !inRange(lineSpacing, RULES.blockQuote.lineSpacing)
      ) {
        const actual = lineSpacing
          ? `${(lineSpacing / 240).toFixed(1)}`
          : "no definido";
        paragraphErrors.push(
          `Interlineado cita: ${actual}, se requiere 1.0 (sencillo)`,
        );
      }

      // Sangría izquierda (5 espacios ≈ 567 twips desde el margen)
      const indLeft = effectivePPr.indentLeft;
      if (!indLeft || !inRange(indLeft, RULES.paragraph.firstLineIndent)) {
        const actualCm = indLeft
          ? (indLeft / 567).toFixed(2) + " cm"
          : "no definida";
        paragraphErrors.push(
          `Sangria izquierda cita: ${actualCm}, se requiere 1 cm`,
        );
      }

      // Sangría derecha (5 espacios ≈ 567 twips)
      const indRight = effectivePPr.indentRight;
      if (!indRight || !inRange(indRight, RULES.paragraph.firstLineIndent)) {
        const actualCm = indRight
          ? (indRight / 567).toFixed(2) + " cm"
          : "no definida";
        paragraphErrors.push(
          `Sangria derecha cita: ${actualCm}, se requiere 1 cm`,
        );
      }
    } else {
      // --- VALIDACIONES PARA PARRAFOS NORMALES ---

      // Interlineado doble
      if (
        !lineSpacing ||
        lineRule !== "auto" ||
        !inRange(lineSpacing, RULES.paragraph.lineSpacing)
      ) {
        const actual = lineSpacing
          ? `${(lineSpacing / 240).toFixed(1)}`
          : "no definido";
        paragraphErrors.push(`Interlineado: ${actual}, se requiere 2.0`);
      }

      // Sangría primera línea
      const firstIndent = effectivePPr.firstLineIndent;
      if (
        !firstIndent ||
        !inRange(firstIndent, RULES.paragraph.firstLineIndent)
      ) {
        const actualCm = firstIndent
          ? (firstIndent / 567).toFixed(2) + " cm"
          : "no definida";
        paragraphErrors.push(
          `Sangria primera linea: ${actualCm}, se requiere 1 cm`,
        );
      }

      // Líneas estimadas (4-10)
      const estimatedLines = estimateLines(text, RULES.charsPerLine);
      if (
        estimatedLines < RULES.paragraph.minLines ||
        estimatedLines > RULES.paragraph.maxLines
      ) {
        paragraphErrors.push(
          `Lineas estimadas: ~${estimatedLines} (${text.length} chars), se requieren entre ${RULES.paragraph.minLines} y ${RULES.paragraph.maxLines}`,
        );
      }
    }

    // --- VALIDACIONES COMUNES (todos los tipos) ---
    if (runPropsArray.length > 0) {
      let fontError = null;
      let sizeError = null;

      for (const rp of runPropsArray) {
        const resolvedFontName = resolveFont(
          rp,
          themeMinorFont,
          themeMajorFont,
        );
        if (
          resolvedFontName &&
          resolvedFontName.toLowerCase() !== RULES.fontName.toLowerCase()
        ) {
          fontError = resolvedFontName;
        }
        const fontSize = rp.fontSize;
        if (fontSize && fontSize !== RULES.fontSize) {
          sizeError = fontSize;
        }
      }

      if (fontError) {
        paragraphErrors.push(`Fuente: "${fontError}", se requiere Arial`);
      }
      if (sizeError) {
        paragraphErrors.push(
          `Tamano de fuente: ${sizeError / 2}pt, se requiere 12pt`,
        );
      }
    }

    if (paragraphErrors.length > 0) {
      let type = "PARRAFO";
      if (isHeading) type = "TITULO";
      else if (blockQuote) type = "CITA";

      const preview = text.substring(0, 80) + (text.length > 80 ? "..." : "");
      errors.push({
        index: paragraphIndex,
        type,
        preview,
        errors: paragraphErrors,
      });
    }
  }

  // --- Reporte ---
  if (pageErrors.length === 0 && errors.length === 0) {
    console.log(`\n  RESULTADO: El documento cumple con las normas URBE.\n`);
  } else {
    if (errors.length > 0) {
      console.log(
        `\n  Se encontraron errores en ${errors.length} elemento(s):\n`,
      );
      for (const e of errors) {
        console.log(`  ${e.type} ${e.index}: "${e.preview}"`);
        for (const err of e.errors) {
          console.log(`    - ${err}`);
        }
        console.log();
      }
    }
    console.log("=".repeat(60));
    const total = pageErrors.length + errors.length;
    console.log(`  TOTAL: ${total} error(es).\n`);
  }

  return pageErrors.length === 0 && errors.length === 0;
}

// --- CLI ---
const filePath = process.argv[2];

if (!filePath) {
  console.error("Uso: node index.js <archivo.docx>");
  process.exit(1);
}

validateDocument(path.resolve(filePath))
  .then((valid) => process.exit(valid ? 0 : 1))
  .catch((err) => {
    console.error(`Error al procesar el archivo: ${err.message}`);
    process.exit(1);
  });
