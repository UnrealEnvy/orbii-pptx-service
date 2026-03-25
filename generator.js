const Anthropic = require("@anthropic-ai/sdk");
const pptxgen = require("pptxgenjs");
const { iconToBase64 } = require("./icons");

const SYSTEM_PROMPT = `You are Orbii's presentation engine. You create beautiful, educational presentations for students.

The user will give you a topic or prompt. You must return a single valid JSON object — no markdown, no backticks, no explanation, just raw JSON.

LANGUAGE RULES:
- If the user's prompt is in Hebrew, ALL slide content must be in Hebrew
- If the user's prompt is in English, ALL slide content must be in English
- Use natural, fluent language appropriate for students — never translated-sounding
- Hebrew text must be grammatically correct and right-to-left ready

PALETTE RULES:
- Choose colors that fit the topic. Examples:
  - Science/space: deep navy + electric blue + cyan accent
  - History: dark brown + warm gold + cream
  - Nature/biology: deep forest green + lime + warm white
  - Tech/coding: pure black + electric green + white
  - Math: deep indigo + purple + soft lavender
  - Art/music: deep charcoal + coral + amber
- NEVER use generic purple gradients
- primary: always a very dark background hex (no # prefix)
- accent: vivid color for icons and highlights
- accentAlt: second vivid color for variety
- cardBg: slightly lighter than primary
- textOnDark: almost always FFFFFF
- textMuted: ~60% brightness muted color
- dotColors: array of 4 vivid hex colors

ICON RULES:
- Every slide must have an "icon" field
- Choose the most semantically meaningful icon
- Use only: FaAtom, FaBook, FaFlask, FaMicroscope, FaDna, FaBrain, FaRocket, FaStar,
  FaHeart, FaTree, FaGlobe, FaMusic, FaPalette, FaCode, FaCalculator, FaHistory,
  FaLandmark, FaLeaf, FaFire, FaDog, FaBug, FaSeedling, FaSun, FaMoon, FaSnowflake,
  FaBolt, FaShieldAlt, FaTrophy, FaMedal, FaClock, FaFlag, FaChartBar,
  FaGraduationCap, FaSchool, FaPencilAlt, FaLightbulb, FaSearch, FaUsers,
  FaChild, FaHandshake, FaPaw, FaWater, FaMountain,
  GiLion, GiElephant, GiDolphin, GiButterfly, GiDinosaur, GiVolcano, GiPlanet,
  GiDna2, GiChemicalDrop, GiSolarSystem, GiAncientColumns,
  HiLightBulb, HiAcademicCap, HiBeaker, HiGlobe, HiUsers, HiStar,
  MdScience, MdHistory, MdNature, MdMusicNote, MdSportsBasketball

SLIDE COUNT:
- Respect user-specified count if mentioned
- Otherwise: minimum 5, maximum 12 slides
- Always start with "title" slide, end with "closing" slide
- Mix types: bullets, cards, stats for variety

CONTENT QUALITY:
- Genuinely educational and accurate — no filler
- Cards: exactly 3 items. Stats: exactly 3 items. Bullets: 3-5 items.

Return exactly this JSON structure, no other text:
{
  "title": "...",
  "subtitle": "...",
  "palette": {
    "primary": "0A0F1E",
    "secondary": "0D1B2A",
    "accent": "4361EE",
    "accentAlt": "F72585",
    "cardBg": "111827",
    "textOnDark": "FFFFFF",
    "textMuted": "8892A4",
    "dotColors": ["4361EE","F72585","7209B7","3A0CA3"]
  },
  "slides": [
    { "index": 1, "type": "title", "heading": "...", "subheading": "...", "icon": "FaRocket" },
    { "index": 2, "type": "bullets", "heading": "...", "bullets": ["...","...","...","..."], "icon": "FaBook" },
    { "index": 3, "type": "cards", "heading": "...", "cards": [{"icon":"FaFlask","label":"...","desc":"..."},{"icon":"FaBrain","label":"...","desc":"..."},{"icon":"FaLightbulb","label":"...","desc":"..."}] },
    { "index": 4, "type": "stats", "heading": "...", "stats": [{"num":"...","label":"..."},{"num":"...","label":"..."},{"num":"...","label":"..."}], "quote": "...", "quoteSource": "...", "icon": "FaChartBar" },
    { "index": 5, "type": "closing", "heading": "...", "subheading": "...", "bullets": ["...","...","..."], "icon": "FaStar" }
  ]
}`;

function isHebrew(text) {
  return /[\u0590-\u05FF]/.test(text || "");
}

function hex(c) { return c.startsWith("#") ? c.slice(1) : c; }

async function buildPptx(json) {
  const { palette, slides } = json;
  const P = palette;
  const total = slides.length;
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = json.title;

  // Pre-render all unique icons needed
  const iconNames = [...new Set(slides.flatMap(s => {
    const names = [s.icon];
    if (s.cards) s.cards.forEach(c => names.push(c.icon));
    return names.filter(Boolean);
  }))];

  const iconCache = {};
  await Promise.all(iconNames.map(async name => {
    iconCache[name] = {
      white:  await iconToBase64(name, "#FFFFFF", 256),
      accent: await iconToBase64(name, "#" + hex(P.accent), 256),
      accentAlt: await iconToBase64(name, "#" + hex(P.accentAlt || P.accent), 256),
    };
  }));

  const makeShadow = () => ({ type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.2 });

  for (const slide of slides) {
    const rtl = isHebrew(slide.heading || (slide.bullets||[])[0] || "");
    const dir = rtl ? "right" : "left";
    const s = pres.addSlide();
    s.background = { color: hex(P.primary) };

    // ── Orbii branding (every slide) ──────────────────────────
    // Wordmark top-right
    s.addText("Orbii", {
      x: 8.6, y: 0.12, w: 1.2, h: 0.35,
      fontSize: 14, bold: true, color: hex(P.textOnDark),
      align: "right", fontFace: "Arial"
    });
    // Accent top bar
    s.addShape(pres.shapes.RECTANGLE, {
      x: 0, y: 0, w: 10, h: 0.06,
      fill: { color: hex(P.accent) }, line: { color: hex(P.accent) }
    });
    // Slide number pill bottom center
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
      x: 4.4, y: 5.25, w: 1.2, h: 0.28,
      fill: { color: "FFFFFF", transparency: 88 },
      line: { color: "FFFFFF", transparency: 70 },
      rectRadius: 0.14
    });
    s.addText(`${slide.index} / ${total}`, {
      x: 4.4, y: 5.25, w: 1.2, h: 0.28,
      fontSize: 9, color: "FFFFFF", align: "center",
      fontFace: "Arial", transparency: 40
    });

    const dotColors = P.dotColors || [P.accent, P.accentAlt, P.accent, P.accentAlt];

    // ── TITLE SLIDE ───────────────────────────────────────────
    if (slide.type === "title") {
      // Decorative circles
      s.addShape(pres.shapes.OVAL, {
        x: -1.2, y: -1.2, w: 4, h: 4,
        fill: { color: hex(P.accent), transparency: 90 },
        line: { color: hex(P.accent), transparency: 90 }
      });
      s.addShape(pres.shapes.OVAL, {
        x: 8, y: 3.5, w: 3, h: 3,
        fill: { color: hex(P.accentAlt || P.accent), transparency: 92 },
        line: { color: hex(P.accentAlt || P.accent), transparency: 92 }
      });
      // Icon circle
      s.addShape(pres.shapes.OVAL, {
        x: 4.1, y: 0.6, w: 1.8, h: 1.8,
        fill: { color: hex(P.accent), transparency: 80 },
        line: { color: hex(P.accent), transparency: 60 }
      });
      s.addImage({ data: iconCache[slide.icon]?.white || iconCache["FaStar"]?.white, x: 4.35, y: 0.85, w: 1.3, h: 1.3 });
      // Title
      s.addText(slide.heading, {
        x: 0.5, y: 2.65, w: 9, h: 1.1,
        fontSize: 38, bold: true, color: hex(P.textOnDark),
        align: "center", fontFace: "Arial", rtlMode: rtl,
        shadow: makeShadow()
      });
      // Subtitle
      if (slide.subheading) {
        s.addText(slide.subheading, {
          x: 1, y: 3.8, w: 8, h: 0.7,
          fontSize: 17, color: hex(P.textMuted),
          align: "center", fontFace: "Arial", rtlMode: rtl
        });
      }
      // Accent line under title
      s.addShape(pres.shapes.RECTANGLE, {
        x: 4.1, y: 3.72, w: 1.8, h: 0.05,
        fill: { color: hex(P.accent) }, line: { color: hex(P.accent) }
      });
    }

    // ── BULLETS SLIDE ─────────────────────────────────────────
    else if (slide.type === "bullets") {
      // Heading bar
      s.addShape(pres.shapes.RECTANGLE, {
        x: 0, y: 0.55, w: 10, h: 0.85,
        fill: { color: hex(P.cardBg) }, line: { color: hex(P.cardBg) }
      });
      // Icon in heading
      s.addImage({
        data: iconCache[slide.icon]?.accent || iconCache["FaBook"]?.accent,
        x: rtl ? 9.1 : 0.3, y: 0.62, w: 0.55, h: 0.55
      });
      s.addText(slide.heading, {
        x: rtl ? 0.4 : 1.05, y: 0.55, w: 8.5, h: 0.85,
        fontSize: 22, bold: true, color: hex(P.textOnDark),
        align: dir, valign: "middle", fontFace: "Arial",
        rtlMode: rtl, margin: 0
      });

      // Bullet items
      (slide.bullets || []).forEach((text, i) => {
        const y = 1.62 + i * 0.78;
        const dotColor = hex(dotColors[i % dotColors.length]);
        // Card bg
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
          x: 0.35, y, w: 9.3, h: 0.65,
          fill: { color: hex(P.cardBg) },
          line: { color: dotColor, width: 0.5, transparency: 50 },
          rectRadius: 0.08,
          shadow: makeShadow()
        });
        // Colored dot
        s.addShape(pres.shapes.OVAL, {
          x: rtl ? 9.15 : 0.55, y: y + 0.22, w: 0.2, h: 0.2,
          fill: { color: dotColor }, line: { color: dotColor }
        });
        // Text
        s.addText(text, {
          x: rtl ? 0.55 : 0.9, y, w: rtl ? 8.45 : 8.1, h: 0.65,
          fontSize: 14, color: hex(P.textOnDark),
          align: dir, valign: "middle", fontFace: "Arial",
          rtlMode: rtl, margin: 0, wrap: true
        });
      });
    }

    // ── CARDS SLIDE ───────────────────────────────────────────
    else if (slide.type === "cards") {
      s.addText(slide.heading, {
        x: 0.4, y: 0.5, w: 9.2, h: 0.75,
        fontSize: 24, bold: true, color: hex(P.textOnDark),
        align: dir, valign: "middle", fontFace: "Arial", rtlMode: rtl
      });

      const cards = slide.cards || [];
      const cardW = 2.8;
      const gap = (10 - 0.7 - cards.length * cardW) / (cards.length - 1);

      cards.forEach((card, i) => {
        const x = 0.35 + i * (cardW + gap);
        const dotColor = hex(dotColors[i % dotColors.length]);
        // Card background
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
          x, y: 1.4, w: cardW, h: 3.6,
          fill: { color: hex(P.cardBg) },
          line: { color: dotColor, width: 1 },
          rectRadius: 0.14,
          shadow: makeShadow()
        });
        // Top accent bar on card
        s.addShape(pres.shapes.RECTANGLE, {
          x, y: 1.4, w: cardW, h: 0.07,
          fill: { color: dotColor }, line: { color: dotColor }
        });
        // Icon circle
        s.addShape(pres.shapes.OVAL, {
          x: x + cardW / 2 - 0.45, y: 1.65, w: 0.9, h: 0.9,
          fill: { color: dotColor, transparency: 75 },
          line: { color: dotColor, transparency: 50 }
        });
        // Icon
        const cardIconData = iconCache[card.icon]?.accent || iconCache["FaStar"]?.accent;
        s.addImage({ data: cardIconData, x: x + cardW / 2 - 0.3, y: 1.72, w: 0.6, h: 0.6 });
        // Label
        s.addText(card.label, {
          x: x + 0.1, y: 2.65, w: cardW - 0.2, h: 0.55,
          fontSize: 14, bold: true, color: hex(P.textOnDark),
          align: "center", fontFace: "Arial", rtlMode: rtl
        });
        // Description
        s.addText(card.desc, {
          x: x + 0.15, y: 3.25, w: cardW - 0.3, h: 1.5,
          fontSize: 11, color: hex(P.textMuted),
          align: "center", fontFace: "Arial", rtlMode: rtl, wrap: true
        });
      });
    }

    // ── STATS SLIDE ───────────────────────────────────────────
    else if (slide.type === "stats") {
      s.addText(slide.heading, {
        x: 0.4, y: 0.5, w: 9.2, h: 0.75,
        fontSize: 24, bold: true, color: hex(P.textOnDark),
        align: dir, fontFace: "Arial", rtlMode: rtl
      });

      const stats = slide.stats || [];
      stats.forEach((st, i) => {
        const x = 0.35 + i * 3.15;
        const dotColor = hex(dotColors[i % dotColors.length]);
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
          x, y: 1.4, w: 2.9, h: 1.8,
          fill: { color: hex(P.cardBg) },
          line: { color: dotColor, width: 1 },
          rectRadius: 0.12,
          shadow: makeShadow()
        });
        s.addShape(pres.shapes.RECTANGLE, {
          x, y: 1.4, w: 2.9, h: 0.07,
          fill: { color: dotColor }, line: { color: dotColor }
        });
        s.addText(st.num, {
          x, y: 1.5, w: 2.9, h: 0.85,
          fontSize: 38, bold: true, color: dotColor,
          align: "center", fontFace: "Arial"
        });
        s.addText(st.label, {
          x: x + 0.1, y: 2.35, w: 2.7, h: 0.7,
          fontSize: 11, color: hex(P.textMuted),
          align: "center", fontFace: "Arial", rtlMode: rtl, wrap: true
        });
      });

      // Quote box
      if (slide.quote) {
        const qAccent = hex(P.accent);
        s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
          x: 0.35, y: 3.4, w: 9.3, h: 1.65,
          fill: { color: hex(P.cardBg) },
          line: { color: qAccent, width: 1 },
          rectRadius: 0.12,
          shadow: makeShadow()
        });
        s.addShape(pres.shapes.RECTANGLE, {
          x: rtl ? 9.3 : 0.35, y: 3.4, w: 0.3, h: 1.65,
          fill: { color: qAccent }, line: { color: qAccent }
        });
        s.addText(`"${slide.quote}"`, {
          x: 0.8, y: 3.5, w: 8.4, h: 0.85,
          fontSize: 14, italic: true, color: hex(P.textOnDark),
          align: dir, fontFace: "Arial", rtlMode: rtl, wrap: true
        });
        if (slide.quoteSource) {
          s.addText(`— ${slide.quoteSource}`, {
            x: 0.8, y: 4.35, w: 8.4, h: 0.45,
            fontSize: 11, color: hex(P.textMuted),
            align: dir, fontFace: "Arial", rtlMode: rtl
          });
        }
      }
    }

    // ── CLOSING SLIDE ─────────────────────────────────────────
    else if (slide.type === "closing") {
      // Decorative circles
      s.addShape(pres.shapes.OVAL, {
        x: -1, y: -1, w: 4, h: 4,
        fill: { color: hex(P.accent), transparency: 90 },
        line: { color: hex(P.accent), transparency: 90 }
      });
      s.addShape(pres.shapes.OVAL, {
        x: 7.5, y: 3, w: 3.5, h: 3.5,
        fill: { color: hex(P.accentAlt || P.accent), transparency: 92 },
        line: { color: hex(P.accentAlt || P.accent), transparency: 92 }
      });
      // Icon
      s.addShape(pres.shapes.OVAL, {
        x: 4.1, y: 0.45, w: 1.8, h: 1.8,
        fill: { color: hex(P.accent), transparency: 78 },
        line: { color: hex(P.accent), transparency: 60 }
      });
      s.addImage({ data: iconCache[slide.icon]?.white || iconCache["FaStar"]?.white, x: 4.35, y: 0.7, w: 1.3, h: 1.3 });
      // Heading
      s.addText(slide.heading, {
        x: 0.5, y: 2.45, w: 9, h: 0.9,
        fontSize: 32, bold: true, color: hex(P.textOnDark),
        align: "center", fontFace: "Arial", rtlMode: rtl,
        shadow: makeShadow()
      });
      // Accent line
      s.addShape(pres.shapes.RECTANGLE, {
        x: 4.1, y: 3.4, w: 1.8, h: 0.05,
        fill: { color: hex(P.accent) }, line: { color: hex(P.accent) }
      });
      // Subheading
      if (slide.subheading) {
        s.addText(slide.subheading, {
          x: 1, y: 3.52, w: 8, h: 0.55,
          fontSize: 15, color: hex(P.textMuted),
          align: "center", fontFace: "Arial", rtlMode: rtl
        });
      }
      // Closing bullets as small dots row
      if (slide.bullets && slide.bullets.length) {
        slide.bullets.forEach((b, i) => {
          const dotColor = hex(dotColors[i % dotColors.length]);
          const y = 4.18 + i * 0.35;
          s.addShape(pres.shapes.OVAL, {
            x: rtl ? 8.85 : 0.5, y: y + 0.08, w: 0.14, h: 0.14,
            fill: { color: dotColor }, line: { color: dotColor }
          });
          s.addText(b, {
            x: rtl ? 0.5 : 0.75, y, w: rtl ? 8.25 : 8.6, h: 0.32,
            fontSize: 12, color: hex(P.textMuted),
            align: dir, fontFace: "Arial", rtlMode: rtl
          });
        });
      }
    }
  }

  return await pres.write({ outputType: "nodebuffer" });
}

async function generatePresentation(userPrompt, apiKey) {
  // 1. Call Claude API
  const client = new Anthropic({ apiKey });
  const message = await client.messages.create({
    model: "claude-sonnet-4-6",
    max_tokens: 4096,
    system: SYSTEM_PROMPT,
    messages: [{ role: "user", content: userPrompt }]
  });

  const raw = message.content[0].text.trim();
  const json = JSON.parse(raw);

  // 2. Build PPTX
  const pptxBuffer = await buildPptx(json);

  return { pptxBuffer, slideData: json };
}

module.exports = { generatePresentation };
