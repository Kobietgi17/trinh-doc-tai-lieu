// src/errors.ts
var PptxViewerError = class extends Error {
  code;
  cause;
  details;
  constructor(code, message, options = {}) {
    super(message);
    this.name = "PptxViewerError";
    this.code = code;
    if (options.cause !== void 0) this.cause = options.cause;
    if (options.details !== void 0) this.details = options.details;
  }
};
function toPptxViewerError(error, fallbackCode, fallbackMessage) {
  if (error instanceof PptxViewerError) return error;
  if (error instanceof DOMException && error.name === "AbortError") {
    return new PptxViewerError("aborted", "Presentation loading was cancelled.", { cause: error });
  }
  if (error instanceof Error && error.name === "AbortError") {
    return new PptxViewerError("aborted", "Presentation loading was cancelled.", { cause: error });
  }
  return new PptxViewerError(fallbackCode, fallbackMessage, { cause: error });
}
function throwIfAborted(signal) {
  if (signal?.aborted) {
    throw new PptxViewerError("aborted", "Presentation loading was cancelled.", {
      cause: signal.reason
    });
  }
}

// ../../node_modules/.pnpm/@extend-ai+office-fonts@https+++github.com+extend-hq+rust-office+releases+download+office-fon_7r4y6vimjxvcmpreabk5ezevri/node_modules/@extend-ai/office-fonts/families.js
var families = [
  { id: "carlito", family: "Carlito", original: "Calibri", load: () => import('./carlito-data-LDQ4YMUR.js') },
  { id: "arimo", family: "Arimo", original: "Arial", load: () => import('./arimo-data-4NQ7UA57.js') },
  { id: "tinos", family: "Tinos", original: "Times New Roman", load: () => import('./tinos-data-IPPHZ4Y6.js') },
  { id: "cousine", family: "Cousine", original: "Courier New", load: () => import('./cousine-data-IPO23HJ5.js') },
  { id: "intos", family: "Intos", original: "Aptos", load: () => import('./intos-data-55TEPAXO.js') },
  { id: "intos-narrow", family: "Intos Narrow", original: "Aptos Narrow", load: () => import('./intos-narrow-data-FHJNOFRV.js') }
];

// ../../node_modules/.pnpm/@extend-ai+office-fonts@https+++github.com+extend-hq+rust-office+releases+download+office-fon_7r4y6vimjxvcmpreabk5ezevri/node_modules/@extend-ai/office-fonts/runtime.js
var registry = /* @__PURE__ */ Symbol.for("@extend-ai/office-fonts/loads/v2");
var loads = globalThis[registry] ??= /* @__PURE__ */ new WeakMap();
var normalize = (family) => family.trim().replace(/^["']|["']$/g, "").toLowerCase();
var primary = (family) => family.split(",")[0];
var lookup = new Map(families.flatMap((family) => [family.original, family.family].map((name) => [normalize(name), family])));
var variants = [
  { style: "normal", weight: "400", suffix: "" },
  { style: "normal", weight: "700", suffix: " Bold" },
  { style: "italic", weight: "400", suffix: " Italic" },
  { style: "italic", weight: "700", suffix: " Bold Italic" }
];
function matches(face, family, variant) {
  const weight = face.weight === "normal" ? "400" : face.weight === "bold" ? "700" : face.weight;
  const range = weight.split(/\s+/).map(Number);
  return normalize(face.family) === normalize(family) && face.style === variant.style && Number(variant.weight) >= range[0] && Number(variant.weight) <= (range[1] ?? range[0]);
}
async function loadOfficeFonts(target = globalThis.document, requestedFamilies = ["Calibri"]) {
  const FontFaceClass = target?.defaultView?.FontFace ?? globalThis.FontFace;
  if (!target?.fonts || !FontFaceClass) return;
  const fonts = target.fonts;
  let entries = loads.get(fonts);
  if (!entries) loads.set(fonts, entries = /* @__PURE__ */ new Map());
  const selected = new Set([...requestedFamilies].map((name) => normalize(primary(name))));
  await Promise.all([...selected].map(async (key) => {
    const definition = lookup.get(key);
    if (!definition) return;
    const previous = entries.get(key);
    if (previous && (!previous.ready || previous.faces.every((face) => fonts.has(face)))) return previous.promise;
    const family = key === normalize(definition.original) ? definition.original : definition.family;
    const state = { ready: false, faces: [], promise: void 0 };
    state.promise = (async () => {
      const added = [];
      try {
        const results = await Promise.allSettled(variants.map(async (variant, index) => {
          const existing = [...fonts].filter((face2) => matches(face2, family, variant) && face2.status !== "error");
          if (existing.length) {
            const loaded = await Promise.allSettled(existing.map((face2) => face2.load()));
            const available = loaded.flatMap((result) => result.status === "fulfilled" ? [result.value] : []);
            if (available.length) return available;
          }
          let face;
          if (family === definition.original) {
            try {
              face = await new FontFaceClass(family, `local("${family}${variant.suffix}")`, variant).load();
            } catch {
              face = void 0;
            }
          }
          if (!face) {
            const { faces: assets } = await definition.load();
            face = new FontFaceClass(family, `url("${assets[index].source}")`, variant);
            fonts.add(face);
            added.push(face);
            await face.load();
          } else {
            fonts.add(face);
            added.push(face);
          }
          return [face];
        }));
        const failure = results.find((result) => result.status === "rejected");
        if (failure) throw failure.reason;
        state.faces = results.flatMap((result) => result.value);
        state.ready = true;
      } catch (error) {
        for (const face of added) fonts.delete(face);
        entries.delete(key);
        throw error;
      }
    })();
    entries.set(key, state);
    return state.promise;
  }));
}

// src/fonts.ts
var GENERIC_FAMILIES = /* @__PURE__ */ new Set([
  "serif",
  "sans-serif",
  "monospace",
  "cursive",
  "fantasy",
  "system-ui",
  "ui-serif",
  "ui-sans-serif",
  "ui-monospace",
  "emoji",
  "math",
  "fangsong"
]);
var OFFICE_FONT_FALLBACKS = {
  aptos: ["Aptos", "Intos", "Segoe UI", "Arial", "sans-serif"],
  "aptos narrow": ["Aptos Narrow", "Intos Narrow", "Arial", "sans-serif"],
  "aptos display": ["Aptos Display", "Segoe UI", "Arial", "sans-serif"],
  calibri: ["Calibri", "Carlito", "Arial", "sans-serif"],
  "calibri light": ["Calibri Light", "Carlito", "Arial", "sans-serif"],
  cambria: ["Cambria", "Caladea", "Georgia", "serif"],
  "cambria math": ["Cambria Math", "STIX Two Math", "STIXGeneral", "math"],
  arial: ["Arial", "Arimo", "Liberation Sans", "Helvetica", "sans-serif"],
  "arial narrow": ["Arial Narrow", "Liberation Sans Narrow", "Arial", "sans-serif"],
  "arial unicode ms": ["Arial Unicode MS", "Noto Sans", "Segoe UI Symbol", "sans-serif"],
  "times new roman": ["Times New Roman", "Tinos", "Liberation Serif", "Times", "serif"],
  "courier new": ["Courier New", "Cousine", "Liberation Mono", "Courier", "monospace"],
  consolas: ["Consolas", "Cascadia Mono", "Liberation Mono", "monospace"],
  "century gothic": ["Century Gothic", "Avenir Next", "Futura", "Arial", "sans-serif"],
  "franklin gothic medium": ["Franklin Gothic Medium", "Arial", "sans-serif"],
  "segoe ui": ["Segoe UI", "Inter", "Arial", "sans-serif"],
  "sitka heading": ["Sitka Heading", "Georgia", "Times New Roman", "serif"],
  sitka: ["Sitka", "Georgia", "Times New Roman", "serif"],
  "source sans pro": ["Source Sans Pro", "Helvetica Neue", "Arial", "sans-serif"],
  candara: ["Candara", "Noto Sans", "Arial", "sans-serif"],
  constantia: ["Constantia", "Georgia", "serif"],
  corbel: ["Corbel", "Noto Sans", "Arial", "sans-serif"],
  garamond: ["Garamond", "EB Garamond", "Georgia", "serif"],
  "book antiqua": ["Book Antiqua", "Palatino Linotype", "Palatino", "serif"],
  "palatino linotype": ["Palatino Linotype", "Palatino", "Georgia", "serif"],
  "ms gothic": ["MS Gothic", "Yu Gothic", "Meiryo", "Noto Sans CJK JP", "sans-serif"],
  "ms pgothic": ["MS PGothic", "Yu Gothic", "Meiryo", "Noto Sans CJK JP", "sans-serif"],
  "ms mincho": ["MS Mincho", "Yu Mincho", "Noto Serif CJK JP", "serif"],
  "ms pmincho": ["MS PMincho", "Yu Mincho", "Noto Serif CJK JP", "serif"],
  meiryo: ["Meiryo", "Yu Gothic", "Noto Sans CJK JP", "sans-serif"],
  "yu gothic": ["Yu Gothic", "Meiryo", "Noto Sans CJK JP", "sans-serif"],
  "yu mincho": ["Yu Mincho", "Noto Serif CJK JP", "serif"],
  simsun: ["SimSun", "Songti SC", "Noto Serif CJK SC", "serif"],
  simhei: ["SimHei", "Heiti SC", "Microsoft YaHei", "Noto Sans CJK SC", "sans-serif"],
  "microsoft yahei": ["Microsoft YaHei", "PingFang SC", "Noto Sans CJK SC", "sans-serif"],
  dengxian: ["DengXian", "Microsoft YaHei", "Noto Sans CJK SC", "sans-serif"],
  fangsong: ["FangSong", "STFangsong", "Noto Serif CJK SC", "serif"],
  kaiti: ["KaiTi", "STKaiti", "Noto Serif CJK SC", "serif"],
  mingliu: ["MingLiU", "PingFang TC", "Noto Serif CJK TC", "serif"],
  pmingliu: ["PMingLiU", "PingFang TC", "Noto Serif CJK TC", "serif"],
  "microsoft jhenghei": ["Microsoft JhengHei", "PingFang TC", "Noto Sans CJK TC", "sans-serif"],
  "malgun gothic": ["Malgun Gothic", "Apple SD Gothic Neo", "Noto Sans CJK KR", "sans-serif"],
  batang: ["Batang", "AppleMyungjo", "Noto Serif CJK KR", "serif"],
  gulim: ["Gulim", "Apple SD Gothic Neo", "Noto Sans CJK KR", "sans-serif"],
  "nirmala ui": ["Nirmala UI", "Noto Sans Devanagari", "Noto Sans", "sans-serif"],
  mangal: ["Mangal", "Noto Sans Devanagari", "Nirmala UI", "sans-serif"],
  "traditional arabic": ["Traditional Arabic", "Noto Naskh Arabic", "Arial", "serif"],
  "simplified arabic": ["Simplified Arabic", "Noto Naskh Arabic", "Arial", "sans-serif"],
  "sakkal majalla": ["Sakkal Majalla", "Noto Naskh Arabic", "serif"],
  gisha: ["Gisha", "Noto Sans Hebrew", "Arial Hebrew", "sans-serif"],
  david: ["David", "Noto Serif Hebrew", "Times New Roman", "serif"]
};
var UNIVERSAL_SANS_FALLBACKS = [
  "Noto Sans",
  "Noto Sans CJK SC",
  "Noto Sans CJK JP",
  "Noto Sans CJK KR",
  "Noto Sans Arabic",
  "Noto Sans Hebrew",
  "Segoe UI Symbol",
  "sans-serif"
];
var DEFAULT_OFFICE_FONT_FALLBACKS = ["Calibri", "Carlito", "Arial", "sans-serif"];
function normalizeFamily(value) {
  return value.trim().replace(/^['"]|['"]$/g, "");
}
function parseFamilyList(value) {
  const result = [];
  let token = "";
  let quote = "";
  for (const character of value) {
    if ((character === '"' || character === "'") && (!quote || quote === character)) {
      quote = quote ? "" : character;
      token += character;
    } else if (character === "," && !quote) {
      if (normalizeFamily(token)) result.push(normalizeFamily(token));
      token = "";
    } else token += character;
  }
  if (normalizeFamily(token)) result.push(normalizeFamily(token));
  return result;
}
function serializeFamily(family) {
  if (GENERIC_FAMILIES.has(family.toLowerCase())) return family;
  return `"${family.replaceAll('"', '\\"')}"`;
}
function uniqueFamilies(families2) {
  const seen = /* @__PURE__ */ new Set();
  return families2.filter((family) => {
    const key = normalizeFamily(family).toLowerCase();
    if (!key || seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}
function resolvePptxFontFamily(fontFamily2, options = {}) {
  const requested = parseFamilyList(fontFamily2);
  const primary2 = requested[0] ?? "";
  const configured = options.fallbacks?.[primary2] ?? options.fallbacks?.[primary2.toLowerCase()];
  const configuredList = typeof configured === "string" ? [configured] : configured ?? [];
  const office = options.useOfficeFallbacks === false ? [] : OFFICE_FONT_FALLBACKS[primary2.toLowerCase()] ?? DEFAULT_OFFICE_FONT_FALLBACKS;
  const lower = primary2.toLowerCase();
  const generic = /serif|times|cambria|mincho|ming|song|batang|david|garamond|palatino/.test(lower) ? ["Noto Serif", "Noto Serif CJK SC", "serif"] : [...UNIVERSAL_SANS_FALLBACKS];
  return uniqueFamilies([
    ...primary2 ? [primary2] : [],
    ...configuredList,
    ...office,
    ...requested.slice(1),
    ...options.fallbackFamilies ?? [],
    ...generic
  ]).map(serializeFamily).join(", ");
}
function fontSourceValue(source) {
  if (/^(?:url|local)\(/i.test(source.trim())) return source;
  return `url(${JSON.stringify(source)})`;
}
function browserHasFont(family) {
  if (typeof document.fonts?.check === "function" && !document.fonts.check(`12px ${serializeFamily(family)}`)) {
    return false;
  }
  const canvas = document.createElement("canvas");
  const context = canvas.getContext("2d");
  if (!context) return true;
  const sample = "mmmmmmmmmmlliWWW0123456789";
  return ["monospace", "serif", "sans-serif"].some((baseline) => {
    context.font = `72px ${baseline}`;
    const baselineWidth = context.measureText(sample).width;
    context.font = `72px ${serializeFamily(family)}, ${baseline}`;
    return Math.abs(context.measureText(sample).width - baselineWidth) > 0.01;
  });
}
function timeout(promise, milliseconds) {
  if (!Number.isFinite(milliseconds) || milliseconds <= 0) return promise;
  return new Promise((resolve, reject) => {
    const timer = globalThis.setTimeout(
      () => reject(new Error("Font loading timed out.")),
      milliseconds
    );
    void promise.then(
      (value) => {
        globalThis.clearTimeout(timer);
        resolve(value);
      },
      (error) => {
        globalThis.clearTimeout(timer);
        reject(error);
      }
    );
  });
}
var PptxFontManager = class {
  constructor(options = {}, reportWarning = () => {
  }) {
    this.options = options;
    this.reportWarning = reportWarning;
  }
  options;
  reportWarning;
  faces = [];
  objectUrls = /* @__PURE__ */ new Set();
  warned = /* @__PURE__ */ new Set();
  loadedFamilies = /* @__PURE__ */ new Set();
  warn(warning) {
    const key = `${warning.code}:${warning.feature ?? warning.message}`;
    if (this.warned.has(key)) return;
    this.warned.add(key);
    this.reportWarning(warning);
  }
  embeddedSources(presentation) {
    if (this.options.loadEmbeddedFonts === false) return [];
    return (presentation.embeddedFonts ?? []).flatMap((font) => {
      const asset = presentation.assets[font.assetId];
      if (!asset?.data) return [];
      return [
        {
          family: font.family,
          source: asset.data,
          descriptors: { style: font.style, weight: font.weight }
        }
      ];
    });
  }
  async loadSource(source) {
    if (typeof FontFace === "undefined" || !document.fonts) return;
    let data;
    if (typeof source.source === "string") data = fontSourceValue(source.source);
    else if (source.source instanceof Blob) {
      const url = URL.createObjectURL(source.source);
      this.objectUrls.add(url);
      data = `url(${JSON.stringify(url)})`;
    } else if (source.source instanceof Uint8Array) {
      data = source.source.slice().buffer;
    } else data = source.source;
    const face = new FontFace(source.family, data, source.descriptors);
    document.fonts.add(face);
    this.faces.push(face);
    await timeout(face.load(), this.options.loadTimeoutMs ?? 5e3);
    this.loadedFamilies.add(source.family.toLowerCase());
    this.options.onFontLoaded?.(source.family, face);
  }
  async prepare(presentation) {
    const sources = [...this.embeddedSources(presentation), ...this.options.sources ?? []];
    const results = await Promise.allSettled(sources.map((source) => this.loadSource(source)));
    results.forEach((result, index) => {
      if (result.status === "fulfilled") return;
      const family = sources[index]?.family ?? "unknown";
      this.warn({
        code: "missing-font",
        severity: "warning",
        feature: family,
        message: `The supplied font \u201C${family}\u201D could not be loaded; a compatible fallback will be used.`
      });
    });
    if (this.options.useOfficeFallbacks !== false) {
      const families2 = /* @__PURE__ */ new Set(["Calibri"]);
      const seen = /* @__PURE__ */ new Set();
      const collect = (value) => {
        if (!value || typeof value !== "object" || seen.has(value)) return;
        seen.add(value);
        for (const [key, child] of Object.entries(value)) {
          if (/fontFamily$/i.test(key) && typeof child === "string") families2.add(child);
          else if (child && typeof child === "object") collect(child);
        }
      };
      collect(presentation.slides);
      collect(presentation.masters);
      collect(presentation.layouts);
      for (const theme of presentation.themes) {
        for (const family of [...Object.values(theme.majorFonts ?? {}), ...Object.values(theme.minorFonts ?? {})]) {
          if (family) families2.add(family);
        }
      }
      await loadOfficeFonts(document, families2).catch(() => void 0);
    }
    if (document.fonts && this.options.waitForFonts !== false) {
      await timeout(
        Promise.resolve(document.fonts.ready).then(() => void 0),
        this.options.loadTimeoutMs ?? 5e3
      ).catch(() => void 0);
    }
    this.options.onFontsReady?.();
  }
  applyTo(root, slideIndex) {
    const elements = [
      root,
      ...root.querySelectorAll('[style*="font-family"], [font-family]')
    ];
    for (const element of elements) {
      const raw = (element instanceof HTMLElement || element instanceof SVGElement ? element.style.fontFamily : "") || element.getAttribute("font-family");
      if (!raw) continue;
      const primary2 = parseFamilyList(raw)[0];
      if (!primary2 || primary2.startsWith("+") || GENERIC_FAMILIES.has(primary2.toLowerCase()))
        continue;
      if (element instanceof HTMLElement || element instanceof SVGElement) {
        element.style.fontFamily = resolvePptxFontFamily(raw, this.options);
      }
      if (this.options.reportMissingFonts === false || this.loadedFamilies.has(primary2.toLowerCase()) || browserHasFont(primary2)) {
        continue;
      }
      this.warn({
        code: "missing-font",
        severity: "warning",
        feature: primary2,
        ...slideIndex === void 0 ? {} : { slideIndex },
        message: `Font \u201C${primary2}\u201D is not available in this browser; the configured fallback stack is being used.`
      });
    }
  }
  destroy() {
    if (document.fonts) for (const face of this.faces) document.fonts.delete(face);
    this.faces.length = 0;
    for (const url of this.objectUrls) URL.revokeObjectURL(url);
    this.objectUrls.clear();
  }
};

// src/zoom.ts
var MIN_VIEWER_ZOOM = 10;
var MAX_VIEWER_ZOOM = 400;
function normalizeViewerZoomLevel(level) {
  if (typeof level !== "number") return level;
  if (Number.isNaN(level)) return 100;
  return Math.max(MIN_VIEWER_ZOOM, Math.min(MAX_VIEWER_ZOOM, level));
}
function resolveViewerZoom(level, viewportWidth, viewportHeight, contentWidth, contentHeight) {
  const normalized = normalizeViewerZoomLevel(level);
  if (typeof normalized === "number") return normalized;
  const safeContentWidth = Number.isFinite(contentWidth) && contentWidth > 0 ? contentWidth : 1;
  const safeContentHeight = Number.isFinite(contentHeight) && contentHeight > 0 ? contentHeight : 1;
  const fitWidth = (Number.isFinite(viewportWidth) && viewportWidth > 0 ? viewportWidth : safeContentWidth) / safeContentWidth * 100;
  const fitHeight = (Number.isFinite(viewportHeight) && viewportHeight > 0 ? viewportHeight : safeContentHeight) / safeContentHeight * 100;
  const resolved = normalized === "fit-width" ? fitWidth : normalized === "fit-page" ? Math.min(fitWidth, fitHeight) : Math.min(fitWidth, 100);
  return Math.max(MIN_VIEWER_ZOOM, Math.min(MAX_VIEWER_ZOOM, resolved));
}

// src/chart-svg.ts
var svgNamespace = "http://www.w3.org/2000/svg";
var xlinkNamespace = "http://www.w3.org/1999/xlink";
var maxMarkupBytes = 128 * 1024 * 1024;
var maxNestedDepth = 3;
var allowedElements = /* @__PURE__ */ new Set([
  "svg",
  "g",
  "defs",
  "clipPath",
  "rect",
  "circle",
  "ellipse",
  "path",
  "line",
  "polyline",
  "polygon",
  "title",
  "desc",
  "text",
  "tspan",
  "linearGradient",
  "radialGradient",
  "stop",
  "pattern",
  "image",
  "filter",
  "feGaussianBlur",
  "feFlood",
  "feComposite",
  "feMorphology",
  "feDiffuseLighting",
  "feSpecularLighting",
  "feDistantLight",
  "feDropShadow",
  "feOffset",
  "feBlend",
  "feColorMatrix",
  "feComponentTransfer",
  "feFuncR",
  "feFuncG",
  "feFuncB",
  "feFuncA",
  "use",
  "mask",
  "marker",
  "symbol"
]);
var plainAttributes = /* @__PURE__ */ new Set([
  "x",
  "y",
  "width",
  "height",
  "x1",
  "x2",
  "y1",
  "y2",
  "cx",
  "cy",
  "fx",
  "fy",
  "r",
  "rx",
  "ry",
  "fr",
  "viewBox",
  "preserveAspectRatio",
  "transform",
  "d",
  "points",
  "dx",
  "dy",
  "textLength",
  "lengthAdjust",
  "font-family",
  "font-weight",
  "font-style",
  "font-size",
  "text-decoration",
  "text-anchor",
  "dominant-baseline",
  "letter-spacing",
  "xml:space",
  "stroke-linecap",
  "stroke-linejoin",
  "stroke-width",
  "stroke-dasharray",
  "stroke-miterlimit",
  "opacity",
  "fill-opacity",
  "stroke-opacity",
  "fill-rule",
  "clip-rule",
  "shape-rendering",
  "overflow",
  "offset",
  "stop-opacity",
  "gradientUnits",
  "gradientTransform",
  "patternUnits",
  "patternContentUnits",
  "patternTransform",
  "maskUnits",
  "maskContentUnits",
  "markerUnits",
  "markerWidth",
  "markerHeight",
  "refX",
  "refY",
  "orient",
  "color-interpolation",
  "color-interpolation-filters",
  "type",
  "mode",
  "values",
  "slope",
  "intercept",
  "tableValues",
  "amplitude",
  "exponent",
  "filterUnits",
  "primitiveUnits",
  "in",
  "in2",
  "result",
  "stdDeviation",
  "flood-opacity",
  "operator",
  "radius",
  "surfaceScale",
  "diffuseConstant",
  "specularConstant",
  "specularExponent",
  "azimuth",
  "elevation",
  "k1",
  "k2",
  "k3",
  "k4",
  "pointer-events",
  "data-chart-kind",
  "data-chart-series",
  "data-chart-point",
  "data-chart-x",
  "data-chart-y",
  "data-chart-effect",
  "data-chart-drawing",
  "data-chart-overflow"
]);
var paintAttributes = /* @__PURE__ */ new Set([
  "fill",
  "stroke",
  "stop-color",
  "flood-color",
  "lighting-color",
  "clip-path",
  "filter",
  "mask",
  "marker-start",
  "marker-mid",
  "marker-end"
]);
var colorPattern = /^(?:#[\da-fA-F]{3,8}|[a-zA-Z]+|rgba?\(\s*[\d.%]+(?:\s*[, ]\s*[\d.%]+){2,3}\s*\))$/;
var rasterDataUrl = /^data:image\/(?:png|jpeg|gif|webp);base64,[A-Za-z0-9+/]+={0,2}$/;
var svgDataUrlPrefix = "data:image/svg+xml;base64,";
var sequence = 0;
function isHref(name) {
  return name === "href" || name === "xlink:href";
}
function decodeBase64(value) {
  const bytes = Uint8Array.from(atob(value), (character) => character.charCodeAt(0));
  return new TextDecoder().decode(bytes);
}
function encodeBase64(value) {
  const bytes = new TextEncoder().encode(value);
  const chunks = [];
  for (let offset = 0; offset < bytes.length; offset += 32768) {
    chunks.push(String.fromCharCode(...bytes.subarray(offset, offset + 32768)));
  }
  return btoa(chunks.join(""));
}
function sanitizeChartSvg(markup, prefix, depth = 0) {
  if (depth > maxNestedDepth || markup.length > maxMarkupBytes) return null;
  const root = new DOMParser().parseFromString(markup, "image/svg+xml").documentElement;
  if (root.localName !== "svg" || root.namespaceURI !== svgNamespace) return null;
  const svg = root;
  const ids = new Set(Array.from(svg.querySelectorAll("[id]"), (node) => node.id));
  let imageIndex = 0;
  for (const node of [svg, ...Array.from(svg.querySelectorAll("*"))]) {
    if (node.namespaceURI !== svgNamespace || !allowedElements.has(node.localName)) return null;
    for (const attribute of Array.from(node.attributes)) {
      const { name, value } = attribute;
      if (name === "xmlns" || name === "xmlns:xlink") continue;
      if (attribute.namespaceURI && attribute.namespaceURI !== xlinkNamespace && name !== "xml:space") {
        node.removeAttributeNode(attribute);
        continue;
      }
      if (plainAttributes.has(name)) continue;
      if (name === "id") {
        if (/^[\w.-]+$/.test(value)) node.setAttribute("id", prefix + value);
        else node.removeAttribute("id");
        continue;
      }
      if (isHref(name) && node.localName === "image") {
        if (rasterDataUrl.test(value)) {
          if (name !== "href") {
            node.removeAttributeNode(attribute);
            node.setAttribute("href", value);
          }
          continue;
        }
        if (value.startsWith(svgDataUrlPrefix)) {
          try {
            const nested = sanitizeChartSvg(
              decodeBase64(value.slice(svgDataUrlPrefix.length)),
              `${prefix}image${imageIndex++}-`,
              depth + 1
            );
            if (!nested) return null;
            node.removeAttributeNode(attribute);
            node.setAttribute(
              "href",
              svgDataUrlPrefix + encodeBase64(new XMLSerializer().serializeToString(nested))
            );
            continue;
          } catch {
            return null;
          }
        }
        node.removeAttributeNode(attribute);
        continue;
      }
      if (isHref(name) && /^(?:linearGradient|radialGradient|pattern|use)$/.test(node.localName)) {
        if (/^#[\w.-]+$/.test(value) && ids.has(value.slice(1))) {
          node.removeAttributeNode(attribute);
          node.setAttribute("href", `#${prefix}${value.slice(1)}`);
        } else {
          node.removeAttributeNode(attribute);
        }
        continue;
      }
      if (paintAttributes.has(name)) {
        const reference = /^url\(#([\w.-]+)\)$/.exec(value);
        if (reference && ids.has(reference[1])) {
          node.setAttribute(name, `url(#${prefix}${reference[1]})`);
          continue;
        }
        if (colorPattern.test(value)) continue;
      }
      node.removeAttributeNode(attribute);
    }
  }
  return svg;
}
function annotateInteractiveGeometry(svg) {
  for (const element of Array.from(svg.querySelectorAll("[data-chart-series]"))) {
    if (element.closest("defs,[data-chart-effect],[data-chart-drawing]")) {
      element.removeAttribute("data-chart-series");
      element.removeAttribute("data-chart-point");
      element.removeAttribute("data-chart-kind");
      continue;
    }
    const series = element.getAttribute("data-chart-series");
    if (series === null) continue;
    element.setAttribute("data-xlsx-chart-series-index", series);
    const point = element.getAttribute("data-chart-point");
    if (point !== null) element.setAttribute("data-xlsx-chart-point-index", point);
    const kind = element.getAttribute("data-chart-kind");
    if (kind === "bar") element.setAttribute("data-xlsx-chart-selection-mode", "seriesFirst");
    if (kind === "legendEntry") element.setAttribute("data-xlsx-chart-element-kind", "legendEntry");
    if (kind === "point") {
      const hit = svg.ownerDocument.createElementNS(svgNamespace, "circle");
      hit.setAttribute("cx", element.getAttribute("data-chart-x") ?? "0");
      hit.setAttribute("cy", element.getAttribute("data-chart-y") ?? "0");
      hit.setAttribute("r", "5");
      hit.setAttribute("fill", "transparent");
      element.append(hit);
    }
    element.setAttribute("cursor", "pointer");
  }
}
function mountChartSvg(container, markup, label) {
  const svg = sanitizeChartSvg(markup, `rpv-chart-${++sequence}-`);
  if (!svg) return false;
  annotateInteractiveGeometry(svg);
  const view = container.ownerDocument.importNode(svg, true);
  view.style.cssText = "width:100%;height:100%;display:block;";
  view.setAttribute("role", "img");
  view.setAttribute("aria-label", label);
  container.replaceChildren(view);
  return true;
}
function renderChartInto(container, node) {
  if (!node.chartSvg) return false;
  try {
    return mountChartSvg(container, node.chartSvg, node.title ?? node.name ?? "Chart");
  } catch {
    return false;
  }
}

// ../../node_modules/.pnpm/@tanstack+virtual-core@3.17.4/node_modules/@tanstack/virtual-core/dist/esm/lazy-measurements.js
function createLazyMeasurementsView(count, flat, getItemKey) {
  const cache = new Array(count);
  return new Proxy(cache, {
    get(target, prop, receiver) {
      if (typeof prop === "string") {
        const c = prop.charCodeAt(0);
        if (c >= 48 && c <= 57) {
          const i = +prop;
          if (Number.isInteger(i) && i >= 0 && i < count) {
            let v = target[i];
            if (!v) {
              const s = flat[i * 2];
              v = target[i] = {
                index: i,
                key: getItemKey(i),
                start: s,
                size: flat[i * 2 + 1],
                end: s + flat[i * 2 + 1],
                lane: 0
              };
            }
            return v;
          }
        }
        if (prop === "length") return count;
      }
      return Reflect.get(target, prop, receiver);
    }
  });
}

// ../../node_modules/.pnpm/@tanstack+virtual-core@3.17.4/node_modules/@tanstack/virtual-core/dist/esm/utils.js
function memo(getDeps, fn, opts) {
  let deps = opts.initialDeps ?? [];
  let result;
  let isInitial = true;
  function memoizedFunction() {
    var _a;
    const debugEnabled = process.env.NODE_ENV !== "production" && !!opts.key && !!((_a = opts.debug) == null ? void 0 : _a.call(opts));
    let depTime = 0;
    if (debugEnabled) depTime = Date.now();
    const newDeps = getDeps();
    const depsChanged = newDeps.length !== deps.length || newDeps.some((dep, index) => deps[index] !== dep);
    if (!depsChanged) {
      return result;
    }
    deps = newDeps;
    let resultTime = 0;
    if (debugEnabled) resultTime = Date.now();
    result = fn(...newDeps);
    if (debugEnabled) {
      const depEndTime = Math.round((Date.now() - depTime) * 100) / 100;
      const resultEndTime = Math.round((Date.now() - resultTime) * 100) / 100;
      const resultFpsPercentage = resultEndTime / 16;
      const pad = (str, num) => {
        str = String(str);
        while (str.length < num) {
          str = " " + str;
        }
        return str;
      };
      console.info(
        `%c\u23F1 ${pad(resultEndTime, 5)} /${pad(depEndTime, 5)} ms`,
        `
            font-size: .6rem;
            font-weight: bold;
            color: hsl(${Math.max(
          0,
          Math.min(120 - 120 * resultFpsPercentage, 120)
        )}deg 100% 31%);`,
        opts == null ? void 0 : opts.key
      );
    }
    if ((opts == null ? void 0 : opts.onChange) && !(isInitial && opts.skipInitialOnChange)) {
      opts.onChange(result);
    }
    isInitial = false;
    return result;
  }
  memoizedFunction.updateDeps = (newDeps) => {
    deps = newDeps;
  };
  return memoizedFunction;
}
function notUndefined(value, msg) {
  if (value === void 0) {
    throw new Error(`Unexpected undefined${""}`);
  } else {
    return value;
  }
}
var approxEqual = (a, b) => Math.abs(a - b) < 1.01;
var debounce = (targetWindow, fn, ms) => {
  let timeoutId;
  return function(...args) {
    targetWindow.clearTimeout(timeoutId);
    timeoutId = targetWindow.setTimeout(() => fn.apply(this, args), ms);
  };
};

// ../../node_modules/.pnpm/@tanstack+virtual-core@3.17.4/node_modules/@tanstack/virtual-core/dist/esm/index.js
var _isIOSResult;
var isIOSWebKit = () => {
  if (_isIOSResult !== void 0) return _isIOSResult;
  if (typeof navigator === "undefined") return _isIOSResult = false;
  if (/iP(hone|od|ad)/.test(navigator.userAgent)) return _isIOSResult = true;
  const mtp = navigator.maxTouchPoints;
  return _isIOSResult = navigator.platform === "MacIntel" && mtp !== void 0 && mtp > 0;
};
var getRect = (element) => {
  const { offsetWidth, offsetHeight } = element;
  return { width: offsetWidth, height: offsetHeight };
};
var defaultKeyExtractor = (index) => index;
var defaultRangeExtractor = (range) => {
  const start = Math.max(range.startIndex - range.overscan, 0);
  const end = Math.min(range.endIndex + range.overscan, range.count - 1);
  const len = end - start + 1;
  const arr = new Array(len);
  for (let i = 0; i < len; i++) {
    arr[i] = start + i;
  }
  return arr;
};
var observeElementRect = (instance, cb) => {
  const element = instance.scrollElement;
  if (!element) {
    return;
  }
  const targetWindow = instance.targetWindow;
  if (!targetWindow) {
    return;
  }
  const handler = (rect) => {
    const { width, height } = rect;
    cb({ width: Math.round(width), height: Math.round(height) });
  };
  handler(getRect(element));
  if (!targetWindow.ResizeObserver) {
    return () => {
    };
  }
  const observer = new targetWindow.ResizeObserver((entries) => {
    const run = () => {
      const entry = entries[0];
      if (entry == null ? void 0 : entry.borderBoxSize) {
        const box = entry.borderBoxSize[0];
        if (box) {
          handler({ width: box.inlineSize, height: box.blockSize });
          return;
        }
      }
      handler(getRect(element));
    };
    instance.options.useAnimationFrameWithResizeObserver ? requestAnimationFrame(run) : run();
  });
  observer.observe(element, { box: "border-box" });
  return () => {
    observer.unobserve(element);
  };
};
var addEventListenerOptions = {
  passive: true
};
var supportsScrollend = typeof window == "undefined" ? true : "onscrollend" in window;
var observeOffset = (instance, cb, readOffset) => {
  const element = instance.scrollElement;
  if (!element) {
    return;
  }
  const targetWindow = instance.targetWindow;
  if (!targetWindow) {
    return;
  }
  const registerScrollendEvent = instance.options.useScrollendEvent && supportsScrollend;
  let offset = 0;
  const fallback = registerScrollendEvent ? null : debounce(
    targetWindow,
    () => cb(offset, false),
    instance.options.isScrollingResetDelay
  );
  const createHandler = (isScrolling) => () => {
    offset = readOffset(element);
    fallback == null ? void 0 : fallback();
    cb(offset, isScrolling);
  };
  const handler = createHandler(true);
  const endHandler = createHandler(false);
  element.addEventListener("scroll", handler, addEventListenerOptions);
  if (registerScrollendEvent) {
    element.addEventListener("scrollend", endHandler, addEventListenerOptions);
  }
  return () => {
    element.removeEventListener("scroll", handler);
    if (registerScrollendEvent) {
      element.removeEventListener("scrollend", endHandler);
    }
  };
};
var observeElementOffset = (instance, cb) => observeOffset(instance, cb, (el) => {
  const { horizontal, isRtl } = instance.options;
  return horizontal ? el.scrollLeft * (isRtl && -1 || 1) : el.scrollTop;
});
var measureElement = (element, entry, instance) => {
  if (instance.options.useCachedMeasurements) {
    const index = instance.indexFromElement(element);
    const key = instance.options.getItemKey(index);
    return instance.itemSizeCache.get(key) ?? instance.options.estimateSize(index);
  }
  if (entry == null ? void 0 : entry.borderBoxSize) {
    const box = entry.borderBoxSize[0];
    if (box) {
      const size = Math.round(
        box[instance.options.horizontal ? "inlineSize" : "blockSize"]
      );
      return size;
    }
  }
  if (!entry) {
    const index = instance.indexFromElement(element);
    const key = instance.options.getItemKey(index);
    const cachedSize = instance.itemSizeCache.get(key);
    if (cachedSize !== void 0) {
      return cachedSize;
    }
  }
  return element[instance.options.horizontal ? "offsetWidth" : "offsetHeight"];
};
var scrollWithAdjustments = (offset, {
  adjustments = 0,
  behavior
}, instance) => {
  var _a, _b;
  (_b = (_a = instance.scrollElement) == null ? void 0 : _a.scrollTo) == null ? void 0 : _b.call(_a, {
    [instance.options.horizontal ? "left" : "top"]: offset + adjustments,
    behavior
  });
};
var elementScroll = scrollWithAdjustments;
var Virtualizer = class {
  constructor(opts) {
    this.unsubs = [];
    this.scrollElement = null;
    this.targetWindow = null;
    this.isScrolling = false;
    this.scrollState = null;
    this.measurementsCache = [];
    this._flatMeasurements = null;
    this.itemSizeCache = /* @__PURE__ */ new Map();
    this.itemSizeCacheVersion = 0;
    this.laneAssignments = /* @__PURE__ */ new Map();
    this.pendingMin = null;
    this.prevLanes = void 0;
    this.lanesChangedFlag = false;
    this.lanesSettling = false;
    this.pendingScrollAnchor = null;
    this.scrollRect = null;
    this.scrollOffset = null;
    this.scrollDirection = null;
    this.scrollAdjustments = 0;
    this._iosDeferredAdjustment = 0;
    this._iosTouching = false;
    this._iosJustTouchEnded = false;
    this._iosTouchEndTimerId = null;
    this._intendedScrollOffset = null;
    this.elementsCache = /* @__PURE__ */ new Map();
    this.now = () => {
      var _a, _b, _c;
      return ((_c = (_b = (_a = this.targetWindow) == null ? void 0 : _a.performance) == null ? void 0 : _b.now) == null ? void 0 : _c.call(_b)) ?? Date.now();
    };
    this.observer = /* @__PURE__ */ (() => {
      let _ro = null;
      const get = () => {
        if (_ro) {
          return _ro;
        }
        if (!this.targetWindow || !this.targetWindow.ResizeObserver) {
          return null;
        }
        return _ro = new this.targetWindow.ResizeObserver((entries) => {
          entries.forEach((entry) => {
            const run = () => {
              const node = entry.target;
              const index = this.indexFromElement(node);
              if (!node.isConnected) {
                this.observer.unobserve(node);
                for (const [cacheKey, cachedNode] of this.elementsCache) {
                  if (cachedNode === node) {
                    this.elementsCache.delete(cacheKey);
                    break;
                  }
                }
                return;
              }
              if (this.shouldMeasureDuringScroll(index)) {
                this.resizeItem(
                  index,
                  this.options.measureElement(node, entry, this)
                );
              }
            };
            this.options.useAnimationFrameWithResizeObserver ? requestAnimationFrame(run) : run();
          });
        });
      };
      return {
        disconnect: () => {
          var _a;
          (_a = get()) == null ? void 0 : _a.disconnect();
          _ro = null;
        },
        observe: (target) => {
          var _a;
          return (_a = get()) == null ? void 0 : _a.observe(target, { box: "border-box" });
        },
        unobserve: (target) => {
          var _a;
          return (_a = get()) == null ? void 0 : _a.unobserve(target);
        }
      };
    })();
    this.range = null;
    this.setOptions = (opts2) => {
      var _a, _b;
      const merged = {
        debug: false,
        initialOffset: 0,
        overscan: 1,
        paddingStart: 0,
        paddingEnd: 0,
        scrollPaddingStart: 0,
        scrollPaddingEnd: 0,
        horizontal: false,
        getItemKey: defaultKeyExtractor,
        rangeExtractor: defaultRangeExtractor,
        onChange: () => {
        },
        measureElement,
        initialRect: { width: 0, height: 0 },
        scrollMargin: 0,
        gap: 0,
        indexAttribute: "data-index",
        initialMeasurementsCache: [],
        lanes: 1,
        anchorTo: "start",
        followOnAppend: false,
        scrollEndThreshold: 1,
        isScrollingResetDelay: 150,
        enabled: true,
        isRtl: false,
        useScrollendEvent: false,
        useAnimationFrameWithResizeObserver: false,
        laneAssignmentMode: "estimate",
        useCachedMeasurements: false
      };
      for (const key in opts2) {
        const v = opts2[key];
        if (v !== void 0) merged[key] = v;
      }
      const prevOptions = this.options;
      let anchor = null;
      let followOnAppend = null;
      let edgeKeysChanged = false;
      if (prevOptions !== void 0 && prevOptions.enabled && merged.enabled && merged.anchorTo === "end" && this.scrollElement !== null) {
        const prevCount = prevOptions.count;
        const nextCount = merged.count;
        const measurements = this.getMeasurements();
        const prevFirstKey = prevCount > 0 ? ((_a = measurements[0]) == null ? void 0 : _a.key) ?? prevOptions.getItemKey(0) : null;
        const prevLastKey = prevCount > 0 ? ((_b = measurements[prevCount - 1]) == null ? void 0 : _b.key) ?? prevOptions.getItemKey(prevCount - 1) : null;
        const didCountChange = nextCount !== prevCount;
        const didEdgeKeysChange = didCountChange || prevCount > 0 && nextCount > 0 && (merged.getItemKey(0) !== prevFirstKey || merged.getItemKey(nextCount - 1) !== prevLastKey);
        if (didEdgeKeysChange) {
          edgeKeysChanged = true;
          const item = prevCount > 0 ? this.getVirtualItemForOffset(this.getScrollOffset()) ?? measurements[0] : null;
          if (item) {
            anchor = [item.key, this.getScrollOffset() - item.start];
          }
          const behavior = merged.followOnAppend === true ? "auto" : merged.followOnAppend || null;
          if (behavior && nextCount > prevCount && this.isAtEnd(prevOptions.scrollEndThreshold) && (prevCount === 0 || merged.getItemKey(nextCount - 1) !== prevLastKey)) {
            followOnAppend = behavior;
          }
        }
      }
      this.options = merged;
      if (edgeKeysChanged) {
        this.pendingMin = 0;
        this.itemSizeCacheVersion++;
      }
      let anchorResolved = false;
      let anchorDelta = 0;
      if (anchor && this.scrollOffset !== null) {
        const [anchorKey, anchorOffset] = anchor;
        const newMeasurements = this.getMeasurements();
        const { count, getItemKey } = this.options;
        let idx = 0;
        while (idx < count && getItemKey(idx) !== anchorKey) {
          idx++;
        }
        if (idx < count) {
          const anchorItem = newMeasurements[idx];
          if (anchorItem) {
            const newOffset = anchorItem.start + anchorOffset;
            if (newOffset !== this.scrollOffset) {
              anchorDelta = newOffset - this.scrollOffset;
              this.scrollOffset = newOffset;
              anchorResolved = true;
            }
          }
        }
      }
      if (anchorResolved || followOnAppend) {
        this.pendingScrollAnchor = [
          anchorResolved ? anchor[0] : null,
          anchorResolved ? anchor[1] : 0,
          followOnAppend,
          anchorDelta
        ];
      }
    };
    this.notify = (sync) => {
      var _a, _b;
      (_b = (_a = this.options).onChange) == null ? void 0 : _b.call(_a, this, sync);
    };
    this.maybeNotify = memo(
      () => {
        this.calculateRange();
        return [
          this.isScrolling,
          this.range ? this.range.startIndex : null,
          this.range ? this.range.endIndex : null
        ];
      },
      (isScrolling) => {
        this.notify(isScrolling);
      },
      {
        key: process.env.NODE_ENV !== "production" && "maybeNotify",
        debug: () => this.options.debug,
        initialDeps: [
          this.isScrolling,
          this.range ? this.range.startIndex : null,
          this.range ? this.range.endIndex : null
        ]
      }
    );
    this.cleanup = () => {
      this.unsubs.filter(Boolean).forEach((d) => d());
      this.unsubs = [];
      this.observer.disconnect();
      if (this.rafId != null && this.targetWindow) {
        this.targetWindow.cancelAnimationFrame(this.rafId);
        this.rafId = null;
      }
      this.scrollState = null;
      this._iosDeferredAdjustment = 0;
      this._iosTouching = false;
      this._iosJustTouchEnded = false;
      this.scrollElement = null;
      this.targetWindow = null;
    };
    this._didMount = () => {
      return () => {
        this.cleanup();
      };
    };
    this._willUpdate = () => {
      var _a;
      const scrollElement = this.options.enabled ? this.options.getScrollElement() : null;
      if (this.scrollElement !== scrollElement) {
        this.cleanup();
        if (!scrollElement) {
          this.maybeNotify();
          return;
        }
        this.scrollElement = scrollElement;
        if (this.scrollElement && "ownerDocument" in this.scrollElement) {
          this.targetWindow = this.scrollElement.ownerDocument.defaultView;
        } else {
          this.targetWindow = ((_a = this.scrollElement) == null ? void 0 : _a.window) ?? null;
        }
        this.elementsCache.forEach((cached) => {
          this.observer.observe(cached);
        });
        this.unsubs.push(
          this.options.observeElementRect(this, (rect) => {
            this.scrollRect = rect;
            this.maybeNotify();
          })
        );
        this.unsubs.push(
          this.options.observeElementOffset(this, (offset, isScrolling) => {
            if (isScrolling && this._intendedScrollOffset === null && offset === this.scrollOffset) {
              return;
            }
            if (this._intendedScrollOffset !== null && Math.abs(offset - this._intendedScrollOffset) < 1.5) {
              offset = this._intendedScrollOffset;
            }
            this._intendedScrollOffset = null;
            this.scrollAdjustments = 0;
            const prevOffset = this.getScrollOffset();
            this.scrollDirection = isScrolling ? prevOffset === offset ? this.scrollDirection : prevOffset < offset ? "forward" : "backward" : null;
            this.scrollOffset = offset;
            this.isScrolling = isScrolling;
            this._flushIosDeferredIfReady();
            if (this.scrollState) {
              this.scheduleScrollReconcile();
            }
            this.maybeNotify();
          })
        );
        if ("addEventListener" in this.scrollElement) {
          const scrollEl = this.scrollElement;
          const onTouchStart = () => {
            this._iosTouching = true;
            this._iosJustTouchEnded = false;
            if (this._iosTouchEndTimerId !== null && this.targetWindow != null) {
              this.targetWindow.clearTimeout(this._iosTouchEndTimerId);
              this._iosTouchEndTimerId = null;
            }
          };
          const onTouchEnd = () => {
            this._iosTouching = false;
            if (!isIOSWebKit() || this.targetWindow == null) {
              return;
            }
            this._iosJustTouchEnded = true;
            this._iosTouchEndTimerId = this.targetWindow.setTimeout(() => {
              this._iosJustTouchEnded = false;
              this._iosTouchEndTimerId = null;
              this._flushIosDeferredIfReady();
            }, 150);
          };
          scrollEl.addEventListener(
            "touchstart",
            onTouchStart,
            addEventListenerOptions
          );
          scrollEl.addEventListener(
            "touchend",
            onTouchEnd,
            addEventListenerOptions
          );
          this.unsubs.push(() => {
            scrollEl.removeEventListener("touchstart", onTouchStart);
            scrollEl.removeEventListener("touchend", onTouchEnd);
            if (this._iosTouchEndTimerId !== null && this.targetWindow != null) {
              this.targetWindow.clearTimeout(this._iosTouchEndTimerId);
              this._iosTouchEndTimerId = null;
            }
          });
        }
        this._scrollToOffset(this.getScrollOffset(), {
          adjustments: void 0,
          behavior: void 0
        });
      }
      const anchor = this.pendingScrollAnchor;
      this.pendingScrollAnchor = null;
      if (anchor && this.scrollElement && this.options.enabled) {
        const [key, _offset, followOnAppend, anchorDelta] = anchor;
        if (key !== null && !followOnAppend) {
          if (isIOSWebKit() && (this.isScrolling || this._iosTouching || this._iosJustTouchEnded)) {
            if (anchorDelta !== 0) {
              this._iosDeferredAdjustment += anchorDelta;
            }
          } else {
            this._scrollToOffset(this.getScrollOffset(), {
              adjustments: void 0,
              behavior: void 0
            });
          }
        }
        if (followOnAppend) {
          this.scrollToEnd({ behavior: followOnAppend });
        }
      }
    };
    this._flushIosDeferredIfReady = () => {
      if (this._iosDeferredAdjustment === 0) return;
      if (this.isScrolling) return;
      if (this._iosTouching) return;
      if (this._iosJustTouchEnded) return;
      const cur = this.getScrollOffset();
      const max = this.getMaxScrollOffset();
      if (cur < 0 || cur > max) return;
      const delta = this._iosDeferredAdjustment;
      this._iosDeferredAdjustment = 0;
      this._scrollToOffset(cur, {
        adjustments: this.scrollAdjustments += delta,
        behavior: void 0
      });
    };
    this.rafId = null;
    this.getSize = () => {
      if (!this.options.enabled) {
        this.scrollRect = null;
        return 0;
      }
      this.scrollRect = this.scrollRect ?? this.options.initialRect;
      return this.scrollRect[this.options.horizontal ? "width" : "height"];
    };
    this.getScrollOffset = () => {
      if (!this.options.enabled) {
        this.scrollOffset = null;
        return 0;
      }
      this.scrollOffset = this.scrollOffset ?? (typeof this.options.initialOffset === "function" ? this.options.initialOffset() : this.options.initialOffset);
      return this.scrollOffset;
    };
    this.getMeasurementOptions = memo(
      () => [
        this.options.count,
        this.options.paddingStart,
        this.options.scrollMargin,
        this.options.getItemKey,
        this.options.enabled,
        this.options.lanes,
        this.options.laneAssignmentMode,
        this.options.gap
      ],
      (count, paddingStart, scrollMargin, getItemKey, enabled, lanes, laneAssignmentMode, gap) => {
        const lanesChanged = this.prevLanes !== void 0 && this.prevLanes !== lanes;
        if (lanesChanged) {
          this.lanesChangedFlag = true;
        }
        this.prevLanes = lanes;
        this.pendingMin = null;
        return {
          count,
          paddingStart,
          scrollMargin,
          getItemKey,
          enabled,
          lanes,
          laneAssignmentMode,
          gap
        };
      },
      {
        key: false
      }
    );
    this.getMeasurements = memo(
      () => [this.getMeasurementOptions(), this.itemSizeCacheVersion],
      ({
        count,
        paddingStart,
        scrollMargin,
        getItemKey,
        enabled,
        lanes,
        laneAssignmentMode,
        gap
      }, _itemSizeCacheVersion) => {
        const itemSizeCache = this.itemSizeCache;
        if (!enabled) {
          this.measurementsCache = [];
          this.itemSizeCache.clear();
          this.laneAssignments.clear();
          return [];
        }
        if (this.laneAssignments.size > count) {
          for (const index of this.laneAssignments.keys()) {
            if (index >= count) {
              this.laneAssignments.delete(index);
            }
          }
        }
        if (this.lanesChangedFlag) {
          this.lanesChangedFlag = false;
          this.lanesSettling = true;
          this.measurementsCache = [];
          this.itemSizeCache.clear();
          this.laneAssignments.clear();
          this.pendingMin = null;
        }
        if (this.measurementsCache.length === 0 && !this.lanesSettling) {
          this.measurementsCache = this.options.initialMeasurementsCache;
          this.measurementsCache.forEach((item) => {
            this.itemSizeCache.set(item.key, item.size);
          });
        }
        const min = this.lanesSettling ? 0 : this.pendingMin ?? 0;
        this.pendingMin = null;
        if (this.lanesSettling && this.measurementsCache.length === count) {
          this.lanesSettling = false;
        }
        if (lanes === 1) {
          const need = count * 2;
          let flat = this._flatMeasurements;
          if (!flat || flat.length < need) {
            const next = new Float64Array(need);
            if (flat && min > 0) next.set(flat.subarray(0, min * 2));
            flat = next;
            this._flatMeasurements = flat;
          }
          let runningStart;
          if (min === 0) {
            runningStart = paddingStart + scrollMargin;
          } else {
            const prevIdx = min - 1;
            runningStart = flat[prevIdx * 2] + flat[prevIdx * 2 + 1] + gap;
          }
          for (let i = min; i < count; i++) {
            const key = getItemKey(i);
            const measuredSize = itemSizeCache.get(key);
            const size = typeof measuredSize === "number" ? measuredSize : this.options.estimateSize(i);
            flat[i * 2] = runningStart;
            flat[i * 2 + 1] = size;
            runningStart += size + gap;
          }
          const view = createLazyMeasurementsView(count, flat, getItemKey);
          this.measurementsCache = view;
          return view;
        }
        const measurements = this.measurementsCache.slice(0, min);
        const laneLastIndex = new Array(lanes).fill(
          void 0
        );
        const laneEnds = new Float64Array(lanes);
        let filledLanes = 0;
        for (let m = 0; m < min; m++) {
          const item = measurements[m];
          if (item) {
            if (laneLastIndex[item.lane] === void 0) filledLanes++;
            laneLastIndex[item.lane] = m;
            laneEnds[item.lane] = item.end;
          }
        }
        for (let i = min; i < count; i++) {
          const key = getItemKey(i);
          const cachedLane = this.laneAssignments.get(i);
          let lane;
          let start;
          const shouldCacheLane = laneAssignmentMode === "estimate" || itemSizeCache.has(key);
          if (cachedLane !== void 0 && this.options.lanes > 1) {
            lane = cachedLane;
            const prevIndex = laneLastIndex[lane];
            const prevInLane = prevIndex !== void 0 ? measurements[prevIndex] : void 0;
            start = prevInLane ? prevInLane.end + gap : paddingStart + scrollMargin;
          } else if (filledLanes === lanes) {
            let bestLane = 0;
            let bestEnd = laneEnds[0];
            let bestIdx = laneLastIndex[0];
            for (let l = 1; l < lanes; l++) {
              const e = laneEnds[l];
              if (e < bestEnd || e === bestEnd && laneLastIndex[l] < bestIdx) {
                bestLane = l;
                bestEnd = e;
                bestIdx = laneLastIndex[l];
              }
            }
            lane = bestLane;
            start = bestEnd + gap;
            if (shouldCacheLane) {
              this.laneAssignments.set(i, lane);
            }
          } else {
            lane = i % this.options.lanes;
            start = paddingStart + scrollMargin;
            if (shouldCacheLane) {
              this.laneAssignments.set(i, lane);
            }
          }
          const measuredSize = itemSizeCache.get(key);
          const size = typeof measuredSize === "number" ? measuredSize : this.options.estimateSize(i);
          const end = start + size;
          measurements[i] = {
            index: i,
            start,
            size,
            end,
            key,
            lane
          };
          if (laneLastIndex[lane] === void 0) filledLanes++;
          laneLastIndex[lane] = i;
          laneEnds[lane] = end;
        }
        this.measurementsCache = measurements;
        return measurements;
      },
      {
        key: process.env.NODE_ENV !== "production" && "getMeasurements",
        debug: () => this.options.debug
      }
    );
    this.calculateRange = memo(
      () => [
        this.getMeasurements(),
        this.getSize(),
        this.getScrollOffset(),
        this.options.lanes
      ],
      (measurements, outerSize, scrollOffset, lanes) => {
        if (measurements.length === 0 || outerSize === 0) {
          this.range = null;
          return null;
        }
        this.range = calculateRangeImpl(
          measurements,
          outerSize,
          scrollOffset,
          lanes,
          // Pass the typed array so binary search + forward-walk can read
          // start/end directly from Float64Array, skipping the Proxy traps.
          lanes === 1 && this._flatMeasurements != null ? this._flatMeasurements : null
        );
        return this.range;
      },
      {
        key: process.env.NODE_ENV !== "production" && "calculateRange",
        debug: () => this.options.debug
      }
    );
    this.getVirtualIndexes = memo(
      () => {
        let startIndex = null;
        let endIndex = null;
        const range = this.calculateRange();
        if (range) {
          startIndex = range.startIndex;
          endIndex = range.endIndex;
        }
        this.maybeNotify.updateDeps([this.isScrolling, startIndex, endIndex]);
        return [
          this.options.rangeExtractor,
          this.options.overscan,
          this.options.count,
          startIndex,
          endIndex
        ];
      },
      (rangeExtractor, overscan, count, startIndex, endIndex) => {
        return startIndex === null || endIndex === null ? [] : rangeExtractor({
          startIndex,
          endIndex,
          overscan,
          count
        });
      },
      {
        key: process.env.NODE_ENV !== "production" && "getVirtualIndexes",
        debug: () => this.options.debug
      }
    );
    this.indexFromElement = (node) => {
      const attributeName = this.options.indexAttribute;
      const indexStr = node.getAttribute(attributeName);
      if (!indexStr) {
        console.warn(
          `Missing attribute name '${attributeName}={index}' on measured element.`
        );
        return -1;
      }
      return parseInt(indexStr, 10);
    };
    this.shouldMeasureDuringScroll = (index) => {
      var _a;
      if (!this.scrollState || this.scrollState.behavior !== "smooth") {
        return true;
      }
      const scrollIndex = this.scrollState.index ?? ((_a = this.getVirtualItemForOffset(this.scrollState.lastTargetOffset)) == null ? void 0 : _a.index);
      if (scrollIndex !== void 0 && this.range) {
        const bufferSize = Math.max(
          this.options.overscan,
          Math.ceil((this.range.endIndex - this.range.startIndex) / 2)
        );
        const minIndex = Math.max(0, scrollIndex - bufferSize);
        const maxIndex = Math.min(
          this.options.count - 1,
          scrollIndex + bufferSize
        );
        return index >= minIndex && index <= maxIndex;
      }
      return true;
    };
    this.measureElement = (node) => {
      if (!node) {
        this.elementsCache.forEach((cached, key2) => {
          if (!cached.isConnected) {
            this.observer.unobserve(cached);
            this.elementsCache.delete(key2);
          }
        });
        return;
      }
      const index = this.indexFromElement(node);
      const key = this.options.getItemKey(index);
      const prevNode = this.elementsCache.get(key);
      if (prevNode !== node) {
        if (prevNode) {
          this.observer.unobserve(prevNode);
        }
        this.observer.observe(node);
        this.elementsCache.set(key, node);
      }
      if ((!this.isScrolling || this.scrollState) && this.shouldMeasureDuringScroll(index)) {
        this.resizeItem(index, this.options.measureElement(node, void 0, this));
      }
    };
    this.resizeItem = (index, size) => {
      var _a, _b;
      if (index < 0 || index >= this.options.count) return;
      let cachedSize;
      let itemStart;
      let key;
      const flat = this._flatMeasurements;
      if (this.options.lanes === 1 && flat !== null) {
        key = this.options.getItemKey(index);
        itemStart = flat[index * 2];
        cachedSize = flat[index * 2 + 1];
      } else {
        const item = this.measurementsCache[index];
        if (!item) return;
        key = item.key;
        itemStart = item.start;
        cachedSize = item.size;
      }
      const itemSize = this.itemSizeCache.get(key) ?? cachedSize;
      const delta = size - itemSize;
      if (delta !== 0) {
        const wasAtEnd = this.options.anchorTo === "end" && ((_a = this.scrollState) == null ? void 0 : _a.behavior) !== "smooth" && this.getVirtualDistanceFromEnd() <= this.options.scrollEndThreshold;
        const prevTotalSize = wasAtEnd ? this.getTotalSize() : 0;
        const shouldAdjustScroll = ((_b = this.scrollState) == null ? void 0 : _b.behavior) !== "smooth" && (this.shouldAdjustScrollPositionOnItemSizeChange !== void 0 ? this.shouldAdjustScrollPositionOnItemSizeChange(
          // The callback expects a VirtualItem; build one lazily only
          // when the consumer actually supplied a custom predicate.
          this.measurementsCache[index] ?? {
            index,
            key,
            start: itemStart,
            size: cachedSize,
            end: itemStart + cachedSize,
            lane: 0
          },
          delta,
          this
        ) : (
          // Default: adjust when the resize is an above-viewport item.
          // First measurement (!has(key)): always adjust — the item
          // has never been sized, so the estimate→actual delta must
          // be compensated regardless of scroll direction.
          // Re-measurement (has(key)): skip during backward scroll
          // to avoid the "items jump while scrolling up" cascade.
          itemStart < this.getScrollOffset() + this.scrollAdjustments && (!this.itemSizeCache.has(key) || this.scrollDirection !== "backward")
        ));
        if (this.pendingMin === null || index < this.pendingMin) {
          this.pendingMin = index;
        }
        this.itemSizeCache.set(key, size);
        this.itemSizeCacheVersion++;
        if (wasAtEnd) {
          this.applyScrollAdjustment(this.getTotalSize() - prevTotalSize);
        } else if (shouldAdjustScroll) {
          this.applyScrollAdjustment(delta);
        }
        this.notify(false);
      }
    };
    this.getVirtualItems = memo(
      () => [this.getVirtualIndexes(), this.getMeasurements()],
      (indexes, measurements) => {
        const virtualItems = [];
        for (let k = 0, len = indexes.length; k < len; k++) {
          const i = indexes[k];
          const measurement = measurements[i];
          virtualItems.push(measurement);
        }
        return virtualItems;
      },
      {
        key: process.env.NODE_ENV !== "production" && "getVirtualItems",
        debug: () => this.options.debug
      }
    );
    this.getVirtualItemForOffset = (offset) => {
      const measurements = this.getMeasurements();
      if (measurements.length === 0) {
        return void 0;
      }
      const flat = this._flatMeasurements;
      const useFlat = this.options.lanes === 1 && flat != null;
      const idx = findNearestBinarySearch(
        0,
        measurements.length - 1,
        useFlat ? (i) => flat[i * 2] : (i) => notUndefined(measurements[i]).start,
        offset
      );
      return notUndefined(measurements[idx]);
    };
    this.getMaxScrollOffset = () => {
      if (!this.scrollElement) return 0;
      if ("scrollHeight" in this.scrollElement) {
        return this.options.horizontal ? this.scrollElement.scrollWidth - this.scrollElement.clientWidth : this.scrollElement.scrollHeight - this.scrollElement.clientHeight;
      } else {
        const doc = this.scrollElement.document.documentElement;
        return this.options.horizontal ? doc.scrollWidth - this.scrollElement.innerWidth : doc.scrollHeight - this.scrollElement.innerHeight;
      }
    };
    this.getVirtualDistanceFromEnd = () => {
      return Math.max(
        this.getTotalSize() - this.getSize() - this.getScrollOffset(),
        0
      );
    };
    this.getDistanceFromEnd = () => {
      return Math.max(this.getMaxScrollOffset() - this.getScrollOffset(), 0);
    };
    this.isAtEnd = (threshold = this.options.scrollEndThreshold) => {
      return this.getDistanceFromEnd() <= threshold;
    };
    this.getOffsetForAlignment = (toOffset, align, itemSize = 0) => {
      if (!this.scrollElement) return 0;
      const size = this.getSize();
      const scrollOffset = this.getScrollOffset();
      if (align === "auto") {
        align = toOffset >= scrollOffset + size ? "end" : "start";
      }
      if (align === "center") {
        toOffset += (itemSize - size) / 2;
      } else if (align === "end") {
        toOffset -= size;
      }
      const maxOffset = this.getMaxScrollOffset();
      return Math.max(Math.min(maxOffset, toOffset), 0);
    };
    this.getOffsetForIndex = (index, align = "auto") => {
      index = Math.max(0, Math.min(index, this.options.count - 1));
      const size = this.getSize();
      const scrollOffset = this.getScrollOffset();
      const item = this.measurementsCache[index];
      if (!item) return;
      if (align === "auto") {
        if (item.end >= scrollOffset + size - this.options.scrollPaddingEnd) {
          align = "end";
        } else if (item.start <= scrollOffset + this.options.scrollPaddingStart) {
          align = "start";
        } else {
          return [scrollOffset, align];
        }
      }
      if (align === "end" && index === this.options.count - 1) {
        return [this.getMaxScrollOffset(), align];
      }
      const toOffset = align === "end" ? item.end + this.options.scrollPaddingEnd : item.start - this.options.scrollPaddingStart;
      return [
        this.getOffsetForAlignment(toOffset, align, item.size),
        align
      ];
    };
    this.scrollToOffset = (toOffset, { align = "start", behavior = "auto" } = {}) => {
      const offset = this.getOffsetForAlignment(toOffset, align);
      const now = this.now();
      this.scrollState = {
        index: null,
        align,
        behavior,
        startedAt: now,
        lastTargetOffset: offset,
        stableFrames: 0
      };
      this._scrollToOffset(offset, { adjustments: void 0, behavior });
      this.scheduleScrollReconcile();
    };
    this.scrollToIndex = (index, {
      align: initialAlign = "auto",
      behavior = "auto"
    } = {}) => {
      index = Math.max(0, Math.min(index, this.options.count - 1));
      const offsetInfo = this.getOffsetForIndex(index, initialAlign);
      if (!offsetInfo) {
        return;
      }
      const [offset, align] = offsetInfo;
      const now = this.now();
      this.scrollState = {
        index,
        align,
        behavior,
        startedAt: now,
        lastTargetOffset: offset,
        stableFrames: 0
      };
      this._scrollToOffset(offset, { adjustments: void 0, behavior });
      this.scheduleScrollReconcile();
    };
    this.scrollBy = (delta, { behavior = "auto" } = {}) => {
      const offset = this.getScrollOffset() + delta;
      const now = this.now();
      this.scrollState = {
        index: null,
        align: "start",
        behavior,
        startedAt: now,
        lastTargetOffset: offset,
        stableFrames: 0
      };
      this._scrollToOffset(offset, { adjustments: void 0, behavior });
      this.scheduleScrollReconcile();
    };
    this.scrollToEnd = ({ behavior = "auto" } = {}) => {
      if (this.options.count > 0) {
        this.scrollToIndex(this.options.count - 1, {
          align: "end",
          behavior
        });
        return;
      }
      this.scrollToOffset(Math.max(this.getTotalSize() - this.getSize(), 0), {
        behavior
      });
    };
    this.getTotalSize = () => {
      var _a;
      const measurements = this.getMeasurements();
      let end;
      if (measurements.length === 0) {
        end = this.options.paddingStart;
      } else if (this.options.lanes === 1) {
        const lastIdx = measurements.length - 1;
        const flat = this._flatMeasurements;
        if (flat != null) {
          end = flat[lastIdx * 2] + flat[lastIdx * 2 + 1];
        } else {
          end = ((_a = measurements[lastIdx]) == null ? void 0 : _a.end) ?? 0;
        }
      } else {
        const endByLane = Array(this.options.lanes).fill(null);
        let endIndex = measurements.length - 1;
        while (endIndex >= 0 && endByLane.some((val) => val === null)) {
          const item = measurements[endIndex];
          if (endByLane[item.lane] === null) {
            endByLane[item.lane] = item.end;
          }
          endIndex--;
        }
        end = Math.max(...endByLane.filter((val) => val !== null));
      }
      return Math.max(
        end - this.options.scrollMargin + this.options.paddingEnd,
        0
      );
    };
    this.takeSnapshot = () => {
      const snapshot = [];
      if (this.itemSizeCache.size === 0) return snapshot;
      const m = this.getMeasurements();
      for (const item of m) {
        if (item && this.itemSizeCache.has(item.key)) {
          snapshot.push({
            index: item.index,
            key: item.key,
            start: item.start,
            size: item.size,
            end: item.end,
            lane: item.lane
          });
        }
      }
      return snapshot;
    };
    this._scrollToOffset = (offset, {
      adjustments,
      behavior
    }) => {
      this._intendedScrollOffset = offset + (adjustments ?? 0);
      this.options.scrollToFn(offset, { behavior, adjustments }, this);
    };
    this.measure = () => {
      this.pendingMin = null;
      this.itemSizeCache.clear();
      this.laneAssignments.clear();
      this.itemSizeCacheVersion++;
      this.notify(false);
    };
    this.setOptions(opts);
  }
  applyScrollAdjustment(delta, behavior) {
    if (delta === 0) return;
    if (process.env.NODE_ENV !== "production" && this.options.debug) {
      console.info("correction", delta);
    }
    if (isIOSWebKit() && (this.isScrolling || this._iosTouching || this._iosJustTouchEnded)) {
      this._iosDeferredAdjustment += delta;
    } else {
      this._scrollToOffset(this.getScrollOffset(), {
        adjustments: this.scrollAdjustments += delta,
        behavior
      });
      if (this.scrollOffset !== null) {
        this.scrollOffset += this.scrollAdjustments;
        this.scrollAdjustments = 0;
      }
    }
  }
  scheduleScrollReconcile() {
    if (!this.targetWindow) {
      this.scrollState = null;
      return;
    }
    if (this.rafId != null) return;
    this.rafId = this.targetWindow.requestAnimationFrame(() => {
      this.rafId = null;
      this.reconcileScroll();
    });
  }
  reconcileScroll() {
    if (!this.scrollState) return;
    const el = this.scrollElement;
    if (!el) return;
    const MAX_RECONCILE_MS = 5e3;
    if (this.now() - this.scrollState.startedAt > MAX_RECONCILE_MS) {
      this.scrollState = null;
      return;
    }
    const offsetInfo = this.scrollState.index != null ? this.getOffsetForIndex(this.scrollState.index, this.scrollState.align) : void 0;
    const targetOffset = offsetInfo ? offsetInfo[0] : this.scrollState.lastTargetOffset;
    const STABLE_FRAMES = 1;
    const targetChanged = targetOffset !== this.scrollState.lastTargetOffset;
    if (!targetChanged && approxEqual(targetOffset, this.getScrollOffset())) {
      this.scrollState.stableFrames++;
      if (this.scrollState.stableFrames >= STABLE_FRAMES) {
        if (this.getScrollOffset() !== targetOffset) {
          this._scrollToOffset(targetOffset, {
            adjustments: void 0,
            behavior: "auto"
          });
        }
        this.scrollState = null;
        return;
      }
    } else {
      this.scrollState.stableFrames = 0;
      if (targetChanged) {
        const viewport = this.getSize() || 600;
        const distance = Math.abs(targetOffset - this.getScrollOffset());
        const keepSmooth = this.scrollState.behavior === "smooth" && distance > viewport;
        this.scrollState.lastTargetOffset = targetOffset;
        if (!keepSmooth) {
          this.scrollState.behavior = "auto";
        }
        this._scrollToOffset(targetOffset, {
          adjustments: void 0,
          behavior: keepSmooth ? "smooth" : "auto"
        });
      }
    }
    this.scheduleScrollReconcile();
  }
};
var findNearestBinarySearch = (low, high, getCurrentValue, value) => {
  while (low <= high) {
    const middle = (low + high) / 2 | 0;
    const currentValue = getCurrentValue(middle);
    if (currentValue < value) {
      low = middle + 1;
    } else if (currentValue > value) {
      high = middle - 1;
    } else {
      return middle;
    }
  }
  if (low > 0) {
    return low - 1;
  } else {
    return 0;
  }
};
function findNearestBinarySearchFlat(flat, high, value) {
  let low = 0;
  while (low <= high) {
    const middle = (low + high) / 2 | 0;
    const currentValue = flat[middle * 2];
    if (currentValue < value) {
      low = middle + 1;
    } else if (currentValue > value) {
      high = middle - 1;
    } else {
      return middle;
    }
  }
  return low > 0 ? low - 1 : 0;
}
function calculateRangeImpl(measurements, outerSize, scrollOffset, lanes, flat) {
  const lastIndex = measurements.length - 1;
  if (measurements.length <= lanes) {
    return { startIndex: 0, endIndex: lastIndex };
  }
  if (lanes === 1 && flat !== null) {
    const startIndex2 = findNearestBinarySearchFlat(
      flat,
      lastIndex,
      scrollOffset
    );
    let endIndex2 = startIndex2;
    const limit = scrollOffset + outerSize;
    while (endIndex2 < lastIndex && flat[endIndex2 * 2] + flat[endIndex2 * 2 + 1] < limit) {
      endIndex2++;
    }
    return { startIndex: startIndex2, endIndex: endIndex2 };
  }
  const getStart = (index) => measurements[index].start;
  let startIndex = findNearestBinarySearch(0, lastIndex, getStart, scrollOffset);
  let endIndex = startIndex;
  if (lanes === 1) {
    while (endIndex < lastIndex && measurements[endIndex].end < scrollOffset + outerSize) {
      endIndex++;
    }
  } else if (lanes > 1) {
    const endPerLane = Array(lanes).fill(0);
    while (endIndex < lastIndex && endPerLane.some((pos) => pos < scrollOffset + outerSize)) {
      const item = measurements[endIndex];
      endPerLane[item.lane] = item.end;
      endIndex++;
    }
    const startPerLane = Array(lanes).fill(scrollOffset + outerSize);
    while (startIndex >= 0 && startPerLane.some((pos) => pos >= scrollOffset)) {
      const item = measurements[startIndex];
      startPerLane[item.lane] = item.start;
      startIndex--;
    }
    startIndex = Math.max(0, startIndex - startIndex % lanes);
    endIndex = Math.min(lastIndex, endIndex + (lanes - 1 - endIndex % lanes));
  }
  return { startIndex, endIndex };
}

// src/metafile-renderer.ts
var DEFAULT_MAX_DIMENSION = 4096;
var DEFAULT_MAX_RECORDS = 2e5;
var DEFAULT_FONT = {
  kind: "font",
  family: "sans-serif",
  height: 12,
  weight: 400,
  italic: false,
  underline: false,
  strike: false,
  escapement: 0
};
var DEFAULT_PEN = { kind: "pen", color: "#000000", width: 1, style: 0, null: false };
var DEFAULT_BRUSH = {
  kind: "brush",
  color: "#ffffff",
  style: 0,
  null: false
};
function finitePositive(value, fallback) {
  return value !== void 0 && Number.isFinite(value) && value > 0 ? value : fallback;
}
function readOptions(maxWidth, maxHeight, optionsOrScale) {
  const options = typeof optionsOrScale === "number" ? { dpiScale: optionsOrScale } : optionsOrScale;
  return {
    maxWidth: finitePositive(options?.maxWidth ?? maxWidth, Number.POSITIVE_INFINITY),
    maxHeight: finitePositive(options?.maxHeight ?? maxHeight, Number.POSITIVE_INFINITY),
    dpiScale: Math.min(4, finitePositive(options?.dpiScale, 1)),
    maxCanvasDimension: Math.floor(
      finitePositive(options?.maxCanvasDimension, DEFAULT_MAX_DIMENSION)
    ),
    maxRecords: Math.floor(finitePositive(options?.maxRecords, DEFAULT_MAX_RECORDS)),
    fontFamilyMap: options?.fontFamilyMap ?? {}
  };
}
function createSurface(logicalWidth, logicalHeight, options) {
  if (!(logicalWidth > 0) || !(logicalHeight > 0)) return void 0;
  const fit = Math.min(
    1,
    options.maxWidth / logicalWidth,
    options.maxHeight / logicalHeight,
    options.maxCanvasDimension / (logicalWidth * options.dpiScale),
    options.maxCanvasDimension / (logicalHeight * options.dpiScale)
  );
  const width = Math.max(1, Math.round(logicalWidth * fit * options.dpiScale));
  const height = Math.max(1, Math.round(logicalHeight * fit * options.dpiScale));
  let canvas;
  if (typeof OffscreenCanvas !== "undefined") canvas = new OffscreenCanvas(width, height);
  else if (typeof document !== "undefined") {
    canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
  } else return void 0;
  const context = canvas.getContext("2d");
  if (!context) return void 0;
  return {
    canvas,
    context,
    scaleX: width / logicalWidth,
    scaleY: height / logicalHeight
  };
}
async function exportPng(canvas) {
  if ("convertToBlob" in canvas) {
    const blob = await canvas.convertToBlob({ type: "image/png" });
    if (typeof FileReader !== "undefined") {
      return await new Promise((resolve) => {
        const reader = new FileReader();
        reader.onerror = () => resolve(null);
        reader.onload = () => resolve(typeof reader.result === "string" ? reader.result : null);
        reader.readAsDataURL(blob);
      });
    }
    const bytes = new Uint8Array(await blob.arrayBuffer());
    let binary = "";
    for (const byte of bytes) binary += String.fromCharCode(byte);
    return typeof btoa === "function" ? `data:image/png;base64,${btoa(binary)}` : null;
  }
  return canvas.toDataURL("image/png");
}
function colorRef(view, offset) {
  const hex = (value) => value.toString(16).padStart(2, "0");
  return `#${hex(view.getUint8(offset))}${hex(view.getUint8(offset + 1))}${hex(view.getUint8(offset + 2))}`;
}
function readUtf16(view, offset, characters) {
  const end = Math.min(view.byteLength, offset + characters * 2);
  let value = "";
  for (let cursor = offset; cursor + 1 < end; cursor += 2) {
    const code = view.getUint16(cursor, true);
    if (code === 0) break;
    value += String.fromCharCode(code);
  }
  return value;
}
function readAnsi(view, offset, length) {
  const end = Math.min(view.byteLength, offset + length);
  let value = "";
  for (let cursor = offset; cursor < end; cursor += 1) {
    const code = view.getUint8(cursor);
    if (code === 0) break;
    value += String.fromCharCode(code);
  }
  return value;
}
function fontFamily(face, map) {
  const clean = face.trim() || "sans-serif";
  const mapped = map[clean] ?? map[clean.toLowerCase()] ?? clean;
  return /^(?:serif|sans-serif|monospace|system-ui)$/i.test(mapped) ? mapped : `"${mapped.replaceAll('"', '\\"')}"`;
}
function cloneState(state) {
  return {
    ...state,
    pen: { ...state.pen },
    brush: { ...state.brush },
    font: { ...state.font },
    current: { ...state.current },
    windowOrigin: { ...state.windowOrigin },
    windowExtent: { ...state.windowExtent },
    viewportOrigin: { ...state.viewportOrigin },
    viewportExtent: { ...state.viewportExtent },
    world: { ...state.world }
  };
}
function multiplyMatrices(left, right) {
  return {
    a: left.a * right.a + left.c * right.b,
    b: left.b * right.a + left.d * right.b,
    c: left.a * right.c + left.c * right.d,
    d: left.b * right.c + left.d * right.d,
    e: left.a * right.e + left.c * right.f + left.e,
    f: left.b * right.e + left.d * right.f + left.f
  };
}
function readMatrix(view, offset) {
  return {
    a: view.getFloat32(offset, true),
    b: view.getFloat32(offset + 4, true),
    c: view.getFloat32(offset + 8, true),
    d: view.getFloat32(offset + 12, true),
    e: view.getFloat32(offset + 16, true),
    f: view.getFloat32(offset + 20, true)
  };
}
function initialState(bounds) {
  return {
    pen: { ...DEFAULT_PEN },
    brush: { ...DEFAULT_BRUSH },
    font: { ...DEFAULT_FONT },
    textColor: "#000000",
    backgroundColor: "#ffffff",
    backgroundMode: 2,
    textAlign: 0,
    fillMode: "evenodd",
    current: { x: 0, y: 0 },
    windowOrigin: { x: bounds.left, y: bounds.top },
    windowExtent: { x: bounds.right - bounds.left, y: bounds.bottom - bounds.top },
    viewportOrigin: { x: 0, y: 0 },
    viewportExtent: { x: bounds.right - bounds.left, y: bounds.bottom - bounds.top },
    mappingEnabled: false,
    world: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
  };
}
var GdiRenderer = class {
  constructor(context, bounds, scaleX, scaleY, familyMap) {
    this.context = context;
    this.bounds = bounds;
    this.scaleX = scaleX;
    this.scaleY = scaleY;
    this.familyMap = familyMap;
    this.state = initialState(bounds);
  }
  context;
  bounds;
  scaleX;
  scaleY;
  familyMap;
  objects = /* @__PURE__ */ new Map();
  stack = [];
  state;
  path = [];
  pathOpen = false;
  point(x, y) {
    const matrix = this.state.world;
    const transformed = {
      x: matrix.a * x + matrix.c * y + matrix.e,
      y: matrix.b * x + matrix.d * y + matrix.f
    };
    const deviceX = this.state.mappingEnabled ? (transformed.x - this.state.windowOrigin.x) / (this.state.windowExtent.x || 1) * (this.state.viewportExtent.x || 1) + this.state.viewportOrigin.x : transformed.x;
    const deviceY = this.state.mappingEnabled ? (transformed.y - this.state.windowOrigin.y) / (this.state.windowExtent.y || 1) * (this.state.viewportExtent.y || 1) + this.state.viewportOrigin.y : transformed.y;
    return {
      x: (deviceX - this.bounds.left) * this.scaleX,
      y: (deviceY - this.bounds.top) * this.scaleY
    };
  }
  lengthX(value) {
    const origin = this.point(0, 0);
    const end = this.point(value, 0);
    return Math.hypot(end.x - origin.x, end.y - origin.y);
  }
  lengthY(value) {
    const origin = this.point(0, 0);
    const end = this.point(0, value);
    return Math.hypot(end.x - origin.x, end.y - origin.y);
  }
  applyPen() {
    const pen = this.state.pen;
    if (pen.null) return false;
    this.context.strokeStyle = pen.color;
    this.context.lineWidth = Math.max(1, this.lengthX(pen.width || 1));
    const cap = pen.style & 3840;
    const join = pen.style & 61440;
    this.context.lineCap = cap === 256 ? "square" : cap === 512 ? "butt" : "round";
    this.context.lineJoin = join === 4096 ? "bevel" : join === 8192 ? "miter" : "round";
    const dash = pen.style & 15;
    this.context.setLineDash?.(
      dash === 1 ? [8, 4] : dash === 2 ? [2, 3] : dash === 3 ? [8, 3, 2, 3] : []
    );
    return true;
  }
  applyBrush() {
    if (this.state.brush.null) return false;
    this.context.fillStyle = this.state.brush.color;
    return true;
  }
  paintPath(fill2, stroke = true) {
    if (fill2 && this.applyBrush()) this.context.fill(this.state.fillMode);
    if (stroke && this.applyPen()) this.context.stroke();
  }
  replayPath(commands, closeFigures = false) {
    this.context.beginPath();
    for (const command of commands) {
      if (command.kind === "move") {
        if (closeFigures) this.context.closePath();
        this.context.moveTo(command.point.x, command.point.y);
      } else if (command.kind === "line") this.context.lineTo(command.point.x, command.point.y);
      else if (command.kind === "bezier") {
        this.context.bezierCurveTo(
          command.first.x,
          command.first.y,
          command.second.x,
          command.second.y,
          command.end.x,
          command.end.y
        );
      } else this.context.closePath();
    }
    if (closeFigures) this.context.closePath();
  }
  drawPath(commands, fill2) {
    const transformed = commands.map((command) => {
      if (command.kind === "close") return command;
      if (command.kind === "bezier") {
        return {
          kind: "bezier",
          first: this.point(command.first.x, command.first.y),
          second: this.point(command.second.x, command.second.y),
          end: this.point(command.end.x, command.end.y)
        };
      }
      return { kind: command.kind, point: this.point(command.point.x, command.point.y) };
    });
    if (this.pathOpen) {
      for (const command of transformed) this.path.push(command);
    } else {
      this.replayPath(transformed);
      this.paintPath(fill2);
    }
  }
  restore(level) {
    const index = level < 0 ? this.stack.length + level : level - 1;
    const restored = this.stack[index];
    if (!restored) return;
    while (this.stack.length > index) {
      this.stack.pop();
      this.context.restore();
    }
    this.state = restored;
  }
  selectObject(index) {
    const object = index >= 2147483648 ? stockObject(index & 2147483647) : this.objects.get(index);
    if (!object) return;
    if (object.kind === "pen") this.state.pen = { ...object };
    else if (object.kind === "brush") this.state.brush = { ...object };
    else if (object.kind === "font") this.state.font = { ...object };
  }
  drawText(text, x, y) {
    if (!text) return;
    const position = this.point(x, y);
    const size = Math.max(8, this.lengthY(this.state.font.height));
    const weight = Math.max(100, Math.min(900, Math.round(this.state.font.weight / 100) * 100));
    const weightPart = weight === 400 ? "" : `${weight} `;
    this.context.font = `${this.state.font.italic ? "italic " : ""}${weightPart}${size}px ${fontFamily(this.state.font.family, this.familyMap)}`;
    this.context.fillStyle = this.state.textColor;
    this.context.textAlign = (this.state.textAlign & 6) === 6 ? "center" : (this.state.textAlign & 2) === 2 ? "right" : "left";
    this.context.textBaseline = (this.state.textAlign & 24) === 24 ? "alphabetic" : (this.state.textAlign & 8) === 8 ? "bottom" : "top";
    const angle = -this.state.font.escapement / 10 * (Math.PI / 180);
    if (angle) {
      this.context.save();
      this.context.translate(position.x, position.y);
      this.context.rotate(angle);
      this.context.fillText(text, 0, 0);
      this.context.restore();
    } else this.context.fillText(text, position.x, position.y);
  }
};
function stockObject(index) {
  if (index === 0) return { ...DEFAULT_BRUSH };
  if (index === 4) return { ...DEFAULT_BRUSH, color: "#000000" };
  if (index === 5) return { ...DEFAULT_BRUSH, null: true };
  if (index === 6) return { ...DEFAULT_PEN, color: "#ffffff" };
  if (index === 7) return { ...DEFAULT_PEN };
  if (index === 8) return { ...DEFAULT_PEN, null: true };
  if (index >= 10 && index <= 16) return { ...DEFAULT_FONT };
  return void 0;
}
function validRange(view, offset, length) {
  return offset >= 0 && length >= 0 && offset <= view.byteLength - length;
}
function rectanglePath(bounds, radius) {
  const left = Math.min(bounds.left, bounds.right);
  const right = Math.max(bounds.left, bounds.right);
  const top = Math.min(bounds.top, bounds.bottom);
  const bottom = Math.max(bounds.top, bounds.bottom);
  const rx = Math.min(Math.abs(radius?.x ?? 0), right - left) / 2;
  const ry = Math.min(Math.abs(radius?.y ?? 0), bottom - top) / 2;
  if (!rx || !ry) {
    return [
      { kind: "move", point: { x: left, y: top } },
      { kind: "line", point: { x: right, y: top } },
      { kind: "line", point: { x: right, y: bottom } },
      { kind: "line", point: { x: left, y: bottom } },
      { kind: "close" }
    ];
  }
  const k = 0.5522847498307936;
  return [
    { kind: "move", point: { x: left + rx, y: top } },
    { kind: "line", point: { x: right - rx, y: top } },
    {
      kind: "bezier",
      first: { x: right - rx * (1 - k), y: top },
      second: { x: right, y: top + ry * (1 - k) },
      end: { x: right, y: top + ry }
    },
    { kind: "line", point: { x: right, y: bottom - ry } },
    {
      kind: "bezier",
      first: { x: right, y: bottom - ry * (1 - k) },
      second: { x: right - rx * (1 - k), y: bottom },
      end: { x: right - rx, y: bottom }
    },
    { kind: "line", point: { x: left + rx, y: bottom } },
    {
      kind: "bezier",
      first: { x: left + rx * (1 - k), y: bottom },
      second: { x: left, y: bottom - ry * (1 - k) },
      end: { x: left, y: bottom - ry }
    },
    { kind: "line", point: { x: left, y: top + ry } },
    {
      kind: "bezier",
      first: { x: left, y: top + ry * (1 - k) },
      second: { x: left + rx * (1 - k), y: top },
      end: { x: left + rx, y: top }
    },
    { kind: "close" }
  ];
}
function drawRectangle(renderer, bounds, radius) {
  renderer.drawPath(rectanglePath(bounds, radius), true);
}
function drawEllipse(renderer, bounds) {
  drawRectangle(renderer, bounds, {
    x: bounds.right - bounds.left,
    y: bounds.bottom - bounds.top
  });
}
function drawBrushBlit(renderer, bounds, operation) {
  const raster = operation >>> 16 & 255;
  if (raster === 240) {
    if (!renderer.applyBrush()) return;
  } else if (raster === 0) renderer.context.fillStyle = "#000000";
  else if (raster === 255) renderer.context.fillStyle = "#ffffff";
  else return;
  const corners = [
    renderer.point(bounds.left, bounds.top),
    renderer.point(bounds.right, bounds.top),
    renderer.point(bounds.right, bounds.bottom),
    renderer.point(bounds.left, bounds.bottom)
  ];
  renderer.replayPath(pointCommands(corners, true));
  renderer.context.fill();
}
function readRgbBitmap(view, infoOffset, infoLength, bitsOffset, bitsLength) {
  if (infoLength < 40 || !validRange(view, infoOffset, infoLength) || !validRange(view, bitsOffset, bitsLength)) {
    return void 0;
  }
  const headerSize = view.getUint32(infoOffset, true);
  const width = view.getInt32(infoOffset + 4, true);
  const signedHeight = view.getInt32(infoOffset + 8, true);
  const height = Math.abs(signedHeight);
  const planes = view.getUint16(infoOffset + 12, true);
  const depth = view.getUint16(infoOffset + 14, true);
  const compression = view.getUint32(infoOffset + 16, true);
  if (headerSize < 40 || headerSize > infoLength || width < 1 || height < 1 || width > DEFAULT_MAX_DIMENSION || height > DEFAULT_MAX_DIMENSION || planes !== 1 || depth !== 24 && depth !== 32 || compression !== 0) {
    return void 0;
  }
  const stride = Math.ceil(width * depth / 32) * 4;
  if (stride * height > bitsLength) return void 0;
  const surface = createSurface(width, height, readOptions(void 0, void 0, void 0));
  if (!surface) return void 0;
  const pixels = surface.context.createImageData(width, height);
  for (let y = 0; y < height; y += 1) {
    const row = signedHeight > 0 ? height - y - 1 : y;
    for (let x = 0; x < width; x += 1) {
      const source = bitsOffset + row * stride + x * depth / 8;
      const target = (y * width + x) * 4;
      pixels.data[target] = view.getUint8(source + 2);
      pixels.data[target + 1] = view.getUint8(source + 1);
      pixels.data[target + 2] = view.getUint8(source);
      pixels.data[target + 3] = 255;
    }
  }
  surface.context.putImageData(pixels, 0, 0);
  return { canvas: surface.canvas, height, bottomUp: signedHeight > 0 };
}
function drawRgbBitmap(renderer, bitmap, source, destination) {
  const width = source.right - source.left;
  const height = source.bottom - source.top;
  if (!width || !height) return;
  const x = width < 0 ? destination.right : destination.left;
  const y = height < 0 ? destination.bottom : destination.top;
  const origin = renderer.point(x, y);
  const horizontal = renderer.point(width < 0 ? destination.left : destination.right, y);
  const vertical = renderer.point(x, height < 0 ? destination.top : destination.bottom);
  renderer.context.save();
  renderer.context.transform(
    horizontal.x - origin.x,
    horizontal.y - origin.y,
    vertical.x - origin.x,
    vertical.y - origin.y,
    origin.x,
    origin.y
  );
  renderer.context.drawImage(
    bitmap.canvas,
    Math.min(source.left, source.right),
    bitmap.bottomUp ? bitmap.height - Math.max(source.top, source.bottom) : Math.min(source.top, source.bottom),
    Math.abs(width),
    Math.abs(height),
    0,
    0,
    1,
    1
  );
  renderer.context.restore();
}
function pointCommands(points, close) {
  const commands = [];
  for (const [index, point] of points.entries()) {
    commands.push({ kind: index === 0 ? "move" : "line", point });
  }
  if (close && points.length > 0) commands.push({ kind: "close" });
  return commands;
}
function drawPoints(renderer, points, close) {
  if (points.length > 0) renderer.drawPath(pointCommands(points, close), close);
}
function drawConnectedPoints(renderer, points, bezier, continues) {
  const first = continues ? renderer.state.current : points[0];
  const offset = continues ? 0 : 1;
  if (!first || bezier && (points.length - offset) % 3 !== 0) return;
  const commands = [];
  const previous = renderer.path.at(-1);
  const previousEnd = previous?.kind === "bezier" ? previous.end : previous?.kind === "move" || previous?.kind === "line" ? previous.point : void 0;
  const start = renderer.point(first.x, first.y);
  if (!continues || !renderer.pathOpen || previousEnd?.x !== start.x || previousEnd?.y !== start.y) {
    commands.push({ kind: "move", point: first });
  }
  for (let index = offset; index < points.length; index += bezier ? 3 : 1) {
    if (bezier) {
      commands.push({
        kind: "bezier",
        first: points[index],
        second: points[index + 1],
        end: points[index + 2]
      });
    } else commands.push({ kind: "line", point: points[index] });
  }
  renderer.drawPath(commands, false);
  if (continues && points.length > 0) renderer.state.current = points[points.length - 1];
}
function readPoints(view, offset, count, short) {
  const stride = short ? 4 : 8;
  if (count > 1e6 || !validRange(view, offset, count * stride)) {
    throw new RangeError("Invalid metafile point array");
  }
  const points = [];
  for (let index = 0; index < count; index += 1) {
    const cursor = offset + index * stride;
    points.push({
      x: short ? view.getInt16(cursor, true) : view.getInt32(cursor, true),
      y: short ? view.getInt16(cursor + 2, true) : view.getInt32(cursor + 4, true)
    });
  }
  return points;
}
function readBounds32(view, offset) {
  return {
    left: view.getInt32(offset, true),
    top: view.getInt32(offset + 4, true),
    right: view.getInt32(offset + 8, true),
    bottom: view.getInt32(offset + 12, true)
  };
}
function replayEmfRecord(renderer, view, recordOffset, type, size) {
  const data = recordOffset + 8;
  switch (type) {
    case 9:
      renderer.state.windowExtent = {
        x: view.getInt32(data, true),
        y: view.getInt32(data + 4, true)
      };
      renderer.state.mappingEnabled = true;
      break;
    case 10:
      renderer.state.windowOrigin = {
        x: view.getInt32(data, true),
        y: view.getInt32(data + 4, true)
      };
      renderer.state.mappingEnabled = true;
      break;
    case 11:
      renderer.state.viewportExtent = {
        x: view.getInt32(data, true),
        y: view.getInt32(data + 4, true)
      };
      renderer.state.mappingEnabled = true;
      break;
    case 12:
      renderer.state.viewportOrigin = {
        x: view.getInt32(data, true),
        y: view.getInt32(data + 4, true)
      };
      renderer.state.mappingEnabled = true;
      break;
    case 14:
      return false;
    case 15: {
      const point = renderer.point(view.getInt32(data, true), view.getInt32(data + 4, true));
      renderer.context.fillStyle = colorRef(view, data + 8);
      renderer.context.fillRect(point.x, point.y, 1, 1);
      break;
    }
    case 17:
      renderer.state.mappingEnabled = view.getInt32(data, true) !== 1;
      break;
    case 18:
      renderer.state.backgroundMode = view.getInt32(data, true);
      break;
    case 19:
      renderer.state.fillMode = view.getInt32(data, true) === 1 ? "evenodd" : "nonzero";
      break;
    case 22:
      renderer.state.textAlign = view.getInt32(data, true);
      break;
    case 24:
      renderer.state.textColor = colorRef(view, data);
      break;
    case 25:
      renderer.state.backgroundColor = colorRef(view, data);
      break;
    case 27:
      renderer.state.current = {
        x: view.getInt32(data, true),
        y: view.getInt32(data + 4, true)
      };
      if (renderer.pathOpen) {
        renderer.drawPath([{ kind: "move", point: renderer.state.current }], false);
      }
      break;
    case 30: {
      const bounds = readBounds32(view, data);
      renderer.replayPath(
        rectanglePath(bounds).map(
          (command) => command.kind === "move" || command.kind === "line" ? { kind: command.kind, point: renderer.point(command.point.x, command.point.y) } : command
        )
      );
      renderer.context.clip();
      break;
    }
    case 33:
      renderer.stack.push(cloneState(renderer.state));
      renderer.context.save();
      break;
    case 34:
      renderer.restore(view.getInt32(data, true));
      break;
    case 35:
      renderer.state.world = readMatrix(view, data);
      break;
    case 36: {
      const matrix = readMatrix(view, data);
      const mode = view.getUint32(data + 24, true);
      if (mode === 1) renderer.state.world = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 };
      else if (mode === 2) renderer.state.world = multiplyMatrices(renderer.state.world, matrix);
      else if (mode === 3) renderer.state.world = multiplyMatrices(matrix, renderer.state.world);
      else if (mode === 4) renderer.state.world = matrix;
      break;
    }
    case 37:
      renderer.selectObject(view.getUint32(data, true));
      break;
    case 38: {
      const style = view.getUint32(data + 4, true);
      renderer.objects.set(view.getUint32(data, true), {
        kind: "pen",
        style,
        width: Math.abs(view.getInt32(data + 8, true)) || 1,
        color: colorRef(view, data + 16),
        null: (style & 15) === 5
      });
      break;
    }
    case 39: {
      const style = view.getUint32(data + 4, true);
      renderer.objects.set(view.getUint32(data, true), {
        kind: "brush",
        style,
        color: colorRef(view, data + 8),
        null: style === 1
      });
      break;
    }
    case 40:
      renderer.objects.delete(view.getUint32(data, true));
      break;
    case 42:
      drawEllipse(renderer, readBounds32(view, data));
      break;
    case 43:
      drawRectangle(renderer, readBounds32(view, data));
      break;
    case 44:
      drawRectangle(renderer, readBounds32(view, data), {
        x: view.getInt32(data + 16, true),
        y: view.getInt32(data + 20, true)
      });
      break;
    case 54: {
      const end = { x: view.getInt32(data, true), y: view.getInt32(data + 4, true) };
      drawConnectedPoints(renderer, [end], false, true);
      break;
    }
    case 59:
      renderer.path = [];
      renderer.pathOpen = true;
      break;
    case 60:
      renderer.pathOpen = false;
      break;
    case 61:
      if (renderer.pathOpen) renderer.path.push({ kind: "close" });
      break;
    case 62:
    case 63:
    case 64:
      if (!renderer.pathOpen) {
        renderer.replayPath(renderer.path, type !== 64);
        renderer.paintPath(type !== 64, type !== 62);
        renderer.path = [];
      }
      break;
    case 68:
      renderer.path = [];
      renderer.pathOpen = false;
      break;
    case 76: {
      const x = view.getInt32(data + 16, true);
      const y = view.getInt32(data + 20, true);
      drawBrushBlit(
        renderer,
        {
          left: x,
          top: y,
          right: x + view.getInt32(data + 24, true),
          bottom: y + view.getInt32(data + 28, true)
        },
        view.getUint32(data + 32, true)
      );
      break;
    }
    case 81: {
      const operation = view.getUint32(data + 60, true);
      const usage = view.getUint32(data + 56, true);
      if (operation !== 13369376 || usage !== 0) break;
      const bitmap = readRgbBitmap(
        view,
        recordOffset + view.getUint32(data + 40, true),
        view.getUint32(data + 44, true),
        recordOffset + view.getUint32(data + 48, true),
        view.getUint32(data + 52, true)
      );
      if (!bitmap) break;
      const x = view.getInt32(data + 16, true);
      const y = view.getInt32(data + 20, true);
      const sourceX = view.getInt32(data + 24, true);
      const sourceY = view.getInt32(data + 28, true);
      drawRgbBitmap(
        renderer,
        bitmap,
        {
          left: sourceX,
          top: sourceY,
          right: sourceX + view.getInt32(data + 32, true),
          bottom: sourceY + view.getInt32(data + 36, true)
        },
        {
          left: x,
          top: y,
          right: x + view.getInt32(data + 64, true),
          bottom: y + view.getInt32(data + 68, true)
        }
      );
      break;
    }
    case 82:
      renderer.objects.set(view.getUint32(data, true), {
        kind: "font",
        height: Math.abs(view.getInt32(data + 4, true)) || 12,
        escapement: view.getInt32(data + 12, true),
        weight: view.getInt32(data + 20, true) || 400,
        italic: view.getUint8(data + 24) !== 0,
        underline: view.getUint8(data + 25) !== 0,
        strike: view.getUint8(data + 26) !== 0,
        family: readUtf16(view, data + 32, 32) || "sans-serif"
      });
      break;
    case 84: {
      const count = view.getUint32(data + 36, true);
      const stringOffset = view.getUint32(data + 40, true);
      if (count <= 1e6 && stringOffset >= 8 && stringOffset + count * 2 <= size) {
        renderer.drawText(
          readUtf16(view, recordOffset + stringOffset, count),
          view.getInt32(data + 28, true),
          view.getInt32(data + 32, true)
        );
      }
      break;
    }
    case 2:
    case 3:
    case 4:
    case 5:
    case 6:
    case 85:
    case 86:
    case 87:
    case 88:
    case 89: {
      const count = view.getUint32(data + 16, true);
      const short = type >= 85;
      const points = readPoints(view, data + 20, count, short);
      const kind = short ? type - 83 : type;
      if (kind === 3) drawPoints(renderer, points, true);
      else drawConnectedPoints(renderer, points, kind === 2 || kind === 5, kind >= 5);
      break;
    }
    case 7:
    case 8:
    case 90:
    case 91: {
      const polygons = view.getUint32(data + 16, true);
      const count = view.getUint32(data + 20, true);
      if (polygons > count || !validRange(view, data + 24, polygons * 4)) {
        throw new RangeError("Invalid metafile polygon array");
      }
      const points = readPoints(view, data + 24 + polygons * 4, count, type >= 90);
      const close = type === 8 || type === 91;
      const commands = [];
      let pointOffset = 0;
      for (let index = 0; index < polygons; index += 1) {
        const polygonCount = view.getUint32(data + 24 + index * 4, true);
        if (polygonCount > count - pointOffset) {
          throw new RangeError("Invalid metafile polygon size");
        }
        for (const command of pointCommands(
          points.slice(pointOffset, pointOffset + polygonCount),
          close
        )) {
          commands.push(command);
        }
        pointOffset += polygonCount;
      }
      if (pointOffset !== count) throw new RangeError("Invalid metafile polygon count");
      renderer.drawPath(commands, close);
      break;
    }
    case 95: {
      const style = view.getUint32(data + 20, true);
      renderer.objects.set(view.getUint32(data, true), {
        kind: "pen",
        style,
        width: view.getUint32(data + 24, true) || 1,
        color: colorRef(view, data + 32),
        null: (style & 15) === 5 || view.getUint32(data + 28, true) === 1
      });
      break;
    }
  }
  return true;
}
function emfBounds(view) {
  if (view.byteLength < 88 || view.getUint32(0, true) !== 1) return void 0;
  const bounds = readBounds32(view, 8);
  if (bounds.right > bounds.left && bounds.bottom > bounds.top) return bounds;
  return void 0;
}
async function renderEmfToDataUrl(buffer, maxWidth, maxHeight, optionsOrScale) {
  try {
    const view = new DataView(buffer);
    const bounds = emfBounds(view);
    if (!bounds) return null;
    const options = readOptions(maxWidth, maxHeight, optionsOrScale);
    const surface = createSurface(bounds.right - bounds.left, bounds.bottom - bounds.top, options);
    if (!surface) return null;
    const renderer = new GdiRenderer(
      surface.context,
      bounds,
      surface.scaleX,
      surface.scaleY,
      options.fontFamilyMap
    );
    let offset = 0;
    let records = 0;
    while (offset + 8 <= view.byteLength && records < options.maxRecords) {
      const type = view.getUint32(offset, true);
      const size = view.getUint32(offset + 4, true);
      if (size < 8 || size % 4 !== 0 || !validRange(view, offset, size)) return null;
      records += 1;
      const keepGoing = replayEmfRecord(
        renderer,
        new DataView(buffer, offset, size),
        0,
        type,
        size
      );
      offset += size;
      if (!keepGoing) break;
    }
    return await exportPng(surface.canvas);
  } catch {
    return null;
  }
}
var PLACEABLE_WMF_KEY = 2596720087;
function wmfHeader(view) {
  if (view.byteLength < 18) return void 0;
  if (view.getUint32(0, true) === PLACEABLE_WMF_KEY) {
    if (view.byteLength < 40) return void 0;
    const bounds = {
      left: view.getInt16(6, true),
      top: view.getInt16(8, true),
      right: view.getInt16(10, true),
      bottom: view.getInt16(12, true)
    };
    if (bounds.right <= bounds.left || bounds.bottom <= bounds.top) return void 0;
    return { recordsOffset: 40, bounds };
  }
  return { recordsOffset: 18, bounds: { left: 0, top: 0, right: 1024, bottom: 768 } };
}
function addWmfObject(renderer, object) {
  let index = 0;
  while (renderer.objects.has(index)) index += 1;
  renderer.objects.set(index, object);
}
function wmfPoint(view, offset) {
  return { x: view.getInt16(offset, true), y: view.getInt16(offset + 2, true) };
}
function replayWmfRecord(renderer, view, data, functionId, dataLength) {
  switch (functionId) {
    case 0:
      return false;
    case 30:
      renderer.stack.push(cloneState(renderer.state));
      renderer.context.save();
      break;
    case 247:
    case 322:
      addWmfObject(renderer, { kind: "unsupported" });
      break;
    case 258:
      renderer.state.backgroundMode = view.getUint16(data, true);
      break;
    case 262:
      renderer.state.fillMode = view.getUint16(data, true) === 1 ? "evenodd" : "nonzero";
      break;
    case 301:
      renderer.selectObject(view.getUint16(data, true));
      break;
    case 302:
      renderer.state.textAlign = view.getUint16(data, true);
      break;
    case 295:
      renderer.restore(view.getInt16(data, true));
      break;
    case 496:
      renderer.objects.delete(view.getUint16(data, true));
      break;
    case 513:
      renderer.state.backgroundColor = colorRef(view, data);
      break;
    case 521:
      renderer.state.textColor = colorRef(view, data);
      break;
    case 523:
      renderer.state.windowOrigin = {
        x: view.getInt16(data + 2, true),
        y: view.getInt16(data, true)
      };
      renderer.state.mappingEnabled = true;
      break;
    case 524:
      renderer.state.windowExtent = {
        x: view.getInt16(data + 2, true),
        y: view.getInt16(data, true)
      };
      renderer.state.mappingEnabled = true;
      break;
    case 532:
      renderer.state.current = {
        x: view.getInt16(data + 2, true),
        y: view.getInt16(data, true)
      };
      break;
    case 531: {
      const end = { x: view.getInt16(data + 2, true), y: view.getInt16(data, true) };
      drawPoints(renderer, [renderer.state.current, end], false);
      renderer.state.current = end;
      break;
    }
    case 762: {
      const style = view.getUint16(data, true);
      addWmfObject(renderer, {
        kind: "pen",
        style,
        width: Math.abs(view.getInt16(data + 2, true)) || 1,
        color: colorRef(view, data + 6),
        null: (style & 15) === 5
      });
      break;
    }
    case 764: {
      const style = view.getUint16(data, true);
      addWmfObject(renderer, {
        kind: "brush",
        style,
        color: colorRef(view, data + 2),
        null: style === 1
      });
      break;
    }
    case 763:
      addWmfObject(renderer, {
        kind: "font",
        height: Math.abs(view.getInt16(data, true)) || 12,
        escapement: view.getInt16(data + 4, true),
        weight: view.getInt16(data + 8, true) || 400,
        italic: view.getUint8(data + 10) !== 0,
        underline: view.getUint8(data + 11) !== 0,
        strike: view.getUint8(data + 12) !== 0,
        family: readAnsi(view, data + 18, Math.max(0, dataLength - 18)) || "sans-serif"
      });
      break;
    case 804:
    case 805: {
      const count = view.getUint16(data, true);
      if (2 + count * 4 > dataLength) break;
      const points = [];
      for (let index = 0; index < count; index += 1) {
        points.push(wmfPoint(view, data + 2 + index * 4));
      }
      drawPoints(renderer, points, functionId === 804);
      break;
    }
    case 1048: {
      const bottom = view.getInt16(data, true);
      const right = view.getInt16(data + 2, true);
      const top = view.getInt16(data + 4, true);
      const left = view.getInt16(data + 6, true);
      drawEllipse(renderer, { left, top, right, bottom });
      break;
    }
    case 1051: {
      const bottom = view.getInt16(data, true);
      const right = view.getInt16(data + 2, true);
      const top = view.getInt16(data + 4, true);
      const left = view.getInt16(data + 6, true);
      drawRectangle(renderer, { left, top, right, bottom });
      break;
    }
    case 1564: {
      const bottom = view.getInt16(data + 4, true);
      const right = view.getInt16(data + 6, true);
      const top = view.getInt16(data + 8, true);
      const left = view.getInt16(data + 10, true);
      drawRectangle(
        renderer,
        { left, top, right, bottom },
        {
          x: view.getInt16(data + 2, true),
          y: view.getInt16(data, true)
        }
      );
      break;
    }
    case 1565: {
      const x = view.getInt16(data + 10, true);
      const y = view.getInt16(data + 8, true);
      drawBrushBlit(
        renderer,
        {
          left: x,
          top: y,
          right: x + view.getInt16(data + 6, true),
          bottom: y + view.getInt16(data + 4, true)
        },
        view.getUint32(data, true)
      );
      break;
    }
    case 1313: {
      const count = view.getUint16(data, true);
      const padded = count + 1 & -2;
      if (2 + padded + 4 > dataLength) break;
      renderer.drawText(
        readAnsi(view, data + 2, count),
        view.getInt16(data + 2 + padded + 2, true),
        view.getInt16(data + 2 + padded, true)
      );
      break;
    }
    case 2610: {
      const count = view.getUint16(data + 4, true);
      const options = view.getUint16(data + 6, true);
      const stringOffset = data + ((options & 6) !== 0 ? 16 : 8);
      if (stringOffset + count > data + dataLength) break;
      renderer.drawText(
        readAnsi(view, stringOffset, count),
        view.getInt16(data + 2, true),
        view.getInt16(data, true)
      );
      break;
    }
  }
  return true;
}
async function renderWmfToDataUrl(buffer, maxWidth, maxHeight, optionsOrScale) {
  try {
    const view = new DataView(buffer);
    const header = wmfHeader(view);
    if (!header) return null;
    const options = readOptions(maxWidth, maxHeight, optionsOrScale);
    const surface = createSurface(
      header.bounds.right - header.bounds.left,
      header.bounds.bottom - header.bounds.top,
      options
    );
    if (!surface) return null;
    const renderer = new GdiRenderer(
      surface.context,
      {
        left: 0,
        top: 0,
        right: header.bounds.right - header.bounds.left,
        bottom: header.bounds.bottom - header.bounds.top
      },
      surface.scaleX,
      surface.scaleY,
      options.fontFamilyMap
    );
    renderer.state.windowOrigin = { x: header.bounds.left, y: header.bounds.top };
    renderer.state.mappingEnabled = true;
    let offset = header.recordsOffset;
    let records = 0;
    while (offset + 6 <= view.byteLength && records < options.maxRecords) {
      const words = view.getUint32(offset, true);
      const size = words * 2;
      if (words < 3 || !validRange(view, offset, size)) return null;
      const functionId = view.getUint16(offset + 4, true);
      records += 1;
      const keepGoing = replayWmfRecord(
        renderer,
        new DataView(buffer, offset, size),
        6,
        functionId,
        size - 6
      );
      offset += size;
      if (!keepGoing) break;
    }
    return await exportPng(surface.canvas);
  } catch {
    return null;
  }
}

// src/normalized-viewer.ts
var EMU_PER_CSS_PIXEL = 9525;
var DEFAULT_TEXT_HORIZONTAL_INSET_EMU = 91440;
var DEFAULT_TEXT_VERTICAL_INSET_EMU = 45720;
var POWERPOINT_SINGLE_LINE_HEIGHT = 1.15;
var PresentationAssetCache = class {
  references = 0;
  objectUrls = /* @__PURE__ */ new Set();
  assetUrls = /* @__PURE__ */ new Map();
  metafileUrls = /* @__PURE__ */ new Map();
  pendingPictureUrls = /* @__PURE__ */ new Map();
  imageDecodeWaiters = [];
  activeImageDecodes = 0;
  generation = 0;
  acquire() {
    this.references += 1;
    return this;
  }
  metafileUrl(assetId, contentType, data) {
    const cached = this.metafileUrls.get(assetId);
    if (cached) return cached;
    const convert = contentType.includes("wmf") ? renderWmfToDataUrl : renderEmfToDataUrl;
    const ownedBytes = data.slice();
    const pending = convert(ownedBytes.buffer, 2048, 2048, {
      dpiScale: 2,
      maxCanvasDimension: 4096,
      maxRecords: 2e5,
      fontFamilyMap: METAFILE_FONT_MAP
    }).then((url) => url || void 0);
    this.metafileUrls.set(assetId, pending);
    return pending;
  }
  assetUrl(asset) {
    if (asset.url) return Promise.resolve(asset.url);
    if (!asset.data) return Promise.resolve(void 0);
    const contentType = asset.contentType.toLowerCase();
    if (contentType.includes("emf") || contentType.includes("wmf")) {
      return this.metafileUrl(asset.id, contentType, asset.data);
    }
    const cached = this.assetUrls.get(asset.id);
    if (cached) return Promise.resolve(cached);
    const ownedBytes = asset.data.slice();
    const url = URL.createObjectURL(
      new Blob([ownedBytes.buffer], { type: asset.contentType })
    );
    this.objectUrls.add(url);
    this.assetUrls.set(asset.id, url);
    return Promise.resolve(url);
  }
  async decodeImageUrl(url, generation) {
    await new Promise((resolve) => {
      if (this.activeImageDecodes < 4) {
        this.activeImageDecodes += 1;
        resolve();
      } else {
        this.imageDecodeWaiters.push(resolve);
      }
    });
    try {
      if (!this.references || generation !== this.generation) throw new Error("Picture render is no longer active.");
      const image = new Image();
      image.src = url;
      await image.decode();
    } finally {
      const next = this.imageDecodeWaiters.shift();
      if (next) next();
      else this.activeImageDecodes -= 1;
    }
  }
  pictureUrl(svg) {
    const cached = this.pendingPictureUrls.get(svg);
    if (cached) return cached;
    const generation = this.generation;
    const operation = async () => {
      const resources = /* @__PURE__ */ new Set();
      const remaining = [{ svg, depth: 0 }];
      while (remaining.length) {
        if (!this.references || generation !== this.generation) throw new Error("Picture render is no longer active.");
        const current = remaining.pop();
        if (current.depth > 32) throw new Error("Embedded picture nesting is too deep.");
        const document2 = new DOMParser().parseFromString(current.svg, "image/svg+xml");
        const root = document2.documentElement;
        if (root.namespaceURI !== "http://www.w3.org/2000/svg" || root.localName !== "svg" || document2.getElementsByTagName("parsererror").length) {
          throw new Error("Picture artwork could not be decoded.");
        }
        for (const name of ["image", "feImage"]) {
          for (const element of document2.getElementsByTagNameNS("http://www.w3.org/2000/svg", name)) {
            const source = element.getAttribute("href") ?? element.getAttributeNS("http://www.w3.org/1999/xlink", "href");
            if (!source || source.startsWith("#") || resources.has(source)) continue;
            if (!/^data:/i.test(source)) throw new Error("Picture artwork contains an unavailable embedded resource.");
            resources.add(source);
            if (/^data:image\/svg\+xml[;,]/i.test(source)) {
              const separator = source.indexOf(",");
              if (separator < 0) throw new Error("Embedded picture data is invalid.");
              const fragment = source.indexOf("#", separator + 1);
              const payload = source.slice(separator + 1, fragment < 0 ? void 0 : fragment);
              let bytes;
              if (/;base64\s*$/i.test(source.slice(0, separator))) {
                const binary = atob(payload.replace(/%([\da-f]{2})/gi, (_, value) => String.fromCharCode(parseInt(value, 16))));
                bytes = Uint8Array.from(binary, (value) => value.charCodeAt(0));
              } else {
                const encoded = new TextEncoder().encode(payload);
                const decoded = new Uint8Array(encoded.length);
                let length = 0;
                for (let index = 0; index < encoded.length; index++) {
                  const value = encoded[index];
                  if (value === 37) {
                    const hex = String.fromCharCode(encoded[index + 1] ?? 0, encoded[index + 2] ?? 0);
                    if (/^[\da-f]{2}$/i.test(hex)) {
                      decoded[length++] = parseInt(hex, 16);
                      index += 2;
                      continue;
                    }
                  }
                  decoded[length++] = value;
                }
                bytes = decoded.subarray(0, length);
              }
              const prefix = String.fromCharCode(...bytes.subarray(0, 256));
              const encoding = bytes[0] === 255 && bytes[1] === 254 || bytes[0] === 60 && bytes[1] === 0 ? "utf-16le" : bytes[0] === 254 && bytes[1] === 255 || bytes[0] === 0 && bytes[1] === 60 ? "utf-16be" : prefix.match(/^\uFEFF?<\?xml[^>]*\bencoding\s*=\s*["']([^"']+)["']/i)?.[1] ?? "utf-8";
              remaining.push({ svg: new TextDecoder(encoding, { fatal: true }).decode(bytes), depth: current.depth + 1 });
            }
          }
        }
      }
      const url = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
      await Promise.all([...resources, url].map((source) => this.decodeImageUrl(source, generation)));
      return url;
    };
    const pending = operation().then(
      (url) => {
        if (this.pendingPictureUrls.get(svg) === pending) this.pendingPictureUrls.delete(svg);
        return url;
      },
      (error) => {
        if (this.pendingPictureUrls.get(svg) === pending) this.pendingPictureUrls.delete(svg);
        throw error;
      }
    );
    this.pendingPictureUrls.set(svg, pending);
    return pending;
  }
  release() {
    this.references = Math.max(0, this.references - 1);
    if (this.references > 0) return;
    this.generation += 1;
    this.pendingPictureUrls.clear();
    for (const url of this.objectUrls) URL.revokeObjectURL(url);
    this.objectUrls.clear();
    this.assetUrls.clear();
    this.metafileUrls.clear();
  }
};
var presentationAssetCaches = /* @__PURE__ */ new WeakMap();
function acquirePresentationAssetCache(presentation) {
  let cache = presentationAssetCaches.get(presentation);
  if (!cache) {
    cache = new PresentationAssetCache();
    presentationAssetCaches.set(presentation, cache);
  }
  return cache.acquire();
}
var LIST_ITEM_GAP = 24;
var FALLBACK_VIEWPORT_RECT = { width: 800, height: 600 };
function pixelValue(value) {
  const parsed = Number.parseFloat(value);
  return Number.isFinite(parsed) ? parsed : 0;
}
function scaleListAnchorOffset(offset, previousSlideHeight, nextSlideHeight) {
  if (previousSlideHeight <= 0) return offset;
  if (offset <= previousSlideHeight) return offset * (nextSlideHeight / previousSlideHeight);
  return nextSlideHeight + (offset - previousSlideHeight);
}
var METAFILE_FONT_MAP = Object.fromEntries(
  Object.entries(OFFICE_FONT_FALLBACKS).map(([family, fallbacks]) => [
    family,
    fallbacks.find(
      (candidate) => candidate.toLowerCase() !== family && !candidate.endsWith("serif")
    ) ?? fallbacks[0] ?? family
  ])
);
function safeCssColorToken(raw) {
  const value = raw.trim();
  if (!value || /[\u0000-\u001f\u007f;{}'"\\]/.test(value)) return void 0;
  if (/^(?:url|var|image|element|cross-fade)\s*\(/i.test(value)) return void 0;
  if (/^#(?:[\da-f]{3,4}|[\da-f]{6}|[\da-f]{8})$/i.test(value)) return value;
  if (/^(?:[\da-f]{3,4}|[\da-f]{6}|[\da-f]{8})$/i.test(value)) return `#${value}`;
  if (/^(?:rgb|rgba|hsl|hsla)\([\d\s.,%+/-]+\)$/i.test(value)) return value;
  if (/^[a-z]+$/i.test(value)) {
    if (/^(?:inherit|initial|unset|revert|currentcolor)$/i.test(value)) return void 0;
    const probe = document.createElement("span");
    probe.style.color = value;
    return probe.style.color ? value : void 0;
  }
  return void 0;
}
function color(value) {
  if (!value) return void 0;
  const safe = safeCssColorToken(value.value);
  if (!safe) return void 0;
  if (value.alpha === void 0 || value.alpha >= 1) return safe;
  const alpha = Math.max(0, Math.min(1, value.alpha));
  return `color-mix(in srgb, ${safe} ${Math.round(alpha * 100)}%, transparent)`;
}
function fill(fillStyle) {
  if (!fillStyle || fillStyle.type === "none") return void 0;
  if (fillStyle.type === "solid") return color(fillStyle.color);
  if (fillStyle.type === "gradient") {
    const stops = [...fillStyle.stops].sort((first, second) => first.position - second.position).map((stop) => {
      const stopColor = color(stop.color);
      const position = Math.max(0, Math.min(1, stop.position));
      return stopColor ? `${stopColor} ${position * 100}%` : void 0;
    });
    if (stops.some((stop) => !stop)) return void 0;
    const cssAngle = (((fillStyle.angle ?? 0) + 90) % 360 + 360) % 360;
    return `linear-gradient(${cssAngle}deg, ${stops.join(", ")})`;
  }
  if (fillStyle.type === "pattern") {
    const foreground = color(fillStyle.foreground) ?? "currentColor";
    const background = color(fillStyle.background) ?? "transparent";
    const angle = /(?:vert|vertical)/i.test(fillStyle.preset) ? 90 : /(?:diag|cross)/i.test(fillStyle.preset) ? 45 : 0;
    return `repeating-linear-gradient(${angle}deg, ${foreground} 0 1px, ${background} 1px 5px)`;
  }
  return void 0;
}
function safeHyperlink(raw) {
  if (!raw) return void 0;
  const value = raw.trim();
  if (!value || /[\u0000-\u001f\u007f\\]/.test(value)) return void 0;
  if (value.startsWith("//")) return void 0;
  const scheme = /^([a-z][a-z\d+.-]*):/i.exec(value)?.[1]?.toLowerCase();
  if (scheme && !["http", "https", "mailto", "tel"].includes(scheme)) return void 0;
  return value;
}
function boundedScale(value) {
  return value === void 0 || !Number.isFinite(value) ? 1 : Math.max(0.01, Math.min(1, value));
}
function lineSpacingValue(value, reduction) {
  if (typeof value === "object") {
    if (value.unit === "points") return `${value.value}pt`;
    return String(value.value * POWERPOINT_SINGLE_LINE_HEIGHT * (1 - reduction));
  }
  return value >= 50 ? `${value * POWERPOINT_SINGLE_LINE_HEIGHT * (1 - reduction)}%` : `${value}pt`;
}
function paragraphSpacingValue(value) {
  if (typeof value === "object") {
    return value.unit === "points" ? `${value.value}pt` : `${value.value * POWERPOINT_SINGLE_LINE_HEIGHT}em`;
  }
  return value >= 50 ? `${value / 100 * POWERPOINT_SINGLE_LINE_HEIGHT}em` : `${value}pt`;
}
var SYMBOL_FONT_BULLETS = {
  wingdings: {
    70: "\u261E",
    74: "\u263A",
    108: "\u25CF",
    109: "\u274D",
    110: "\u25A0",
    111: "\u25A1",
    113: "\u2751",
    114: "\u2752",
    116: "\u29EB",
    117: "\u25C6",
    118: "\u2756",
    119: "\u2B25",
    159: "\u2022",
    161: "\u25CB",
    164: "\u25C9",
    167: "\u25AA",
    168: "\u25FB",
    171: "\u2605",
    216: "\u27A2",
    224: "\u2192",
    232: "\u2794",
    240: "\u21E8",
    251: "\u2717",
    252: "\u2713",
    253: "\u2612",
    254: "\u2611"
  },
  "wingdings 2": {
    79: "\u2717",
    80: "\u2713",
    81: "\u2612",
    82: "\u2611",
    151: "\u25CF",
    162: "\u25A0",
    163: "\u25A1"
  },
  "wingdings 3": {
    112: "\u25B2",
    113: "\u25BC",
    116: "\u25C0",
    117: "\u25B6",
    125: "\u25B6"
  },
  symbol: {
    167: "\u2663",
    168: "\u2666",
    169: "\u2665",
    170: "\u2660",
    174: "\u2192",
    183: "\u2022",
    222: "\u21D2"
  }
};
function symbolFontBullet(value, fontFamily2) {
  const table = fontFamily2 ? SYMBOL_FONT_BULLETS[fontFamily2.trim().toLowerCase()] : void 0;
  if (!table || [...value].length !== 1) return void 0;
  const code = value.codePointAt(0);
  return table[code >= 61440 && code <= 61695 ? code - 61440 : code];
}
function bulletCharacter(paragraph, counters) {
  const bullet = paragraph.bullet;
  if (!bullet) return "";
  if (bullet.kind === "number") {
    const level = paragraph.level ?? 0;
    const next = counters.get(level) ?? bullet.startAt ?? 1;
    counters.set(level, next + 1);
    for (const key of counters.keys()) if (key > level) counters.delete(key);
    return `${next}.`;
  }
  if (bullet.kind === "picture") return "\u2022";
  const value = bullet.value ?? "\u2022";
  return symbolFontBullet(value, bullet.fontFamily) ?? (/[\uE000-\uF8FF]/u.test(value) ? "\u2022" : value);
}
function paragraphHasText(paragraph) {
  return paragraph.runs.some((run) => run.text.length > 0 || run.math !== void 0);
}
function isEastAsianLanguage(language) {
  return /^(?:ja|ko|zh)(?:-|$)/i.test(language);
}
function isComplexScriptLanguage(language) {
  return /^(?:ar|dv|fa|he|ku|ps|syr|ug|ur|yi)(?:-|$)/i.test(language);
}
function runFontFamily(run) {
  const language = run.language ?? run.alternativeLanguage ?? "";
  const symbolFirst = /^[\u2000-\u206f\u2190-\u2bff\ue000-\uf8ff\s]+$/u.test(run.text);
  const ordered = symbolFirst ? [run.symbolFontFamily, run.fontFamily, run.eastAsianFontFamily, run.complexScriptFontFamily] : isEastAsianLanguage(language) ? [run.eastAsianFontFamily, run.fontFamily, run.complexScriptFontFamily, run.symbolFontFamily] : isComplexScriptLanguage(language) || run.rightToLeft ? [
    run.complexScriptFontFamily,
    run.fontFamily,
    run.eastAsianFontFamily,
    run.symbolFontFamily
  ] : [
    run.fontFamily,
    run.eastAsianFontFamily,
    run.complexScriptFontFamily,
    run.symbolFontFamily
  ];
  const families2 = ordered.filter(
    (family, index) => Boolean(family) && ordered.indexOf(family) === index
  );
  return families2.length > 0 ? families2.join(", ") : void 0;
}
function createMathElement(markup) {
  if (markup.length > 1024 * 1024) return void 0;
  const namespace = "http://www.w3.org/1998/Math/MathML";
  const root = new DOMParser().parseFromString(markup, "application/xml").documentElement;
  if (root.localName !== "math" || root.namespaceURI !== namespace) return void 0;
  const tags = /* @__PURE__ */ new Set([
    "math",
    "mrow",
    "mi",
    "mn",
    "mo",
    "mtext",
    "mfrac",
    "msub",
    "msup",
    "msubsup",
    "mmultiscripts",
    "mprescripts",
    "none",
    "msqrt",
    "mroot",
    "munder",
    "mover",
    "munderover",
    "mtable",
    "mtr",
    "mtd",
    "mstyle",
    "mphantom",
    "mpadded"
  ]);
  const attributes = /* @__PURE__ */ new Set([
    "display",
    "mathvariant",
    "mathsize",
    "mathcolor",
    "fence",
    "stretchy",
    "separator",
    "largeop",
    "accent",
    "accentunder",
    "linethickness",
    "bevelled",
    "width",
    "height",
    "depth"
  ]);
  let remaining = 16384;
  const clone = (source, depth) => {
    if (--remaining < 0 || depth > 64 || source.namespaceURI !== namespace || !tags.has(source.localName)) return void 0;
    const target = document.createElementNS(namespace, source.localName);
    for (const attribute of source.attributes) {
      if (!attribute.namespaceURI && attributes.has(attribute.name)) target.setAttribute(attribute.name, attribute.value);
    }
    for (const child of source.childNodes) {
      if (child.nodeType === Node.TEXT_NODE) target.append(document.createTextNode(child.textContent ?? ""));
      else if (child instanceof Element) {
        const parsed = clone(child, depth + 1);
        if (!parsed) return void 0;
        target.append(parsed);
      }
    }
    return target;
  };
  return clone(root, 0);
}
var SCRIPT_FONT_SCALE = 2 / 3;
function createTextRunElement(run, paragraph, fontScale, sourceStart) {
  const href = safeHyperlink(run.hyperlink);
  const span = document.createElement(href ? "a" : "span");
  if (sourceStart !== void 0) {
    span.dataset.rpvSourceStart = String(sourceStart);
    span.dataset.rpvSourceEnd = String(sourceStart + run.text.length);
    span.dataset.rpvSourceText = run.text;
  }
  const math = run.math ? createMathElement(run.math.mathMl) : void 0;
  if (math) {
    span.append(math);
    span.dataset.rpvMath = "";
    span.style.display = "inline-block";
    span.style.fontStyle = "normal";
  } else span.textContent = run.text;
  const fontFamily2 = runFontFamily(run);
  if (fontFamily2) span.style.fontFamily = fontFamily2;
  if (run.fontSizePt !== void 0) span.style.fontSize = `${run.fontSizePt * fontScale}pt`;
  if (run.characterSpacingPt !== void 0)
    span.style.letterSpacing = `${run.characterSpacingPt}pt`;
  if (run.kerningThresholdPt !== void 0) {
    const effectiveFontSize = run.fontSizePt === void 0 ? void 0 : run.fontSizePt * fontScale;
    span.style.fontKerning = effectiveFontSize === void 0 || effectiveFontSize >= run.kerningThresholdPt ? "normal" : "none";
  }
  if (run.bold) span.style.fontWeight = "700";
  if (run.italic && !math) span.style.fontStyle = "italic";
  const decorations = [run.underline ? "underline" : "", run.strike ? "line-through" : ""].filter(
    Boolean
  );
  if (decorations.length) span.style.textDecoration = decorations.join(" ");
  if (run.color) span.style.color = color(run.color) ?? "";
  if (run.highlight) span.style.backgroundColor = color(run.highlight) ?? "";
  if (run.baseline) {
    span.style.verticalAlign = run.baseline > 0 ? "super" : "sub";
    span.style.fontSize = run.fontSizePt !== void 0 ? `${run.fontSizePt * fontScale * SCRIPT_FONT_SCALE}pt` : `${SCRIPT_FONT_SCALE}em`;
    span.style.lineHeight = "0";
  }
  const language = run.language ?? run.alternativeLanguage;
  if (language) span.lang = language;
  if (run.rightToLeft !== void 0) {
    span.dir = run.rightToLeft ? "rtl" : "ltr";
    span.style.unicodeBidi = "embed";
  }
  if (paragraph.latinLineBreak && !isEastAsianLanguage(language ?? "")) {
    span.style.overflowWrap = "anywhere";
  }
  if (paragraph.eastAsianLineBreak === false && isEastAsianLanguage(language ?? "")) {
    span.style.wordBreak = "keep-all";
  }
  if (href && span instanceof HTMLAnchorElement) {
    span.href = href;
    span.target = "_blank";
    span.rel = "noreferrer noopener";
    if (!run.color) span.style.color = "inherit";
    if (!decorations.length) span.style.textDecoration = "none";
  }
  return span;
}
function splitRunsIntoTabRows(runs) {
  const rows = [[[]]];
  for (const run of runs) {
    if (run.math) {
      rows.at(-1).at(-1).push(run);
      continue;
    }
    for (const token of run.text.split(/([\t\n])/u)) {
      if (!token) continue;
      if (token === "	") {
        rows.at(-1).push([]);
      } else if (token === "\n") {
        rows.push([[]]);
      } else {
        rows.at(-1).at(-1).push({ ...run, text: token });
      }
    }
  }
  return rows;
}
function appendExplicitTabLayout(line, paragraph, fontScale) {
  const stops = [...paragraph.tabStops ?? []].filter((stop) => Number.isFinite(stop.positionEmu) && stop.positionEmu >= 0).sort((first, second) => first.positionEmu - second.positionEmu);
  if (stops.length === 0 || !paragraph.runs.some((run) => run.text.includes("	"))) return false;
  const widths = [];
  let previous = 0;
  for (const stop of stops) {
    widths.push(Math.max(0, (stop.positionEmu - previous) / EMU_PER_CSS_PIXEL));
    previous = stop.positionEmu;
  }
  const template = `${widths.map((width) => `${width}px`).join(" ")} minmax(0, 1fr)`;
  let sourceOffset = 0;
  for (const [rowIndex, cells] of splitRunsIntoTabRows(paragraph.runs).entries()) {
    if (rowIndex > 0) sourceOffset += 1;
    const row = document.createElement("span");
    row.dataset.rpvTabRow = "";
    row.style.display = "grid";
    row.style.position = "relative";
    row.style.gridTemplateColumns = template;
    row.style.minWidth = "0";
    row.style.minHeight = "1em";
    cells.forEach((runs, cellIndex) => {
      if (cellIndex > 0) sourceOffset += 1;
      const cell = document.createElement("span");
      cell.dataset.rpvTabCell = String(cellIndex);
      cell.style.minWidth = "0";
      if (cellIndex === 0) {
        cell.style.gridColumn = "1";
      } else {
        const stopIndex = Math.min(cellIndex - 1, stops.length - 1);
        const stop = stops[stopIndex];
        if (stop.alignment === "left") {
          cell.style.gridColumn = String(Math.min(stopIndex + 2, stops.length + 1));
        } else if (stop.alignment === "center") {
          cell.style.position = "absolute";
          cell.style.left = `${stop.positionEmu / EMU_PER_CSS_PIXEL}px`;
          cell.style.transform = "translateX(-50%)";
        } else {
          cell.style.gridColumn = String(Math.max(1, stopIndex + 1));
          cell.style.justifySelf = "end";
        }
      }
      for (const run of runs) {
        cell.append(createTextRunElement(run, paragraph, fontScale, sourceOffset));
        sourceOffset += run.text.length;
      }
      row.append(cell);
    });
    line.append(row);
  }
  return true;
}
function applyText(container, paragraphs, options = {}) {
  const fontScale = boundedScale(options.fontScale);
  const lineSpacingReduction = Math.max(0, Math.min(1, options.lineSpacingReduction ?? 0));
  const counters = /* @__PURE__ */ new Map();
  const wraps = !/^(?:none|nowrap)$/i.test(options.textWrap ?? "square");
  container.style.whiteSpace = wraps ? "pre-wrap" : "pre";
  container.style.overflowWrap = "normal";
  for (const [paragraphIndex, paragraph] of paragraphs.entries()) {
    const line = document.createElement("div");
    line.dataset.rpvTextParagraph = String(paragraphIndex);
    line.dataset.rpvSourceText = paragraph.runs.map((run) => run.text).join("");
    line.style.minWidth = "0";
    line.style.fontWeight = "400";
    line.style.lineHeight = String(POWERPOINT_SINGLE_LINE_HEIGHT * (1 - lineSpacingReduction));
    line.style.textAlign = paragraph.alignment === "distributed" ? "justify" : paragraph.alignment ?? "left";
    if (paragraph.alignment === "distributed") {
      line.style.textAlignLast = "justify";
      line.style.setProperty("text-justify", "inter-character");
    } else if (paragraph.alignment === "justify") {
      line.style.setProperty("text-justify", "inter-word");
    }
    line.style.direction = paragraph.rtl ? "rtl" : "ltr";
    line.style.overflowWrap = wraps && paragraph.latinLineBreak ? "anywhere" : "normal";
    if (paragraph.eastAsianLineBreak !== void 0) {
      line.style.wordBreak = paragraph.eastAsianLineBreak ? "normal" : "keep-all";
      line.style.setProperty("line-break", paragraph.eastAsianLineBreak ? "strict" : "auto");
    }
    if (paragraph.hangingPunctuation) {
      line.style.setProperty("hanging-punctuation", "first allow-end last");
    }
    if (paragraph.defaultTabSizeEmu !== void 0) {
      line.style.tabSize = `${paragraph.defaultTabSizeEmu / EMU_PER_CSS_PIXEL}px`;
    }
    line.style.marginLeft = paragraph.marginLeftEmu !== void 0 ? `${paragraph.marginLeftEmu / EMU_PER_CSS_PIXEL}px` : paragraph.level ? `${paragraph.level * 1.25}em` : "0";
    if (paragraph.indentEmu !== void 0) {
      line.style.textIndent = `${paragraph.indentEmu / EMU_PER_CSS_PIXEL}px`;
    }
    if (paragraph.spaceBefore !== void 0 && (options.spaceFirstLastParagraph !== false || paragraphIndex !== 0)) {
      line.style.marginTop = paragraphSpacingValue(paragraph.spaceBefore);
    }
    if (paragraph.spaceAfter !== void 0 && (options.spaceFirstLastParagraph !== false || paragraphIndex !== paragraphs.length - 1)) {
      line.style.marginBottom = paragraphSpacingValue(paragraph.spaceAfter);
    }
    if (paragraph.lineSpacing !== void 0) {
      line.style.lineHeight = lineSpacingValue(paragraph.lineSpacing, lineSpacingReduction);
    }
    if (paragraph.bullet) {
      const marker = document.createElement("span");
      const surroundingRun = paragraph.runs.find((run) => run.text.length > 0) ?? paragraph.runs[0];
      const surroundingSize = surroundingRun?.fontSizePt;
      marker.dataset.rpvBullet = "";
      marker.textContent = paragraphHasText(paragraph) ? `${bulletCharacter(paragraph, counters)}\xA0` : "\xA0";
      marker.style.textIndent = "0";
      if (!paragraph.rtl && paragraph.indentEmu !== void 0 && paragraph.indentEmu < 0) {
        marker.style.display = "inline-block";
        marker.style.width = `${-paragraph.indentEmu / EMU_PER_CSS_PIXEL}px`;
      }
      const textFont = surroundingRun ? runFontFamily(surroundingRun) : void 0;
      const mappedFromSymbolFont = paragraph.bullet.kind === "character" && symbolFontBullet(paragraph.bullet.value ?? "", paragraph.bullet.fontFamily) !== void 0;
      const markerFont = mappedFromSymbolFont ? textFont : paragraph.bullet.fontFamily ?? textFont;
      if (markerFont) marker.style.fontFamily = markerFont;
      const markerColor = color(surroundingRun?.color);
      if (markerColor) marker.style.color = markerColor;
      if (paragraph.bullet.fontSizePt !== void 0) {
        marker.style.fontSize = `${paragraph.bullet.fontSizePt * fontScale}pt`;
      } else if (paragraph.bullet.sizePercent !== void 0) {
        marker.style.fontSize = surroundingSize !== void 0 ? `${surroundingSize * fontScale * paragraph.bullet.sizePercent}pt` : `${paragraph.bullet.sizePercent * 100}%`;
      } else if (surroundingSize !== void 0) {
        marker.style.fontSize = `${surroundingSize * fontScale}pt`;
      }
      marker.setAttribute("aria-hidden", "true");
      line.append(marker);
    }
    const usedExplicitTabs = !paragraph.bullet && appendExplicitTabLayout(line, paragraph, fontScale);
    if (!usedExplicitTabs) {
      let sourceOffset = 0;
      for (const run of paragraph.runs) {
        line.append(createTextRunElement(run, paragraph, fontScale, sourceOffset));
        sourceOffset += run.text.length;
      }
    }
    container.append(line);
  }
}
function applyLine(element, line) {
  if (!line) return;
  const width = Math.max(0, line.width ?? 1);
  const lineColor = color(line.color) ?? "currentColor";
  const style = /dash|dot/i.test(line.dash ?? "") ? "dashed" : "solid";
  element.style.border = `${width}px ${style} ${lineColor}`;
}
function normalizedPresetGeometryPath(preset) {
  switch (preset) {
    case "straightConnector1":
      return "M 0 0 L 1 1";
    case "heart":
      return "M 0.5 0.25 C 0.7083333333 -0.3333333333 1.5208333333 0.25 0.5 1 C -0.5208333333 0.25 0.2916666667 -0.3333333333 0.5 0.25 Z";
    default:
      return void 0;
  }
}
function applyGeometry(element, preset) {
  switch (preset) {
    case "ellipse":
      element.style.borderRadius = "50%";
      break;
    case "roundRect":
      element.style.borderRadius = "10%";
      break;
    case "triangle":
      element.style.clipPath = "polygon(50% 0, 100% 100%, 0 100%)";
      break;
    case "rtTriangle":
      element.style.clipPath = "polygon(0 0, 100% 100%, 0 100%)";
      break;
    case "diamond":
      element.style.clipPath = "polygon(50% 0, 100% 50%, 50% 100%, 0 50%)";
      break;
    case "parallelogram":
      element.style.clipPath = "polygon(20% 0, 100% 0, 80% 100%, 0 100%)";
      break;
    case "diagStripe":
      element.style.clipPath = "polygon(0 50%, 50% 0, 100% 0, 0 100%)";
      break;
    case "hexagon":
      element.style.clipPath = "polygon(25% 0, 75% 0, 100% 50%, 75% 100%, 25% 100%, 0 50%)";
      break;
    case "chevron":
      element.style.clipPath = "polygon(0 0, 70% 0, 100% 50%, 70% 100%, 0 100%, 30% 50%)";
      break;
    case "rightArrow":
      element.style.clipPath = "polygon(0 25%, 75% 25%, 75% 0, 100% 50%, 75% 100%, 75% 75%, 0 75%)";
      break;
    case "leftArrow":
      element.style.clipPath = "polygon(25% 0, 25% 25%, 100% 25%, 100% 75%, 25% 75%, 25% 100%, 0 50%)";
      break;
    case "upArrow":
      element.style.clipPath = "polygon(50% 0, 100% 25%, 75% 25%, 75% 100%, 25% 100%, 25% 25%, 0 25%)";
      break;
    case "downArrow":
      element.style.clipPath = "polygon(25% 0, 75% 0, 75% 75%, 100% 75%, 50% 100%, 0 75%, 25% 75%)";
      break;
    case "pentagon":
      element.style.clipPath = "polygon(50% 0, 100% 38%, 82% 100%, 18% 100%, 0 38%)";
      break;
    case "star5":
      element.style.clipPath = "polygon(50% 0, 61% 35%, 98% 35%, 68% 57%, 79% 94%, 50% 72%, 21% 94%, 32% 57%, 2% 35%, 39% 35%)";
      break;
  }
}
function applyTextInsets(element, insets, useBodyDefaults) {
  const resolved = insets ?? (useBodyDefaults ? {
    top: DEFAULT_TEXT_VERTICAL_INSET_EMU,
    right: DEFAULT_TEXT_HORIZONTAL_INSET_EMU,
    bottom: DEFAULT_TEXT_VERTICAL_INSET_EMU,
    left: DEFAULT_TEXT_HORIZONTAL_INSET_EMU
  } : void 0);
  if (!resolved) return;
  element.style.padding = `${resolved.top / EMU_PER_CSS_PIXEL}px ${resolved.right / EMU_PER_CSS_PIXEL}px ${resolved.bottom / EMU_PER_CSS_PIXEL}px ${resolved.left / EMU_PER_CSS_PIXEL}px`;
}
function applyTextOrientation(element, textRotation, verticalText, rotationAsVerticalFlow = false) {
  const vertical = verticalText?.toLowerCase();
  if (vertical && vertical !== "horz") {
    element.style.writingMode = vertical.includes("mongolian") ? "vertical-lr" : "vertical-rl";
    element.style.textOrientation = vertical.includes("wordartvert") ? "upright" : "mixed";
  }
  if (textRotation === void 0 || !Number.isFinite(textRotation) || textRotation === 0) return;
  const normalized = (textRotation % 360 + 360) % 360;
  if (rotationAsVerticalFlow && (normalized === 90 || normalized === 270)) {
    element.style.writingMode = "vertical-rl";
    element.style.textOrientation = "mixed";
    if (normalized === 270) element.style.transform = "rotate(180deg)";
    return;
  }
  element.style.transform = `rotate(${textRotation}deg)`;
  element.style.transformOrigin = "center";
}
function allowsTextOverflow(value) {
  return value === void 0 || /overflow/i.test(value);
}
function applyPicturePaintBounds(image, bounds, allowZeroLayout = false) {
  if (!bounds || ![
    bounds.xPx,
    bounds.yPx,
    bounds.widthPx,
    bounds.heightPx,
    bounds.layoutWidthPx,
    bounds.layoutHeightPx
  ].every(Number.isFinite) || bounds.widthPx <= 0 || bounds.heightPx <= 0 || (allowZeroLayout ? bounds.layoutWidthPx < 0 : bounds.layoutWidthPx <= 0) || (allowZeroLayout ? bounds.layoutHeightPx < 0 : bounds.layoutHeightPx <= 0))
    return;
  const width = bounds.layoutWidthPx || 1;
  const height = bounds.layoutHeightPx || 1;
  image.style.position = "absolute";
  image.style.left = `${bounds.xPx / width * 100}%`;
  image.style.top = `${bounds.yPx / height * 100}%`;
  image.style.width = `${bounds.widthPx / width * 100}%`;
  image.style.height = `${bounds.heightPx / height * 100}%`;
  image.style.maxWidth = "none";
  image.style.maxHeight = "none";
}
function applyCroppedImage(image, crop) {
  const horizontal = Math.max(1e-6, 1 - crop.left - crop.right);
  const vertical = Math.max(1e-6, 1 - crop.top - crop.bottom);
  image.style.position = "absolute";
  image.style.maxWidth = "none";
  image.style.maxHeight = "none";
  image.style.width = `${100 / horizontal}%`;
  image.style.height = `${100 / vertical}%`;
  image.style.left = `${-crop.left / horizontal * 100}%`;
  image.style.top = `${-crop.top / vertical * 100}%`;
  image.style.objectFit = "fill";
}
function isWordCharacter(value) {
  return Boolean(value && /[\p{L}\p{N}_]/u.test(value));
}
function rgbChannels(value) {
  const hex = value?.trim().replace(/^#/, "");
  if (!hex || hex.length !== 6 || !/^[\da-f]{6}$/i.test(hex)) return void 0;
  return [
    Number.parseInt(hex.slice(0, 2), 16),
    Number.parseInt(hex.slice(2, 4), 16),
    Number.parseInt(hex.slice(4, 6), 16)
  ];
}
function createDuotoneFilter(id, dark, light) {
  const namespace = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(namespace, "svg");
  svg.setAttribute("width", "0");
  svg.setAttribute("height", "0");
  svg.style.position = "absolute";
  svg.setAttribute("aria-hidden", "true");
  const filter = document.createElementNS(namespace, "filter");
  filter.id = id;
  filter.setAttribute("color-interpolation-filters", "sRGB");
  const luminance = document.createElementNS(namespace, "feColorMatrix");
  luminance.setAttribute("type", "matrix");
  luminance.setAttribute(
    "values",
    "0.2126 0.7152 0.0722 0 0 0.2126 0.7152 0.0722 0 0 0.2126 0.7152 0.0722 0 0 0 0 0 1 0"
  );
  const transfer = document.createElementNS(namespace, "feComponentTransfer");
  const channels = [
    ["feFuncR", 0],
    ["feFuncG", 1],
    ["feFuncB", 2]
  ];
  for (const [name, channel] of channels) {
    const func = document.createElementNS(namespace, name);
    func.setAttribute("type", "table");
    func.setAttribute("tableValues", `${dark[channel] / 255} ${light[channel] / 255}`);
    transfer.append(func);
  }
  filter.append(luminance, transfer);
  svg.append(filter);
  return svg;
}
function createBiLevelFilter(id, threshold) {
  const namespace = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(namespace, "svg");
  svg.setAttribute("width", "0");
  svg.setAttribute("height", "0");
  svg.style.position = "absolute";
  svg.setAttribute("aria-hidden", "true");
  const filter = document.createElementNS(namespace, "filter");
  filter.id = id;
  filter.setAttribute("color-interpolation-filters", "sRGB");
  const luminance = document.createElementNS(namespace, "feColorMatrix");
  luminance.setAttribute("type", "matrix");
  luminance.setAttribute(
    "values",
    "0.2126 0.7152 0.0722 0 0 0.2126 0.7152 0.0722 0 0 0.2126 0.7152 0.0722 0 0 0 0 0 1 0"
  );
  const transfer = document.createElementNS(namespace, "feComponentTransfer");
  const tableValues = Array.from(
    { length: 256 },
    (_, index) => index / 255 < threshold ? "0" : "1"
  ).join(" ");
  for (const name of ["feFuncR", "feFuncG", "feFuncB"]) {
    const func = document.createElementNS(namespace, name);
    func.setAttribute("type", "discrete");
    func.setAttribute("tableValues", tableValues);
    transfer.append(func);
  }
  filter.append(luminance, transfer);
  svg.append(filter);
  return svg;
}
function searchDocument(presentation, query, options = {}) {
  if (typeof query === "string" && !query) return [];
  const results = [];
  const expression = query instanceof RegExp ? new RegExp(query.source, query.flags.includes("g") ? query.flags : `${query.flags}g`) : new RegExp(
    options.useRegex ? query : query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"),
    options.matchCase ? "g" : "gi"
  );
  const visit = (slideIndex, nodes) => {
    for (const node of nodes) {
      const texts = [];
      if (node.type === "shape" && options.includeShapes !== false) {
        texts.push(...(node.paragraphs ?? []).map((p) => p.runs.map((run) => run.text).join("")));
      } else if (node.type === "table" && options.includeTables !== false) {
        for (const row of node.rows)
          for (const cell of row) {
            if (cell.merge?.horizontal || cell.merge?.vertical) continue;
            texts.push(...cell.paragraphs.map((p) => p.runs.map((run) => run.text).join("")));
          }
      } else if (node.type === "chart") {
        if (node.title) texts.push(node.title);
        for (const series of node.series) if (series.name) texts.push(series.name);
      } else if (node.type === "group" && options.includeGroups !== false) {
        visit(slideIndex, node.children);
      }
      const text = texts.join("\n");
      expression.lastIndex = 0;
      let match;
      while (match = expression.exec(text)) {
        const matchedText = match[0];
        if (!options.wholeWord || !isWordCharacter(text[match.index - 1]) && !isWordCharacter(text[match.index + matchedText.length])) {
          const radius = options.snippetRadius ?? 32;
          results.push({
            slideIndex,
            nodeId: node.id,
            nodeType: node.type,
            text,
            matchStart: match.index,
            matchEnd: match.index + matchedText.length,
            snippet: text.slice(
              Math.max(0, match.index - radius),
              match.index + matchedText.length + radius
            ),
            bounds: node.transform
          });
        }
        if (!matchedText) expression.lastIndex += 1;
      }
    }
  };
  for (const slide of presentation.slides) visit(slide.index, slide.nodes);
  return results;
}
var NormalizedPresentationViewer = class {
  constructor(container, presentation, callbacks = {}) {
    this.container = container;
    this.presentation = presentation;
    this.callbacks = callbacks;
    this.assetCache = acquirePresentationAssetCache(presentation);
  }
  container;
  presentation;
  callbacks;
  current = 0;
  zoomLevel = "automatic";
  resolvedZoom = 100;
  assetCache;
  resizeObserver;
  activeViewport;
  listCleanup;
  highlight;
  activeMountResources;
  activeMountLifetime;
  mountedHandles = /* @__PURE__ */ new Set();
  handlesByTarget = /* @__PURE__ */ new Map();
  destroyed = false;
  renderingSlideIndex;
  customGeometrySequence = 0;
  renderGeneration = 0;
  navigationGeneration = 0;
  lastNotifiedSlide;
  lastZoomNotification;
  listState;
  renderState;
  updatePresentation(next) {
    if (this.destroyed) return false;
    const previous = this.presentation;
    const equal = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    if (previous.format !== next.format || !equal(previous.size, next.size) || !equal(previous.embeddedFonts, next.embeddedFonts) || !equal(previous.themes, next.themes) || !equal(previous.masters, next.masters) || !equal(previous.layouts, next.layouts) || previous.slides.length !== next.slides.length)
      return false;
    const assetIds = Object.keys(previous.assets);
    if (assetIds.length !== Object.keys(next.assets).length) return false;
    for (const id of assetIds) {
      const a = previous.assets[id];
      const b = next.assets[id];
      if (!b || a.contentType !== b.contentType || a.url !== b.url || a.byteLength !== b.byteLength || Boolean(a.data) !== Boolean(b.data) || a.data?.length !== b.data?.length)
        return false;
      if (a.data && b.data && a.data !== b.data) {
        for (let index = 0; index < a.data.length; index++) {
          if (a.data[index] !== b.data[index]) return false;
        }
      }
    }
    const changes = /* @__PURE__ */ new Map();
    for (const [index, slide] of next.slides.entries()) {
      const old = previous.slides[index];
      const { nodes: oldNodes, ...oldProperties } = old;
      const { nodes, ...properties } = slide;
      if (!equal(oldProperties, properties) || oldNodes.length !== nodes.length) return false;
      const changed = [];
      for (const [nodeIndex, node] of nodes.entries()) {
        if (node.id !== oldNodes[nodeIndex]?.id || node.type !== oldNodes[nodeIndex]?.type)
          return false;
        if (!equal(node, oldNodes[nodeIndex])) changed.push(nodeIndex);
      }
      if (changed.length) changes.set(index, changed);
    }
    this.presentation = next;
    for (const handle of this.mountedHandles) {
      const slideIndex = Number(handle.element.dataset.rpvSlideIndex);
      const changed = changes.get(slideIndex);
      if (!changed) continue;
      this.renderingSlideIndex = slideIndex;
      for (const index of changed) {
        const old = handle.element.querySelector(`[data-rpv-node-path="${index}"]`);
        if (!old || old.querySelector('[contenteditable="true"]')) continue;
        const node = next.slides[slideIndex].nodes[index];
        try {
          const focused = old === document.activeElement;
          const replacement = this.createNode(
            node,
            {
              x: 0,
              y: 0,
              width: next.size.widthEmu,
              height: next.size.heightEmu
            },
            String(index)
          );
          old.replaceWith(replacement);
          if (focused) {
            replacement.tabIndex = -1;
            replacement.focus({ preventScroll: true });
          }
        } catch (error) {
          this.callbacks.onNodeError?.(node.id, error);
        }
      }
      this.renderingSlideIndex = void 0;
      this.callbacks.onSlideRendered?.(slideIndex, handle.element);
    }
    return true;
  }
  get slideCount() {
    return this.presentation.slides.length;
  }
  get currentSlideIndex() {
    return this.current;
  }
  get zoom() {
    return this.zoomLevel;
  }
  get zoomPercent() {
    return this.resolvedZoom;
  }
  get resolvedZoomPercent() {
    return this.resolvedZoom;
  }
  get fitMode() {
    return typeof this.zoomLevel === "number" ? "none" : "contain";
  }
  get naturalSlideWidth() {
    const width = this.presentation.size.widthEmu / EMU_PER_CSS_PIXEL;
    return Number.isFinite(width) && width > 0 ? width : 1;
  }
  get naturalSlideHeight() {
    const height = this.presentation.size.heightEmu / EMU_PER_CSS_PIXEL;
    return Number.isFinite(height) && height > 0 ? height : 1;
  }
  viewportSize(viewport) {
    const rect = viewport.getBoundingClientRect();
    let width = viewport.clientWidth || rect.width;
    let height = viewport.clientHeight || rect.height;
    if (typeof getComputedStyle === "function") {
      const viewportStyle = getComputedStyle(viewport);
      width -= pixelValue(viewportStyle.paddingLeft) + pixelValue(viewportStyle.paddingRight);
      height -= pixelValue(viewportStyle.paddingTop) + pixelValue(viewportStyle.paddingBottom);
      if (viewport !== this.container) {
        const containerStyle = getComputedStyle(this.container);
        width -= pixelValue(containerStyle.paddingLeft) + pixelValue(containerStyle.paddingRight);
        height -= pixelValue(containerStyle.paddingTop) + pixelValue(containerStyle.paddingBottom);
      }
    }
    return { width: Math.max(0, width), height: Math.max(0, height) };
  }
  resolveZoom(level, viewport = this.activeViewport ?? this.container) {
    const size = this.viewportSize(viewport);
    return resolveViewerZoom(
      level,
      size.width,
      size.height,
      this.naturalSlideWidth,
      this.naturalSlideHeight
    );
  }
  scaleForViewport(viewport) {
    return this.resolveZoom(this.zoomLevel, viewport) / 100;
  }
  publishZoom(resolvedZoom) {
    const normalized = Math.max(MIN_VIEWER_ZOOM, Math.min(MAX_VIEWER_ZOOM, resolvedZoom));
    const levelChanged = this.lastZoomNotification?.level !== this.zoomLevel;
    const resolutionChanged = this.lastZoomNotification === void 0 || Math.abs(this.lastZoomNotification.resolvedZoom - normalized) > 0.01;
    this.resolvedZoom = normalized;
    if (!levelChanged && !resolutionChanged) return;
    const state = { level: this.zoomLevel, resolvedZoom: normalized };
    this.lastZoomNotification = state;
    this.callbacks.onZoomChange?.(state);
  }
  observeViewport(viewport) {
    if (this.activeViewport === viewport && this.resizeObserver) return;
    this.resizeObserver?.disconnect();
    this.resizeObserver = void 0;
    this.activeViewport = viewport;
    if (typeof ResizeObserver === "undefined") return;
    this.resizeObserver = new ResizeObserver(() => {
      if (this.destroyed || typeof this.zoomLevel === "number") return;
      void this.updateRenderedScale();
    });
    this.resizeObserver.observe(viewport);
    if (viewport !== this.container) this.resizeObserver.observe(this.container);
  }
  isRenderActive(generation) {
    return !this.destroyed && generation === this.renderGeneration;
  }
  beginRender() {
    if (this.destroyed) return void 0;
    const generation = ++this.renderGeneration;
    this.navigationGeneration += 1;
    this.listCleanup?.();
    this.listCleanup = void 0;
    this.resizeObserver?.disconnect();
    this.resizeObserver = void 0;
    this.activeViewport = void 0;
    this.listState = void 0;
    this.clearSearchHighlights();
    return generation;
  }
  notifySlideChange(index) {
    if (this.destroyed || this.lastNotifiedSlide === index) return;
    this.lastNotifiedSlide = index;
    this.callbacks.onSlideChange?.(index);
  }
  assetUrl(asset) {
    return this.assetCache.assetUrl(asset);
  }
  applyAsset(assetId, apply, nodeId) {
    const asset = this.presentation.assets[assetId];
    if (!asset) return;
    const resources = this.activeMountResources;
    const pending = this.assetUrl(asset).then((url) => {
      if (url && !this.destroyed) apply(url);
    }).catch((error) => {
      if (!this.destroyed) this.callbacks.onNodeError?.(nodeId, error);
    });
    resources?.add(pending);
  }
  applyImageAsset(image, assetId, fallbackAssetId, nodeId) {
    if (!fallbackAssetId || fallbackAssetId === assetId) {
      this.applyAsset(assetId, (url) => image.src = url, nodeId);
      return;
    }
    const resources = this.activeMountResources;
    const generation = this.renderGeneration;
    const candidates = [assetId, fallbackAssetId];
    let index = 0;
    let lastError;
    const lifetime = this.activeMountLifetime;
    const active = () => this.isRenderActive(generation) && !lifetime?.disposed;
    const next = async () => {
      while (active() && index < candidates.length) {
        const candidate = candidates[index++];
        if (!candidate) continue;
        const asset = this.presentation.assets[candidate];
        try {
          const url = asset ? await this.assetUrl(asset) : void 0;
          if (!active()) return;
          if (url) {
            image.src = url;
            return;
          }
          lastError = new Error("Image asset is unavailable.");
        } catch (error) {
          lastError = error;
        }
      }
      image.onerror = null;
      if (active()) this.callbacks.onNodeError?.(nodeId, lastError);
    };
    image.onerror = () => {
      lastError = new Error("Image asset could not be decoded.");
      const pending2 = next();
      resources?.add(pending2);
    };
    image.onload = () => {
      image.onerror = null;
      image.onload = null;
    };
    const pending = next();
    resources?.add(pending);
  }
  applyPictureArtwork(image, node) {
    const generation = this.renderGeneration;
    const resources = this.activeMountResources;
    const lifetime = this.activeMountLifetime;
    const active = () => this.isRenderActive(generation) && !lifetime?.disposed;
    const candidates = [
      node.pictureSvg ? { svg: node.pictureSvg, paintBounds: node.paintBounds } : void 0,
      node.fallbackPicture
    ];
    const pending = (async () => {
      let lastError;
      for (const candidate of candidates) {
        if (!candidate || !active()) continue;
        try {
          const url = await this.assetCache.pictureUrl(candidate.svg);
          if (!active()) return;
          applyPicturePaintBounds(image, candidate.paintBounds ?? void 0, !!node.ink);
          image.src = url;
          return;
        } catch (error) {
          lastError = error;
        }
      }
      if (active()) this.callbacks.onNodeError?.(node.id, lastError);
    })();
    resources?.add(pending);
  }
  /**
   * Applies DrawingML picture recolor effects (`a:biLevel`, `a:grayscl`,
   * `a:duotone`, `a:lum`) to the element that paints the picture, matching
   * PowerPoint's rendering as closely as CSS/SVG filters allow.
   */
  applyImageEffects(target, effects, filterHost) {
    if (!effects) return;
    const filters = [];
    if (effects.duotone && effects.duotone.length >= 2) {
      const dark = rgbChannels(effects.duotone[0]?.value);
      const light = rgbChannels(effects.duotone[1]?.value);
      if (dark && light) {
        const id = `rpv-duotone-${++this.customGeometrySequence}`;
        filterHost.append(createDuotoneFilter(id, dark, light));
        filters.push(`url(#${id})`);
      }
    }
    if (effects.biLevelThreshold !== void 0) {
      const threshold = Math.min(0.98, Math.max(0.02, effects.biLevelThreshold));
      const id = `rpv-bilevel-${++this.customGeometrySequence}`;
      filterHost.append(createBiLevelFilter(id, threshold));
      filters.push(`url(#${id})`);
    } else if (effects.grayscale) {
      filters.push("grayscale(1)");
    }
    if (effects.brightness) {
      filters.push(`brightness(${1 + Math.max(-1, Math.min(1, effects.brightness))})`);
    }
    if (effects.contrast) {
      filters.push(`contrast(${1 + Math.max(-1, Math.min(1, effects.contrast))})`);
    }
    if (filters.length > 0) target.style.filter = filters.join(" ");
  }
  applyFill(element, fillStyle, nodeId) {
    if (fillStyle?.type === "image") {
      const opacity = Math.max(0, Math.min(1, fillStyle.opacity ?? 1));
      const target = opacity < 1 || fillStyle.effects ? (() => {
        const layer = document.createElement("div");
        layer.dataset.rpvImageFill = "";
        layer.style.position = "absolute";
        layer.style.inset = "0";
        layer.style.pointerEvents = "none";
        layer.style.opacity = String(opacity);
        layer.style.zIndex = "0";
        if (!element.style.position) element.style.position = "relative";
        element.prepend(layer);
        return layer;
      })() : element;
      target.style.backgroundRepeat = fillStyle.mode === "tile" ? "repeat" : "no-repeat";
      if (fillStyle.mode === "tile") target.style.backgroundSize = "auto";
      else if (fillStyle.crop) {
        const horizontal = Math.max(1e-6, 1 - fillStyle.crop.left - fillStyle.crop.right);
        const vertical = Math.max(1e-6, 1 - fillStyle.crop.top - fillStyle.crop.bottom);
        target.style.backgroundSize = `${100 / horizontal}% ${100 / vertical}%`;
        const horizontalCrop = fillStyle.crop.left + fillStyle.crop.right;
        const verticalCrop = fillStyle.crop.top + fillStyle.crop.bottom;
        target.style.backgroundPosition = `${Math.abs(horizontalCrop) > 1e-6 ? fillStyle.crop.left / horizontalCrop * 100 : 50}% ${Math.abs(verticalCrop) > 1e-6 ? fillStyle.crop.top / verticalCrop * 100 : 50}%`;
      } else {
        target.style.backgroundSize = "100% 100%";
      }
      this.applyImageEffects(target, fillStyle.effects, element);
      this.applyAsset(
        fillStyle.assetId,
        (url) => {
          target.style.backgroundImage = `url(${JSON.stringify(url)})`;
        },
        nodeId
      );
      return;
    }
    element.style.background = fill(fillStyle) ?? "transparent";
  }
  createCustomGeometry(node, pathData = node.geometry.path ?? "") {
    const namespace = "http://www.w3.org/2000/svg";
    const svg = document.createElementNS(namespace, "svg");
    svg.dataset.rpvCustomGeometry = "";
    svg.setAttribute("viewBox", "0 0 1 1");
    svg.setAttribute("preserveAspectRatio", "none");
    svg.style.position = "absolute";
    svg.style.inset = "0";
    svg.style.width = "100%";
    svg.style.height = "100%";
    svg.style.overflow = "visible";
    svg.style.pointerEvents = "none";
    let renderedPathData = pathData;
    if (node.geometry.preset === "straightConnector1") {
      if (node.transform.width === 0 && node.transform.height !== 0) {
        svg.style.left = "-0.5px";
        svg.style.width = "1px";
        renderedPathData = "M 0.5 0 L 0.5 1";
      } else if (node.transform.height === 0 && node.transform.width !== 0) {
        svg.style.top = "-0.5px";
        svg.style.height = "1px";
        renderedPathData = "M 0 0.5 L 1 0.5";
      }
    }
    const path = document.createElementNS(namespace, "path");
    path.setAttribute("d", renderedPathData);
    path.setAttribute("vector-effect", "non-scaling-stroke");
    path.style.fill = "none";
    const fillStyle = node.fill;
    if (fillStyle?.type === "solid") {
      path.style.fill = color(fillStyle.color) ?? "none";
    } else if (fillStyle?.type === "gradient" && fillStyle.stops.length) {
      const definitions = document.createElementNS(namespace, "defs");
      const gradient = document.createElementNS(namespace, "linearGradient");
      const gradientId = `rpv-gradient-${++this.customGeometrySequence}`;
      gradient.id = gradientId;
      const radians = (fillStyle.angle ?? 0) * Math.PI / 180;
      const horizontal = Math.cos(radians) / 2;
      const vertical = Math.sin(radians) / 2;
      gradient.setAttribute("x1", String(0.5 - horizontal));
      gradient.setAttribute("y1", String(0.5 - vertical));
      gradient.setAttribute("x2", String(0.5 + horizontal));
      gradient.setAttribute("y2", String(0.5 + vertical));
      for (const stopStyle of [...fillStyle.stops].sort(
        (first, second) => first.position - second.position
      )) {
        const stop = document.createElementNS(namespace, "stop");
        stop.setAttribute("offset", String(Math.max(0, Math.min(1, stopStyle.position))));
        stop.style.stopColor = color(stopStyle.color) ?? "transparent";
        gradient.append(stop);
      }
      definitions.append(gradient);
      svg.append(definitions);
      path.style.fill = `url(#${gradientId})`;
    } else if (fillStyle?.type === "pattern") {
      path.style.fill = color(fillStyle.foreground) ?? "none";
    } else if (fillStyle?.type === "image") {
      const definitions = document.createElementNS(namespace, "defs");
      const clipPath = document.createElementNS(namespace, "clipPath");
      const clipId = `rpv-clip-${++this.customGeometrySequence}`;
      clipPath.id = clipId;
      const clipShape = path.cloneNode();
      clipShape.removeAttribute("style");
      clipPath.append(clipShape);
      definitions.append(clipPath);
      svg.append(definitions);
      const image = document.createElementNS(namespace, "image");
      const horizontal = Math.max(
        1e-6,
        1 - (fillStyle.crop?.left ?? 0) - (fillStyle.crop?.right ?? 0)
      );
      const vertical = Math.max(
        1e-6,
        1 - (fillStyle.crop?.top ?? 0) - (fillStyle.crop?.bottom ?? 0)
      );
      image.setAttribute("x", String(-(fillStyle.crop?.left ?? 0) / horizontal));
      image.setAttribute("y", String(-(fillStyle.crop?.top ?? 0) / vertical));
      image.setAttribute("width", String(1 / horizontal));
      image.setAttribute("height", String(1 / vertical));
      image.setAttribute("preserveAspectRatio", "none");
      image.setAttribute("clip-path", `url(#${clipId})`);
      image.style.opacity = String(Math.max(0, Math.min(1, fillStyle.opacity ?? 1)));
      this.applyAsset(fillStyle.assetId, (url) => image.setAttribute("href", url), node.id);
      svg.append(image);
    }
    if (node.line) {
      path.style.stroke = color(node.line.color) ?? "currentColor";
      path.style.strokeWidth = `${Math.max(0, node.line.width ?? 1)}px`;
      if (/dash/i.test(node.line.dash ?? "")) path.style.strokeDasharray = "6 4";
      else if (/dot/i.test(node.line.dash ?? "")) path.style.strokeDasharray = "1 3";
    }
    svg.append(path);
    return svg;
  }
  createChart(node) {
    const container = document.createElement("div");
    container.style.width = "100%";
    container.style.height = "100%";
    container.setAttribute("role", "img");
    container.setAttribute("aria-label", node.title ?? `${node.chartType} chart`);
    if (renderChartInto(container, node)) {
      return container;
    }
    return this.createChartFallback(node);
  }
  createChartFallback(node) {
    const chart = document.createElement("div");
    chart.style.width = "100%";
    chart.style.height = "100%";
    chart.style.display = "flex";
    chart.style.flexDirection = "column";
    chart.style.boxSizing = "border-box";
    chart.style.padding = "4%";
    chart.setAttribute("role", "img");
    chart.setAttribute("aria-label", node.title ?? `${node.chartType} chart`);
    if (node.title) {
      const title = document.createElement("div");
      title.textContent = node.title;
      title.style.textAlign = "center";
      title.style.fontWeight = "600";
      title.style.flex = "0 0 auto";
      chart.append(title);
    }
    const values = node.series.flatMap((series) => series.values).filter((value) => typeof value === "number" && Number.isFinite(value));
    if (!values.length) {
      const empty = document.createElement("div");
      empty.textContent = node.title ?? "Chart";
      empty.style.margin = "auto";
      chart.append(empty);
      return chart;
    }
    const palette = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
    if (/pie|doughnut/i.test(node.chartType)) {
      const total = values.reduce((sum, value) => sum + Math.max(0, value), 0) || 1;
      let cursor = 0;
      const stops = values.map((value, index) => {
        const start = cursor / total * 360;
        cursor += Math.max(0, value);
        const end = cursor / total * 360;
        return `${palette[index % palette.length]} ${start}deg ${end}deg`;
      });
      const pie = document.createElement("div");
      pie.style.margin = "auto";
      pie.style.width = "min(78%, 220px)";
      pie.style.aspectRatio = "1";
      pie.style.borderRadius = "50%";
      pie.style.background = `conic-gradient(${stops.join(", ")})`;
      if (/doughnut/i.test(node.chartType)) {
        pie.style.mask = "radial-gradient(circle, transparent 0 42%, #000 43%)";
      }
      chart.append(pie);
      return chart;
    }
    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("viewBox", "0 0 1000 600");
    svg.setAttribute("preserveAspectRatio", "none");
    svg.style.width = "100%";
    svg.style.flex = "1 1 auto";
    const hasNegativeValues = values.some((value) => value < 0);
    const minimum = hasNegativeValues ? Math.min(0, ...values) : 0;
    const maximum = hasNegativeValues ? Math.max(0, ...values) : Math.max(1, ...values);
    const range = maximum - minimum || 1;
    const plotTop = hasNegativeValues ? 60 : 80;
    const plotHeight = hasNegativeValues ? 480 : 460;
    const yPosition = (value) => plotTop + (maximum - value) / range * plotHeight;
    const zeroY = yPosition(0);
    const pointCount = Math.max(1, ...node.series.map((series) => series.values.length));
    if (/line|scatter|area/i.test(node.chartType)) {
      node.series.forEach((series, seriesIndex) => {
        const points = series.values.map(
          (value, index) => typeof value !== "number" || !Number.isFinite(value) ? null : `${80 + index / Math.max(1, pointCount - 1) * 840},${yPosition(value)}`
        ).filter((point) => point !== null).join(" ");
        const line = document.createElementNS("http://www.w3.org/2000/svg", "polyline");
        line.setAttribute("points", points);
        line.setAttribute("fill", "none");
        line.setAttribute("stroke", color(series.color) ?? palette[seriesIndex % palette.length]);
        line.setAttribute("stroke-width", "8");
        line.setAttribute("data-rpv-chart-series", String(seriesIndex));
        svg.append(line);
      });
    } else {
      const seriesCount = Math.max(1, node.series.length);
      const slot = 840 / pointCount;
      const barWidth = Math.max(4, slot * 0.72 / seriesCount);
      node.series.forEach((series, seriesIndex) => {
        series.values.forEach((value, index) => {
          if (typeof value !== "number" || !Number.isFinite(value)) return;
          const valueY = yPosition(value);
          const height = Math.abs(zeroY - valueY);
          const rect = document.createElementNS("http://www.w3.org/2000/svg", "rect");
          rect.setAttribute("x", String(80 + index * slot + seriesIndex * barWidth));
          rect.setAttribute("y", String(Math.min(zeroY, valueY)));
          rect.setAttribute("width", String(barWidth * 0.9));
          rect.setAttribute("height", String(height));
          rect.setAttribute("fill", color(series.color) ?? palette[seriesIndex % palette.length]);
          rect.setAttribute("data-rpv-chart-series", String(seriesIndex));
          rect.setAttribute("data-rpv-chart-point", String(index));
          svg.append(rect);
        });
      });
    }
    chart.append(svg);
    return chart;
  }
  createNode(node, coordinate, sourcePath) {
    const paintedPicture = node.type === "image" && !!(node.pictureSvg || node.fallbackPicture);
    const paintedShape = node.type === "shape" && !!node.shapeSvg;
    const paintedInk = node.type === "image" && !!node.ink && !!node.pictureSvg;
    const sourceSlide = this.renderingSlideIndex ?? this.currentSlideIndex;
    const action = node.clickAction;
    const internalSlide = action?.external === false && action.target ? this.presentation.slides.findIndex((slide) => slide.sourcePart === action.target) : -1;
    const jump = action?.action?.match(/^ppaction:\/\/hlinkshowjump\?jump=(firstslide|lastslide|nextslide|previousslide)$/)?.[1];
    const jumpSlide = jump === "firstslide" ? 0 : jump === "lastslide" ? this.slideCount - 1 : jump === "nextslide" ? Math.min(this.slideCount - 1, sourceSlide + 1) : jump === "previousslide" ? Math.max(0, sourceSlide - 1) : void 0;
    const slideTarget = internalSlide >= 0 ? internalSlide : jumpSlide;
    const href = action?.external === false || node.type === "media" ? void 0 : safeHyperlink(node.hyperlink);
    const element = document.createElement(href ? "a" : "div");
    element.dataset.rpvNodeId = node.id;
    if (sourcePath !== void 0) element.dataset.rpvNodePath = sourcePath;
    if (node.sourcePart) element.dataset.rpvSourcePart = node.sourcePart;
    if (node.sourceId) element.dataset.rpvSourceId = node.sourceId;
    element.style.position = "absolute";
    element.style.left = `${(node.transform.x - coordinate.x) / coordinate.width * 100}%`;
    element.style.top = `${(node.transform.y - coordinate.y) / coordinate.height * 100}%`;
    element.style.width = `${((paintedShape || paintedInk) && node.transform.width === 0 ? EMU_PER_CSS_PIXEL / (coordinate.scaleX || 1) : node.transform.width) / coordinate.width * 100}%`;
    element.style.height = `${((paintedShape || paintedInk) && node.transform.height === 0 ? EMU_PER_CSS_PIXEL / (coordinate.scaleY || 1) : node.transform.height) / coordinate.height * 100}%`;
    element.style.boxSizing = "border-box";
    const transforms = [`rotate(${node.transform.rotation ?? 0}deg)`];
    if (node.transform.flipHorizontal) transforms.push("scaleX(-1)");
    if (node.transform.flipVertical) transforms.push("scaleY(-1)");
    element.style.transform = paintedPicture && !paintedInk || paintedShape ? "" : transforms.join(" ");
    element.style.transformOrigin = "center";
    const mirrored = Boolean(coordinate.mirrored) !== (Boolean(node.transform.flipHorizontal) !== Boolean(node.transform.flipVertical));
    if (node.hidden) element.hidden = true;
    if (!paintedPicture && node.opacity !== void 0) element.style.opacity = String(node.opacity);
    if (node.altText) element.setAttribute("aria-label", node.altText);
    if (node.accessibilityTitle) element.title = node.accessibilityTitle;
    if (node.decorative && !href && slideTarget === void 0) element.setAttribute("aria-hidden", "true");
    if (slideTarget !== void 0) {
      element.tabIndex = 0;
      element.setAttribute("role", "link");
      element.style.cursor = "pointer";
      const navigate = () => {
        void this.goToSlide(slideTarget);
      };
      element.addEventListener("click", (event) => {
        event.preventDefault();
        navigate();
      });
      element.addEventListener("keydown", (event) => {
        if (event instanceof KeyboardEvent && event.key === "Enter") {
          event.preventDefault();
          navigate();
        }
      });
    }
    if (href && element instanceof HTMLAnchorElement) {
      element.href = href;
      element.target = "_blank";
      element.rel = "noreferrer noopener";
      element.style.color = "inherit";
      element.style.textDecoration = "none";
    }
    if (node.type === "shape") {
      const presetPath = normalizedPresetGeometryPath(node.geometry.preset);
      if (node.shapeSvg) {
        const paint = document.createElement("img");
        paint.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(node.shapeSvg)}`;
        paint.alt = "";
        paint.setAttribute("aria-hidden", "true");
        paint.style.position = "absolute";
        paint.style.left = "0";
        paint.style.top = "0";
        paint.style.width = "100%";
        paint.style.height = "100%";
        paint.style.objectFit = "fill";
        paint.style.pointerEvents = "none";
        applyPicturePaintBounds(paint, node.paintBounds, true);
        element.append(paint);
      } else if (node.geometry.path || presetPath) {
        element.append(this.createCustomGeometry(node, node.geometry.path ?? presetPath));
      } else {
        this.applyFill(element, node.fill, node.id);
        applyGeometry(element, node.geometry.preset);
        applyLine(element, node.line);
      }
      const shapeAutofit = node.autofit?.mode === "shape";
      const verticalText = Boolean(node.verticalText && node.verticalText.toLowerCase() !== "horz");
      const growsToFitText = shapeAutofit && !verticalText && !node.textTransform;
      if (growsToFitText) {
        const minimumHeight = element.style.height;
        element.style.height = "auto";
        element.style.minHeight = minimumHeight;
        element.style.display = "flex";
        element.style.flexDirection = "column";
      }
      const horizontalOverflow = shapeAutofit || allowsTextOverflow(node.horizontalOverflow) ? "visible" : "clip";
      const verticalOverflow = shapeAutofit || allowsTextOverflow(node.verticalOverflow) ? "visible" : "clip";
      element.style.overflowX = paintedShape ? "visible" : horizontalOverflow;
      element.style.overflowY = paintedShape ? "visible" : verticalOverflow;
      if (node.paragraphs) {
        const textBody = document.createElement("div");
        textBody.dataset.rpvTextBody = "";
        textBody.style.position = growsToFitText ? "relative" : "absolute";
        if (!growsToFitText) textBody.style.inset = "0";
        textBody.style.width = "100%";
        textBody.style.height = growsToFitText ? "auto" : "100%";
        if (growsToFitText) textBody.style.flex = "1 0 auto";
        textBody.style.boxSizing = "border-box";
        textBody.style.display = "flex";
        textBody.style.flexDirection = "column";
        textBody.style.justifyContent = node.verticalAlignment === "middle" ? "center" : node.verticalAlignment === "bottom" ? "flex-end" : "flex-start";
        applyTextInsets(textBody, node.textInsets, true);
        applyTextOrientation(textBody, node.textRotation, node.verticalText);
        const textContent = document.createElement("div");
        textContent.dataset.rpvTextContent = "";
        textContent.style.minWidth = "0";
        textContent.style.maxHeight = "100%";
        if (node.columnCount && node.columnCount > 1) {
          textContent.style.width = "100%";
          textContent.style.height = "100%";
          textContent.style.columnCount = String(Math.floor(node.columnCount));
          textContent.style.columnFill = "auto";
          if (node.columnSpacing !== void 0) {
            textContent.style.columnGap = `${node.columnSpacing / EMU_PER_CSS_PIXEL}px`;
          }
          if (node.rightToLeftColumns) textContent.style.direction = "rtl";
        }
        applyText(textContent, node.paragraphs, {
          ...node.autofit?.mode === "normal" ? {
            fontScale: node.autofit.fontScale,
            lineSpacingReduction: node.autofit.lineSpacingReduction
          } : {},
          ...node.textWrap !== void 0 ? { textWrap: node.textWrap } : {},
          ...node.spaceFirstLastParagraph !== void 0 ? { spaceFirstLastParagraph: node.spaceFirstLastParagraph } : {}
        });
        textBody.append(textContent);
        const unmirrorText = mirrored && !node.textTransform;
        if (paintedShape || node.textTransform || unmirrorText) {
          const textFrame = document.createElement("div");
          textFrame.style.position = growsToFitText ? "relative" : "absolute";
          if (!growsToFitText) textFrame.style.inset = "0";
          textFrame.style.width = "100%";
          textFrame.style.height = growsToFitText ? "auto" : "100%";
          if (growsToFitText) textFrame.style.flex = "1 0 auto";
          textFrame.style.transform = [
            ...paintedShape ? transforms : [],
            ...unmirrorText ? ["scaleX(-1)"] : []
          ].join(" ");
          textFrame.style.transformOrigin = "center";
          textFrame.style.overflowX = node.textTransform ? "visible" : horizontalOverflow;
          textFrame.style.overflowY = node.textTransform ? "visible" : verticalOverflow;
          if (node.textTransform && node.transform.width > 0 && node.transform.height > 0) {
            const saved = node.textTransform;
            const savedFrame = document.createElement("div");
            savedFrame.dataset.rpvIndependentTextFrame = "";
            savedFrame.style.position = "absolute";
            savedFrame.style.left = `${(saved.x - node.transform.x) / node.transform.width * 100}%`;
            savedFrame.style.top = `${(saved.y - node.transform.y) / node.transform.height * 100}%`;
            savedFrame.style.width = `${saved.width / node.transform.width * 100}%`;
            savedFrame.style.height = `${saved.height / node.transform.height * 100}%`;
            savedFrame.style.transformOrigin = "center";
            savedFrame.style.transform = `rotate(${saved.rotation ?? 0}deg) scale(${saved.flipHorizontal ? -1 : 1}, ${saved.flipVertical ? -1 : 1})`;
            savedFrame.style.overflowX = horizontalOverflow;
            savedFrame.style.overflowY = verticalOverflow;
            savedFrame.append(textBody);
            textFrame.append(savedFrame);
          } else {
            textFrame.append(textBody);
          }
          element.append(textFrame);
        } else {
          element.append(textBody);
        }
      }
    } else if (node.type === "image") {
      const image = document.createElement("img");
      image.alt = node.altText ?? node.name ?? "";
      image.style.display = "block";
      image.style.width = "100%";
      image.style.height = "100%";
      if (node.pictureSvg || node.fallbackPicture) {
        if (node.fallbackPicture) {
          this.applyPictureArtwork(image, node);
        } else {
          image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(node.pictureSvg)}`;
          applyPicturePaintBounds(image, node.paintBounds, !!node.ink);
        }
        image.style.objectFit = "fill";
        element.style.overflow = "visible";
      } else {
        this.applyImageAsset(image, node.assetId, node.fallbackAssetId, node.id);
        image.style.objectFit = node.preserveAspectRatio === false ? "fill" : "contain";
        element.style.overflow = "hidden";
        if (node.crop) applyCroppedImage(image, node.crop);
        this.applyImageEffects(image, node.effects, element);
      }
      element.append(image);
    } else if (node.type === "group") {
      const childCoordinate = node.childTransform ?? {
        x: 0,
        y: 0,
        width: node.transform.width,
        height: node.transform.height
      };
      const scaleX = (coordinate.scaleX ?? 1) * node.transform.width / childCoordinate.width;
      const scaleY = (coordinate.scaleY ?? 1) * node.transform.height / childCoordinate.height;
      for (const [childIndex, child] of node.children.entries())
        element.append(
          this.createNode(child, {
            ...childCoordinate,
            scaleX: Number.isFinite(scaleX) && scaleX > 0 ? scaleX : coordinate.scaleX ?? 1,
            scaleY: Number.isFinite(scaleY) && scaleY > 0 ? scaleY : coordinate.scaleY ?? 1,
            mirrored
          }, sourcePath === void 0 ? void 0 : `${sourcePath}.${childIndex}`)
        );
    } else if (node.type === "table") {
      const table = document.createElement("table");
      table.style.width = "100%";
      table.style.height = "100%";
      table.style.borderCollapse = "collapse";
      table.style.tableLayout = "fixed";
      if (node.columnWidths?.length) {
        const total = node.columnWidths.reduce((sum, width) => sum + width, 0) || 1;
        const columns = document.createElement("colgroup");
        for (const width of node.columnWidths) {
          const column = document.createElement("col");
          column.style.width = `${width / total * 100}%`;
          columns.append(column);
        }
        table.append(columns);
      }
      const totalRowHeight = node.rowHeights?.reduce((sum, height) => sum + height, 0) || 0;
      const hasFixedRowHeights = totalRowHeight > 0;
      node.rows.forEach((row, rowIndex) => {
        const tr = table.insertRow();
        if (totalRowHeight && node.rowHeights?.[rowIndex] !== void 0) {
          tr.style.height = `${node.rowHeights[rowIndex] / totalRowHeight * 100}%`;
        }
        for (const [columnIndex, cell] of row.entries()) {
          if (cell.merge?.horizontal || cell.merge?.vertical) continue;
          const td = tr.insertCell();
          td.dataset.rpvCellRow = String(rowIndex);
          td.dataset.rpvCellColumn = String(columnIndex);
          td.colSpan = cell.colSpan ?? 1;
          td.rowSpan = cell.rowSpan ?? 1;
          if (hasFixedRowHeights) {
            td.style.position = "relative";
            td.style.padding = "0";
          } else if (cell.textInsets) applyTextInsets(td, cell.textInsets, false);
          else td.style.padding = "0.25em";
          td.style.overflow = "hidden";
          td.style.verticalAlign = cell.verticalAlignment ?? "middle";
          this.applyFill(td, cell.fill, node.id);
          for (const [side, border] of Object.entries(cell.borders ?? {})) {
            if (!border) continue;
            const width = Math.max(0, border.width ?? 1);
            const style = /dash|dot/i.test(border.dash ?? "") ? "dashed" : "solid";
            td.style.setProperty(
              `border-${side}`,
              `${width}px ${style} ${color(border.color) ?? "currentColor"}`
            );
          }
          const textBody = document.createElement("div");
          textBody.dataset.rpvTableTextBody = "";
          textBody.style.width = "100%";
          textBody.style.boxSizing = "border-box";
          if (hasFixedRowHeights) {
            textBody.style.position = "absolute";
            textBody.style.inset = "0";
            textBody.style.height = "100%";
            textBody.style.display = "flex";
            textBody.style.flexDirection = "column";
            textBody.style.justifyContent = cell.verticalAlignment === "top" ? "flex-start" : cell.verticalAlignment === "bottom" ? "flex-end" : "center";
            if (cell.textInsets) applyTextInsets(textBody, cell.textInsets, false);
            else textBody.style.padding = "0.25em";
          }
          applyTextOrientation(textBody, cell.textRotation, void 0, true);
          applyText(textBody, cell.paragraphs);
          td.append(textBody);
        }
      });
      element.append(table);
    } else if (node.type === "chart") {
      element.append(this.createChart(node));
    } else if (node.type === "media") {
      const poster = node.poster ? this.createNode(node.poster, {
        ...node.transform,
        scaleX: coordinate.scaleX ?? 1,
        scaleY: coordinate.scaleY ?? 1
      }) : void 0;
      if (poster) {
        element.style.transform = "";
        element.append(poster);
      }
      const externalSource = node.sourceUrl && /^https?:\/\//i.test(node.sourceUrl) ? safeHyperlink(node.sourceUrl) : void 0;
      if (node.mediaType === "audio" || node.mediaType === "video") {
        const media = document.createElement(node.mediaType);
        media.controls = true;
        media.preload = "none";
        media.style.width = "100%";
        media.style.height = "100%";
        if (poster) media.style.transform = transforms.join(" ");
        if (node.assetId) this.applyAsset(node.assetId, (url) => media.src = url, node.id);
        if (node.posterAssetId && media instanceof HTMLVideoElement) {
          this.applyAsset(node.posterAssetId, (url) => media.poster = url, node.id);
        }
        const start = Math.max(0, (node.playback?.trimStartMs ?? 0) / 1e3);
        const trimEnd = Math.max(0, (node.playback?.trimEndMs ?? 0) / 1e3);
        media.addEventListener("loadedmetadata", () => {
          if (Number.isFinite(media.duration) && start < media.duration) media.currentTime = start;
        });
        media.addEventListener("play", () => {
          if (!Number.isFinite(media.duration)) return;
          const end = Math.max(0, media.duration - trimEnd);
          if (end <= start) media.pause();
          else if (media.currentTime < start || media.currentTime >= end) media.currentTime = start;
        });
        media.addEventListener("seeking", () => {
          if (!Number.isFinite(media.duration)) return;
          const end = Math.max(0, media.duration - trimEnd);
          if (start < end && media.currentTime < start) media.currentTime = start;
          else if (media.currentTime > end) media.currentTime = end;
        });
        media.addEventListener("timeupdate", () => {
          if (Number.isFinite(media.duration) && trimEnd > 0 && media.currentTime >= media.duration - trimEnd) media.pause();
        });
        element.append(media);
        if (poster) {
          media.hidden = true;
          const play = document.createElement("button");
          play.type = "button";
          play.textContent = "Play";
          play.setAttribute("aria-label", `Play ${node.altText || node.name || node.mediaType}`);
          play.style.cssText = "position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);cursor:pointer";
          play.addEventListener("click", (event) => {
            event.stopPropagation();
            poster.hidden = true;
            play.remove();
            media.hidden = false;
            void Promise.resolve(media.play()).catch(() => {
              media.setAttribute("aria-label", "Media playback unavailable");
            });
          });
          element.append(play);
        }
      } else {
        element.dataset.rpvEmbeddedObject = node.embeddedObject?.programId ?? node.mediaType;
        const download = document.createElement("a");
        download.textContent = "Download embedded object";
        download.style.cssText = "position:absolute;left:0;bottom:0;background:white;color:#174ea6;padding:4px";
        download.addEventListener("click", (event) => event.stopPropagation());
        if (node.assetId) {
          download.download = this.presentation.assets[node.assetId]?.fileName ?? "embedded-object";
          this.applyAsset(node.assetId, (url) => download.href = url, node.id);
          element.append(download);
        } else if (externalSource) {
          download.textContent = "Open linked object";
          download.href = externalSource;
          download.target = "_blank";
          download.rel = "noreferrer noopener";
          element.append(download);
        } else if (!poster) {
          element.textContent = "Embedded object preview unavailable";
        }
      }
    } else if (node.type === "unknown") {
      element.dataset.rpvUnsupportedFeature = node.feature;
      if (node.fallbackAssetId) {
        const image = document.createElement("img");
        image.alt = node.altText ?? node.name ?? "";
        image.style.width = "100%";
        image.style.height = "100%";
        image.style.objectFit = "contain";
        this.applyAsset(node.fallbackAssetId, (url) => image.src = url, node.id);
        element.append(image);
      }
    }
    return element;
  }
  createSlide(index) {
    const slide = this.presentation.slides[index];
    if (!slide) throw new RangeError(`Slide ${index} does not exist.`);
    this.renderingSlideIndex = index;
    const element = document.createElement("section");
    element.className = "rpv-normalized-slide";
    element.dataset.rpvSlideIndex = String(index);
    element.dataset.rpvSlideId = slide.id;
    element.dataset.rpvDocumentId = this.presentation.documentId ?? "";
    if (slide.sourcePart) element.dataset.rpvSourcePart = slide.sourcePart;
    element.dataset.rpvSlideHidden = String(Boolean(slide.hidden));
    element.setAttribute("aria-label", `Slide ${index + 1} of ${this.slideCount}`);
    element.style.position = "relative";
    element.style.width = `${this.naturalSlideWidth}px`;
    element.style.height = `${this.naturalSlideHeight}px`;
    element.style.overflow = "hidden";
    element.style.background = "#fff";
    element.style.color = "#000";
    element.style.fontFamily = "Arial, sans-serif";
    element.style.fontWeight = "400";
    element.style.lineHeight = String(POWERPOINT_SINGLE_LINE_HEIGHT);
    if (slide.background && slide.background.type !== "none") {
      this.applyFill(element, slide.background, slide.id);
    }
    for (const [nodeIndex, node] of slide.nodes.entries()) {
      try {
        element.append(
          this.createNode(node, {
            x: 0,
            y: 0,
            width: this.presentation.size.widthEmu,
            height: this.presentation.size.heightEmu
          }, String(nodeIndex))
        );
      } catch (error) {
        this.callbacks.onNodeError?.(node.id, error);
      }
    }
    this.renderingSlideIndex = void 0;
    return element;
  }
  emptyHandle(target) {
    const element = document.createElement("section");
    return {
      element,
      target,
      ready: Promise.resolve(),
      setScale: () => {
      },
      dispose: () => element.remove()
    };
  }
  mount(index, target, scale, thumbnail = false) {
    if (this.destroyed) return this.emptyHandle(target);
    this.handlesByTarget.get(target)?.dispose();
    const resources = /* @__PURE__ */ new Set();
    const previousResources = this.activeMountResources;
    const lifetime = { disposed: false };
    const previousLifetime = this.activeMountLifetime;
    this.activeMountResources = resources;
    this.activeMountLifetime = lifetime;
    let slide;
    try {
      slide = this.createSlide(index);
      slide.dataset.rpvCitationSurface = thumbnail ? "thumbnail" : "main";
    } finally {
      this.activeMountResources = previousResources;
      this.activeMountLifetime = previousLifetime;
    }
    const effectiveScale = scale ?? this.scaleForViewport(target);
    const wrapper = document.createElement("div");
    wrapper.dataset.rpvSlideWrapper = String(index);
    wrapper.style.position = "relative";
    wrapper.style.margin = "0 auto";
    slide.style.transformOrigin = "top left";
    const setScale = (nextScale) => {
      wrapper.style.width = `${this.naturalSlideWidth * nextScale}px`;
      wrapper.style.height = `${this.naturalSlideHeight * nextScale}px`;
      slide.style.transform = `scale(${nextScale})`;
    };
    setScale(effectiveScale);
    wrapper.append(slide);
    target.replaceChildren(wrapper);
    this.callbacks.onSlideRendered?.(index, slide);
    const handle = {
      element: slide,
      target,
      ready: Promise.all([...resources]).then(() => void 0),
      setScale,
      dispose: () => {
        if (lifetime.disposed) return;
        lifetime.disposed = true;
        wrapper.remove();
        this.mountedHandles.delete(handle);
        if (this.handlesByTarget.get(target) === handle) this.handlesByTarget.delete(target);
        this.callbacks.onSlideUnmounted?.(index);
      }
    };
    this.mountedHandles.add(handle);
    this.handlesByTarget.set(target, handle);
    return handle;
  }
  disposeContainerSlides() {
    for (const handle of [...this.mountedHandles]) {
      if (handle.target === this.container || this.container.contains(handle.target)) {
        handle.dispose();
      }
    }
  }
  async yieldRenderBatch() {
    if (typeof requestAnimationFrame !== "undefined") {
      await new Promise((resolve) => requestAnimationFrame(() => resolve()));
    } else {
      await Promise.resolve();
    }
  }
  async yieldNavigationPaint() {
    if (typeof requestAnimationFrame !== "undefined") {
      await new Promise((resolve) => {
        let settled = false;
        let firstFrame;
        let secondFrame;
        const complete = () => {
          if (settled) return;
          settled = true;
          clearTimeout(timeout2);
          if (typeof cancelAnimationFrame !== "undefined") {
            if (firstFrame !== void 0) cancelAnimationFrame(firstFrame);
            if (secondFrame !== void 0) cancelAnimationFrame(secondFrame);
          }
          resolve();
        };
        const timeout2 = setTimeout(complete, 100);
        firstFrame = requestAnimationFrame(() => {
          if (settled) return;
          secondFrame = requestAnimationFrame(complete);
        });
      });
    } else {
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
  }
  async mountInBatches(placeholders, indices, batchSize, generation) {
    const uniqueIndices = [...new Set(indices)].filter(
      (index) => index >= 0 && index < placeholders.length
    );
    const size = Number.isFinite(batchSize) && batchSize > 0 ? Math.max(1, Math.floor(batchSize)) : 3;
    for (let offset = 0; offset < uniqueIndices.length; offset += size) {
      if (!this.isRenderActive(generation)) return;
      await Promise.all(
        uniqueIndices.slice(offset, offset + size).map((index) => placeholders[index].mount())
      );
      if (!this.isRenderActive(generation)) return;
      if (offset + size < uniqueIndices.length) await this.yieldRenderBatch();
    }
  }
  async renderSlide(index = this.current) {
    this.renderState = { mode: "single" };
    const generation = this.beginRender();
    if (generation === void 0) return;
    this.observeViewport(this.container);
    this.current = Math.max(0, Math.min(this.slideCount - 1, index));
    this.disposeContainerSlides();
    this.container.replaceChildren();
    if (this.slideCount === 0) return;
    const handle = this.mount(this.current, this.container);
    await handle.ready;
    if (!this.isRenderActive(generation) || this.handlesByTarget.get(this.container) !== handle) {
      return;
    }
    this.publishZoom(this.scaleForViewport(this.container) * 100);
    this.notifySlideChange(this.current);
  }
  createListPlaceholder(index, item, generation, scale) {
    let handle;
    let mountPromise;
    let effectiveScale = scale;
    const isActive = () => this.isRenderActive(generation) && this.listState?.generation === generation;
    const mount = () => {
      if (!isActive()) return Promise.resolve();
      if (handle) return handle.ready;
      if (mountPromise) return mountPromise;
      const nextHandle = this.mount(index, item, effectiveScale);
      handle = nextHandle;
      const pending = nextHandle.ready.then(() => {
        if (!isActive() || handle !== nextHandle) {
          if (handle === nextHandle) handle = void 0;
          nextHandle.dispose();
        }
      }).finally(() => {
        if (mountPromise === pending) mountPromise = void 0;
      });
      mountPromise = pending;
      return pending;
    };
    const unmount = () => {
      const mounted = handle;
      handle = void 0;
      mountPromise = void 0;
      if (mounted) {
        mounted.dispose();
      }
    };
    const setScale = (nextScale) => {
      effectiveScale = nextScale;
      handle?.setScale(nextScale);
    };
    return { item, mount, unmount, isMounted: () => Boolean(handle), setScale };
  }
  async renderList(options = {}) {
    const windowingEnabled = options.enabled !== false;
    const normalizedOptions = { ...options, enabled: windowingEnabled };
    this.renderState = { mode: "continuous", options: normalizedOptions };
    const generation = this.beginRender();
    if (generation === void 0) return;
    this.disposeContainerSlides();
    this.container.replaceChildren();
    if (!options.scrollElement) {
      this.container.scrollTop = 0;
      this.container.scrollLeft = 0;
    }
    if (this.slideCount === 0) {
      this.current = 0;
      this.listState = { generation, options: normalizedOptions, placeholders: [] };
      return;
    }
    const initialIndex = Math.max(
      0,
      Math.min(this.slideCount - 1, options.initialSlideIndex ?? this.current)
    );
    const scroller = options.scrollElement ?? this.container;
    this.observeViewport(scroller);
    let effectiveScale = this.scaleForViewport(scroller);
    let slideHeight = this.naturalSlideHeight * effectiveScale;
    let itemStride = slideHeight + LIST_ITEM_GAP;
    if (!windowingEnabled) {
      const placeholders2 = this.presentation.slides.map((_, index) => {
        const item = document.createElement("div");
        item.dataset.rpvListItem = String(index);
        item.style.minHeight = `${slideHeight}px`;
        item.style.margin = `0 auto ${LIST_ITEM_GAP}px`;
        this.container.append(item);
        return this.createListPlaceholder(index, item, generation, effectiveScale);
      });
      const state2 = { generation, options: normalizedOptions, placeholders: placeholders2 };
      state2.updateScale = () => {
        if (!this.isRenderActive(generation) || this.listState !== state2) return;
        const previousScale = effectiveScale;
        const previousScrollLeft = scroller.scrollLeft;
        const previousStride = itemStride;
        const previousSlideHeight = slideHeight;
        const listStart = scroller === this.container ? 0 : this.container.getBoundingClientRect().top - scroller.getBoundingClientRect().top + scroller.scrollTop;
        const listOffset = scroller.scrollTop - listStart;
        const anchorIndex = Math.max(
          0,
          Math.min(this.slideCount - 1, Math.floor(listOffset / previousStride))
        );
        const anchorOffset = listOffset - anchorIndex * previousStride;
        effectiveScale = this.scaleForViewport(scroller);
        slideHeight = this.naturalSlideHeight * effectiveScale;
        itemStride = slideHeight + LIST_ITEM_GAP;
        placeholders2.forEach((placeholder) => {
          placeholder.item.style.minHeight = `${slideHeight}px`;
          placeholder.setScale(effectiveScale);
        });
        if (previousScale > 0 && previousScrollLeft > 0) {
          scroller.scrollLeft = previousScrollLeft * (effectiveScale / previousScale);
        }
        this.publishZoom(effectiveScale * 100);
        if (listOffset < 0) return;
        const nextAnchorOffset = scaleListAnchorOffset(
          anchorOffset,
          previousSlideHeight,
          slideHeight
        );
        scroller.scrollTop = Math.max(0, listStart + anchorIndex * itemStride + nextAnchorOffset);
      };
      this.listState = state2;
      await this.mountInBatches(
        placeholders2,
        this.presentation.slides.map((_, index) => index),
        options.batchSize ?? 3,
        generation
      );
      if (!this.isRenderActive(generation) || this.listState !== state2) return;
      if (!options.scrollElement) {
        this.container.scrollTop = 0;
        this.container.scrollLeft = 0;
      }
      const initialItem = placeholders2[initialIndex]?.item;
      if (initialItem && initialIndex !== 0) {
        initialItem.scrollIntoView?.({ behavior: "instant", block: "start" });
      }
      this.current = initialIndex;
      this.publishZoom(effectiveScale * 100);
      this.notifySlideChange(initialIndex);
      return;
    }
    const sizer = document.createElement("div");
    sizer.dataset.rpvVirtualSizer = "";
    sizer.style.position = "relative";
    sizer.style.width = "100%";
    sizer.style.height = `${this.slideCount * itemStride - LIST_ITEM_GAP}px`;
    this.container.append(sizer);
    const placeholders = this.presentation.slides.map((_, index) => {
      const item = document.createElement("div");
      item.dataset.rpvListItem = String(index);
      item.style.position = "absolute";
      item.style.top = "0";
      item.style.left = "0";
      item.style.width = "100%";
      item.style.height = `${slideHeight}px`;
      item.style.transform = `translateY(${index * itemStride}px)`;
      sizer.append(item);
      return this.createListPlaceholder(index, item, generation, effectiveScale);
    });
    const state = { generation, options: normalizedOptions, placeholders };
    this.listState = state;
    const isActive = () => this.isRenderActive(generation) && this.listState === state;
    const deferredMounts = /* @__PURE__ */ new Map();
    let virtualWindow = /* @__PURE__ */ new Set();
    state.deferMount = (index) => {
      deferredMounts.set(index, (deferredMounts.get(index) ?? 0) + 1);
    };
    state.resumeMount = (index) => {
      const remaining = (deferredMounts.get(index) ?? 0) - 1;
      if (remaining > 0) {
        deferredMounts.set(index, remaining);
        return;
      }
      deferredMounts.delete(index);
      if (virtualWindow.has(index)) void placeholders[index]?.mount();
    };
    const measureViewportRect = () => {
      const rect = scroller.getBoundingClientRect();
      if (rect.width > 0 && rect.height > 0) return { width: rect.width, height: rect.height };
      if (scroller.clientHeight > 0) {
        return { width: scroller.clientWidth, height: scroller.clientHeight };
      }
      return { ...FALLBACK_VIEWPORT_RECT };
    };
    const initialRect = measureViewportRect();
    const requestedOverscan = options.overscanViewport ?? 1.5;
    const overscanViewports = Number.isFinite(requestedOverscan) && requestedOverscan >= 0 ? requestedOverscan : 1.5;
    let overscan = Math.max(1, Math.ceil(overscanViewports * initialRect.height / itemStride));
    const measureScrollMargin = () => sizer.getBoundingClientRect().top - scroller.getBoundingClientRect().top + scroller.scrollTop;
    let scrollMargin = measureScrollMargin();
    let needsSettleAlignment = initialIndex > 0;
    let lastProgrammaticTop;
    const writeScrollTop = (top, behavior) => {
      lastProgrammaticTop = top;
      if (typeof scroller.scrollTo === "function") {
        scroller.scrollTo(behavior ? { top, behavior } : { top });
      } else {
        scroller.scrollTop = top;
      }
    };
    const reconcile = (instance) => {
      if (!isActive()) return;
      const windowed = new Set(instance.getVirtualItems().map((item) => item.index));
      virtualWindow = windowed;
      placeholders.forEach((placeholder, index) => {
        if (windowed.has(index) && !deferredMounts.has(index)) void placeholder.mount();
        else placeholder.unmount();
      });
      const offset = (instance.scrollOffset ?? 0) - scrollMargin;
      const viewportHeight = instance.scrollRect?.height ?? initialRect.height;
      const firstCandidate = Math.max(0, Math.floor(offset / itemStride));
      const lastCandidate = Math.min(
        this.slideCount - 1,
        Math.max(firstCandidate, Math.floor((offset + viewportHeight) / itemStride))
      );
      let best = firstCandidate;
      let bestOverlap = Number.NEGATIVE_INFINITY;
      for (let index = firstCandidate; index <= lastCandidate; index += 1) {
        const start = index * itemStride;
        const overlap = Math.min(offset + viewportHeight, start + slideHeight) - Math.max(offset, start);
        if (overlap > bestOverlap + 0.5) {
          bestOverlap = overlap;
          best = index;
        }
      }
      if (best !== this.current) {
        this.current = best;
        this.notifySlideChange(best);
      }
    };
    const virtualizer = new Virtualizer({
      count: this.slideCount,
      getScrollElement: () => scroller,
      estimateSize: () => slideHeight,
      gap: LIST_ITEM_GAP,
      overscan,
      scrollMargin,
      initialRect,
      initialOffset: initialIndex > 0 ? scrollMargin + initialIndex * itemStride : 0,
      observeElementRect: (instance, callback) => {
        const publish = () => {
          callback(measureViewportRect());
          const nextMargin = measureScrollMargin();
          if (Math.abs(nextMargin - scrollMargin) > 1) {
            scrollMargin = nextMargin;
            instance.setOptions({ ...instance.options, scrollMargin: nextMargin });
            instance.measure();
          }
          if (needsSettleAlignment && scroller.clientHeight > 0) {
            needsSettleAlignment = false;
            const undisturbed = scroller.scrollTop === 0 || lastProgrammaticTop !== void 0 && Math.abs(scroller.scrollTop - lastProgrammaticTop) <= 2;
            if (undisturbed) state.scrollToIndex?.(initialIndex);
          }
        };
        publish();
        if (typeof ResizeObserver === "undefined") return;
        const observer = new ResizeObserver(publish);
        observer.observe(scroller);
        return () => observer.disconnect();
      },
      observeElementOffset: (_instance, callback) => {
        const onScroll = () => callback(scroller.scrollTop, true);
        callback(scroller.scrollTop, false);
        scroller.addEventListener("scroll", onScroll, { passive: true });
        return () => scroller.removeEventListener("scroll", onScroll);
      },
      scrollToFn: (offset, { adjustments, behavior }) => {
        const top = offset + (adjustments ?? 0);
        writeScrollTop(top, behavior);
      },
      onChange: (instance) => reconcile(instance)
    });
    state.scrollToIndex = (index, scrollOptions) => {
      if (!isActive()) return;
      virtualizer.scrollToIndex(index, {
        align: scrollOptions?.block === "center" ? "center" : scrollOptions?.block === "end" ? "end" : scrollOptions?.block === "nearest" ? "auto" : "start",
        behavior: scrollOptions?.behavior === "smooth" ? "smooth" : "auto"
      });
    };
    state.updateScale = () => {
      if (!isActive()) return;
      const previousScale = effectiveScale;
      const previousScrollLeft = scroller.scrollLeft;
      const previousStride = itemStride;
      const previousSlideHeight = slideHeight;
      const anchorIndex = this.current;
      const observedScrollTop = virtualizer.scrollOffset ?? scroller.scrollTop;
      const observedIndex = Math.floor((observedScrollTop - scrollMargin) / previousStride);
      const intendedIndex = lastProgrammaticTop === void 0 ? void 0 : Math.floor((lastProgrammaticTop - scrollMargin) / previousStride);
      const previousScrollTop = Math.abs(observedIndex - anchorIndex) > 1 && intendedIndex !== void 0 && Math.abs(intendedIndex - anchorIndex) <= 1 ? lastProgrammaticTop : observedScrollTop;
      const previousOffset = previousScrollTop - scrollMargin;
      const anchorOffset = previousOffset - anchorIndex * previousStride;
      effectiveScale = this.scaleForViewport(scroller);
      slideHeight = this.naturalSlideHeight * effectiveScale;
      itemStride = slideHeight + LIST_ITEM_GAP;
      sizer.style.height = `${this.slideCount * itemStride - LIST_ITEM_GAP}px`;
      placeholders.forEach((placeholder, index) => {
        placeholder.item.style.height = `${slideHeight}px`;
        placeholder.item.style.transform = `translateY(${index * itemStride}px)`;
        placeholder.setScale(effectiveScale);
      });
      if (previousScale > 0 && previousScrollLeft > 0) {
        scroller.scrollLeft = previousScrollLeft * (effectiveScale / previousScale);
      }
      const nextAnchorOffset = scaleListAnchorOffset(
        anchorOffset,
        previousSlideHeight,
        slideHeight
      );
      const nextScrollTop = previousOffset < 0 ? previousScrollTop : Math.max(0, scrollMargin + anchorIndex * itemStride + nextAnchorOffset);
      const viewportRect = measureViewportRect();
      overscan = Math.max(1, Math.ceil(overscanViewports * viewportRect.height / itemStride));
      virtualizer.scrollOffset = nextScrollTop;
      writeScrollTop(nextScrollTop);
      virtualizer.setOptions({ ...virtualizer.options, overscan });
      virtualizer.measure();
      this.publishZoom(effectiveScale * 100);
    };
    const teardown = virtualizer._didMount();
    this.listCleanup = teardown;
    virtualizer._willUpdate();
    const initialWindow = virtualizer.getVirtualItems().map((item) => item.index);
    await this.mountInBatches(
      placeholders,
      [...initialWindow, initialIndex],
      options.batchSize ?? 3,
      generation
    );
    if (!isActive()) return;
    if (initialIndex > 0) state.scrollToIndex(initialIndex);
    else if (!options.scrollElement) {
      this.container.scrollTop = 0;
      this.container.scrollLeft = 0;
    }
    this.current = initialIndex;
    this.publishZoom(effectiveScale * 100);
    this.notifySlideChange(initialIndex);
  }
  async goToSlide(index, scrollOptions) {
    if (this.destroyed || this.slideCount === 0) return;
    const next = Math.max(0, Math.min(this.slideCount - 1, index));
    const changed = next !== this.current;
    const state = this.listState;
    if (state && this.isRenderActive(state.generation)) {
      const navigation = ++this.navigationGeneration;
      const placeholder = state.placeholders[next];
      let mountDeferred = Boolean(state.deferMount && placeholder && !placeholder.isMounted());
      if (mountDeferred) state.deferMount?.(next);
      try {
        if (changed) {
          if (state.scrollToIndex) state.scrollToIndex(next, scrollOptions);
          else placeholder?.item.scrollIntoView?.(scrollOptions);
          this.current = next;
          this.notifySlideChange(next);
        }
        if (mountDeferred) await this.yieldNavigationPaint();
        if (this.destroyed || navigation !== this.navigationGeneration || !this.isRenderActive(state.generation) || this.listState !== state) {
          return;
        }
        if (mountDeferred) {
          state.resumeMount?.(next);
          mountDeferred = false;
        }
        await placeholder?.mount();
      } finally {
        if (mountDeferred) state.resumeMount?.(next);
      }
      return;
    }
    if (!changed && this.container.querySelector(`[data-rpv-slide-index="${next}"]`)) return;
    await this.renderSlide(next);
  }
  async updateRenderedScale() {
    if (this.renderState?.mode === "continuous") {
      const state = this.listState;
      if (state && this.isRenderActive(state.generation) && state.updateScale) {
        state.updateScale();
      } else {
        await this.renderList({ ...this.renderState.options, initialSlideIndex: this.current });
      }
    } else if (this.renderState) {
      const handle = this.handlesByTarget.get(this.container);
      if (handle) {
        const viewport = this.activeViewport ?? this.container;
        const previousScale = this.resolvedZoom / 100;
        const previousScrollTop = viewport.scrollTop;
        const previousScrollLeft = viewport.scrollLeft;
        const nextScale = this.scaleForViewport(viewport);
        handle.setScale(nextScale);
        if (previousScale > 0) {
          viewport.scrollTop = previousScrollTop * (nextScale / previousScale);
          viewport.scrollLeft = previousScrollLeft * (nextScale / previousScale);
        }
        this.publishZoom(nextScale * 100);
      } else await this.renderSlide(this.current);
    } else {
      this.publishZoom(this.resolveZoom(this.zoomLevel));
    }
  }
  async setZoom(level) {
    const next = normalizeViewerZoomLevel(level);
    if (this.zoomLevel === next) {
      if (typeof next !== "number") await this.updateRenderedScale();
      return;
    }
    this.zoomLevel = next;
    await this.updateRenderedScale();
  }
  async setFitMode(mode) {
    await this.setZoom(mode === "contain" ? "automatic" : 100);
  }
  searchText(query, options) {
    return searchDocument(this.presentation, query, options);
  }
  renderThumbnailToContainer(index, target, options = {}) {
    if (this.destroyed || index < 0 || index >= this.slideCount) return this.emptyHandle(target);
    return this.mount(index, target, (options.width ?? 144) / this.naturalSlideWidth, true);
  }
  async highlightSearchResult(result, options = {}) {
    if (this.destroyed || result.slideIndex < 0 || result.slideIndex >= this.slideCount) return;
    if (options.scrollIntoView !== false) {
      await this.goToSlide(
        result.slideIndex,
        typeof options.scrollIntoView === "object" ? options.scrollIntoView : void 0
      );
    } else if (this.listState) {
      const state = this.listState;
      await state.placeholders[result.slideIndex]?.mount();
      if (!this.isRenderActive(state.generation) || this.listState !== state) return;
    } else if (!this.container.querySelector(`[data-rpv-slide-index="${result.slideIndex}"]`)) {
      await this.renderSlide(result.slideIndex);
    }
    if (this.destroyed) return;
    this.clearSearchHighlights();
    const slide = this.container.querySelector(
      `[data-rpv-slide-index="${result.slideIndex}"]`
    );
    const node = [...slide?.querySelectorAll("[data-rpv-node-id]") ?? []].find(
      (candidate) => candidate.dataset.rpvNodeId === result.nodeId
    );
    const parent = node?.parentElement;
    if (!node || !parent) return;
    const highlight = document.createElement("div");
    highlight.className = ["rpv-search-highlight", options.className].filter(Boolean).join(" ");
    highlight.style.position = "absolute";
    highlight.style.left = node.style.left;
    highlight.style.top = node.style.top;
    highlight.style.width = node.style.width;
    highlight.style.height = node.style.height;
    highlight.style.boxSizing = "border-box";
    highlight.style.transform = node.style.transform;
    highlight.style.transformOrigin = node.style.transformOrigin;
    const padding = options.padding ?? 3;
    const width = typeof options.borderWidth === "number" ? `${options.borderWidth}px` : options.borderWidth ?? "3px";
    highlight.style.outline = `${width} solid ${options.borderColor ?? "#ef8b2c"}`;
    highlight.style.outlineOffset = `${padding}px`;
    highlight.style.background = options.backgroundColor ?? "transparent";
    highlight.style.boxShadow = options.boxShadow ?? "0 0 0 2px color-mix(in srgb, #ef8b2c 30%, transparent)";
    if (options.borderRadius !== void 0) {
      highlight.style.borderRadius = typeof options.borderRadius === "number" ? `${options.borderRadius}px` : options.borderRadius;
    }
    highlight.style.zIndex = String(options.zIndex ?? 2147483646);
    for (const [property, value] of Object.entries(options.style ?? {})) {
      if (value === void 0) continue;
      if (property.startsWith("--") || property.includes("-")) {
        highlight.style.setProperty(property, String(value));
      } else {
        highlight.style[property] = String(value);
      }
    }
    highlight.style.pointerEvents = "none";
    parent.append(highlight);
    this.highlight = highlight;
  }
  clearSearchHighlights() {
    this.highlight?.remove();
    this.highlight = void 0;
  }
  destroy() {
    if (this.destroyed) return;
    this.destroyed = true;
    this.renderGeneration += 1;
    this.navigationGeneration += 1;
    this.listCleanup?.();
    this.listCleanup = void 0;
    this.resizeObserver?.disconnect();
    this.resizeObserver = void 0;
    this.activeViewport = void 0;
    this.listState = void 0;
    this.clearSearchHighlights();
    this.assetCache.release();
    this.activeMountResources = void 0;
    for (const handle of [...this.mountedHandles]) handle.dispose();
    this.handlesByTarget.clear();
    this.renderState = void 0;
    this.container.replaceChildren();
  }
};

// ../presentation-model/dist/index.js
function flattenPresentationBlocks(blocks) {
  return blocks.flatMap((block) => [block, ...flattenPresentationBlocks(block.children)]);
}
var PRESENTATION_FORMATS = ["pptx", "ppt", "odp", "odg"];
function isPresentationFormat(value) {
  return typeof value === "string" && PRESENTATION_FORMATS.includes(value);
}

// src/wasm.ts
var configuredSource;
var hasConfiguredSource = false;
var configuredWorkerSource;
var runtimePromise;
var initialized = false;
async function loadRuntime() {
  runtimePromise ??= import('./dist-Q5NX7HUT.js');
  return runtimePromise;
}
function setWasmSource(source) {
  hasConfiguredSource = true;
  configuredSource = source;
  configuredWorkerSource = sourceToWorkerSource(source);
  initialized = false;
  void runtimePromise?.then((runtime) => runtime.setWasmSource?.(source));
}
function bufferSourceToArrayBuffer(source) {
  if (source instanceof ArrayBuffer) return source.slice(0);
  const bytes = new Uint8Array(source.buffer, source.byteOffset, source.byteLength);
  return new Uint8Array(bytes).buffer;
}
function sourceToWorkerSource(source) {
  if (typeof source === "string") return source;
  if (typeof URL !== "undefined" && source instanceof URL) return source.href;
  if (typeof Request !== "undefined" && source instanceof Request) return source.url;
  if (source instanceof ArrayBuffer || ArrayBuffer.isView(source)) {
    return bufferSourceToArrayBuffer(source);
  }
  if (typeof WebAssembly !== "undefined" && source instanceof WebAssembly.Module) return source;
  return void 0;
}
function canUseConfiguredSourceInWorker() {
  return !hasConfiguredSource || configuredWorkerSource !== void 0;
}
async function initWasm(source) {
  if (source !== void 0) setWasmSource(source);
  if (initialized) return;
  try {
    const runtime = await loadRuntime();
    if (configuredSource !== void 0) runtime.setWasmSource?.(configuredSource);
    const initialize = runtime.initWasm ?? runtime.init ?? runtime.default;
    if (initialize) await initialize(configuredSource);
    initialized = true;
  } catch (error) {
    runtimePromise = void 0;
    throw new PptxViewerError("parse-failed", "Could not initialize the PowerPoint parser.", {
      cause: error
    });
  }
}
function isPresentationDocument(value) {
  if (!value || typeof value !== "object") return false;
  const candidate = value;
  return isPresentationFormat(candidate.format) && !!candidate.size && Array.isArray(candidate.slides) && Array.isArray(candidate.warnings);
}
function parserFailure(error) {
  if (error instanceof PptxViewerError) return error;
  const message = error instanceof Error ? error.message : String(error);
  const normalized = message.toLowerCase();
  if (normalized.includes("encrypted presentation")) {
    return new PptxViewerError(
      "encrypted-document",
      "Encrypted presentations are not supported.",
      { cause: error }
    );
  }
  if (normalized.includes("resource limit exceeded") || normalized.includes("input exceeds the configured")) {
    return new PptxViewerError("resource-limit", message, { cause: error });
  }
  return null;
}
async function parseWithWasm(bytes, options) {
  try {
    if (canUseConfiguredSourceInWorker() && typeof window !== "undefined" && typeof Worker !== "undefined") {
      const result2 = await parseInWorker(bytes, options?.signal, configuredWorkerSource, { include3dModels: options?.include3dModels ?? false });
      return isPresentationDocument(result2) ? result2 : null;
    }
    await initWasm();
    const runtime = await loadRuntime();
    const parse = runtime.parsePresentation ?? runtime.parse_presentation;
    if (!parse) return null;
    const result = await parse(bytes, {
      include3dModels: options?.include3dModels ?? false
    });
    const value = typeof result === "string" ? JSON.parse(result) : result;
    return isPresentationDocument(value) ? value : null;
  } catch (error) {
    if (options?.signal?.aborted) throw error;
    const failure = parserFailure(error);
    if (failure) throw failure;
    return null;
  }
}
var workerRequestId = 0;
async function parseInWorker(bytes, signal, wasmSource, parserOptions) {
  if (signal?.aborted) throw new DOMException("Parsing was aborted.", "AbortError");
  const worker = new Worker(new URL("./native-parser-worker.js", import.meta.url), {
    type: "module",
    name: "react-pptx-parser"
  });
  const id = ++workerRequestId;
  const owned = bytes.slice().buffer;
  return await new Promise((resolve, reject) => {
    let settled = false;
    const cleanup = () => {
      signal?.removeEventListener("abort", abort);
      worker.removeEventListener("message", handleMessage);
      worker.removeEventListener("error", handleError);
      worker.removeEventListener("messageerror", handleMessageError);
      worker.terminate();
    };
    const settle = (callback) => {
      if (settled) return;
      settled = true;
      cleanup();
      callback();
    };
    const abort = () => {
      settle(() => reject(new DOMException("Parsing was aborted.", "AbortError")));
    };
    const handleMessage = (event) => {
      if (event.data.id !== id) return;
      settle(() => {
        if (event.data.error) reject(new Error(event.data.error));
        else resolve(event.data.result);
      });
    };
    const handleError = (event) => {
      settle(() => reject(event.error ?? new Error(event.message)));
    };
    const handleMessageError = () => {
      settle(() => reject(new Error("The parser worker returned an unreadable response.")));
    };
    signal?.addEventListener("abort", abort, { once: true });
    worker.addEventListener("message", handleMessage);
    worker.addEventListener("error", handleError);
    worker.addEventListener("messageerror", handleMessageError);
    if (signal?.aborted) {
      abort();
      return;
    }
    try {
      worker.postMessage({ id, bytes: owned, wasmSource, parserOptions }, [owned]);
    } catch (error) {
      settle(() => reject(error));
    }
  });
}
async function extractPresentationBlocks(document2, options = {}) {
  await initWasm();
  const runtime = await loadRuntime();
  if (!runtime.extractPresentationBlocks) throw new Error("This parser runtime does not support presentation block extraction.");
  return await runtime.extractPresentationBlocks(document2, options);
}

// src/performance.ts
function performanceNow() {
  return globalThis.performance?.now?.() ?? Date.now();
}
function performanceMeasurement(phase, startedAt, slideIndex) {
  return {
    durationMs: Math.max(0, performanceNow() - startedAt),
    phase,
    ...slideIndex === void 0 ? {} : { slideIndex }
  };
}

// src/parse.ts
var DEFAULT_MAX_INPUT_BYTES = 100 * 1024 * 1024;
function isParsedPresentation(source) {
  return !!source && typeof source === "object" && "kind" in source && source.kind === "parsed-presentation" && "document" in source;
}
function isPresentationDocument2(source) {
  return !!source && typeof source === "object" && "format" in source && isPresentationFormat(source.format) && "slides" in source && Array.isArray(source.slides);
}
async function readSource(source, options) {
  throwIfAborted(options.signal);
  let buffer;
  if (source instanceof ArrayBuffer) {
    buffer = source.slice(0);
  } else if (source instanceof Uint8Array) {
    buffer = source.buffer.slice(
      source.byteOffset,
      source.byteOffset + source.byteLength
    );
  } else if (typeof Blob !== "undefined" && source instanceof Blob) {
    buffer = await source.arrayBuffer();
  } else if (typeof source === "string" || source instanceof URL) {
    let response;
    try {
      const requestInit = { ...options.fetchInit };
      if (options.signal) requestInit.signal = options.signal;
      response = await fetch(source, requestInit);
    } catch (error) {
      throw toPptxViewerError(error, "fetch-failed", "Could not fetch the presentation.");
    }
    if (!response.ok) {
      throw new PptxViewerError(
        "fetch-failed",
        `Could not fetch the presentation (${response.status} ${response.statusText}).`,
        { details: { status: response.status, url: response.url } }
      );
    }
    const declaredLength = Number(response.headers.get("content-length"));
    const maximum2 = options.maxInputBytes ?? DEFAULT_MAX_INPUT_BYTES;
    if (Number.isFinite(declaredLength) && declaredLength > maximum2) {
      throw new PptxViewerError(
        "resource-limit",
        `The presentation exceeds the ${Math.round(maximum2 / 1024 / 1024)} MB input limit.`,
        { details: { byteLength: declaredLength, maximum: maximum2 } }
      );
    }
    buffer = await response.arrayBuffer();
  } else {
    throw new PptxViewerError("invalid-source", "Unsupported presentation source.");
  }
  throwIfAborted(options.signal);
  const maximum = options.maxInputBytes ?? DEFAULT_MAX_INPUT_BYTES;
  if (buffer.byteLength > maximum) {
    throw new PptxViewerError(
      "resource-limit",
      `The presentation exceeds the ${Math.round(maximum / 1024 / 1024)} MB input limit.`,
      { details: { byteLength: buffer.byteLength, maximum } }
    );
  }
  if (buffer.byteLength === 0) {
    throw new PptxViewerError("invalid-source", "The presentation is empty.");
  }
  return buffer;
}
var OPENDOCUMENT_PREFIX = "application/vnd.oasis.opendocument.";
function openDocumentFormat(mediaType) {
  const kind = mediaType.slice(OPENDOCUMENT_PREFIX.length);
  if (kind.startsWith("presentation")) return "odp";
  if (kind.startsWith("graphics")) return "odg";
  return void 0;
}
function unsupportedOpenDocument(mediaType) {
  return new PptxViewerError(
    "unsupported-format",
    `This OpenDocument file is not a presentation or drawing (${mediaType}).`,
    { details: { mediaType } }
  );
}
function detectFormat(buffer, hint) {
  if (hint) return hint;
  const bytes = new Uint8Array(buffer, 0, Math.min(4096, buffer.byteLength));
  if (bytes[0] === 80 && bytes[1] === 75) {
    const head = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(bytes.length, 160)));
    if (head.slice(30, 38) === "mimetype" && head.startsWith(OPENDOCUMENT_PREFIX, 38)) {
      const mediaType = /^[a-z0-9.+\/-]+/.exec(head.slice(38))?.[0] ?? OPENDOCUMENT_PREFIX;
      const format = openDocumentFormat(mediaType);
      if (!format) throw unsupportedOpenDocument(mediaType);
      return format;
    }
    return "pptx";
  }
  if (bytes[0] === 208 && bytes[1] === 207 && bytes[2] === 17 && bytes[3] === 224 && bytes[4] === 161 && bytes[5] === 177 && bytes[6] === 26 && bytes[7] === 225) {
    return "ppt";
  }
  const text = new TextDecoder("utf-8").decode(bytes).replace(/^\uFEFF/, "").trimStart();
  if (text.startsWith("<")) {
    const mediaType = /office:mimetype\s*=\s*["'](application\/vnd\.oasis\.opendocument\.[a-z.+-]+)["']/.exec(
      text
    )?.[1];
    if (mediaType) {
      const format = openDocumentFormat(mediaType);
      if (!format) throw unsupportedOpenDocument(mediaType);
      return format;
    }
  }
  throw new PptxViewerError(
    "unsupported-format",
    "The file is not a PowerPoint presentation (.pptx, .ppt) or an OpenDocument presentation or drawing (.odp, .odg)."
  );
}
function presentationWarnings(document2) {
  return [
    ...document2.warnings,
    ...document2.slides.flatMap(
      (slide) => (slide.warnings ?? []).map((warning) => ({
        ...warning,
        slideIndex: warning.slideIndex ?? slide.index
      }))
    )
  ];
}
async function parsePresentation(source, options = {}) {
  if (isParsedPresentation(source)) return source;
  if (isPresentationDocument2(source)) {
    return {
      kind: "parsed-presentation",
      document: source,
      warnings: presentationWarnings(source)
    };
  }
  const downloadStartedAt = performanceNow();
  const buffer = await readSource(source, options);
  if (typeof source === "string" || source instanceof URL) {
    options.onPerformanceMeasurement?.(performanceMeasurement("download", downloadStartedAt));
  }
  const format = detectFormat(buffer, options.formatHint);
  const bytes = new Uint8Array(buffer);
  throwIfAborted(options.signal);
  const parsingStartedAt = performanceNow();
  const nativeDocument = await parseWithWasm(bytes, {
    formatHint: format,
    ...options.include3dModels !== void 0 ? { include3dModels: options.include3dModels } : {},
    ...options.signal ? { signal: options.signal } : {}
  });
  options.onPerformanceMeasurement?.(performanceMeasurement("wasm-parsing", parsingStartedAt));
  throwIfAborted(options.signal);
  if (!nativeDocument) {
    throw new PptxViewerError(
      format === "ppt" ? "unsupported-format" : "parse-failed",
      format === "ppt" ? "This legacy .ppt file could not be decoded by the native parser." : format === "odp" || format === "odg" ? "The OpenDocument file could not be decoded by the native parser." : "The PowerPoint presentation could not be decoded by the native parser."
    );
  }
  return {
    kind: "parsed-presentation",
    document: nativeDocument,
    warnings: presentationWarnings(nativeDocument)
  };
}
var presentationParsingDefaults = Object.freeze({
  maxInputBytes: DEFAULT_MAX_INPUT_BYTES,
  include3dModels: false
});

// src/thumbnail-renderer.ts
var EMU_PER_CSS_PIXEL2 = 9525;
var DEFAULT_MAX_DIMENSION2 = 160;
var RenderQueue = class {
  constructor(limit) {
    this.limit = limit;
  }
  limit;
  active = 0;
  destroyed = false;
  waiters = [];
  acquire(signal) {
    throwIfAborted(signal);
    if (this.destroyed) return Promise.reject(abortedError());
    return new Promise((resolve, reject) => {
      const waiter = { resolve, reject, ...signal ? { signal } : {} };
      if (signal) {
        waiter.abort = () => {
          const index = this.waiters.indexOf(waiter);
          if (index >= 0) this.waiters.splice(index, 1);
          reject(abortedError(signal.reason));
        };
        signal.addEventListener("abort", waiter.abort, { once: true });
      }
      this.waiters.push(waiter);
      this.drain();
    });
  }
  destroy() {
    this.destroyed = true;
    for (const waiter of this.waiters.splice(0)) {
      if (waiter.abort && waiter.signal) {
        waiter.signal.removeEventListener("abort", waiter.abort);
      }
      waiter.reject(abortedError());
    }
  }
  drain() {
    while (!this.destroyed && this.active < this.limit && this.waiters.length) {
      const waiter = this.waiters.shift();
      if (waiter.abort && waiter.signal) {
        waiter.signal.removeEventListener("abort", waiter.abort);
      }
      if (waiter.signal?.aborted) {
        waiter.reject(abortedError(waiter.signal.reason));
        continue;
      }
      this.active += 1;
      let released = false;
      waiter.resolve(() => {
        if (released) return;
        released = true;
        this.active -= 1;
        this.drain();
      });
    }
  }
};
function abortedError(reason) {
  return new PptxViewerError("aborted", "Thumbnail rendering was cancelled.", { cause: reason });
}
function finitePositive2(value, fallback) {
  return value !== void 0 && Number.isFinite(value) && value > 0 ? value : fallback;
}
function outputSize(presentation, options) {
  const naturalWidth = Math.max(1, presentation.document.size.widthEmu / EMU_PER_CSS_PIXEL2);
  const naturalHeight = Math.max(1, presentation.document.size.heightEmu / EMU_PER_CSS_PIXEL2);
  const hasWidth = options.maxWidth !== void 0 && Number.isFinite(options.maxWidth) && options.maxWidth > 0;
  const hasHeight = options.maxHeight !== void 0 && Number.isFinite(options.maxHeight) && options.maxHeight > 0;
  const maxWidth = hasWidth ? options.maxWidth : hasHeight ? Number.POSITIVE_INFINITY : DEFAULT_MAX_DIMENSION2;
  const maxHeight = hasHeight ? options.maxHeight : hasWidth ? Number.POSITIVE_INFINITY : DEFAULT_MAX_DIMENSION2;
  const scale = Math.min(maxWidth / naturalWidth, maxHeight / naturalHeight);
  return {
    height: Math.max(1, Math.round(naturalHeight * scale)),
    naturalHeight,
    naturalWidth,
    width: Math.max(1, Math.round(naturalWidth * scale))
  };
}
function blobToDataUrl(blob, signal) {
  return abortable(
    new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => reject(reader.error ?? new Error("Could not read a slide asset."));
      reader.readAsDataURL(blob);
    }),
    signal
  );
}
async function inlineResourceUrl(url, signal) {
  if (/^(?:data:|#)/i.test(url)) return url;
  if (!/^blob:/i.test(url)) return "data:,";
  try {
    const response = await fetch(url, signal ? { signal } : void 0);
    if (!response.ok) return url;
    return await blobToDataUrl(await response.blob(), signal);
  } catch {
    throwIfAborted(signal);
    return url;
  }
}
async function inlineResources(root, signal) {
  const cache = /* @__PURE__ */ new Map();
  const inline = (url) => {
    let pending = cache.get(url);
    if (!pending) {
      pending = inlineResourceUrl(url, signal);
      cache.set(url, pending);
    }
    return pending;
  };
  const elements = [root, ...root.querySelectorAll("*")];
  await Promise.all(
    elements.flatMap((element) => {
      const attributeNames = ["src", "poster", ...element.localName === "image" ? ["href"] : []];
      const attributes = attributeNames.map((name) => ({ name, value: element.getAttribute(name) })).filter((entry) => Boolean(entry.value));
      const attributeTasks = attributes.map(async ({ name, value }) => {
        element.setAttribute(name, await inline(value));
      });
      const styleTasks = Array.from(
        { length: element.style.length },
        (_, index) => element.style.item(index)
      ).map((property) => ({ property, value: element.style.getPropertyValue(property) })).filter(({ value }) => value.includes("url(")).map(async ({ property, value }) => {
        const urls = [...value.matchAll(/url\(["']?([^"')]+)["']?\)/g)].map((match) => match[1]);
        let next = value;
        for (const url of urls) next = next.replace(url, await inline(url));
        element.style.setProperty(property, next);
      });
      return [...attributeTasks, ...styleTasks];
    })
  );
}
async function serializeSlide(slide, naturalWidth, naturalHeight, width, height, signal) {
  const clone = slide.cloneNode(true);
  clone.style.transform = "none";
  clone.style.transformOrigin = "top left";
  clone.setAttribute("xmlns", "http://www.w3.org/1999/xhtml");
  const sourceCanvases = slide.querySelectorAll("canvas");
  const clonedCanvases = clone.querySelectorAll("canvas");
  sourceCanvases.forEach((canvas, index) => {
    const cloned = clonedCanvases[index];
    if (!cloned) return;
    try {
      const image = document.createElement("img");
      image.src = canvas.toDataURL("image/png");
      image.setAttribute("style", cloned.getAttribute("style") ?? "");
      cloned.replaceWith(image);
    } catch {
      cloned.remove();
    }
  });
  await inlineResources(clone, signal);
  const content = new XMLSerializer().serializeToString(clone);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${naturalWidth} ${naturalHeight}"><foreignObject width="${naturalWidth}" height="${naturalHeight}">${content}</foreignObject></svg>`;
}
async function abortable(promise, signal) {
  throwIfAborted(signal);
  if (!signal) return promise;
  return new Promise((resolve, reject) => {
    const abort = () => reject(abortedError(signal.reason));
    signal.addEventListener("abort", abort, { once: true });
    void promise.then(
      (value) => {
        signal.removeEventListener("abort", abort);
        resolve(value);
      },
      (error) => {
        signal.removeEventListener("abort", abort);
        reject(error);
      }
    );
  });
}
async function decodeElementImages(root, signal) {
  const images = [...root.querySelectorAll("img")];
  const svgImages = [...root.querySelectorAll("image")].map((image) => image.href.baseVal || image.getAttribute("href") || "").filter(Boolean);
  await abortable(
    Promise.all([
      ...images.map(async (image) => {
        if (typeof image.decode === "function") await image.decode().catch(() => void 0);
      }),
      ...svgImages.map(
        (source) => new Promise((resolve) => {
          const image = new Image();
          image.onload = () => resolve();
          image.onerror = () => resolve();
          image.src = source;
        })
      )
    ]).then(() => void 0),
    signal
  );
}
async function decodeSvg(svg, signal) {
  return abortable(
    new Promise((resolve, reject) => {
      const image = new Image();
      image.onload = () => resolve(image);
      image.onerror = () => reject(new Error("The rendered slide SVG could not be decoded."));
      image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
    }),
    signal
  );
}
function canvasToBlob(canvas, quality) {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (blob) resolve(blob);
        else reject(new Error("The browser could not encode the thumbnail."));
      },
      "image/png",
      quality
    );
  });
}
var ThumbnailRenderer = class {
  constructor(presentation, options) {
    this.presentation = presentation;
    this.options = options;
    if (typeof document === "undefined") {
      throw new PptxViewerError(
        "unsupported-environment",
        "Thumbnail rendering requires a browser DOM."
      );
    }
    const concurrency = Math.max(1, Math.floor(finitePositive2(options.concurrency, 2)));
    this.queue = new RenderQueue(concurrency);
    this.root = document.createElement("div");
    this.root.setAttribute("aria-hidden", "true");
    this.root.style.position = "fixed";
    this.root.style.left = "-100000px";
    this.root.style.top = "0";
    this.root.style.pointerEvents = "none";
    this.root.style.opacity = "0";
    document.body.append(this.root);
    this.fontManager = new PptxFontManager(
      {
        loadEmbeddedFonts: false,
        reportMissingFonts: false,
        waitForFonts: false,
        ...options.fonts
      },
      (warning) => options.onWarning?.(warning)
    );
    this.viewer = new NormalizedPresentationViewer(this.root, presentation.document, {
      onNodeError: (nodeId, error) => options.onWarning?.({
        code: "degraded-rendering",
        severity: "warning",
        nodeId,
        feature: "thumbnail-renderer",
        message: `A slide element could not be rendered: ${error instanceof Error ? error.message : String(error)}`
      })
    });
    const startedAt = performanceNow();
    this.ready = this.fontManager.prepare(presentation.document).then(() => {
      this.report(performanceMeasurement("embedded-font-preparation", startedAt));
    });
  }
  presentation;
  options;
  ready;
  fontManager;
  queue;
  root;
  viewer;
  destroyed = false;
  async renderSlide(slideIndex, options = {}) {
    const release = await this.queue.acquire(options.signal);
    try {
      this.assertAvailable(options.signal);
      await abortable(this.ready, options.signal);
      this.assertAvailable(options.signal);
      if (!Number.isInteger(slideIndex) || slideIndex < 0 || slideIndex >= this.presentation.document.slides.length) {
        throw new RangeError(`Slide ${slideIndex} does not exist.`);
      }
      const measurements = [];
      const size = outputSize(this.presentation, options);
      const target = document.createElement("div");
      this.root.append(target);
      const domStartedAt = performanceNow();
      const handle = this.viewer.renderThumbnailToContainer(slideIndex, target, {
        width: size.naturalWidth
      });
      try {
        await abortable(handle.ready, options.signal);
        this.fontManager.applyTo(handle.element, slideIndex);
        const domDurationMs = performanceNow() - domStartedAt;
        const decodeStartedAt = performanceNow();
        await decodeElementImages(handle.element, options.signal);
        let decodeDurationMs = performanceNow() - decodeStartedAt;
        const serializationStartedAt = performanceNow();
        const svg = await serializeSlide(
          handle.element,
          size.naturalWidth,
          size.naturalHeight,
          size.width,
          size.height,
          options.signal
        );
        this.record(
          {
            durationMs: Math.max(0, domDurationMs + performanceNow() - serializationStartedAt),
            phase: "slide-dom-svg-rendering",
            slideIndex
          },
          measurements
        );
        const output = options.output ?? "blob";
        if (output === "svg") {
          this.record(
            { durationMs: Math.max(0, decodeDurationMs), phase: "image-decoding", slideIndex },
            measurements
          );
          return this.result(svg, output, slideIndex, size, measurements);
        }
        const svgDecodeStartedAt = performanceNow();
        const image = await decodeSvg(svg, options.signal);
        decodeDurationMs += performanceNow() - svgDecodeStartedAt;
        this.record(
          { durationMs: Math.max(0, decodeDurationMs), phase: "image-decoding", slideIndex },
          measurements
        );
        this.assertAvailable(options.signal);
        const encodeStartedAt = performanceNow();
        const pixelRatio = finitePositive2(options.pixelRatio, 1);
        const canvas = document.createElement("canvas");
        canvas.width = Math.max(1, Math.round(size.width * pixelRatio));
        canvas.height = Math.max(1, Math.round(size.height * pixelRatio));
        canvas.style.width = `${size.width}px`;
        canvas.style.height = `${size.height}px`;
        const context = canvas.getContext("2d");
        if (!context) throw new Error("The browser does not provide a 2D canvas renderer.");
        context.drawImage(image, 0, 0, canvas.width, canvas.height);
        let data;
        if (output === "canvas") data = canvas;
        else if (output === "imageBitmap") {
          if (typeof createImageBitmap !== "function") {
            throw new PptxViewerError(
              "unsupported-environment",
              "ImageBitmap output is not supported by this browser."
            );
          }
          data = await abortable(createImageBitmap(canvas), options.signal);
        } else data = await abortable(canvasToBlob(canvas, options.quality), options.signal);
        this.measure("raster-encoding", encodeStartedAt, slideIndex, measurements);
        return this.result(data, output, slideIndex, size, measurements);
      } finally {
        handle.dispose();
        target.remove();
      }
    } finally {
      release();
    }
  }
  renderSlides(slideIndexes, options = {}) {
    return Promise.all(slideIndexes.map((slideIndex) => this.renderDynamic(slideIndex, options)));
  }
  destroy() {
    if (this.destroyed) return;
    this.destroyed = true;
    this.queue.destroy();
    this.viewer.destroy();
    this.fontManager.destroy();
    this.root.remove();
  }
  renderDynamic(slideIndex, options) {
    return this.renderSlide(slideIndex, options);
  }
  assertAvailable(signal) {
    throwIfAborted(signal);
    if (this.destroyed) throw abortedError();
  }
  measure(phase, startedAt, slideIndex, measurements) {
    this.record(performanceMeasurement(phase, startedAt, slideIndex), measurements);
  }
  record(measurement, measurements) {
    measurements.push(measurement);
    this.report(measurement);
  }
  report(measurement) {
    this.options.onPerformanceMeasurement?.(measurement);
  }
  result(data, output, slideIndex, size, measurements) {
    return {
      data,
      height: size.height,
      measurements,
      output,
      slideIndex,
      width: size.width
    };
  }
};
function createPptxThumbnailRenderer(presentation, options = {}) {
  return new ThumbnailRenderer(presentation, options);
}

export { MAX_VIEWER_ZOOM, MIN_VIEWER_ZOOM, NormalizedPresentationViewer, OFFICE_FONT_FALLBACKS, PRESENTATION_FORMATS, PptxFontManager, PptxViewerError, Virtualizer, createPptxThumbnailRenderer, elementScroll, extractPresentationBlocks, flattenPresentationBlocks, initWasm, isPresentationFormat, normalizeViewerZoomLevel, observeElementOffset, observeElementRect, parsePresentation, parseWithWasm, performanceMeasurement, performanceNow, presentationParsingDefaults, resolvePptxFontFamily, resolveViewerZoom, setWasmSource, throwIfAborted, toPptxViewerError };
//# sourceMappingURL=chunk-3WK4PUNS.js.map
//# sourceMappingURL=chunk-3WK4PUNS.js.map