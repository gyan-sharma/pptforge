/*! PPTForge 1.3.1 | MIT License | https://github.com/gyan-sharma/pptforge */
'use strict';

var JSZip = require('jszip');

function _interopDefault (e) { return e && e.__esModule ? e : { default: e }; }

var JSZip__default = /*#__PURE__*/_interopDefault(JSZip);

var version = "1.3.1";

/** Every preset shape of PowerPoint, plus `custGeom` for custom ones (named as in OOXML, see ST_ShapeType) */
const SHAPE_NAMES = [
    'accentBorderCallout1', 'accentBorderCallout2', 'accentBorderCallout3', 'accentCallout1', 'accentCallout2', 'accentCallout3',
    'actionButtonBackPrevious', 'actionButtonBeginning', 'actionButtonBlank', 'actionButtonDocument', 'actionButtonEnd', 'actionButtonForwardNext',
    'actionButtonHelp', 'actionButtonHome', 'actionButtonInformation', 'actionButtonMovie', 'actionButtonReturn', 'actionButtonSound', 'arc',
    'bentArrow', 'bentConnector2', 'bentConnector3', 'bentConnector4', 'bentConnector5', 'bentUpArrow', 'bevel', 'blockArc', 'borderCallout1',
    'borderCallout2', 'borderCallout3', 'bracePair', 'bracketPair', 'callout1', 'callout2', 'callout3', 'can', 'chartPlus', 'chartStar', 'chartX',
    'chevron', 'chord', 'circularArrow', 'cloud', 'cloudCallout', 'corner', 'cornerTabs', 'cube', 'curvedConnector2', 'curvedConnector3',
    'curvedConnector4', 'curvedConnector5', 'curvedDownArrow', 'curvedLeftArrow', 'curvedRightArrow', 'curvedUpArrow', 'custGeom', 'decagon',
    'diagStripe', 'diamond', 'dodecagon', 'donut', 'doubleWave', 'downArrow', 'downArrowCallout', 'ellipse', 'ellipseRibbon', 'ellipseRibbon2',
    'flowChartAlternateProcess', 'flowChartCollate', 'flowChartConnector', 'flowChartDecision', 'flowChartDelay', 'flowChartDisplay',
    'flowChartDocument', 'flowChartExtract', 'flowChartInputOutput', 'flowChartInternalStorage', 'flowChartMagneticDisk', 'flowChartMagneticDrum',
    'flowChartMagneticTape', 'flowChartManualInput', 'flowChartManualOperation', 'flowChartMerge', 'flowChartMultidocument', 'flowChartOfflineStorage',
    'flowChartOffpageConnector', 'flowChartOnlineStorage', 'flowChartOr', 'flowChartPredefinedProcess', 'flowChartPreparation', 'flowChartProcess',
    'flowChartPunchedCard', 'flowChartPunchedTape', 'flowChartSort', 'flowChartSummingJunction', 'flowChartTerminator', 'foldedCorner', 'frame',
    'funnel', 'gear6', 'gear9', 'halfFrame', 'heart', 'heptagon', 'hexagon', 'homePlate', 'horizontalScroll', 'irregularSeal1', 'irregularSeal2',
    'leftArrow', 'leftArrowCallout', 'leftBrace', 'leftBracket', 'leftCircularArrow', 'leftRightArrow', 'leftRightArrowCallout',
    'leftRightCircularArrow', 'leftRightRibbon', 'leftRightUpArrow', 'leftUpArrow', 'lightningBolt', 'line', 'lineInv', 'mathDivide', 'mathEqual',
    'mathMinus', 'mathMultiply', 'mathNotEqual', 'mathPlus', 'moon', 'nonIsoscelesTrapezoid', 'noSmoking', 'notchedRightArrow', 'octagon',
    'parallelogram', 'pentagon', 'pie', 'pieWedge', 'plaque', 'plaqueTabs', 'plus', 'quadArrow', 'quadArrowCallout', 'rect', 'ribbon', 'ribbon2',
    'rightArrow', 'rightArrowCallout', 'rightBrace', 'rightBracket', 'round1Rect', 'round2DiagRect', 'round2SameRect', 'roundRect', 'rtTriangle',
    'smileyFace', 'snip1Rect', 'snip2DiagRect', 'snip2SameRect', 'snipRoundRect', 'squareTabs', 'star10', 'star12', 'star16', 'star24', 'star32',
    'star4', 'star5', 'star6', 'star7', 'star8', 'straightConnector1', 'stripedRightArrow', 'sun', 'swooshArrow', 'teardrop', 'trapezoid', 'triangle',
    'upArrow', 'upArrowCallout', 'upDownArrow', 'upDownArrowCallout', 'uturnArrow', 'verticalScroll', 'wave', 'wedgeEllipseCallout', 'wedgeRectCallout',
    'wedgeRoundRectCallout',
];
/** Ex: `pptx.ShapeType.roundRect` */
const ShapeType = Object.fromEntries(SHAPE_NAMES.map(name => [name, name]));

const DEF_CELL_BORDER = { type: 'solid', color: '666666', pt: 1 };
/** "Normal" margins in PowerPoint ("Narrow" is 0.05 for all sides) */
const DEF_CELL_MARGIN_IN = [0.05, 0.1, 0.05, 0.1];
const DEF_FONT_COLOR = '000000';
const DEF_FONT_SIZE = 12;
const DEF_LAYOUT = 'LAYOUT_16x9';
const DEF_MASTER_NAME = 'DEFAULT';
const DEF_SHAPE_LINE_COLOR = '333333';
const DEF_SLIDE_MARGIN_IN = [0.5, 0.5, 0.5, 0.5];
const CHART_COLORS = ['C0504D', '4F81BD', '9BBB59', '8064A2', '4BACC6', 'F79646', '628FC6', 'C86360'];
const PIE_COLORS = ['5DA5DA', 'FAA43A', '60BD68', 'F17CB0', 'B2912F', 'B276B2', 'DECF3F', 'F15854', 'A7A7A7'];
const AlignH = { left: 'left', center: 'center', right: 'right', justify: 'justify' };
const AlignV = { top: 'top', middle: 'middle', bottom: 'bottom' };
const ChartType = {
    area: 'area',
    bar: 'bar',
    bar3d: 'bar3D',
    bubble: 'bubble',
    bubble3d: 'bubble3D',
    doughnut: 'doughnut',
    line: 'line',
    pie: 'pie',
    radar: 'radar',
    scatter: 'scatter',
};
const OutputType = {
    arraybuffer: 'arraybuffer',
    base64: 'base64',
    binarystring: 'binarystring',
    blob: 'blob',
    nodebuffer: 'nodebuffer',
    uint8array: 'uint8array',
};
const PlaceholderType = { title: 'title', body: 'body', image: 'pic', chart: 'chart', table: 'tbl', media: 'media' };
const SchemeColor = {
    text1: 'tx1',
    text2: 'tx2',
    background1: 'bg1',
    background2: 'bg2',
    accent1: 'accent1',
    accent2: 'accent2',
    accent3: 'accent3',
    accent4: 'accent4',
    accent5: 'accent5',
    accent6: 'accent6',
};

/** Building blocks for XML strings */
const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS = {
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
    p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    x: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
    mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
    p14: 'http://schemas.microsoft.com/office/powerpoint/2010/main',
    p159: 'http://schemas.microsoft.com/office/powerpoint/2015/09/main',
    adec: 'http://schemas.microsoft.com/office/drawing/2017/decorative',
    contentTypes: 'http://schemas.openxmlformats.org/package/2006/content-types',
    relationships: 'http://schemas.openxmlformats.org/package/2006/relationships',
};
// XML 1.0 has no way to represent these characters, not even escaped ones (they are common in text pasted from other apps)
// NOTE: with the `u` flag, surrogates only match when they are not part of a pair
// eslint-disable-next-line no-control-regex
const INVALID_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/gu;
const ENTITIES = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\'': '&apos;' };
// Apps reading the file turn tabs and line-breaks of attributes into spaces, unless they are written like this
const ATTR_ENTITIES = { ...ENTITIES, '\t': '&#9;', '\n': '&#10;', '\r': '&#13;' };
/** Make a value safe to use as XML text */
function escapeXml(value) {
    if (value === undefined || value === null)
        return '';
    return String(value).replace(INVALID_CHARS, '').replace(/[&<>"']/g, char => ENTITIES[char]);
}
/** Make a value safe to use as the value of an attribute */
function escapeAttr(name, key, value) {
    // A file with `NaN` in it does not open, so this is the last chance to say so
    if (typeof value === 'number') {
        if (!Number.isFinite(value) || Math.abs(value) >= 1e21)
            throw new Error(`An option has an invalid number: ${value} (\`${key}\` of \`${name}\` in the file)`);
        return String(value);
    }
    return String(value).replace(INVALID_CHARS, '').replace(/[&<>"'\t\n\r]/g, char => ATTR_ENTITIES[char]);
}
/**
 * Create an element
 * @param name - tag name
 * @param attrs - attributes: values are escaped, `true`/`false` become 1/0, and `null`/`undefined` are left out
 * @param children - content (already XML): falsy items are left out
 * @example el('a:off', { x: 1, y: 2 }) // <a:off x="1" y="2"/>
 */
function el(name, attrs, ...children) {
    let xml = `<${name}`;
    for (const key in attrs) {
        const value = attrs[key];
        if (value === undefined || value === null)
            continue;
        xml += ` ${key}="${typeof value === 'boolean' ? Number(value) : escapeAttr(name, key, value)}"`;
    }
    const content = join(children);
    return content ? `${xml}>${content}</${name}>` : `${xml}/>`;
}
/** Create an element which only has a `val` attribute, by far the most common kind */
function val(name, value) {
    return el(name, { val: value });
}
/** Create an element with text content */
function textEl(name, text, attrs) {
    return el(name, attrs, escapeXml(text));
}
function join(children) {
    let xml = '';
    for (const child of children)
        if (child)
            xml += Array.isArray(child) ? join(child) : child;
    return xml;
}

function isNodeRuntime() {
    return typeof process !== 'undefined' && !!process.versions?.node && process.release?.name === 'node';
}
/** Whether an object has a property itself, as opposed to inheriting it (like `constructor` and `toString`) */
const hasOwn = (object, key) => Object.prototype.hasOwnProperty.call(object, key);
/** Objects written as `{ … }`, including those without a prototype and those of another window or `vm` context */
function isPlainObject(value) {
    if (value === null || typeof value !== 'object' || Array.isArray(value))
        return false;
    const proto = Object.getPrototypeOf(value);
    return proto === null || proto === Object.prototype || (Object.getPrototypeOf(proto) === null && proto.constructor?.name === 'Object');
}
/** Options never need to be nested deeper than this, so anything beyond refers to itself */
const MAX_DEPTH = 40;
/** Copy plain objects and arrays at any depth, so options shared between calls are never modified */
function clone(value, depth = 0) {
    if (depth > MAX_DEPTH)
        throw new Error('Options are nested too deep: an object probably contains itself');
    if (Array.isArray(value))
        return value.map(item => clone(item, depth + 1));
    if (isPlainObject(value))
        return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, clone(item, depth + 1)]));
    return value;
}
/** Combine options: the ones of a child override those of its parent, unless they are missing */
function inherit(parent, child) {
    const result = { ...parent };
    for (const key in child)
        if (child[key] !== undefined && child[key] !== null)
            result[key] = child[key];
    return result;
}
/** A short and stable id, for things which need one that stays the same when the presentation is exported again */
function hashText(text, seed = 0x811c9dc5) {
    let hash = seed;
    for (let idx = 0; idx < text.length; idx++)
        hash = Math.imul(hash ^ text.charCodeAt(idx), 0x01000193);
    return hash >>> 0;
}
/** Create an id in the format of a UUID from text. The same text always results in the same id */
function toUuid(text) {
    const hex = [0x811c9dc5, 0x1234567, 0x9e3779b9, 0x85ebca6b].map(seed => hashText(text, seed).toString(16).padStart(8, '0')).join('').toUpperCase();
    return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-A${hex.slice(17, 20)}-${hex.slice(20, 32)}`;
}
// Messages ==========================================================================================
/** Show a value in a message: on one line, not too long, and with quotes around text */
function describe(value) {
    let text;
    try {
        text = (typeof value === 'string' || (typeof value === 'object' && value !== null) ? JSON.stringify(value) : undefined) ?? String(value);
    }
    catch {
        text = Object.prototype.toString.call(value);
    }
    return text.length > 80 ? `${text.slice(0, 77)}...` : text;
}
let warningHandler;
/** Where the warnings of the task at hand go, when that is not `warningHandler`: `'console'` stands for no handler at all */
let pin;
/** Presentations can have a handler of their own. Their slides and slide masters are known by their labels */
const owners = new WeakMap();
const scope = [];
const getScope = () => scope.map(label => (typeof label === 'function' ? label() : label)).join(', ');
const located = new WeakSet();
const getWarningHandler = () => warningHandler;
/** @returns the handler, or `null` for none */
function toWarningHandler(handler) {
    if (handler !== undefined && handler !== null && typeof handler !== 'function')
        throw new Error('`onWarning` should be a function, or `null` to write warnings to the console');
    return handler ?? null;
}
function setWarningHandler(handler) {
    warningHandler = toWarningHandler(handler) ?? undefined;
}
/** Send the warnings of everything with this label to the handler of its presentation, when it has one */
function setWarningOwner(label, getHandler) {
    owners.set(label, getHandler);
}
/**
 * Run a task whose warnings go to this handler, whatever the handler of all presentations is (or becomes while a file is created)
 * @param handler - `'console'` for none. Nothing changes without one
 */
function pinned(handler, task) {
    if (!handler)
        return task();
    const before = pin;
    pin = handler;
    try {
        return task();
    }
    finally {
        pin = before;
    }
}
/** Warnings of the task at hand, as the same mistake tends to be found more than once (by every cell of a table, for example) */
const reported = new Set();
let isMuted = false;
/** Run a task without its warnings: for estimates of what is reported in full when it is added or created */
function muted(task) {
    const before = isMuted;
    isMuted = true;
    try {
        return task();
    }
    finally {
        isMuted = before;
    }
}
/** Report something which was ignored or corrected */
function warn(message) {
    if (isMuted)
        return;
    // Messages repeat names from the input, which should not be able to start a line of their own in a log
    const text = (scope.length > 0 ? `${getScope()}: ${message}` : message).replace(/\p{Cc}+/gu, ' ');
    if (scope.length > 0) {
        if (reported.has(text))
            return;
        reported.add(text);
    }
    const handler = pin === undefined ? warningHandler : pin === 'console' ? undefined : pin;
    if (!handler) {
        console.warn(text);
        return;
    }
    try {
        handler(text);
    }
    catch (ex) {
        // A handler which stops at the first warning: its message says where the problem is already
        if (ex instanceof Error)
            located.add(ex);
        throw ex;
    }
}
/** Run a task, and add to its warnings and errors what they are about. EX: `Slide 2, "Chart 1": …` */
function within(label, task) {
    // A task which is part of another one with the same label has nothing to add
    if (scope[scope.length - 1] === label)
        return task();
    const own = typeof label === 'function' ? owners.get(label)?.() : undefined;
    if (own && pin !== own)
        return pinned(own, () => within(label, task));
    scope.push(label);
    try {
        return task();
    }
    catch (ex) {
        // The innermost task knows the whole path, so the ones around it leave the message alone
        if (ex instanceof Error && !located.has(ex)) {
            const message = `${getScope()}: ${ex.message}`;
            // NOTE: Node.js prints the stack, which holds a copy of the message
            // IMPORTANT: The message can hold text of the caller, in which `$&` and the like should stay what they are
            try {
                if (ex.stack?.includes(ex.message))
                    ex.stack = ex.stack.replace(ex.message, () => message);
                ex.message = message;
            }
            catch { /* An error which cannot be changed is passed on as it is */ }
            located.add(ex);
        }
        throw ex;
    }
    finally {
        scope.pop();
        if (scope.length === 0)
            reported.clear();
    }
}
/** Names for in a message: the first ones, as a list of thousands helps nobody */
function listNames(names, most = 10) {
    const shown = names.slice(0, most).map(name => (name.length > 80 ? `${name.slice(0, 77)}...` : name));
    return shown.join(', ') + (names.length > most ? ` and ${names.length - most} more` : '');
}
/**
 * Find the name which was probably meant
 * @returns `undefined` when none of the names is similar enough to be a typo
 */
function closest(name, names) {
    const target = name.toLowerCase();
    let best;
    let bestDistance = Math.max(1, Math.floor(name.length / 3)) + 1;
    for (const candidate of names) {
        const other = candidate.toLowerCase();
        if (other === target)
            return candidate;
        if (Math.abs(other.length - target.length) >= bestDistance)
            continue;
        const distance = editDistance(target, other, bestDistance);
        if (distance < bestDistance)
            [best, bestDistance] = [candidate, distance];
    }
    if (best !== undefined || target.length < 3)
        return best;
    // The start of a name is a hint too, when there is only one name which starts like that. EX: `master` for `masterName`
    let match;
    let count = 0;
    for (const candidate of names) {
        if (!candidate.toLowerCase().startsWith(target))
            continue;
        match = candidate;
        count++;
    }
    return count === 1 ? match : undefined;
}
/** Number of characters to add, remove or replace to get from one text to another (which stops counting at `limit`) */
function editDistance(a, b, limit) {
    let previous = Array.from({ length: b.length + 1 }, (_, idx) => idx);
    for (let row = 1; row <= a.length; row++) {
        const current = [row];
        let lowest = row;
        for (let col = 1; col <= b.length; col++) {
            current[col] = Math.min(previous[col] + 1, current[col - 1] + 1, previous[col - 1] + (a[row - 1] === b[col - 1] ? 0 : 1));
            lowest = Math.min(lowest, current[col]);
        }
        if (lowest >= limit)
            return limit;
        previous = current;
    }
    return previous[b.length];
}
function oneOf(value, allowed, fallback, option) {
    if (value === undefined || value === null)
        return fallback;
    if (allowed.includes(value))
        return value;
    const hint = typeof value === 'string' ? closest(value, allowed) : undefined;
    const action = fallback === undefined ? 'It is ignored' : `Using "${fallback}"`;
    warn(`Unknown \`${option}\`: ${describe(value)}. ${action} (${hint ? `did you mean "${hint}"? ` : ''}options: ${allowed.join(', ')})`);
    return fallback;
}
/** Limit a number to a range, and use the fallback when there is none */
function clamp(value, min, max, fallback) {
    const number = value === undefined || value === null || value === '' ? NaN : Number(value);
    return Number.isNaN(number) ? fallback : Math.min(max, Math.max(min, number));
}
function toNumber(value, option, [min, max] = [-1e9, 1e9], fallback) {
    if (value === undefined || value === null)
        return fallback;
    const number = typeof value === 'number' ? value : typeof value === 'string' && value.trim() !== '' ? Number(value) : NaN;
    if (!Number.isFinite(number)) {
        warn(`Invalid \`${option}\`: ${describe(value)}. It should be a number${fallback === undefined ? ', so it is ignored' : `: using ${fallback}`}`);
        return fallback;
    }
    if (number < min || number > max) {
        const limited = Math.min(max, Math.max(min, number));
        // Limits which only exist to keep numbers sane are not worth mentioning
        const range = max >= 1e9 ? (min <= -1e9 ? 'a smaller number' : `${min} or more`) : min <= -1e9 ? `${max} or less` : `${min} to ${max}`;
        warn(`\`${option}\` should be ${range}: using ${limited} instead of ${number}`);
        return limited;
    }
    return number;
}
/** Read an on/off option. Everything but `undefined` and `null` is either on or off, as files cannot hold anything else */
const toBoolean = (value) => (value === undefined || value === null ? undefined : !!value && value !== 'false');

// Generated from types/index.d.ts by `npm run names`. Do not edit
/** Names of the options of each type, followed by the types of the options which have options themselves */
const OPTION_NAMES = {
    'AddSlideProps': ['masterName sectionTitle title'],
    'BackgroundProps': ['sizing path data color gradient pattern transparency type', { gradient: 'GradientProps', pattern: 'PatternProps' }],
    'BorderProps': ['type color pt'],
    'BulletProps': ['type characterCode color indent numberType numberStartAt'],
    'ChartAreaProps': ['border fill', { border: 'BorderProps', fill: 'ShapeFillProps' }],
    'ChartCatAxisProps': ['showCatAxisTitle catAxisTitle catAxisTitleColor catAxisTitleFontFace catAxisTitleFontSize catAxisTitleRotate catAxisHidden catAxisLabelColor catAxisLabelFontBold catAxisLabelFontFace catAxisLabelFontItalic catAxisLabelFontSize catAxisLabelFrequency catAxisLabelPos catAxisLabelRotate catAxisLineColor catAxisLineShow catAxisLineSize catAxisLineStyle catAxisMajorTickMark catAxisMinorTickMark catAxisMultiLevelLabels catAxisOrientation catAxisPosition catAxisCrossesAt catGridLine catMinorGridLine catLabelFormatCode catAxisBaseTimeUnit catAxisMajorTimeUnit catAxisMinorTimeUnit catAxisMajorUnit catAxisMinorUnit catAxisMaxVal catAxisMinVal', { catGridLine: 'ChartGridLine', catMinorGridLine: 'ChartGridLine' }],
    'ChartGridLine': ['color size style cap'],
    'ChartOptions': ['chartColors chartColorsOpacity invertedColors chartArea plotArea layout dataBorder displayBlanksAs lang placeholder shadow showTitle title titleAlign titleBold titleColor titleFontFace titleFontSize titlePos titleRotate showLegend legendColor legendFontFace legendFontSize legendPos showValue showLabel showSerName showPercent showLeaderLines dataLabelBkgrdColors dataLabelColor dataLabelFontBold dataLabelFontFace dataLabelFontItalic dataLabelFontSize dataLabelFormatCode dataLabelFormatScatter dataLabelPosition showDataTable dataTableFontSize dataTableFormatCode showDataTableHorzBorder showDataTableKeys showDataTableOutline showDataTableVertBorder barDir barGrouping barGapWidthPct barOverlapPct barGapDepthPct bar3DShape lineSize lineCap lineDash lineSmooth lineDataSymbol lineDataSymbolSize lineDataSymbolLineColor lineDataSymbolLineSize radarStyle firstSliceAng holeSize v3DPerspective v3DRAngAx v3DRotX v3DRotY catAxes valAxes secondaryCatAxis secondaryValAxis x y w h objectName altText decorative showCatAxisTitle catAxisTitle catAxisTitleColor catAxisTitleFontFace catAxisTitleFontSize catAxisTitleRotate catAxisHidden catAxisLabelColor catAxisLabelFontBold catAxisLabelFontFace catAxisLabelFontItalic catAxisLabelFontSize catAxisLabelFrequency catAxisLabelPos catAxisLabelRotate catAxisLineColor catAxisLineShow catAxisLineSize catAxisLineStyle catAxisMajorTickMark catAxisMinorTickMark catAxisMultiLevelLabels catAxisOrientation catAxisPosition catAxisCrossesAt catGridLine catMinorGridLine catLabelFormatCode catAxisBaseTimeUnit catAxisMajorTimeUnit catAxisMinorTimeUnit catAxisMajorUnit catAxisMinorUnit catAxisMaxVal catAxisMinVal showValAxisTitle valAxisTitle valAxisTitleColor valAxisTitleFontFace valAxisTitleFontSize valAxisTitleRotate valAxisHidden valAxisLabelColor valAxisLabelFontBold valAxisLabelFontFace valAxisLabelFontItalic valAxisLabelFontSize valAxisLabelFormatCode valAxisLabelPos valAxisLabelRotate valAxisLineColor valAxisLineShow valAxisLineSize valAxisLineStyle valAxisLogScaleBase valAxisMajorTickMark valAxisMinorTickMark valAxisMajorUnit valAxisMinorUnit valAxisMaxVal valAxisMinVal valAxisOrientation valAxisCrossesAt valAxisDisplayUnit valAxisDisplayUnitLabel valGridLine valMinorGridLine showSerAxisTitle serAxisTitle serAxisTitleColor serAxisTitleFontFace serAxisTitleFontSize serAxisTitleRotate serAxisHidden serAxisLabelColor serAxisLabelFontBold serAxisLabelFontFace serAxisLabelFontItalic serAxisLabelFontSize serAxisLabelFrequency serAxisLabelPos serAxisLineColor serAxisLineShow serAxisOrientation serGridLine serLabelFormatCode', { chartArea: 'ChartOptions.chartArea', plotArea: 'ChartAreaProps', layout: 'ChartOptions.layout', dataBorder: 'BorderProps', shadow: 'ShadowProps', titlePos: 'ChartOptions.titlePos', catAxes: 'ChartCatAxisProps', valAxes: 'ChartValAxisProps', catGridLine: 'ChartGridLine', catMinorGridLine: 'ChartGridLine', valGridLine: 'ChartGridLine', valMinorGridLine: 'ChartGridLine', serGridLine: 'ChartGridLine' }],
    'ChartOptions.chartArea': ['border fill roundedCorners', { border: 'BorderProps', fill: 'ShapeFillProps' }],
    'ChartOptions.layout': ['x y w h'],
    'ChartOptions.titlePos': ['x y'],
    'ChartSeries': ['name labels values sizes color pointColors dataLabels trendline', { trendline: 'TrendlineProps' }],
    'ChartValAxisProps': ['showValAxisTitle valAxisTitle valAxisTitleColor valAxisTitleFontFace valAxisTitleFontSize valAxisTitleRotate valAxisHidden valAxisLabelColor valAxisLabelFontBold valAxisLabelFontFace valAxisLabelFontItalic valAxisLabelFontSize valAxisLabelFormatCode valAxisLabelPos valAxisLabelRotate valAxisLineColor valAxisLineShow valAxisLineSize valAxisLineStyle valAxisLogScaleBase valAxisMajorTickMark valAxisMinorTickMark valAxisMajorUnit valAxisMinorUnit valAxisMaxVal valAxisMinVal valAxisOrientation valAxisCrossesAt valAxisDisplayUnit valAxisDisplayUnitLabel valGridLine valMinorGridLine', { valGridLine: 'ChartGridLine', valMinorGridLine: 'ChartGridLine' }],
    'ComboChart': ['type data options', { data: 'ChartSeries', options: 'ChartOptions' }],
    'ConnectorPoint': ['x y'],
    'ConnectorProps': ['from to type fromSide toSide line objectName altText decorative', { from: 'ConnectorPoint', to: 'ConnectorPoint', line: 'ShapeLineProps' }],
    'GradientProps': ['type angle stops', { stops: 'GradientStop' }],
    'GradientStop': ['color position transparency'],
    'GroupProps': ['rotate objectName altText decorative'],
    'HyperlinkProps': ['url slide action tooltip'],
    'ImageProps': ['hyperlink line placeholder rectRadius rounding shadow sizing shape transparency x y w h path data objectName altText decorative flipH flipV rotate', { hyperlink: 'HyperlinkProps', line: 'ShapeLineProps', shadow: 'ShadowProps', sizing: 'ImageProps.sizing' }],
    'ImageProps.sizing': ['type x y w h'],
    'LayoutProps': ['name width height'],
    'MediaProps': ['type cover extn link x y w h path data objectName altText decorative'],
    'PatternProps': ['type color background'],
    'PlaceholderProps': ['name type vert x line baseline subscript superscript charSpacing columns columnSpacing fill fit glow hyperlink isTextBox lineSpacing lineSpacingMultiple margin outline paraSpaceAfter paraSpaceBefore rectRadius rtlMode shadow shape textFill wrap y w h align valign bold italic underline strike color transparency highlight fontFace fontWeight fontSize breakLine softBreakBefore bullet indentLevel lang tabStops objectName altText decorative flipH flipV rotate', { line: 'ShapeLineProps', fill: 'ShapeFillProps', glow: 'TextGlowProps', hyperlink: 'HyperlinkProps', outline: 'PlaceholderProps.outline', shadow: 'ShadowProps', textFill: 'ShapeFillProps', underline: 'UnderlineProps', bullet: 'BulletProps', tabStops: 'PlaceholderProps.tabStops' }],
    'PlaceholderProps.outline': ['color size'],
    'PlaceholderProps.tabStops': ['position alignment'],
    'SectionProps': ['title order'],
    'ShadowProps': ['type color opacity blur offset angle rotateWithShape'],
    'ShapeFillProps': ['color gradient pattern transparency type', { gradient: 'GradientProps', pattern: 'PatternProps' }],
    'ShapeLineProps': ['width dashType beginArrowType endArrowType color gradient pattern transparency type', { gradient: 'GradientProps', pattern: 'PatternProps' }],
    'ShapeProps': ['angleRange arcThicknessRatio fill hyperlink line points svgPath viewBox rectRadius shadow x y w h objectName altText decorative flipH flipV rotate', { fill: 'ShapeFillProps', hyperlink: 'HyperlinkProps', line: 'ShapeLineProps', shadow: 'ShadowProps' }],
    'SlideMasterProps': ['title background margin objects slideNumber', { background: 'BackgroundProps', slideNumber: 'SlideNumberProps' }],
    'SlideNumberProps': ['margin x y w h align valign bold italic underline strike color transparency highlight fontFace fontWeight fontSize breakLine softBreakBefore bullet indentLevel lang tabStops', { underline: 'UnderlineProps', bullet: 'BulletProps', tabStops: 'PlaceholderProps.tabStops' }],
    'TableCell': ['text options', { text: 'TextProps', options: 'TableCellProps' }],
    'TableCellProps': ['border colspan rowspan fill hyperlink margin textDirection align valign bold italic underline strike color transparency highlight fontFace fontWeight fontSize breakLine softBreakBefore bullet indentLevel lang tabStops', { border: 'BorderProps', fill: 'ShapeFillProps', hyperlink: 'HyperlinkProps', underline: 'UnderlineProps', bullet: 'BulletProps', tabStops: 'PlaceholderProps.tabStops' }],
    'TableProps': ['border colW fill headerColumn headerRow margin placeholder rowH rtlMode textDirection x y w h align valign bold italic underline strike color transparency highlight fontFace fontWeight fontSize breakLine softBreakBefore bullet indentLevel lang tabStops objectName altText decorative autoPage autoPageCharWeight autoPageLineWeight autoPageRepeatHeader autoPageHeaderRows autoPageSlideStartY slideMargin', { border: 'BorderProps', fill: 'ShapeFillProps', underline: 'UnderlineProps', bullet: 'BulletProps', tabStops: 'PlaceholderProps.tabStops' }],
    'TableToSlidesProps': ['addImage addShape addTable addText masterSlideName border colW fill headerColumn headerRow margin placeholder rowH rtlMode textDirection x y w h align valign bold italic underline strike color transparency highlight fontFace fontWeight fontSize breakLine softBreakBefore bullet indentLevel lang tabStops objectName altText decorative autoPage autoPageCharWeight autoPageLineWeight autoPageRepeatHeader autoPageHeaderRows autoPageSlideStartY slideMargin', { addImage: 'ImageProps', addShape: 'TableToSlidesProps.addShape', addTable: 'TableToSlidesProps.addTable', addText: 'TableToSlidesProps.addText', border: 'BorderProps', fill: 'ShapeFillProps', underline: 'UnderlineProps', bullet: 'BulletProps', tabStops: 'PlaceholderProps.tabStops' }],
    'TableToSlidesProps.addShape': ['shapeName options', { options: 'ShapeProps' }],
    'TableToSlidesProps.addTable': ['rows options', { rows: 'TableCell', options: 'TableProps' }],
    'TableToSlidesProps.addText': ['text options', { text: 'TextProps', options: 'TextPropsOptions' }],
    'TextGlowProps': ['color opacity size'],
    'TextProps': ['text options', { options: 'TextPropsOptions' }],
    'TextPropsOptions': ['baseline subscript superscript charSpacing columns columnSpacing fill fit glow hyperlink isTextBox line lineSpacing lineSpacingMultiple margin outline paraSpaceAfter paraSpaceBefore placeholder rectRadius rtlMode shadow shape textFill vert wrap x y w h align valign bold italic underline strike color transparency highlight fontFace fontWeight fontSize breakLine softBreakBefore bullet indentLevel lang tabStops objectName altText decorative flipH flipV rotate', { fill: 'ShapeFillProps', glow: 'TextGlowProps', hyperlink: 'HyperlinkProps', line: 'ShapeLineProps', outline: 'PlaceholderProps.outline', shadow: 'ShadowProps', textFill: 'ShapeFillProps', underline: 'UnderlineProps', bullet: 'BulletProps', tabStops: 'PlaceholderProps.tabStops' }],
    'ThemeProps': ['headFontFace bodyFontFace name colors', { colors: 'ThemeProps.colors' }],
    'ThemeProps.colors': ['dark1 light1 dark2 light2 accent1 accent2 accent3 accent4 accent5 accent6 hyperlink followedHyperlink'],
    'TransitionProps': ['type direction speed duration morphBy advanceOnClick advanceAfter'],
    'TrendlineProps': ['type name color width dashType order period forward backward showEquation showRSquared'],
    'UnderlineProps': ['style color'],
    'WriteFileProps': ['fileName compression'],
    'WriteProps': ['outputType compression'],
};

/** Finds options which do not exist, as a typo like `fontsize` would otherwise be ignored without a word */
/** What options are called elsewhere (in lower case), and the names they could stand for here */
const SYNONYMS = new Map([
    ['width', ['w']], ['height', ['h']], ['left', ['x']], ['top', ['y']],
    ['opts', ['options']], ['option', ['options']], ['props', ['options']], ['style', ['options']],
    ['size', ['fontSize', 'w']], ['font', ['fontFace']], ['fontfamily', ['fontFace']], ['fontname', ['fontFace']], ['fontcolor', ['color']], ['textcolor', ['color']],
    ['fontweight', ['bold']], ['fontstyle', ['italic']], ['textalign', ['align']], ['halign', ['align']], ['verticalalign', ['valign']],
    ['backgroundcolor', ['fill', 'background']], ['bgcolor', ['fill', 'background']], ['bg', ['background', 'fill']], ['background', ['fill']], ['fillcolor', ['fill']],
    ['border', ['line']], ['stroke', ['line']], ['bordercolor', ['line', 'border']], ['borderwidth', ['line', 'border']],
    ['alt', ['altText']], ['description', ['altText']], ['name', ['objectName', 'title']], ['id', ['objectName']],
    ['link', ['hyperlink']], ['href', ['hyperlink', 'url']], ['url', ['hyperlink', 'path', 'link']], ['src', ['path']], ['source', ['path']], ['file', ['path', 'fileName']],
    ['rotation', ['rotate']], ['angle', ['rotate']], ['opacity', ['transparency']], ['alpha', ['transparency']], ['radius', ['rectRadius']],
    ['master', ['masterName']], ['layout', ['masterName']], ['section', ['sectionTitle']], ['filename', ['fileName']], ['type', ['outputType']],
    ['data', ['values']], ['value', ['values']], ['label', ['labels']], ['categories', ['labels']], ['colors', ['chartColors']], ['legend', ['showLegend']],
    ['header', ['headerRow']], ['colwidths', ['colW']], ['columnwidths', ['colW']], ['rowheight', ['rowH']],
    ['dk1', ['dark1']], ['tx1', ['dark1']], ['text1', ['dark1']], ['lt1', ['light1']], ['bg1', ['light1']], ['background1', ['light1']],
    ['dk2', ['dark2']], ['tx2', ['dark2']], ['text2', ['dark2']], ['lt2', ['light2']], ['bg2', ['light2']], ['background2', ['light2']],
    ['hlink', ['hyperlink']], ['folhlink', ['followedHyperlink']], ['headfont', ['headFontFace']], ['headingfont', ['headFontFace']], ['titlefont', ['headFontFace']], ['bodyfont', ['bodyFontFace']],
]);
/** @returns the name which was probably meant */
function getHint(key, names) {
    return SYNONYMS.get(key.toLowerCase())?.find(name => names.has(name)) ?? closest(key, names);
}
const namesByType = new Map();
function getNames(type) {
    let names = namesByType.get(type);
    if (!names)
        namesByType.set(type, names = new Set(OPTION_NAMES[type][0].split(' ')));
    return names;
}
/**
 * Warn about options which do not exist, at any depth
 * @param where - what the options belong to. EX: `addText()`
 * @param reported - warnings so far, as the cells of a table (for example) tend to have the same mistake
 */
function checkOptions(options, type, where, reported = new Set()) {
    if (!isPlainObject(options))
        return;
    const names = getNames(type);
    const nested = OPTION_NAMES[type][1];
    for (const key of Object.keys(options)) {
        if (!names.has(key)) {
            const hint = getHint(key, names);
            report(`${where}: unknown option \`${key}\`${hint ? `. Did you mean \`${hint}\`?` : ', which is ignored'}`, reported);
            continue;
        }
        const childType = nested?.[key];
        if (!childType)
            continue;
        const value = options[key];
        for (const item of Array.isArray(value) ? value.flat() : [value])
            checkOptions(item, childType, `${where} \`${key}\``, reported);
    }
}
/**
 * Check something which holds a text and its options, such as `{ text: 'Hello', options: { bold: true } }`.
 * Options next to the text, instead of in `options`, are a common mistake
 */
function checkTextItem(item, type, where, reported) {
    const optionNames = getNames(type === 'TableCell' ? 'TableCellProps' : 'TextPropsOptions');
    for (const key of Object.keys(item)) {
        if (key === 'text' || key === 'options')
            continue;
        const hint = optionNames.has(key) ? `. Put it in \`options\`: { text: …, options: { ${key}: ${describe(item[key])} } }` : ', which is ignored (only `text` and `options` are used)';
        report(`${where}: unknown option \`${key}\`${hint}`, reported);
    }
}
function report(message, reported) {
    if (reported.has(message))
        return;
    reported.add(message);
    warn(message);
}
/** Use the options when they are an object (or missing). Anything else is a mistake which is better found right away */
function toOptions(options, where) {
    if (options === undefined || options === null)
        return {};
    if (typeof options !== 'object' || Array.isArray(options))
        throw new Error(`${where}: options should be an object like \`{ … }\`, not ${describe(options)}`);
    return options;
}

/** English Metric Units per inch, the unit of every position and size in OOXML */
const EMU = 914400;
/** EMU per point */
const ONEPT = 12700;
/** Nothing in a presentation is further away than this (inches), and files cannot hold much larger numbers */
const MAX_INCHES = 100000;
/** Largest margin (points, or inches for the ones of slides) */
const MAX_MARGIN = 4000;
const inchToEmu = (inches) => Math.round(Number(inches) * EMU);
const pointsToEmu = (points) => Math.round((Number(points) || 0) * ONEPT);
/** Font sizes are measured in hundredths of a point */
const fontSizeToXml = (points) => Math.round(points * 100);
/** Percentages are measured in thousandths of a percent */
const percentToXml = (percent) => Math.round(percent * 1000);
/** Turn any angle into one from 0 up to (but not including) 360 degrees */
function wrapDegrees(degrees) {
    const angle = Number(degrees);
    return Number.isFinite(angle) ? ((angle % 360) + 360) % 360 : 0;
}
/** Angles are measured in 60,000ths of a degree */
function degreesToXml(degrees) {
    const angle = Number(degrees);
    if (!Number.isFinite(angle))
        return 0;
    return Math.round((Math.abs(angle) > 360 ? angle % 360 : angle) * 60000);
}
function isFiniteNumber(value) {
    return typeof value === 'number' && Number.isFinite(value);
}
/** Read inches (`1.5`, or `'1.5'`) or a percentage (`'50%'`). Units such as `'100px'` are not understood, so they are not a coordinate */
function readCoord(value) {
    if (typeof value === 'number')
        return Number.isFinite(value) && Math.abs(value) <= MAX_INCHES ? { number: value, isPercent: false } : undefined;
    if (typeof value !== 'string')
        return undefined;
    const text = value.trim();
    const isPercent = text.endsWith('%');
    const digits = isPercent ? text.slice(0, -1).trim() : text;
    const number = digits === '' ? NaN : Number(digits);
    return Number.isFinite(number) && Math.abs(number) <= MAX_INCHES ? { number, isPercent } : undefined;
}
const isCoord = (value) => readCoord(value) !== undefined;
const COORD_HINT = 'Use inches (1.5) or a percentage of the slide (\'50%\')';
/**
 * Convert a coordinate to EMU
 * @param value - inches (`1.5`) or percentage of the slide (`'50%'`)
 * @param axis - percentages refer to the slide width (X) or height (Y)
 * @param fallback - inches used when there is no value
 */
function coordToEmu(value, axis, layout, fallback = 0) {
    if (value === undefined || value === null)
        return inchToEmu(fallback);
    const coord = readCoord(value);
    if (!coord)
        throw new Error(`Invalid position or size: ${describe(value)}. ${COORD_HINT}`);
    return coord.isPercent ? Math.round((coord.number / 100) * (axis === 'X' ? layout.width : layout.height)) : inchToEmu(coord.number);
}
/** Convert a margin to its four sides (top, right, bottom, left) */
function toSides(margin, fallback) {
    const limit = (value) => Math.min(MAX_MARGIN, Math.max(-MAX_MARGIN, Number(value) || 0));
    if (isFiniteNumber(margin))
        return [limit(margin), limit(margin), limit(margin), limit(margin)];
    if (Array.isArray(margin))
        return [0, 1, 2, 3].map(side => limit(margin[side]));
    return fallback;
}

/**
 * Validates chart data and options, and applies defaults, so the code generating XML only has to deal with valid input
 */
const isXY = (type) => type === 'scatter' || type === 'bubble' || type === 'bubble3D';
const isPie = (type) => type === 'pie' || type === 'doughnut';
const isStacked = ({ barGrouping }) => barGrouping === 'stacked' || barGrouping === 'percentStacked';
const CHART_NAMES = ['area', 'bar', 'bar3D', 'bubble', 'bubble3D', 'doughnut', 'line', 'pie', 'radar', 'scatter'];
const COMBO_TYPES = ['area', 'bar', 'line'];
/** Types of charts which can show their values in a table below them */
const DATA_TABLE_TYPES = ['area', 'bar', 'bar3D', 'line'];
/** What these charts are called elsewhere */
const CHART_ALIASES = new Map([['column', 'bar'], ['donut', 'doughnut'], ['bar3d', 'bar3D'], ['bubble3d', 'bubble3D']]);
const SERIES_EXAMPLE = 'Ex: `[{ name: \'Sales\', labels: [\'Q1\', \'Q2\'], values: [10, 20] }]`';
/** Excel does not chart more values than this per series */
const MAX_VALUES = 32000;
/** Excel has this limit as well */
const MAX_SERIES = 255;
/** Every series repeats the categories, so the size of a chart is the number of series times the number of categories */
const MAX_POINTS$1 = 1000000;
/** Levels of labels, such as months within quarters within years */
const MAX_LABEL_LEVELS = 8;
function toChartName(type) {
    if (CHART_NAMES.includes(type))
        return type;
    const name = typeof type === 'string' ? CHART_ALIASES.get(type.toLowerCase()) ?? CHART_NAMES.find(item => item.toLowerCase() === type.toLowerCase()) : undefined;
    if (name)
        return name;
    const hint = typeof type === 'string' ? closest(type, CHART_NAMES) : undefined;
    throw new Error(`Unknown chart type: ${describe(type)}.${hint ? ` Did you mean "${hint}"?` : ''} Use one of \`pptx.ChartType\`: ${CHART_NAMES.join(', ')}`);
}
function normalizeChart(type, data, options, layout) {
    const isCombo = Array.isArray(type);
    const reported = new Set();
    const charts = (isCombo ? type : [{ type, data }]).map((chart, idx) => {
        if (!isPlainObject(chart))
            throw new Error(`addChart(): chart ${idx + 1} of the combo chart should be an object like \`{ type: 'bar', data: [...] }\`, not ${describe(chart)}`);
        if (isCombo)
            checkOptions(chart, 'ComboChart', 'addChart() combo chart', reported);
        const chartType = toChartName(chart.type);
        if (isCombo && !COMBO_TYPES.includes(chartType))
            throw new Error(`Combo charts can consist of: ${COMBO_TYPES.join(', ')} (and not: ${chartType})`);
        if (!Array.isArray(chart.data) || chart.data.length === 0)
            throw new Error(`addChart() requires an array with at least one series. ${SERIES_EXAMPLE}`);
        if (chart.options !== undefined && chart.options !== null && !isPlainObject(chart.options))
            throw new Error(`addChart(): \`options\` of chart ${idx + 1} of the combo chart should be an object like \`{ secondaryValAxis: true }\`, not ${describe(chart.options)}`);
        chart.data.forEach((series, seriesIdx) => {
            if (!isPlainObject(series))
                throw new Error(`addChart(): series ${seriesIdx + 1} should be an object, not ${describe(series)}. ${SERIES_EXAMPLE}`);
            checkOptions(series, 'ChartSeries', 'addChart() series', reported);
        });
        return { type: chartType, data: chart.data, options: chart.options };
    });
    if (charts.length === 0)
        throw new Error('addChart(): a combo chart requires at least one chart. Ex: `[{ type: \'bar\', data: [...] }, { type: \'line\', data: [...], options: { secondaryValAxis: true } }]`');
    const chartType = isCombo ? 'combo' : charts[0].type;
    const allSeries = charts.flatMap(chart => chart.data);
    if (allSeries.length > MAX_SERIES)
        throw new Error(`addChart(): a chart cannot have more than ${MAX_SERIES} series, and this one has ${allSeries.length}`);
    // The first series of these charts holds the X values
    const xSeries = isXY(chartType) ? allSeries[0] : undefined;
    if (xSeries && !Array.isArray(xSeries.values) && !ArrayBuffer.isView(xSeries.values)) {
        throw new Error(`addChart(): the first series of a ${chartType} chart holds the X values, so it requires \`values\`. Ex: \`[{ name: 'X', values: [1, 2, 3] }, { name: 'Y', values: [5, 3, 8] }]\``);
    }
    const normalizedOptions = normalizeOptions(chartType, options);
    // The categories are shared, so the format of one part is the format of all
    const catLabelFormatCode = normalizedOptions.catLabelFormatCode ?? charts.map(chart => chart.options?.catLabelFormatCode).find(code => typeof code === 'string');
    const { categories, isDateAxis } = xSeries ? { categories: [], isDateAxis: false } : getCategories(allSeries, { ...normalizedOptions, catLabelFormatCode });
    const longest = Math.max(categories[0]?.length ?? 0, ...allSeries.map(series => (Array.isArray(series.values) || ArrayBuffer.isView(series.values) ? series.values.length : 0)));
    if (allSeries.length * longest > MAX_POINTS$1) {
        throw new Error(`addChart(): a chart cannot have more than ${MAX_POINTS$1} values, and this one has ${allSeries.length} series of ${longest}. Use fewer series, or fewer values and labels`);
    }
    // NOTE: Charts which are not combined have nothing to tell the axes apart, so there is only one
    if (!isCombo && (normalizedOptions.secondaryValAxis || normalizedOptions.secondaryCatAxis)) {
        warn('`secondaryValAxis` and `secondaryCatAxis` are for the parts of a combo chart, so they are ignored. Ex: `slide.addChart([{ type: \'bar\', data }, { type: \'line\', data, options: { secondaryValAxis: true } }])`');
        Object.assign(normalizedOptions, { secondaryValAxis: false, secondaryCatAxis: false });
    }
    let index = 0;
    const parts = charts.map((chart) => {
        // NOTE: Every option can be set for the chart as a whole, as well as for one of its parts
        const ownOptions = isCombo ? sanitizeOptions(clone(chart.options ?? {})) : {};
        // A part on the secondary axes has a scale of its own, so what is set for the chart as a whole is not its scale
        const shared = isCombo && usesOwnAxes(chart.options) ? Object.fromEntries(Object.entries(options ?? {}).filter(([key]) => !OWN_AXIS_OPTIONS.includes(key))) : options;
        const partOptions = isCombo ? normalizeOptions(chart.type, { ...shared, ...withoutUndefined(chart.options) }) : normalizedOptions;
        // The parts of a combo chart continue with the next color, unless they have their own
        const hasOwnColors = !isCombo || !!chart.options?.chartColors;
        const series = chart.data.slice(xSeries ? 1 : 0).map((item, idx) => {
            const color = item.color ?? partOptions.chartColors[(hasOwnColors ? idx : index) % partOptions.chartColors.length];
            return normalizeSeries(item, index++, color, chart.type);
        });
        return { type: chart.type, series, options: partOptions, ownOptions, hasOwnColors };
    });
    if (index === 0)
        throw new Error('addChart(): scatter and bubble charts require a series with X values, followed by at least one with Y values. Ex: `[{ name: \'X\', values: [1, 2, 3] }, { name: \'Y\', values: [5, 3, 8] }]`');
    // A chart of which every part uses the secondary axes has no use for two sets of them
    if (isCombo && parts.every(part => part.options.secondaryValAxis || part.options.secondaryCatAxis)) {
        warn('Every part of the combo chart uses a secondary axis, so they all use the primary one instead. Leave `secondaryValAxis` out for one of them');
        for (const part of parts)
            Object.assign(part.options, { secondaryValAxis: false, secondaryCatAxis: false });
    }
    if (normalizedOptions.showDataTable && !parts.every(part => DATA_TABLE_TYPES.includes(part.type))) {
        warn(`\`showDataTable\` is for area, bar and line charts, so it is ignored for this ${chartType} chart`);
        normalizedOptions.showDataTable = false;
    }
    if (chartType === 'pie' && parts[0].series.length > 1)
        warn(`A pie chart shows one series, so only "${parts[0].series[0].name}" is used. A \`doughnut\` chart has a ring for each of them`);
    const xValues = normalizeValues(xSeries?.values, 'values');
    if (xSeries) {
        // A point needs an X value, so what comes after the last one cannot be drawn
        const longer = parts.flatMap(part => part.series).find(series => series.values.length > xValues.length);
        if (longer)
            warn(`Series "${longer.name}" has ${longer.values.length} values, but the first series, which has the X values, has ${xValues.length}. Only the first ${xValues.length} are shown`);
    }
    return {
        type: chartType,
        parts,
        categories,
        isDateAxis,
        xValues,
        xName: String(xSeries?.name || 'X-Values'),
        options: normalizedOptions,
        width: Math.abs(coordToEmu(options?.w ?? '50%', 'X', layout)) / EMU,
        height: Math.abs(coordToEmu(options?.h ?? '50%', 'Y', layout)) / EMU,
    };
}
const usesOwnAxes = (options) => !!(options?.secondaryValAxis || options?.secondaryCatAxis);
/**
 * Options which belong to one axis. The secondary axis measures something else than the primary one,
 * so it only takes these from the part of the chart which uses it, or from the 2nd item of `valAxes` and `catAxes`
 */
const OWN_AXIS_OPTIONS = [
    'catAxisCrossesAt', 'catAxisMaxVal', 'catAxisMinVal', 'catAxisTitle', 'showCatAxisTitle',
    'valAxisCrossesAt', 'valAxisDisplayUnit', 'valAxisDisplayUnitLabel', 'valAxisLabelFormatCode', 'valAxisLogScaleBase', 'valAxisMajorUnit', 'valAxisMaxVal', 'valAxisMinorUnit', 'valAxisMinVal', 'valAxisTitle', 'showValAxisTitle',
];
const withoutUndefined = (options) => Object.fromEntries(Object.entries(options ?? {}).filter(([, value]) => value !== undefined && value !== null));
/** Make sure that a list is one, as anything else having a `length` could ask for a billion values */
function toList(list, option) {
    if (list === undefined || list === null)
        return undefined;
    const items = ArrayBuffer.isView(list) && !(list instanceof DataView) ? Array.from(list) : list;
    if (!Array.isArray(items))
        throw new Error(`addChart(): \`${option}\` of a series should be an array, not ${describe(list)}. ${SERIES_EXAMPLE}`);
    if (items.length > MAX_VALUES)
        throw new Error(`addChart(): \`${option}\` of a series has ${items.length} items, which is more than the ${MAX_VALUES} a chart can show`);
    return items;
}
function normalizeSeries(series, index, color, type) {
    const name = series.name === undefined || series.name === null ? `Series ${index + 1}` : String(series.name);
    if (!Array.isArray(series.values) && !ArrayBuffer.isView(series.values)) {
        throw new Error(`addChart(): series "${name}" requires \`values\`: an array of numbers. ${SERIES_EXAMPLE}`);
    }
    const values = normalizeValues(series.values, 'values');
    const labels = toList(series.labels, 'labels') ?? [];
    const innerLabels = Array.isArray(labels[0]) ? labels[0] : labels;
    const isBubble = type === 'bubble' || type === 'bubble3D';
    return {
        index,
        name,
        values,
        // Bubbles without a size are all the same
        sizes: series.sizes === undefined || series.sizes === null ? (isBubble ? values.map(value => (value === null ? null : 1)) : []) : normalizeValues(series.sizes, 'sizes'),
        color,
        hasOwnColor: series.color !== undefined && series.color !== null,
        // NOTE: There is nothing to color or label past the last value
        pointColors: toList(series.pointColors, 'pointColors')?.slice(0, values.length),
        labels: innerLabels.map(String),
        dataLabels: toList(series.dataLabels, 'dataLabels')?.slice(0, values.length).map(label => (label === null || label === undefined ? null : String(label))),
        trendline: typeof series.trendline === 'string' ? { type: series.trendline } : clone(series.trendline),
    };
}
function normalizeValues(values, option) {
    return (toList(values, option) ?? []).map(value => {
        if (value === null || value === undefined || value === '')
            return null;
        const number = typeof value === 'number' || typeof value === 'string' ? Number(value) : NaN;
        if (!Number.isFinite(number))
            throw new Error(`Invalid chart value: ${describe(value)}. Use numbers, or \`null\` for gaps`);
        return number;
    });
}
// Dates ============================================================================================
const MS_PER_DAY = 86400000;
/** Excel counts days from here */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30);
/** 1 March 1900 and 31 December 9999 */
const [FIRST_SERIAL, LAST_SERIAL] = [61, 2958465];
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/;
/**
 * Convert a date to the number Excel uses for it
 * @returns `undefined` when it is not a date
 */
function toExcelDate(value) {
    if (value instanceof Date) {
        if (Number.isNaN(value.getTime()))
            return undefined;
        // A date without a time was either made from text (which is midnight in UTC), or from numbers (midnight in the local time zone)
        return toSerial(toWallClock(value));
    }
    // Text is the date as written, whatever the time zone
    const match = typeof value === 'string' ? ISO_DATE.exec(value.trim()) : null;
    if (!match)
        return undefined;
    const [year, month, day, hours, minutes, seconds] = match.slice(1).map(part => Number(part ?? 0));
    const date = new Date(Date.UTC(year, month - 1, day, hours, minutes, seconds));
    // There is no 31st of June
    if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day)
        return undefined;
    return toSerial(date.getTime());
}
/**
 * The moment at which UTC shows what the clock of the caller showed.
 * A date without a time was either made from text (which is midnight in UTC), or from numbers (midnight in the local time zone)
 */
function toWallClock(date) {
    const isUtcDate = date.getTime() % MS_PER_DAY === 0;
    return date.getTime() - (isUtcDate ? 0 : date.getTimezoneOffset() * 60000);
}
/** Excel has no dates before 1900 (and counts a day too many in its first two months) or after 9999 */
function toSerial(time) {
    const serial = (time - EXCEL_EPOCH) / MS_PER_DAY;
    return serial >= FIRST_SERIAL && serial < LAST_SERIAL + 1 ? serial : undefined;
}
/**
 * @returns the labels of the first series having any. Without labels, categories are numbered (like PowerPoint does)
 */
function getCategories(allSeries, options) {
    const count = Math.max(0, ...allSeries.map(series => (Array.isArray(series.values) || ArrayBuffer.isView(series.values) ? series.values.length : 0)));
    const labels = toList(allSeries.find(series => Array.isArray(series.labels) && series.labels.length > 0)?.labels, 'labels');
    if (!labels)
        return { categories: [Array.from({ length: Math.min(count, MAX_VALUES) }, (_, idx) => idx + 1)], isDateAxis: false };
    if (Array.isArray(labels[0]) && labels.length > MAX_LABEL_LEVELS)
        throw new Error(`addChart(): \`labels\` has ${labels.length} levels, which is more than the ${MAX_LABEL_LEVELS} a chart can show`);
    const levels = (Array.isArray(labels[0]) ? labels.map(level => toList(level, 'labels') ?? []) : [labels]);
    const length = Math.min(MAX_VALUES, Math.max(count, ...levels.map(level => level.length)));
    // Dates and numbers can be spread along the axis by their value, which is what a number format asks for
    const hasFormat = options.catLabelFormatCode !== undefined && options.catLabelFormatCode !== null;
    if (levels.length === 1) {
        const dates = levels[0].slice(0, length).map(label => (typeof label === 'number' && Number.isFinite(label) && hasFormat ? label : toExcelDate(label)));
        const hasDates = levels[0].every(label => label instanceof Date);
        if ((hasDates || hasFormat) && dates.every(date => date !== undefined)) {
            return { categories: [Array.from({ length }, (_, idx) => dates[idx] ?? '')], isDateAxis: true };
        }
        const other = describe(levels[0].find((_, idx) => dates[idx] === undefined));
        if (hasFormat)
            warn(`\`catLabelFormatCode\` is for categories which are dates or numbers, such as '2026-01-31' or \`new Date(2026, 0, 31)\`. It is ignored, as ${other} is neither`);
        else if (levels[0].some(label => label instanceof Date))
            warn(`Dates as \`labels\` are spread along a time scale when all labels are dates from 1900 to 9999. They are shown as text, as ${other} is not`);
    }
    else if (hasFormat) {
        warn('`catLabelFormatCode` is for categories which are dates or numbers, so it is ignored for `labels` with several levels');
    }
    const toLabel = (label) => {
        if (label === undefined || label === null)
            return '';
        // The day as the caller sees it, which is not the day in UTC for everyone
        if (label instanceof Date) {
            if (Number.isNaN(label.getTime()))
                return '';
            const shown = new Date(toWallClock(label));
            return [shown.getUTCFullYear(), shown.getUTCMonth() + 1, shown.getUTCDate()].map(part => String(part).padStart(2, '0')).join('-');
        }
        return typeof label === 'number' && Number.isFinite(label) ? label : String(label);
    };
    return { categories: levels.map(level => Array.from({ length }, (_, idx) => toLabel(level[idx]))), isDateAxis: false };
}
// Options ==========================================================================================
const FONT_SIZE = [1, 4000];
const ANGLE = [-360, 360];
const LINE = [0, 1584];
const SCALE = [-1e15, 1e15];
/** Options which are numbers, with their smallest and largest value */
const NUMBERS = [
    ['titleFontSize legendFontSize dataLabelFontSize dataTableFontSize catAxisLabelFontSize valAxisLabelFontSize serAxisLabelFontSize catAxisTitleFontSize valAxisTitleFontSize serAxisTitleFontSize', FONT_SIZE],
    ['titleRotate catAxisLabelRotate valAxisLabelRotate catAxisTitleRotate valAxisTitleRotate serAxisTitleRotate', ANGLE],
    ['catAxisLineSize valAxisLineSize lineSize lineDataSymbolLineSize', LINE],
    ['catAxisMaxVal catAxisMinVal valAxisMaxVal valAxisMinVal', SCALE],
    ['catAxisMajorUnit catAxisMinorUnit valAxisMajorUnit valAxisMinorUnit', [0, 1e15]],
    ['catAxisLabelFrequency serAxisLabelFrequency', [1, 32767]],
    ['valAxisLogScaleBase', [2, 1000]],
    ['chartColorsOpacity', [0, 100]],
    ['barOverlapPct', [-100, 100]],
    ['holeSize', [1, 90]],
    ['firstSliceAng', ANGLE],
];
const TICK_MARKS$1 = ['none', 'inside', 'outside', 'cross'];
const LABEL_POSITIONS = ['none', 'low', 'high', 'nextTo'];
const ORIENTATIONS$1 = ['minMax', 'maxMin'];
/** Options with a fixed set of values */
const CHOICES = [
    ['catAxisMajorTickMark catAxisMinorTickMark valAxisMajorTickMark valAxisMinorTickMark', TICK_MARKS$1],
    ['catAxisLabelPos valAxisLabelPos serAxisLabelPos', LABEL_POSITIONS],
    ['catAxisOrientation valAxisOrientation serAxisOrientation', ORIENTATIONS$1],
    ['catAxisPosition', ['between', 'onTick']],
    ['valAxisDisplayUnit', ['billions', 'hundredMillions', 'hundreds', 'hundredThousands', 'millions', 'tenMillions', 'tenThousands', 'thousands', 'trillions']],
    ['titleAlign', ['left', 'center', 'right']],
    ['dataLabelFormatScatter', ['custom', 'customXY', 'XY']],
    ['lineCap', ['flat', 'round', 'square']],
];
const CROSSES = ['autoZero', 'min', 'max'];
/** Remove the options which cannot be written to a file, and say so */
function sanitizeOptions(options) {
    const opts = options;
    const set = (name, value) => {
        if (value === undefined)
            Reflect.deleteProperty(opts, name);
        else
            opts[name] = value;
    };
    for (const [names, range] of NUMBERS)
        for (const name of names.split(' '))
            if (name in opts)
                set(name, toNumber(opts[name], name, range));
    for (const [names, values] of CHOICES)
        for (const name of names.split(' '))
            if (name in opts)
                set(name, oneOf(opts[name], values, undefined, name));
    for (const name of ['catAxisCrossesAt', 'valAxisCrossesAt']) {
        if (name in opts && !CROSSES.includes(opts[name]))
            set(name, toNumber(opts[name], name, SCALE));
    }
    // Names of fonts and number formats are text
    for (const name of Object.keys(opts)) {
        if (/(FontFace|FormatCode)$/.test(name) && opts[name] !== undefined && opts[name] !== null && typeof opts[name] !== 'string') {
            warn(`\`${name}\` should be text, not ${describe(opts[name])}. It is ignored`);
            set(name, undefined);
        }
    }
    for (const name of ['catAxisMajorUnit', 'catAxisMinorUnit', 'valAxisMajorUnit', 'valAxisMinorUnit'])
        if (opts[name] === 0)
            set(name, undefined);
    return checkAxisRanges(options);
}
/** An axis which starts above its end shows nothing, so such a start and end are removed */
function checkAxisRanges(options) {
    for (const axis of ['catAxis', 'valAxis']) {
        const [min, max] = [options[`${axis}MinVal`], options[`${axis}MaxVal`]];
        if (typeof min === 'number' && typeof max === 'number' && min >= max) {
            warn(`\`${axis}MinVal\` (${min}) should be less than \`${axis}MaxVal\` (${max}). Both are ignored`);
            Reflect.deleteProperty(options, `${axis}MinVal`);
            Reflect.deleteProperty(options, `${axis}MaxVal`);
        }
    }
    return options;
}
function normalizeOptions(type, options = {}) {
    const opts = sanitizeOptions(clone(options ?? {}));
    const defaultGridLine = type === 'scatter' ? { color: 'D9D9D9', size: 1 } : { style: 'none' };
    const barGrouping = normalizeGrouping(type, opts);
    const dataBorder = opts.dataBorder && completeBorder(opts.dataBorder, { color: 'F9F9F9', pt: 0.75 });
    const chartColors = Array.isArray(opts.chartColors) && opts.chartColors.length > 0 ? opts.chartColors : undefined;
    if (opts.chartColors !== undefined && opts.chartColors !== null && !chartColors)
        warn(`\`chartColors\` should be an array of colors, such as ['2F6FED', '12A594'], not ${describe(opts.chartColors)}. Using the default colors`);
    const axisList = (list, name) => {
        if (list === undefined || list === null)
            return undefined;
        if (Array.isArray(list))
            return list.map(item => (isPlainObject(item) ? sanitizeOptions(item) : {}));
        warn(`\`${name}\` should be an array with the options of the primary and the secondary axis, not ${describe(list)}. It is ignored`);
        return undefined;
    };
    return {
        ...opts,
        barGrouping,
        barDir: oneOf(opts.barDir, ['col', 'bar'], 'col', 'barDir'),
        barGapDepthPct: clamp(opts.barGapDepthPct, 0, 500, 150),
        barGapWidthPct: clamp(opts.barGapWidthPct, 0, 500, isStacked({ barGrouping }) ? 50 : 150),
        bar3DShape: oneOf(opts.bar3DShape, ['box', 'cone', 'coneToMax', 'cylinder', 'pyramid', 'pyramidToMax'], 'box', 'bar3DShape'),
        catAxes: axisList(opts.catAxes, 'catAxes'),
        catGridLine: opts.catGridLine ?? defaultGridLine,
        chartColors: chartColors ?? (isPie(type) ? PIE_COLORS : CHART_COLORS),
        chartArea: opts.chartArea && { ...opts.chartArea, border: opts.chartArea.border && completeBorder(opts.chartArea.border) },
        dataBorder,
        dataLabelPosition: normalizeLabelPosition(type, { ...opts, barGrouping }),
        // NOTE: A `null` is a gap, as it is in PowerPoint
        displayBlanksAs: oneOf(opts.displayBlanksAs, ['gap', 'span', 'zero'], 'gap', 'displayBlanksAs'),
        legendPos: oneOf(opts.legendPos, ['b', 'l', 'r', 't', 'tr'], 'r', 'legendPos'),
        lineDataSymbol: oneOf(opts.lineDataSymbol, ['circle', 'dash', 'diamond', 'dot', 'none', 'plus', 'square', 'star', 'triangle', 'x'], 'circle', 'lineDataSymbol'),
        lineDataSymbolLineSize: opts.lineDataSymbolLineSize ?? 0.75,
        lineDataSymbolSize: Math.round(clamp(opts.lineDataSymbolSize, 2, 72, 6)),
        // The points of a scatter chart are not in any order, so a line between them is only drawn when asked for
        lineSize: opts.lineSize ?? (type === 'scatter' && opts.lineDataSymbol !== 'none' && !opts.lineSmooth && !(Array.isArray(opts.lineDash) && opts.lineDash.length > 0) ? 0 : 2),
        plotArea: opts.plotArea && { ...opts.plotArea, border: opts.plotArea.border && completeBorder(opts.plotArea.border) },
        radarStyle: oneOf(opts.radarStyle, ['standard', 'marker', 'filled'], 'standard', 'radarStyle'),
        serGridLine: opts.serGridLine ?? defaultGridLine,
        // Whoever gives a title or the position of the legend, wants to see it
        showLegend: opts.showLegend ?? (opts.legendPos !== undefined && opts.legendPos !== null),
        showTitle: opts.showTitle ?? (opts.title !== undefined && opts.title !== null && opts.title !== ''),
        valAxes: axisList(opts.valAxes, 'valAxes'),
        valGridLine: opts.valGridLine ?? (type === 'scatter' ? defaultGridLine : {}),
        v3DPerspective: Math.round(clamp(opts.v3DPerspective, 0, 240, 30)),
        v3DRotX: Math.round(clamp(opts.v3DRotX, -90, 90, 30)),
        v3DRotY: Math.round(clamp(opts.v3DRotY, 0, 360, 30)),
    };
}
function completeBorder(border, defaults = { color: '363636', pt: 1 }) {
    return { ...border, color: border.color ?? defaults.color, pt: toNumber(border.pt, 'border.pt', LINE, defaults.pt) };
}
function normalizeGrouping(type, { barGrouping }) {
    switch (type) {
        case 'area':
            return oneOf(barGrouping === 'clustered' ? undefined : barGrouping, ['standard', 'stacked', 'percentStacked'], 'standard', 'barGrouping');
        case 'bar':
            return oneOf(barGrouping === 'standard' ? undefined : barGrouping, ['clustered', 'stacked', 'percentStacked'], 'clustered', 'barGrouping');
        case 'line':
            return oneOf(barGrouping === 'clustered' ? undefined : barGrouping, ['standard', 'stacked', 'percentStacked'], 'standard', 'barGrouping');
        case 'bar3D':
            return oneOf(barGrouping, ['clustered', 'stacked', 'percentStacked', 'standard'], 'standard', 'barGrouping');
        default:
            return undefined;
    }
}
/**
 * IMPORTANT: PowerPoint refuses to open files having a position which is not valid for the type of chart
 * @see https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e2b1697c-7adc-463d-9081-3daef72f656f
 */
function normalizeLabelPosition(type, options) {
    const allowed = new Map([
        ['bar', isStacked(options) ? ['ctr', 'inBase', 'inEnd'] : ['ctr', 'inBase', 'inEnd', 'outEnd']],
        ['bubble', ['b', 'ctr', 'l', 'r', 't']],
        ['bubble3D', ['b', 'ctr', 'l', 'r', 't']],
        ['line', ['b', 'ctr', 'l', 'r', 't']],
        ['pie', ['bestFit', 'ctr', 'inEnd', 'outEnd']],
        ['scatter', ['b', 'ctr', 'l', 'r', 't']],
    ]).get(type);
    const position = options.dataLabelPosition;
    if (position === undefined || position === null)
        return undefined;
    // Every part of a combo chart checks this for itself, as what is possible depends on its type
    if (allowed?.includes(position) || type === 'combo')
        return position;
    warn(`\`dataLabelPosition\` "${String(position)}" is not available for ${isStacked(options) ? 'stacked ' : ''}${type} charts, so it is ignored${allowed ? ` (options: ${allowed.join(', ')})` : ''}`);
    return undefined;
}

/**
 * Creates the Excel workbook embedded in every chart, which PowerPoint opens for "Edit Data".
 * Chart XML refers to the cells of this workbook, so both use the same columns
 */
/** @example 1 = 'A', 27 = 'AA' */
function columnName(column) {
    let name = '';
    for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26))
        name = String.fromCharCode(65 + ((rest - 1) % 26)) + name;
    return name;
}
/** Columns used by a series (1 is the first). The ones before hold the categories or X values */
function seriesColumns(chart, series) {
    if (chart.type === 'bubble' || chart.type === 'bubble3D')
        return { values: 2 + series.index * 2, sizes: 3 + series.index * 2 };
    const values = (isXY(chart.type) ? 1 : chart.categories.length) + series.index + 1;
    return { values, sizes: values };
}
/** @example cellRange(2, 5) // Sheet1!$B$2:$B$6 */
function cellRange(column, count, lastColumn = column) {
    return `Sheet1!$${columnName(column)}$2:$${columnName(lastColumn)}$${Math.max(count, 1) + 1}`;
}
const headerCell = (column) => `Sheet1!$${columnName(column)}$1`;
/** Arrange the data in columns, each starting with its header */
function getColumns(chart) {
    const series = chart.parts.flatMap(part => part.series);
    if (isXY(chart.type)) {
        const hasSizes = chart.type !== 'scatter';
        return [[chart.xName, ...chart.xValues], ...series.flatMap(item => [[item.name, ...item.values], ...(hasSizes ? [[`Size ${item.index + 1}`, ...item.sizes]] : [])])];
    }
    // The outermost level comes first
    return [...chart.categories.map(level => ['', ...level]).reverse(), ...series.map(item => [item.name, ...item.values])];
}
/** @param dateColumn - position of the column holding dates (if any), which are numbers shown as a date */
function sheetXml(columns, dateColumn = -1) {
    const rowCount = Math.max(...columns.map(column => column.length));
    const rows = Array.from({ length: rowCount }, (_, row) => {
        const cells = columns.map((column, idx) => {
            const cell = column[row] ?? '';
            const ref = `${columnName(idx + 1)}${row + 1}`;
            if (cell === '')
                return '';
            if (typeof cell === 'number')
                return el('c', { r: ref, s: idx === dateColumn ? DATE_STYLE : undefined }, `<v>${cell}</v>`);
            // Excel removes spaces around text, unless told otherwise
            const text = String(cell);
            return el('c', { r: ref, t: 'inlineStr' }, el('is', null, textEl('t', text, { 'xml:space': text.trim() === text ? undefined : 'preserve' })));
        });
        return el('row', { r: row + 1 }, cells);
    });
    return el('worksheet', { xmlns: NS.x }, el('dimension', { ref: `A1:${columnName(columns.length)}${rowCount}` }), '<sheetFormatPr defaultRowHeight="15"/>', el('cols', null, el('col', { min: 1, max: columns.length, width: 14, customWidth: 1 })), '<sheetData>', rows, '</sheetData>');
}
/** Position of the style for dates in `cellXfs` */
const DATE_STYLE = 1;
const OFFICE_RELS = NS.r;
const SHEET_TYPES = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
const STATIC_PARTS = {
    '[Content_Types].xml': `<Types xmlns="${NS.contentTypes}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        `<Override PartName="/xl/workbook.xml" ContentType="${SHEET_TYPES}.sheet.main+xml"/>` +
        `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SHEET_TYPES}.worksheet+xml"/>` +
        `<Override PartName="/xl/styles.xml" ContentType="${SHEET_TYPES}.styles+xml"/>` +
        '</Types>',
    '_rels/.rels': `<Relationships xmlns="${NS.relationships}"><Relationship Id="rId1" Type="${OFFICE_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${NS.x}" xmlns:r="${NS.r}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${NS.relationships}">` +
        `<Relationship Id="rId1" Type="${OFFICE_RELS}/worksheet" Target="worksheets/sheet1.xml"/>` +
        `<Relationship Id="rId2" Type="${OFFICE_RELS}/styles" Target="styles.xml"/>` +
        '</Relationships>',
    'xl/styles.xml': `<styleSheet xmlns="${NS.x}">` +
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        // 14 is the date format of the language of the reader
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '</styleSheet>',
};
async function createWorkbook(chart) {
    const zip = new JSZip__default.default();
    for (const name in STATIC_PARTS)
        zip.file(name, XML_HEADER + STATIC_PARTS[name], { createFolders: false });
    zip.file('xl/worksheets/sheet1.xml', XML_HEADER + sheetXml(getColumns(chart), chart.isDateAxis ? 0 : -1), { createFolders: false });
    return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

const THEME_COLORS$1 = ['tx1', 'tx2', 'bg1', 'bg2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
/** EX: `accent1+40%` is 40% lighter, `accent1-25%` is 25% darker */
const SHADE = /^(\w+)\s*([+-])\s*(\d{1,3})%$/;
const HEX_COLOR$1 = /^#?([0-9a-f]{6})$/i;
const HEX_COLOR_SHORT = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i;
/**
 * Normalise a color
 * @returns 6-digit uppercase hex or a theme color (which can have a shade), `undefined` when it is neither
 */
function parseColor$1(color) {
    const value = String(color ?? '').trim();
    const [, name, sign, percent] = SHADE.exec(value) ?? [];
    if (THEME_COLORS$1.includes(value))
        return value;
    if (THEME_COLORS$1.includes(name) && Number(percent) <= 100)
        return `${name}${sign}${percent}%`;
    return HEX_COLOR$1.exec(value)?.[1].toUpperCase() ?? HEX_COLOR_SHORT.exec(value)?.slice(1).map(digit => digit + digit).join('').toUpperCase();
}
/**
 * Create a color element
 * @param color - hex (`'FF3399'`), theme color (`'accent1'`) or shade (`'accent1+40%'`)
 * @param transparency - percent, from 0 (opaque) to 100 (invisible)
 */
function colorXml(color, transparency = 0) {
    let value = parseColor$1(color);
    if (!value) {
        warn(`Invalid color: ${describe(color)}. Using "${DEF_FONT_COLOR}" (use 6-digit hex like 'FF3399', or \`pptx.SchemeColor\`)`);
        value = DEF_FONT_COLOR;
    }
    const [, name, sign, percent] = SHADE.exec(value) ?? [];
    // PowerPoint defines the shades in its color picker like this as well
    const shade = name && [
        val('a:lumMod', percentToXml(100 - Number(percent))),
        sign === '+' && val('a:lumOff', percentToXml(Number(percent))),
    ];
    const alpha = transparency ? val('a:alpha', percentToXml(100 - clamp(transparency, 0, 100, 0))) : '';
    return el(name || THEME_COLORS$1.includes(value) ? 'a:schemeClr' : 'a:srgbClr', { val: name ?? value }, shade, alpha);
}
/**
 * Estimate what a color looks like
 * @param theme - hex value of each theme color
 * @returns red, green and blue (0-1), or `undefined` for an invalid color
 */
function toRgb(color, theme) {
    const value = parseColor$1(color);
    if (!value)
        return undefined;
    const [, name = value, sign, percent = 0] = SHADE.exec(value) ?? [];
    const amount = Number(percent) / 100;
    const hex = theme[name] ?? name;
    return [0, 2, 4].map(start => parseInt(hex.slice(start, start + 2), 16) / 255).map(part => (sign === '+' ? part + (1 - part) * amount : part * (1 - amount)));
}
function solidFillXml(color, transparency = 0) {
    return el('a:solidFill', null, colorXml(color, transparency));
}
/** Create the fill of a shape, text, table cell, background or line: a color, gradient or pattern */
function fillXml(fill) {
    if (!fill)
        return '';
    if (typeof fill === 'string')
        return solidFillXml(fill);
    if (typeof fill !== 'object' || Array.isArray(fill)) {
        warn(`Invalid fill: ${describe(fill)}. It is ignored (use a color like 'FF3399', or an object like { color: 'FF3399', transparency: 50 })`);
        return '';
    }
    if (fill.type === 'none')
        return '<a:noFill/>';
    if (fill.gradient)
        return gradientXml$1(fill.gradient, fill.transparency);
    if (fill.pattern) {
        const { type, color, background } = fill.pattern;
        return el('a:pattFill', { prst: oneOf(type, PATTERNS, 'pct50', 'pattern.type') }, el('a:fgClr', null, colorXml(color ?? fill.color, fill.transparency)), el('a:bgClr', null, colorXml(background ?? 'FFFFFF', fill.transparency)));
    }
    return fill.color ? solidFillXml(fill.color, fill.transparency) : '';
}
const PATTERNS = [
    'cross', 'dashDnDiag', 'dashHorz', 'dashUpDiag', 'dashVert', 'diagBrick', 'diagCross', 'divot', 'dkDnDiag', 'dkHorz', 'dkUpDiag', 'dkVert', 'dnDiag', 'dotDmnd', 'dotGrid',
    'horz', 'horzBrick', 'lgCheck', 'lgConfetti', 'lgGrid', 'ltDnDiag', 'ltHorz', 'ltUpDiag', 'ltVert', 'narHorz', 'narVert', 'openDmnd', 'pct5', 'pct10', 'pct20', 'pct25', 'pct30',
    'pct40', 'pct50', 'pct60', 'pct70', 'pct75', 'pct80', 'pct90', 'plaid', 'shingle', 'smCheck', 'smConfetti', 'smGrid', 'solidDmnd', 'sphere', 'trellis', 'upDiag', 'vert', 'wave',
    'wdDnDiag', 'wdUpDiag', 'weave', 'zigZag',
];
/** PowerPoint itself goes up to 10 */
const MAX_GRADIENT_STOPS = 100;
function gradientXml$1(gradient, transparency) {
    const { stops } = gradient;
    const type = oneOf(gradient.type, ['linear', 'radial', 'rectangular'], 'linear', 'gradient.type');
    const angle = toNumber(gradient.angle, 'gradient.angle', undefined, 0);
    if (!Array.isArray(stops) || stops.length < 2)
        throw new Error('A gradient requires at least two `stops`. Ex: `{ gradient: { stops: [\'FF3399\', \'3366FF\'] } }`');
    if (stops.length > MAX_GRADIENT_STOPS)
        throw new Error(`A gradient cannot have more than ${MAX_GRADIENT_STOPS} \`stops\`, and this one has ${stops.length}`);
    const stopsXml = stops
        .map((stop, idx) => {
        const item = typeof stop === 'object' && stop !== null ? stop : { color: stop };
        return { transparency, ...item, position: clamp(item.position, 0, 100, (idx / (stops.length - 1)) * 100) };
    })
        .sort((a, b) => a.position - b.position)
        .map(stop => el('a:gs', { pos: percentToXml(stop.position) }, colorXml(stop.color, stop.transparency)));
    return el('a:gradFill', { rotWithShape: 1 }, el('a:gsLst', null, stopsXml), type === 'linear'
        ? el('a:lin', { ang: degreesToXml(wrapDegrees(angle)), scaled: 0 })
        : el('a:path', { path: type === 'radial' ? 'circle' : 'rect' }, '<a:fillToRect l="50000" t="50000" r="50000" b="50000"/>'));
}
const DASHES = ['solid', 'dash', 'dashDot', 'dot', 'lgDash', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDashDot', 'sysDashDotDot', 'sysDot'];
const dashXml = (dash) => val('a:prstDash', oneOf(dash, DASHES, 'solid', 'dashType'));
const ARROWS = ['none', 'arrow', 'diamond', 'oval', 'stealth', 'triangle'];
const arrowXml = (tag, type) => (type ? el(tag, { type: oneOf(type, ARROWS, 'none', 'arrowType') }) : '');
/** Create the outline of a shape or image */
function lineXml(line) {
    if (line.type === 'none')
        return '<a:ln><a:noFill/></a:ln>';
    return el('a:ln', { w: pointsToEmu(toNumber(line.width, 'line.width', [0, 1584], 1)) }, fillXml(line), dashXml(line.dashType), arrowXml('a:headEnd', line.beginArrowType), arrowXml('a:tailEnd', line.endArrowType));
}
/** Shadow used by text, shapes and images, unless overridden */
const DEF_TEXT_SHADOW = { blur: 8, offset: 4, angle: 270, color: '000000', opacity: 0.75, rotateWithShape: false };
/** Shadow used by chart bars, lines, etc., unless overridden */
const DEF_CHART_SHADOW = { blur: 3, offset: 1.8, angle: 90, color: '000000', opacity: 0.35, rotateWithShape: true };
/** Create an effect list containing a shadow. An empty list (no options or `none`) removes the one set by the theme */
function shadowXml(shadow, defaults) {
    if (!shadow || typeof shadow !== 'object' || shadow.type === 'none')
        return '<a:effectLst/>';
    const type = oneOf(shadow.type, ['outer', 'inner'], 'outer', 'shadow.type');
    const opacity = clamp(shadow.opacity, 0, 1, defaults.opacity);
    const attrs = {
        blurRad: pointsToEmu(clamp(shadow.blur, 0, 100, defaults.blur)),
        dist: pointsToEmu(clamp(shadow.offset, 0, 200, defaults.offset)),
        dir: degreesToXml(clamp(shadow.angle, 0, 359, defaults.angle)),
        // IMPORTANT: PowerPoint needs to repair files having these attributes on inner shadows
        ...(type === 'outer' ? { algn: 'bl', rotWithShape: toBoolean(shadow.rotateWithShape) ?? defaults.rotateWithShape } : {}),
    };
    return el('a:effectLst', null, el(`a:${type}Shdw`, attrs, colorXml(shadow.color ?? defaults.color, (1 - opacity) * 100)));
}
function glowXml(glow) {
    return el('a:glow', { rad: pointsToEmu(toNumber(glow.size, 'glow.size', [0, 1000], 8)) }, colorXml(glow.color ?? 'FFFFFF', (1 - clamp(glow.opacity, 0, 1, 0.75)) * 100));
}

/** Pieces of XML used all over a chart */
const LINE_CAPS = { flat: 'flat', round: 'rnd', square: 'sq' };
/** Fonts and colors which are not specified follow the theme of the presentation */
function fontXml$2(tag, { bold, color, fontFace, fontSize, italic }) {
    return el(tag, { sz: fontSizeToXml(toNumber(fontSize, 'fontSize', [1, 4000], DEF_FONT_SIZE)), b: !!bold, i: !!italic }, color && solidFillXml(color), fontFace && ['latin', 'ea', 'cs'].map(script => el(`a:${script}`, { typeface: String(fontFace) })));
}
// NOTE: Rotation is only set when asked for (0 included, which is horizontal), as the default is automatic
const bodyXml = ({ rotate }) => el('a:bodyPr', rotate === undefined || rotate === null ? null : { rot: degreesToXml(rotate), vert: 'horz' });
/** Style of labels, legends, etc. */
function textStyleXml(font) {
    return el('c:txPr', null, bodyXml(font), '<a:lstStyle/>', el('a:p', null, el('a:pPr', null, fontXml$2('a:defRPr', font)), el('a:endParaRPr', { lang: font.lang })));
}
/** Title of a chart or axis, placed automatically unless there is a position (fractions of the chart) */
function titleXml(title, font, position) {
    const algn = font.align === 'left' ? 'l' : font.align === 'right' ? 'r' : undefined;
    const paragraphs = String(title).split(/\r\n|\r|\n/).map(line => el('a:p', null, el('a:pPr', { algn }, fontXml$2('a:defRPr', font)), el('a:r', null, fontXml$2('a:rPr', font), textEl('a:t', line))));
    return el('c:title', null, el('c:tx', null, el('c:rich', null, bodyXml(font), '<a:lstStyle/>', paragraphs)), position && el('c:layout', null, el('c:manualLayout', null, val('c:xMode', 'edge'), val('c:yMode', 'edge'), val('c:x', position.x), val('c:y', position.y))), val('c:overlay', 0));
}
/** Solid fill, unless the color is `transparent` */
function chartFillXml(color, opacity = 100) {
    return color === 'transparent' ? '<a:noFill/>' : solidFillXml(color, 100 - opacity);
}
function chartLineXml(options) {
    const { color, cap = 'flat', dash = 'solid', opacity = 100 } = options;
    const size = toNumber(options.size, 'line size', [0, 1584], 1);
    if (size === 0 || color === 'transparent')
        return '<a:ln><a:noFill/></a:ln>';
    return el('a:ln', { w: pointsToEmu(size), cap: hasOwn(LINE_CAPS, cap) ? LINE_CAPS[cap] : 'flat' }, el('a:solidFill', null, colorXml(color, 100 - opacity)), dashXml(dash), '<a:round/>');
}
function borderXml(border) {
    if (!border || border.type === 'none')
        return '';
    return chartLineXml({ color: border.color ?? '363636', size: border.pt ?? 1, dash: border.type === 'dash' ? 'dash' : 'solid' });
}

/** Axes of a chart. The order of elements is fixed by the specification (CT_CatAx, CT_DateAx, CT_ValAx and CT_SerAx) */
/** Ids only need to be unique within a chart */
const AXIS_IDS = {
    primary: { category: 111111101, value: 111111102 },
    secondary: { category: 111111103, value: 111111104 },
    series: 111111105,
};
const TICK_MARKS = { none: 'none', inside: 'in', outside: 'out', cross: 'cross' };
/** Format of dates as categories, unless there is a `catLabelFormatCode` */
const DATE_FORMAT = 'yyyy-mm-dd';
/** Everything the 4 types of axes have in common. `extra` holds the elements which differ */
/** Mid grey of the theme text color, so axes and gridlines follow the theme of the presentation (`888888` in the default theme, and close to it) */
const AXIS_COLOR = 'tx1+50%';
function axisXml(tag, axis, ...extra) {
    return el(tag, null, val('c:axId', axis.id), el('c:scaling', null, axis.scaling), val('c:delete', !!axis.hidden), val('c:axPos', axis.position), axis.gridLines, axis.title !== undefined && titleXml(axis.title, axis.titleFont), el('c:numFmt', { formatCode: axis.formatCode, sourceLinked: 0 }), val('c:majorTickMark', TICK_MARKS[axis.majorTickMark] ?? 'out'), val('c:minorTickMark', TICK_MARKS[axis.minorTickMark] ?? 'none'), val('c:tickLblPos', axis.labelPos), el('c:spPr', null, axis.line.show === false
        ? '<a:ln><a:noFill/></a:ln>'
        : chartLineXml({ color: axis.line.color ?? AXIS_COLOR, size: axis.line.size ?? 1, dash: axis.line.style })), textStyleXml(axis.labelFont), val('c:crossAx', axis.crossId), typeof axis.crosses === 'number' ? val('c:crossesAt', axis.crosses) : val('c:crosses', axis.crosses), ...extra);
}
/** @param option - name to use in warnings */
function gridLineXml(tag, line, option) {
    if (line === undefined || line === null)
        return '';
    if (typeof line !== 'object' || Array.isArray(line)) {
        warn(`\`${option}\` should be an object like \`{ color: 'D9D9D9', size: 1 }\`, or \`{ style: 'none' }\` for no lines. It is ignored`);
        return '';
    }
    const style = oneOf(line.style, ['solid', 'dash', 'dot', 'none'], 'solid', `${option}.style`);
    const size = toNumber(line.size, `${option}.size`, [0, 1584], 1);
    if (style === 'none' || size <= 0)
        return '';
    return el(tag, null, el('c:spPr', null, chartLineXml({ color: line.color ?? AXIS_COLOR, size, cap: line.cap, dash: style })));
}
/** The title of an axis shows when there is one, unless told otherwise */
function axisTitle(show, title) {
    const hasTitle = title !== undefined && title !== null && title !== '';
    return show ?? hasTitle ? String(hasTitle ? title : 'Axis Title') : undefined;
}
function scalingXml(orientation = 'minMax', max, min, logBase) {
    // A logarithmic scale has no zero or negative numbers
    const fits = (value) => value !== undefined && value !== null && (!logBase || value > 0);
    if (logBase && [max, min].some(value => value !== undefined && value !== null && value <= 0)) {
        warn('`valAxisMinVal` and `valAxisMaxVal` should be more than 0 for an axis with `valAxisLogScaleBase`. Ignored the one which is not');
    }
    return [
        logBase ? val('c:logBase', logBase) : '',
        val('c:orientation', orientation),
        fits(max) ? val('c:max', max) : '',
        fits(min) ? val('c:min', min) : '',
    ].join('');
}
const TIME_UNITS = ['days', 'months', 'years'];
function timeUnitXml(tag, unit, option) {
    if (unit === undefined || unit === null || unit === '')
        return '';
    const name = String(unit).toLowerCase();
    if (TIME_UNITS.includes(name))
        return val(tag, name);
    warn(`Unknown \`${option}\`: "${String(unit)}". It is ignored (options: ${TIME_UNITS.join(', ')})`);
    return '';
}
/** Horizontal axis of most charts: categories, dates, or the X values of scatter and bubble charts */
function categoryAxisXml(chart, opts, group) {
    const isXYChart = isXY(chart.type);
    const isDate = chart.isDateAxis;
    const axis = {
        id: AXIS_IDS[group].category,
        crossId: AXIS_IDS[group].value,
        position: opts.barDir === 'col' ? 'b' : 'l',
        scaling: scalingXml(opts.catAxisOrientation, opts.catAxisMaxVal, opts.catAxisMinVal),
        hidden: opts.catAxisHidden,
        gridLines: gridLineXml('c:majorGridlines', opts.catGridLine, 'catGridLine') + gridLineXml('c:minorGridlines', opts.catMinorGridLine, 'catMinorGridLine'),
        title: axisTitle(opts.showCatAxisTitle, opts.catAxisTitle),
        titleFont: { color: opts.catAxisTitleColor, fontFace: opts.catAxisTitleFontFace, fontSize: opts.catAxisTitleFontSize, rotate: opts.catAxisTitleRotate },
        // NOTE: Categories which are text have no use for a number format
        formatCode: String((isDate || isXYChart ? opts.catLabelFormatCode : undefined) ?? (isDate ? DATE_FORMAT : 'General')),
        majorTickMark: opts.catAxisMajorTickMark ?? (chart.type === 'scatter' ? 'none' : 'outside'),
        minorTickMark: opts.catAxisMinorTickMark ?? 'none',
        labelPos: opts.catAxisLabelPos ?? (opts.barDir === 'col' ? 'low' : 'nextTo'),
        labelFont: {
            bold: opts.catAxisLabelFontBold,
            color: opts.catAxisLabelColor,
            fontFace: opts.catAxisLabelFontFace,
            fontSize: opts.catAxisLabelFontSize,
            italic: opts.catAxisLabelFontItalic,
            lang: opts.lang,
            rotate: opts.catAxisLabelRotate,
        },
        line: { show: opts.catAxisLineShow, color: opts.catAxisLineColor, size: opts.catAxisLineSize, style: opts.catAxisLineStyle },
        crosses: opts.valAxisCrossesAt ?? 'autoZero',
    };
    const majorUnit = opts.catAxisMajorUnit ? val('c:majorUnit', opts.catAxisMajorUnit) : '';
    const minorUnit = opts.catAxisMinorUnit ? val('c:minorUnit', opts.catAxisMinorUnit) : '';
    if (isXYChart)
        return axisXml('c:valAx', axis, val('c:crossBetween', 'midCat'), majorUnit, minorUnit);
    if (isDate) {
        return axisXml('c:dateAx', axis, val('c:auto', 1), val('c:lblOffset', 100), timeUnitXml('c:baseTimeUnit', opts.catAxisBaseTimeUnit, 'catAxisBaseTimeUnit'), majorUnit, timeUnitXml('c:majorTimeUnit', opts.catAxisMajorTimeUnit, 'catAxisMajorTimeUnit'), minorUnit, timeUnitXml('c:minorTimeUnit', opts.catAxisMinorTimeUnit, 'catAxisMinorTimeUnit'));
    }
    return axisXml('c:catAx', axis, val('c:auto', 1), val('c:lblAlgn', 'ctr'), val('c:lblOffset', 100), opts.catAxisLabelFrequency ? val('c:tickLblSkip', Math.round(opts.catAxisLabelFrequency)) : '', val('c:noMultiLvlLbl', !(opts.catAxisMultiLevelLabels ?? chart.categories.length > 1)));
}
/** @param parts - the parts of the chart which use this axis */
function valueAxisXml(chart, opts, group, parts = chart.parts) {
    const isVertical = opts.barDir === 'col';
    const isPrimary = group === 'primary';
    // Areas start at the axis, but bars need some space there
    const startsAtAxis = chart.parts.some(part => part.type === 'area') && !chart.parts.some(part => part.type === 'bar');
    // The values of these are fractions of the total, which read better as percentages
    const isPercent = parts.length > 0 && parts.every(part => part.options.barGrouping === 'percentStacked');
    const axis = {
        id: AXIS_IDS[group].value,
        crossId: AXIS_IDS[group].category,
        position: isVertical ? (isPrimary ? 'l' : 'r') : (isPrimary ? 'b' : 't'),
        scaling: scalingXml(opts.valAxisOrientation, opts.valAxisMaxVal, opts.valAxisMinVal, opts.valAxisLogScaleBase),
        hidden: opts.valAxisHidden,
        gridLines: gridLineXml('c:majorGridlines', opts.valGridLine, 'valGridLine') + gridLineXml('c:minorGridlines', opts.valMinorGridLine, 'valMinorGridLine'),
        title: axisTitle(opts.showValAxisTitle, opts.valAxisTitle),
        titleFont: { color: opts.valAxisTitleColor, fontFace: opts.valAxisTitleFontFace, fontSize: opts.valAxisTitleFontSize, rotate: opts.valAxisTitleRotate },
        formatCode: String(opts.valAxisLabelFormatCode ?? (isPercent ? '0%' : 'General')),
        majorTickMark: opts.valAxisMajorTickMark ?? (chart.type === 'scatter' ? 'none' : 'outside'),
        minorTickMark: opts.valAxisMinorTickMark ?? 'none',
        labelPos: opts.valAxisLabelPos ?? (isVertical ? 'nextTo' : 'low'),
        labelFont: {
            bold: opts.valAxisLabelFontBold,
            color: opts.valAxisLabelColor,
            fontFace: opts.valAxisLabelFontFace,
            fontSize: opts.valAxisLabelFontSize,
            italic: opts.valAxisLabelFontItalic,
            lang: opts.lang,
            rotate: opts.valAxisLabelRotate,
        },
        line: { show: opts.valAxisLineShow, color: opts.valAxisLineColor, size: opts.valAxisLineSize, style: opts.valAxisLineStyle },
        // The secondary axis is on the opposite side
        crosses: opts.catAxisCrossesAt ?? (isPrimary ? 'autoZero' : 'max'),
    };
    return axisXml('c:valAx', axis, val('c:crossBetween', isXY(chart.type) || (opts.catAxisPosition ? opts.catAxisPosition === 'onTick' : startsAtAxis) ? 'midCat' : 'between'), opts.valAxisMajorUnit ? val('c:majorUnit', opts.valAxisMajorUnit) : '', opts.valAxisMinorUnit ? val('c:minorUnit', opts.valAxisMinorUnit) : '', opts.valAxisDisplayUnit && el('c:dispUnits', null, val('c:builtInUnit', opts.valAxisDisplayUnit), opts.valAxisDisplayUnitLabel && '<c:dispUnitsLbl/>'));
}
/** Depth axis of 3D bar charts */
function seriesAxisXml(opts) {
    return axisXml('c:serAx', {
        id: AXIS_IDS.series,
        // Like the category axis, it crosses the one with the values
        crossId: AXIS_IDS.primary.value,
        position: opts.barDir === 'col' ? 'b' : 'l',
        scaling: scalingXml(opts.serAxisOrientation),
        hidden: opts.serAxisHidden,
        gridLines: gridLineXml('c:majorGridlines', opts.serGridLine, 'serGridLine'),
        title: axisTitle(opts.showSerAxisTitle, opts.serAxisTitle),
        titleFont: { color: opts.serAxisTitleColor, fontFace: opts.serAxisTitleFontFace, fontSize: opts.serAxisTitleFontSize, rotate: opts.serAxisTitleRotate },
        formatCode: String(opts.serLabelFormatCode ?? 'General'),
        majorTickMark: 'outside',
        minorTickMark: 'none',
        labelPos: opts.serAxisLabelPos ?? (opts.barDir === 'col' ? 'low' : 'nextTo'),
        labelFont: {
            bold: opts.serAxisLabelFontBold,
            color: opts.serAxisLabelColor,
            fontFace: opts.serAxisLabelFontFace,
            fontSize: opts.serAxisLabelFontSize,
            italic: opts.serAxisLabelFontItalic,
            lang: opts.lang,
        },
        line: { show: opts.serAxisLineShow, color: opts.serAxisLineColor },
        crosses: 'autoZero',
    }, opts.serAxisLabelFrequency ? val('c:tickLblSkip', Math.round(opts.serAxisLabelFrequency)) : '');
}
/** Secondary axes are used by one or more parts of a combo chart */
const usesSecondaryAxes = (opts) => !!(opts.secondaryValAxis || opts.secondaryCatAxis);
/** Create the axes of a chart (pies and doughnuts have none) */
function axesXml(chart) {
    const opts = chart.options;
    const partsOf = (group) => chart.parts.filter(part => usesSecondaryAxes(part.options) === (group === 'secondary'));
    const hasSecondary = partsOf('secondary').length > 0;
    const axisOptions = (group) => {
        const idx = group === 'primary' ? 0 : 1;
        // What is set for the parts of the chart using these axes (these have been validated already)
        const own = partsOf(group).map(part => Object.fromEntries(Object.keys(withoutUndefined(part.ownOptions)).map(key => [key, part.options[key]])));
        // Gridlines of a 2nd axis would not line up with those of the 1st one, so there are none unless asked for
        const base = group === 'primary'
            ? opts
            : {
                ...Object.fromEntries(Object.entries(opts).filter(([key]) => !OWN_AXIS_OPTIONS.includes(key))),
                valGridLine: { style: 'none' },
                catGridLine: { style: 'none' },
                valMinorGridLine: undefined,
                catMinorGridLine: undefined,
                // The categories are those of the primary axis, so they are only repeated when this axis has options of its own
                catAxisHidden: !opts.catAxes?.[1],
            };
        // What is set for one axis and what is set for the chart meet here, so this is where they are checked together
        return checkAxisRanges(Object.assign({}, base, ...own, withoutUndefined(opts.catAxes?.[idx]), withoutUndefined(opts.valAxes?.[idx])));
    };
    return [
        categoryAxisXml(chart, axisOptions('primary'), 'primary'),
        valueAxisXml(chart, axisOptions('primary'), 'primary', partsOf('primary')),
        chart.type === 'bar3D' ? seriesAxisXml(opts) : '',
        hasSecondary ? valueAxisXml(chart, axisOptions('secondary'), 'secondary', partsOf('secondary')) + categoryAxisXml(chart, axisOptions('secondary'), 'secondary') : '',
    ].join('');
}

/**
 * Creates `ppt/charts/chart*.xml`
 * IMPORTANT: The order of elements is fixed by the specification, and PowerPoint needs to repair files having another one
 * @see ISO/IEC 29500-1, 21.2 (DrawingML - Charts)
 */
const LANG = /^[a-z]{2,3}(-[a-z0-9]{2,8})*$/i;
/** @param lang - language of the presentation, which texts are in unless the chart has its own */
function createChartXml(source, lang) {
    const withLang = (options) => ({ ...options, lang: typeof options.lang === 'string' && LANG.test(options.lang) ? options.lang : lang });
    const chart = { ...source, options: withLang(source.options), parts: source.parts.map(part => ({ ...part, options: withLang(part.options) })) };
    const opts = chart.options;
    const { layout, chartArea, plotArea } = opts;
    const hasFrame = !!(chartArea?.fill || chartArea?.border);
    const titlePosition = opts.titlePos && { x: clamp(opts.titlePos.x / chart.width, 0, 1, 0), y: clamp(opts.titlePos.y / chart.height, 0, 1, 0) };
    const title = opts.showTitle && titleXml(opts.title ?? 'Chart Title', {
        align: opts.titleAlign,
        bold: opts.titleBold,
        color: opts.titleColor,
        fontFace: opts.titleFontFace,
        fontSize: opts.titleFontSize ?? 18,
        lang: opts.lang,
        rotate: opts.titleRotate,
    }, titlePosition);
    const view3D = chart.type === 'bar3D' && el('c:view3D', null, val('c:rotX', opts.v3DRotX), val('c:rotY', opts.v3DRotY), val('c:rAngAx', !!opts.v3DRAngAx), val('c:perspective', opts.v3DPerspective));
    const legend = opts.showLegend && el('c:legend', null, val('c:legendPos', opts.legendPos), val('c:overlay', 0), textStyleXml({ color: opts.legendColor, fontFace: opts.legendFontFace, fontSize: opts.legendFontSize, lang: opts.lang }));
    return XML_HEADER + el('c:chartSpace', { 'xmlns:c': NS.c, 'xmlns:a': NS.a, 'xmlns:r': NS.r }, val('c:date1904', 0), val('c:roundedCorners', hasFrame && (chartArea?.roundedCorners ?? true)), el('c:chart', null, title, val('c:autoTitleDeleted', !title), view3D, el('c:plotArea', null, layout
        ? el('c:layout', null, el('c:manualLayout', null, val('c:layoutTarget', 'inner'), val('c:xMode', 'edge'), val('c:yMode', 'edge'), val('c:x', clamp(layout.x, 0, 1, 0)), val('c:y', clamp(layout.y, 0, 1, 0)), val('c:w', clamp(layout.w, 0, 1, 1)), val('c:h', clamp(layout.h, 0, 1, 1))))
        : '<c:layout/>', chart.parts.map(part => partXml(chart, part)), !isPie(chart.type) && axesXml(chart), !!opts.showDataTable && dataTableXml(opts), el('c:spPr', null, fillXml(plotArea?.fill) || '<a:noFill/>', borderXml(plotArea?.border) || '<a:ln><a:noFill/></a:ln>')), legend, val('c:plotVisOnly', 1), val('c:dispBlanksAs', opts.displayBlanksAs)), el('c:spPr', null, fillXml(chartArea?.fill) || '<a:noFill/>', borderXml(chartArea?.border) || '<a:ln><a:noFill/></a:ln>'), textStyleXml({ lang: opts.lang }), 
    // The embedded workbook is the only relationship of a chart
    el('c:externalData', { 'r:id': 'rId1' }, val('c:autoUpdate', 0)));
}
function dataTableXml(opts) {
    return el('c:dTable', null, val('c:showHorzBorder', toBoolean(opts.showDataTableHorzBorder) ?? true), val('c:showVertBorder', toBoolean(opts.showDataTableVertBorder) ?? true), val('c:showOutline', toBoolean(opts.showDataTableOutline) ?? true), val('c:showKeys', toBoolean(opts.showDataTableKeys) ?? true), el('c:spPr', null, '<a:noFill/>', chartLineXml({ color: 'D9D9D9', size: 0.75 })), textStyleXml({ fontSize: opts.dataTableFontSize, lang: opts.lang }));
}
// Types ============================================================================================
function partXml(chart, part) {
    const { type, options: opts, series } = part;
    const ids = AXIS_IDS[usesSecondaryAxes(opts) ? 'secondary' : 'primary'];
    const axes = val('c:axId', ids.category) + val('c:axId', ids.value);
    // A doughnut has a ring for each of the series, while a pie can only show one
    const seriesXml = (type === 'pie' ? series.slice(0, 1) : series).map(item => createSeriesXml(chart, part, item));
    const varyColors = val('c:varyColors', isPie(type));
    switch (type) {
        case 'area':
            return el('c:areaChart', null, val('c:grouping', opts.barGrouping ?? 'standard'), varyColors, seriesXml, axes);
        case 'bar':
            return el('c:barChart', null, val('c:barDir', opts.barDir), val('c:grouping', opts.barGrouping ?? 'clustered'), varyColors, seriesXml, val('c:gapWidth', Math.round(opts.barGapWidthPct)), val('c:overlap', isStacked(opts) ? 100 : Math.round(clamp(opts.barOverlapPct, -100, 100, 0))), axes);
        case 'bar3D':
            return el('c:bar3DChart', null, val('c:barDir', opts.barDir), val('c:grouping', opts.barGrouping ?? 'standard'), varyColors, seriesXml, val('c:gapWidth', Math.round(opts.barGapWidthPct)), val('c:gapDepth', Math.round(opts.barGapDepthPct)), val('c:shape', opts.bar3DShape), axes, val('c:axId', AXIS_IDS.series));
        case 'bubble':
        case 'bubble3D':
            return el('c:bubbleChart', null, varyColors, seriesXml, axes);
        case 'doughnut':
            return el('c:doughnutChart', null, varyColors, seriesXml, firstSliceXml(opts), val('c:holeSize', Math.round(clamp(opts.holeSize, 1, 90, 50))));
        case 'line':
            return el('c:lineChart', null, val('c:grouping', opts.barGrouping ?? 'standard'), varyColors, seriesXml, val('c:marker', 1), axes);
        case 'pie':
            return el('c:pieChart', null, varyColors, seriesXml, firstSliceXml(opts));
        case 'radar':
            return el('c:radarChart', null, val('c:radarStyle', opts.radarStyle), varyColors, seriesXml, axes);
        case 'scatter':
            return el('c:scatterChart', null, val('c:scatterStyle', 'lineMarker'), varyColors, seriesXml, axes);
    }
}
const firstSliceXml = (opts) => val('c:firstSliceAng', Math.round((((Number(opts.firstSliceAng) || 0) % 360) + 360) % 360));
// Series ===========================================================================================
function createSeriesXml(chart, part, series) {
    const { type, options: opts } = part;
    const columns = seriesColumns(chart, series);
    const header = val('c:idx', series.index) + val('c:order', series.index) + el('c:tx', null, stringRef('c:strRef', headerCell(columns.values), [series.name]));
    const style = el('c:spPr', null, seriesStyleXml(part, series));
    const points = dataPointsXml(chart, part, series);
    const labels = dataLabelsXml(chart, part, series) + trendlineXml(part, series);
    const marker = ['line', 'radar', 'scatter'].includes(type) ? markerXml(part, series.color) : '';
    if (type === 'scatter' || type === 'bubble' || type === 'bubble3D') {
        const count = chart.xValues.length;
        const xy = [
            el('c:xVal', null, numberRef(cellRange(1, count), chart.xValues, count)),
            el('c:yVal', null, numberRef(cellRange(columns.values, count), series.values, count, opts.dataTableFormatCode)),
        ];
        return type === 'scatter'
            ? el('c:ser', null, header, style, marker, points, labels, xy, val('c:smooth', !!opts.lineSmooth))
            : el('c:ser', null, header, style, val('c:invertIfNegative', 0), points, labels, xy, el('c:bubbleSize', null, numberRef(cellRange(columns.sizes, count), series.sizes, count)), val('c:bubble3D', type === 'bubble3D'));
    }
    const count = chart.categories[0].length;
    const data = el('c:cat', null, categoriesXml(chart, count)) + el('c:val', null, numberRef(cellRange(columns.values, count), series.values, count, opts.dataTableFormatCode));
    const isBar = type === 'bar' || type === 'bar3D';
    return el('c:ser', null, header, style, isBar && val('c:invertIfNegative', 0), marker, points, labels, data, type === 'line' && val('c:smooth', !!opts.lineSmooth));
}
function seriesStyleXml({ type, options: opts, series }, item) {
    const shadow = opts.shadow ? shadowXml(opts.shadow, DEF_CHART_SHADOW) : '';
    // A list has one for each of the series
    const position = Math.max(0, series.findIndex(other => other.index === item.index));
    const lineDash = Array.isArray(opts.lineDash) ? opts.lineDash[position % opts.lineDash.length] : opts.lineDash;
    const line = chartLineXml({ color: item.color, size: opts.lineSize, cap: opts.lineCap, dash: lineDash, opacity: opts.chartColorsOpacity });
    if (type === 'line' || type === 'scatter' || (type === 'radar' && opts.radarStyle !== 'filled'))
        return line + shadow;
    return chartFillXml(item.color, opts.chartColorsOpacity) + (borderXml(opts.dataBorder) || (type === 'radar' ? line : '')) + shadow;
}
function markerXml({ type, options: opts }, color) {
    // Only the `marker` style of a radar chart has symbols
    if (opts.lineDataSymbol === 'none' || (type === 'radar' && opts.radarStyle !== 'marker'))
        return el('c:marker', null, val('c:symbol', 'none'));
    return el('c:marker', null, val('c:symbol', opts.lineDataSymbol), val('c:size', opts.lineDataSymbolSize), el('c:spPr', null, chartFillXml(color, opts.chartColorsOpacity), chartLineXml({ color: opts.lineDataSymbolLineColor ?? color, size: opts.lineDataSymbolLineSize })));
}
const TRENDLINES = { exponential: 'exp', linear: 'linear', logarithmic: 'log', movingAverage: 'movingAvg', polynomial: 'poly', power: 'power' };
function trendlineXml({ type, options: opts }, { trendline, color }) {
    if (!trendline)
        return '';
    if (!['area', 'bar', 'bubble', 'line', 'scatter'].includes(type) || isStacked(opts)) {
        warn(`Ignored \`trendline\`: it is not available for ${isStacked(opts) ? 'stacked' : type} charts (only for area, bar, bubble, line and scatter charts which are not stacked)`);
        return '';
    }
    const forward = toNumber(trendline.forward, 'trendline.forward', [0, 1e6]);
    const backward = toNumber(trendline.backward, 'trendline.backward', [0, 1e6]);
    const name = oneOf(trendline.type, ['exponential', 'linear', 'logarithmic', 'movingAverage', 'polynomial', 'power'], 'linear', 'trendline.type');
    return el('c:trendline', null, 
    // Without a name, PowerPoint makes one up from the type of line and the name of the series
    trendline.name !== undefined && trendline.name !== null && trendline.name !== '' && textEl('c:name', String(trendline.name)), el('c:spPr', null, chartLineXml({ color: trendline.color ?? color, size: trendline.width ?? 1.5, cap: 'round', dash: trendline.dashType ?? 'sysDot' })), val('c:trendlineType', TRENDLINES[name]), name === 'polynomial' && val('c:order', Math.round(clamp(trendline.order, 2, 6, 2))), name === 'movingAverage' && val('c:period', Math.round(clamp(trendline.period, 2, 255, 2))), !!forward && val('c:forward', forward), !!backward && val('c:backward', backward), val('c:dispRSqr', !!trendline.showRSquared), val('c:dispEq', !!trendline.showEquation));
}
/** Colors of individual values */
function getPointColors(chart, { type, options: opts, series, hasOwnColors }, item) {
    const { chartColors } = opts;
    const invertedColors = Array.isArray(opts.invertedColors) && opts.invertedColors.length > 0 ? opts.invertedColors : undefined;
    const pick = (colors, idx) => colors[idx % colors.length];
    const own = (item.pointColors ?? []).map(color => color ?? undefined);
    // Every slice has its own color
    if (isPie(type))
        return chart.categories[0].map((_, idx) => own[idx] ?? pick(chartColors, idx));
    if ((type !== 'bar' && type !== 'bar3D') || !hasOwnColors || series.length !== 1)
        return own;
    // So do the bars of a single series, when there are several colors to choose from (and it has none of its own)
    const isMultiColor = chartColors !== CHART_COLORS && chartColors.length > 1 && !item.hasOwnColor;
    if (!isMultiColor && !invertedColors)
        return own;
    return item.values.map((value, idx) => own[idx] ?? ((value ?? 0) < 0 && invertedColors ? pick(invertedColors, idx) : isMultiColor ? pick(chartColors, idx) : undefined));
}
function dataPointsXml(chart, part, series) {
    const { type } = part;
    return getPointColors(chart, part, series).map((color, idx) => {
        if (!color)
            return '';
        const isMarker = ['line', 'radar', 'scatter'].includes(type);
        const isBar = type === 'bar' || type === 'bar3D';
        return el('c:dPt', null, val('c:idx', idx), isBar && val('c:invertIfNegative', 0), isMarker && markerXml(part, color), val('c:bubble3D', type === 'bubble3D'), el('c:spPr', null, seriesStyleXml(part, { ...series, color: isMarker ? series.color : color })));
    }).join('');
}
// Labels ===========================================================================================
function dataLabelsXml(chart, part, series) {
    const { type, options: opts } = part;
    const pie = isPie(type);
    const hasScatterLabels = type === 'scatter' && opts.showLabel && opts.dataLabelFormatScatter !== 'XY';
    const labels = series.dataLabels ?? (hasScatterLabels ? series.labels : []);
    const withXY = hasScatterLabels && !series.dataLabels && opts.dataLabelFormatScatter === 'customXY';
    const font = {
        bold: opts.dataLabelFontBold,
        color: opts.dataLabelColor,
        fontFace: opts.dataLabelFontFace,
        fontSize: opts.dataLabelFontSize ?? DEF_FONT_SIZE,
        italic: opts.dataLabelFontItalic,
        lang: opts.lang,
    };
    const showXY = type === 'scatter' && !!opts.showLabel && opts.dataLabelFormatScatter === 'XY';
    // Whole numbers get a thousands separator, which would round any other number
    const isWhole = part.series.every(item => item.values.every(value => value === null || Number.isInteger(value)));
    const defaultFormat = pie && opts.showPercent && !opts.showValue ? '0%' : type === 'scatter' || pie || !isWhole ? 'General' : '#,##0';
    const style = {
        numFmt: el('c:numFmt', { formatCode: String(opts.dataLabelFormatCode ?? defaultFormat), sourceLinked: 0 }),
        txPr: textStyleXml(font),
        position: opts.dataLabelPosition ? val('c:dLblPos', opts.dataLabelPosition) : '',
        flags: [
            val('c:showLegendKey', 0),
            val('c:showVal', !!opts.showValue || showXY),
            val('c:showCatName', (pie && !!opts.showLabel) || showXY),
            val('c:showSerName', !!opts.showSerName),
            val('c:showPercent', pie && !!opts.showPercent),
            val('c:showBubbleSize', 0),
        ].join(''),
        font,
    };
    // The labels of slices have the color of their slice, not the one of the series
    const fills = opts.dataLabelBkgrdColors && pie ? getPointColors(chart, part, series) : [];
    const pointLabels = Array.from({ length: Math.max(labels.length, fills.length) }, (_, idx) => pointLabelXml(series, idx, labels[idx], fills[idx], style, withXY ? [chart.xValues[idx], series.values[idx]] : undefined));
    return el('c:dLbls', null, pointLabels, style.numFmt, opts.dataLabelBkgrdColors && !pie ? el('c:spPr', null, chartFillXml(series.color)) : '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>', style.txPr, style.position, style.flags, pie && val('c:showLeaderLines', !!opts.showLeaderLines));
}
/**
 * Label of a single value: one with a text instead of the value, or with its own background
 * @param xy - X and Y value to show after the text
 */
function pointLabelXml(series, idx, label, fill, style, xy) {
    const background = fill ? el('c:spPr', null, chartFillXml(fill)) : '';
    if (label === null || label === undefined) {
        return fill ? el('c:dLbl', null, val('c:idx', idx), style.numFmt, background, style.txPr, style.position, style.flags) : '';
    }
    // Points without text have no label, which allows for only labelling some of them
    const text = String(label);
    if (!text.trim())
        return el('c:dLbl', null, val('c:idx', idx), val('c:delete', 1));
    // NOTE: These do not follow the style of the other labels, so they need their own
    const font = fontXml$2('a:rPr', style.font);
    const run = (content) => el('a:r', null, font, textEl('a:t', content));
    // Ids only have to differ, so they are derived from the position, which gives the same file every time
    const field = (type, value) => el('a:fld', { id: `{${toUuid(`${series.index}:${idx}:${type}`)}}`, type }, font, textEl('a:t', value ?? ''));
    const content = xy ? [run(`${text} (`), field('XVALUE', xy[0]), run(', '), field('YVALUE', xy[1]), run(')')] : run(text);
    return el('c:dLbl', null, val('c:idx', idx), el('c:tx', null, el('c:rich', null, '<a:bodyPr/><a:lstStyle/>', el('a:p', null, content))), background, style.position, val('c:showLegendKey', 0), val('c:showVal', 1), val('c:showCatName', 0), val('c:showSerName', 0), val('c:showPercent', 0), val('c:showBubbleSize', 0), xy && el('c:extLst', null, el('c:ext', { uri: '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}', 'xmlns:c15': 'http://schemas.microsoft.com/office/drawing/2012/chart' }, '<c15:dlblFieldTable/>')));
}
// Data =============================================================================================
// Each reference also has a copy of the data, which is shown until the workbook is opened
function stringRef(tag, range, values) {
    return el(tag, null, textEl('c:f', range), el('c:strCache', null, val('c:ptCount', values.length), pointsXml(values)));
}
function numberRef(range, values, count, formatCode = 'General') {
    return el('c:numRef', null, textEl('c:f', range), el('c:numCache', null, textEl('c:formatCode', formatCode), val('c:ptCount', count), pointsXml(values.slice(0, count))));
}
/** Empty values are gaps, which have no point at all */
function pointsXml(values) {
    return values.map((value, idx) => (value === null || value === '' ? '' : el('c:pt', { idx }, textEl('c:v', value)))).join('');
}
function categoriesXml(chart, count) {
    const levels = chart.categories;
    const range = cellRange(1, count, levels.length);
    if (levels.length > 1) {
        return el('c:multiLvlStrRef', null, textEl('c:f', range), el('c:multiLvlStrCache', null, val('c:ptCount', count), levels.map(level => el('c:lvl', null, pointsXml(level)))));
    }
    if (chart.isDateAxis)
        return numberRef(range, levels[0].map(value => (typeof value === 'number' ? value : null)), count, String(chart.options.catLabelFormatCode ?? DATE_FORMAT));
    return stringRef('c:strRef', range, levels[0]);
}

/** Reads the type and dimensions of images from their first bytes, as every environment measures them differently (or not at all) */
const ascii = (bytes, start, length) => String.fromCharCode(...bytes.subarray(start, start + length));
function getType(bytes) {
    if (bytes.length < 4)
        return undefined;
    const start = ascii(bytes, 0, 4);
    if (start === '\x89PNG')
        return 'png';
    if (start === 'GIF8')
        return 'gif';
    if (start === 'RIFF' && ascii(bytes, 8, 4) === 'WEBP')
        return 'webp';
    if (start === 'II*\0' || start === 'MM\0*')
        return 'tiff';
    if (start === '\xd7\xcd\xc6\x9a')
        return 'wmf';
    if (start === '\x01\0\0\0' && ascii(bytes, 40, 4) === ' EMF')
        return 'emf';
    if (bytes[0] === 0xff && bytes[1] === 0xd8)
        return 'jpeg';
    // Only two letters, so also look at the size of the header which follows
    if (start.startsWith('BM') && bytes.length >= 26 && [12, 40, 52, 56, 64, 108, 124].includes(bytes[14]) && bytes[15] === 0)
        return 'bmp';
    return undefined;
}
/** Images are not larger than this (pixels). A file which says otherwise is damaged, or made to look like an image */
const MAX_PIXELS = 1000000;
/** @returns `undefined` when the format is not recognized */
function readImageInfo(bytes) {
    const info = readInfo(bytes);
    const isSize = (value) => value !== undefined && value > 0 && value <= MAX_PIXELS;
    if (!info || (isSize(info.width) && isSize(info.height)))
        return info;
    return { ...info, width: undefined, height: undefined };
}
function readInfo(bytes) {
    const type = getType(bytes);
    if (!type)
        return readSvgInfo(bytes);
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    try {
        switch (type) {
            case 'png': return { type, width: view.getUint32(16), height: view.getUint32(20) };
            case 'gif': return { type, width: view.getUint16(6, true), height: view.getUint16(8, true) };
            case 'bmp': return { type, width: Math.abs(view.getInt32(18, true)), height: Math.abs(view.getInt32(22, true)) };
            case 'webp': return { type, ...readWebpSize(bytes, view) };
            case 'jpeg': return { type, ...readJpegInfo(view) };
        }
    }
    catch (ex) {
        // The file is damaged or incomplete: continue without dimensions
        if (!(ex instanceof RangeError))
            throw ex;
    }
    return { type };
}
function readJpegInfo(view) {
    /** `null` when the file has EXIF data which does not say */
    let orientation;
    for (let pos = 2; pos < view.byteLength;) {
        if (view.getUint8(pos) !== 0xff)
            break;
        const marker = view.getUint8(pos + 1);
        if (marker === 0xff) {
            pos++; // padding
            continue;
        }
        // SOF0-SOF15 contain the size, except DHT (C4), JPG (C8) and DAC (CC)
        if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
            return { width: view.getUint16(pos + 7), height: view.getUint16(pos + 5), ...orientation };
        }
        // NOTE: Files can have several of these segments (XMP uses the same marker), and only the first one with EXIF data counts
        if (marker === 0xe1 && orientation === undefined)
            orientation = readExifOrientation(view, pos + 4);
        pos += 2 + view.getUint16(pos + 2);
    }
    return {};
}
/** The orientation is one of the first notes: a list longer than this is not worth reading to the end */
const MAX_EXIF_ENTRIES = 512;
/**
 * Cameras store photos as the sensor sees them, and note how to turn them
 * @returns `undefined` when this is not EXIF data, and `null` when it does not say how to turn the photo
 */
function readExifOrientation(view, start) {
    try {
        if (view.getUint32(start) !== 0x45786966)
            return undefined; // "Exif"
        const tiff = start + 6;
        const byteOrder = view.getUint16(tiff);
        const isLittleEndian = byteOrder === 0x4949;
        // "II" or "MM", followed by the number which says that this is TIFF data
        if ((!isLittleEndian && byteOrder !== 0x4d4d) || view.getUint16(tiff + 2, isLittleEndian) !== 42)
            return null;
        const ifd = tiff + view.getUint32(tiff + 4, isLittleEndian);
        const count = Math.min(MAX_EXIF_ENTRIES, view.getUint16(ifd, isLittleEndian));
        for (let idx = 0; idx < count; idx++) {
            const entry = ifd + 2 + idx * 12;
            if (view.getUint16(entry, isLittleEndian) !== 0x0112)
                continue;
            const orientation = view.getUint16(entry + 8, isLittleEndian);
            return orientation >= 2 && orientation <= 8 ? { orientation, orientationOffset: entry + 8, orientationIsLittleEndian: isLittleEndian } : null;
        }
    }
    catch (ex) {
        if (!(ex instanceof RangeError))
            throw ex;
    }
    return null;
}
function readWebpSize(bytes, view) {
    switch (ascii(bytes, 12, 4)) {
        case 'VP8 ':
            return { width: view.getUint16(26, true) & 0x3fff, height: view.getUint16(28, true) & 0x3fff };
        case 'VP8L': {
            const bits = view.getUint32(21, true);
            return { width: (bits & 0x3fff) + 1, height: ((bits >> 14) & 0x3fff) + 1 };
        }
        case 'VP8X':
            return { width: (view.getUint32(24, true) & 0xffffff) + 1, height: (view.getUint32(26, true) >>> 8) + 1 };
        default:
            return undefined;
    }
}
// SVG ==============================================================================================
// NOTE: Images come from anywhere, so every step here looks at each character only once (regular expressions easily need much more)
const PIXELS_PER_UNIT = { '': 1, px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 };
const isSpace = (char) => char === ' ' || char === '\n' || char === '\t' || char === '\r';
/**
 * Find the start tag of an SVG image, and return what follows its name.
 * It has to be the first element: text which merely contains an `<svg>`, like a web page, is not an image
 */
function findSvgTag(text) {
    let pos = 0;
    // NOTE: Files have a few of these before the image starts. One which has thousands is not worth the time
    for (let count = 0;; count++) {
        while (isSpace(text[pos]) || text[pos] === '﻿')
            pos++;
        let end;
        if (text.startsWith('<?', pos))
            end = text.indexOf('?>', pos);
        else if (text.startsWith('<!--', pos))
            end = text.indexOf('-->', pos);
        else if (text.startsWith('<!', pos)) {
            // A document type can contain declarations of its own, between brackets
            end = text.indexOf('>', pos);
            const bracket = end < 0 ? -1 : text.slice(pos, end).indexOf('[');
            const close = bracket >= 0 ? text.indexOf(']', pos + bracket) : 0;
            if (close !== 0)
                end = close < 0 ? -1 : text.indexOf('>', close);
        }
        else
            break;
        if (end < pos || count >= MAX_PROLOG_ITEMS)
            return undefined;
        pos = text.indexOf('>', end) + 1;
    }
    // The name can have a prefix: `<svg:svg xmlns:svg="http://www.w3.org/2000/svg">`
    const name = /^<(?:[a-z_][\w.-]{0,40}:)?svg(?=[\s>/])/i.exec(text.slice(pos, pos + 50));
    if (!name)
        return undefined;
    const start = pos + name[0].length;
    let quote = '';
    for (let idx = start; idx < text.length; idx++) {
        const char = text[idx];
        if (quote)
            quote = char === quote ? '' : quote;
        else if (char === '"' || char === '\'')
            quote = char;
        else if (char === '>')
            return text.slice(start, idx + 1);
    }
    // The tag is longer than what was read of the file
    return text.slice(start);
}
/** @param tag - a start tag, from the end of its name */
function readAttributes(tag) {
    const attrs = new Map();
    let pos = 0;
    while (pos < tag.length) {
        while (isSpace(tag[pos]))
            pos++;
        let start = pos;
        while (pos < tag.length && !isSpace(tag[pos]) && !'=>/'.includes(tag[pos]))
            pos++;
        const name = tag.slice(start, pos).toLowerCase();
        while (isSpace(tag[pos]))
            pos++;
        if (tag[pos] !== '=') {
            if (!name)
                pos++;
            continue;
        }
        pos++;
        while (isSpace(tag[pos]))
            pos++;
        const quote = tag[pos];
        if (quote === '"' || quote === '\'') {
            const end = tag.indexOf(quote, pos + 1);
            if (end < 0)
                break;
            attrs.set(name, tag.slice(pos + 1, end));
            pos = end + 1;
        }
        else {
            start = pos;
            while (pos < tag.length && !isSpace(tag[pos]) && tag[pos] !== '>')
                pos++;
            attrs.set(name, tag.slice(start, pos));
        }
    }
    return attrs;
}
/** Number of bytes in which the start tag of an SVG image is expected */
const SVG_START = 65536;
/** Number of declarations and comments which can come before the image */
const MAX_PROLOG_ITEMS = 1000;
/** Whether a file starts like XML does before its first element: with a declaration, a document type or a comment */
function isXmlStart(bytes) {
    const start = new TextDecoder().decode(bytes.subarray(0, 64)).replace(/^\uFEFF/, '').trimStart();
    return start.startsWith('<?') || start.startsWith('<!');
}
function readSvgInfo(bytes) {
    const read = (size) => findSvgTag(new TextDecoder().decode(bytes.subarray(0, size)));
    // The start of the file is enough, unless it holds a long comment (of an editor, or a license) before the image begins
    const tag = read(SVG_START) ?? (bytes.length > SVG_START && isXmlStart(bytes) ? read(SVG_START * 64) : undefined);
    if (!tag)
        return undefined;
    const attrs = readAttributes(tag);
    const [width, height] = ['width', 'height'].map(name => {
        const [, number, unit = ''] = /^\s*(\d+\.?\d*|\.\d+)\s*([a-z]*)\s*$/i.exec((attrs.get(name) ?? '').slice(0, 40)) ?? [];
        const scale = hasOwn(PIXELS_PER_UNIT, unit.toLowerCase()) ? PIXELS_PER_UNIT[unit.toLowerCase()] : NaN;
        const size = Number(number) * scale;
        return size > 0 && Number.isFinite(size) ? size : 0;
    });
    const viewBox = (attrs.get('viewbox') ?? '').slice(0, 200).trim().split(/[\s,]+/).map(Number);
    const [boxWidth, boxHeight] = [viewBox[2], viewBox[3]].map(size => (size > 0 && Number.isFinite(size) ? size : 0));
    const ratio = boxWidth && boxHeight ? boxWidth / boxHeight : 0;
    if (width && height)
        return { type: 'svg', width, height };
    if (width && ratio)
        return { type: 'svg', width, height: width / ratio };
    if (height && ratio)
        return { type: 'svg', width: height * ratio, height };
    return ratio ? { type: 'svg', width: boxWidth, height: boxHeight } : { type: 'svg' };
}

/**
 * Loads images, audio and video, and stores each file only once - no matter how many slides use it
 */
/** Preview of audio and video without a `cover` */
const PLAY_BUTTON = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAUAAAAC0BAAAAAAFf0fMAAAB/ElEQVR42u3aPU4CQRjGce40QCAYGxupbUwwUtgaL6G2WtAaLIgnMLZSGE2s9ggUxsRoQUEwgsBoYWA/ZraBzTwx/+cEv7DLzrwfJSOeEkCAAAECBAgQIECAAAECBAgQIECAAAECBAgQIECAAAECBAgQIECA4sD9q8ja2fO5KHD33v7l40wR2BraZRZ3esBjm8iTGvDApvKoBazbTDpKwMogC5zvCQEvrCNvOsC6daYjA+y7gd8qwIb15FYEeO0DTjSANevNqQTw0A98lQAO/MC5ArBuc9IRALbzgGMBYJQHnIUHVm1ujoIDt5aWT9dv+RAcuHoFR7VhAS/h2sDVOTwyDuE0NLA8jAFNMyNc7AQGxs65X6Bpbvy0WxfYSAJNKw3sBQZup4CZ6uklMLCdBqbrz3Fg4GUGaE4SwK/AwOssMFlCTQIDIwfQdDd4GhcCLHd1gNYFNOVYnScJNJW+ONBUI4D/+hEL/UnkPzPyH2r5o07+siB/3ZK/sMpf+eWLJvmyU75w1299yDeP5Ntv8g1M/RawfBNdfgyhP8iRH4XJDxP949ieCNA30J4aFaD8SoD8UoX+Wor8Yo/+apT+cllqPe/G6AFjC47vkguORn5FtJgABAgQIECAAAECBAgQIECAAAECBAgQIECAAAECBAgQIECAAAECBFhAfgCTL3FWySWS/QAAAABJRU5ErkJggg==';
/** Stands in for SVG images in apps without SVG support, when the SVG cannot be rasterized */
const SVG_PLACEHOLDER = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAKAAAAB4BAAAAACVOUuyAAABw0lEQVR42u3aUW7DIAwA0N7/KITkAGjjAJHWAzDJByCwM0xTl7U4kGDHH6vqfDbSiwOGWKYXI3xdngCcvgSvqKCCCiqooIIKPjv4acy7JBh+So5RDky3IuYqBs430EqBea2zQAiMKzgJgWEFRyHQreAgBN6LVQX/zaSIp414YosvvXObQwbh7StMwhusG2Q/Aak+9PyPVDDEOTsCG+uBDS6tdOOCc2tBMMHcTmAeGNtLjAe69ibAAn+XGOmdd8Gwt61wQLO38THA5Q+0MuB8/xqBBJgf2k+TBBgfQPTOHyzQPXbIoEwnYICpaLn5cnBHBhgK0KJHAR1EXUEoZ38kgwmBHt0BKhgQaFF6jkQwbzqhgEIHGrhsQI/Wz0gD5w1o8dgCBcyV7i+gJ5Eqh1gBPZ58IICuAlo8FGM/mKodb8A3+uvDUAU9nqv+krjek7ebyKETXBpd/k0yTZ3g3ADf8A9DH5j7TyZ8Fxj7waELdOZEiBUwUU5jhg4wkM53/DFIOzAaDsGFeATlj8CZCNoDMJNPya77YCSDdh905lyIGEx0rwwRg4EBFiFi0JmTISKQ88ZliNolVlBBBRVU8LXAl/sT1DeAM30pxfDZ6AAAAABJRU5ErkJggg==';
const CONTENT_TYPES$1 = {
    avi: 'video/x-msvideo',
    bmp: 'image/bmp',
    emf: 'image/x-emf',
    gif: 'image/gif',
    jpeg: 'image/jpeg',
    m4a: 'audio/mp4',
    m4v: 'video/mp4',
    mov: 'video/quicktime',
    mp3: 'audio/mpeg',
    mp4: 'video/mp4',
    mpeg: 'video/mpeg',
    mpg: 'video/mpeg',
    ogg: 'audio/ogg',
    png: 'image/png',
    svg: 'image/svg+xml',
    tiff: 'image/tiff',
    wav: 'audio/wav',
    webm: 'video/webm',
    webp: 'image/webp',
    wma: 'audio/x-ms-wma',
    wmf: 'image/x-wmf',
    wmv: 'video/x-ms-wmv',
};
const EXTENSIONS_BY_TYPE = { 'audio/mpeg': 'mp3', 'audio/mp4': 'm4a', 'video/quicktime': 'mov', 'video/x-msvideo': 'avi', 'video/x-ms-wmv': 'wmv' };
const ALIASES = { jpg: 'jpeg', tif: 'tiff', 'svg+xml': 'svg', 'x-wav': 'wav', 'x-emf': 'emf', 'x-wmf': 'wmf' };
const DEFAULT_EXTENSIONS = { audio: 'mp3', image: 'png', video: 'mp4' };
/** Extensions of the files which describe the package itself: media with one of these would take over their content type */
const RESERVED_EXTENSIONS = ['rels', 'xml', 'xlsx'];
const lookup = (table, key) => (hasOwn(table, key) ? table[key] : undefined);
/**
 * Determine the extension and content type of a file
 * @param hint - content type, or a path, URL or file name with an extension
 */
function getMediaType(kind, hint) {
    const name = hint.slice(0, 2000);
    const extension = lookup(EXTENSIONS_BY_TYPE, name.toLowerCase()) ??
        (/^\w+\/[\w+.-]+$/.test(name) && name.startsWith(kind) ? name.split('/')[1] : /\.(\w+)$/.exec(name.split(/[?#]/)[0].split(/[\\/]/).pop() ?? '')?.[1]);
    let extn = (extension ?? DEFAULT_EXTENSIONS[kind]).toLowerCase();
    extn = lookup(ALIASES, extn) ?? extn;
    if (!/^[a-z0-9]{1,10}$/.test(extn) || RESERVED_EXTENSIONS.includes(extn))
        extn = DEFAULT_EXTENSIONS[kind];
    return { extn, contentType: lookup(CONTENT_TYPES$1, extn) ?? `${kind}/${extn}` };
}
/** Tell audio from video by a content type, path or extension. `undefined` when it is neither */
function getMediaKind(hint) {
    const type = /^(audio|video)\//.exec(hint)?.[1] ?? /^(audio|video)\//.exec(getMediaType('image', hint).contentType)?.[1];
    return type;
}
/** Split a data URL into type and content. Base64 data without the leading `data:` is fine as well */
function splitDataUrl(data) {
    // The part before the content is short, so there is no need to search megabytes of data
    const start = data.slice(0, 300);
    const match = /^(?:data:)?([\w+.-]+\/[\w+.-]+)?[^,]{0,200};base64,/i.exec(start) ?? /^data:([\w+.-]+\/[\w+.-]+)?[^,]{0,200},/i.exec(start);
    return match ? { contentType: (match[1] ?? '').toLowerCase(), isBase64: /;base64,$/i.test(match[0]), start: match[0].length } : undefined;
}
const isDataUrl = (value) => typeof value === 'string' && splitDataUrl(value) !== undefined;
/** @returns type of the data */
function getDataType(data, method, option = 'data') {
    const url = typeof data === 'string' ? splitDataUrl(data) : undefined;
    if (!url)
        throw new Error(`${method} \`${option}\` should be a data URL. Ex: 'data:image/png;base64,iVBORw0KGgo[...]'`);
    return url.contentType;
}
/** All media of one export */
class MediaStore {
    constructor() {
        this.files = new Map();
        /** What there is to say about the files. Loading them takes a while, so the one who created the store decides where this goes */
        this.warnings = [];
    }
    /**
     * Load everything used by the slides (and their masters)
     * @param loader - loads the files which `path` refers to, instead of reading them from disk or the network
     */
    async load(slides, loader) {
        const sources = new Map();
        for (const slide of slides) {
            for (const rel of slide._rels)
                if ('media' in rel)
                    sources.set(rel.media.source, rel.media);
            if (slide._backgroundMedia)
                sources.set(slide._backgroundMedia.source, slide._backgroundMedia);
        }
        // One file which cannot be used stops the others, as there will be no presentation to put them in
        const controller = new AbortController();
        const limits = { signal: controller.signal, bytesLeft: MAX_TOTAL_SIZE };
        const loaded = await mapWithLimit([...sources.values()], MAX_LOADS, async (media) => await prepare$1(media, await loadBytes(media.source, loader, limits), this.warnings)).catch((ex) => {
            controller.abort();
            throw ex;
        });
        const fallbacks = await Promise.all(loaded.map(async ({ media, bytes, info }) => (info?.type === 'svg' ? await createSvgFallback(media, bytes, info) : undefined)));
        // Number files in the order in which slides use them, so the same presentation always results in the same file
        const byContent = new Map();
        loaded.forEach(({ media, bytes, info }, idx) => {
            const isImage = media.contentType.startsWith('image/');
            // The content tells more than the name does (a URL may not even have an extension)
            const { extn, contentType } = info ? getMediaType('image', `.${info.type}`) : media;
            const file = { target: `media/${isImage ? 'image' : 'media'}${idx + 1}.${extn}`, extn, contentType, bytes, width: info?.width, height: info?.height, orientation: info?.orientation };
            // The same file can have several names. Photos which only differ in how to turn them are not the same
            const key = `${extn}:${bytes.length}:${hashBytes(bytes)}:${file.orientation ?? 1}`;
            const duplicate = byContent.get(key)?.find(other => isEqual(other.svg?.bytes ?? other.bytes, bytes));
            if (duplicate) {
                this.files.set(media.source, duplicate);
                return;
            }
            const fallback = fallbacks[idx];
            const stored = fallback ? { ...file, target: `media/image${idx + 1}.png`, extn: 'png', contentType: 'image/png', bytes: fallback, svg: file } : file;
            byContent.set(key, [...byContent.get(key) ?? [], stored]);
            this.files.set(media.source, stored);
        });
    }
    get(media) {
        const file = this.files.get(media.source);
        if (!file)
            throw new Error('Media was added while exporting. Wait for the export to finish before changing slides');
        return file;
    }
    /** Every file, including SVG originals */
    all() {
        return [...new Set(this.files.values())].flatMap(file => (file.svg ? [file, file.svg] : [file]));
    }
    addToZip(zip) {
        // NOTE: These formats are compressed already: trying again costs time and gains nothing
        for (const { target, bytes, extn } of this.all()) {
            zip.file(`ppt/${target}`, bytes, { createFolders: false, ...(['svg', 'bmp', 'wav', 'emf', 'wmf', 'tiff'].includes(extn) ? {} : { compression: 'STORE' }) });
        }
    }
}
function isEqual(a, b) {
    if (a.length !== b.length)
        return false;
    for (let idx = 0; idx < a.length; idx++)
        if (a[idx] !== b[idx])
            return false;
    return true;
}
/** Number which is the same for the same content. The start and end of a file are enough to tell most files apart */
function hashBytes(bytes) {
    const SAMPLE = 65536;
    const parts = bytes.length > SAMPLE * 2 ? [bytes.subarray(0, SAMPLE), bytes.subarray(bytes.length - SAMPLE)] : [bytes];
    let hash = 0x811c9dc5;
    for (const part of parts)
        for (let idx = 0; idx < part.length; idx++)
            hash = Math.imul(hash ^ part[idx], 0x01000193);
    return hash >>> 0;
}
/** Name of a file in messages. Data URLs can be megabytes long */
const getName = (source) => (isDataUrl(source) ? `${source.slice(0, 40)}...` : source);
/** Text has no bytes below a tab, while the first bytes of images, audio and video nearly always do */
function looksLikeText(bytes) {
    const start = bytes.subarray(0, 512);
    // Text of two bytes per character says so with its first two
    if ((start[0] === 0xff && start[1] === 0xfe) || (start[0] === 0xfe && start[1] === 0xff))
        return true;
    return start.every(byte => byte >= 0x20 || byte === 0x09 || byte === 0x0a || byte === 0x0d);
}
const startsWith = (bytes, text, offset = 0) => bytes.length >= offset + text.length && [...text].every((char, idx) => bytes[offset + idx] === char.charCodeAt(0));
/** Whether a file starts like one of the common kinds of audio and video */
function looksLikeAudioOrVideo(bytes) {
    const [first, second, third] = bytes;
    // MP4, MOV, M4A, M4V and 3GP: a list of boxes, of which these come first
    if (['ftyp', 'moov', 'mdat', 'free', 'skip', 'wide', 'pnot'].some(box => startsWith(bytes, box, 4)))
        return true;
    // WAV and AVI, AIFF
    if (startsWith(bytes, 'RIFF') && (startsWith(bytes, 'WAVE', 8) || startsWith(bytes, 'AVI ', 8)))
        return true;
    if (startsWith(bytes, 'FORM') && startsWith(bytes, 'AIF', 8))
        return true;
    // MP3 with a tag, Ogg, FLAC, MIDI, Flash video, AMR and AU
    if (['ID3', 'OggS', 'fLaC', 'MThd', 'FLV', '#!AMR', '.snd'].some(text => startsWith(bytes, text)))
        return true;
    // WebM and Matroska, WMV and WMA, MPEG video
    if (startsWith(bytes, '\x1a\x45\xdf\xa3') || startsWith(bytes, '\x30\x26\xb2\x75') || startsWith(bytes, '\0\0\x01\xba') || startsWith(bytes, '\0\0\x01\xb3'))
        return true;
    // MPEG transport stream: every packet of 188 bytes starts the same
    if (first === 0x47 && bytes[188] === 0x47)
        return true;
    // AAC without a container starts with a frame: 12 bits which are set, no layer, and a sample rate which exists
    if (first === 0xff && (second & 0xf6) === 0xf0 && ((third >> 2) & 0x0f) < 13)
        return true;
    // So does MP3 without a tag: 11 bits which are set, followed by a version, layer, bit rate and sample rate which exist
    return first === 0xff && (second & 0xe0) === 0xe0 && (second & 0x18) !== 0x08 && (second & 0x06) !== 0 && (third & 0xf0) !== 0xf0 && (third & 0x0c) !== 0x0c;
}
/** @returns the kind of text a file holds, without quoting any of it */
function describeText(bytes) {
    const start = new TextDecoder().decode(bytes.subarray(0, 512)).trimStart().toLowerCase();
    if (/^(<!doctype html|<html|<head|<body)/.test(start))
        return 'a web page (often one which says that the file was not found, or that signing in is needed)';
    if (/^[{[]/.test(start))
        return 'JSON (often an error from the server)';
    if (/^<\?xml|^</.test(start))
        return 'XML which is not an SVG image';
    return 'a text file';
}
/** Kinds of images which start with letters, like text can */
const LETTERED_IMAGES = ['bmp', 'gif', 'webp'];
/**
 * Check that a file is what it is used as, and find out what an image looks like
 * @param warnings - gets what there is to say about a file which is used
 */
async function prepare$1(media, bytes, warnings) {
    const isImage = media.contentType.startsWith('image/');
    const name = getName(media.source);
    if (bytes.length === 0)
        throw new Error(`Unable to use media: "${name}" is empty`);
    const info = isImage ? readImageInfo(bytes) : undefined;
    if ((!info || LETTERED_IMAGES.includes(info.type)) && looksLikeText(bytes)) {
        // Such as a page saying that the image is gone, or a path which points at the wrong file
        // NOTE: What the file says is not repeated, as it could be a file with secrets which a path should never have pointed at
        throw new Error(`Unable to use media: "${name}" is not ${isImage ? 'an image' : 'audio or video'}, but ${describeText(bytes)}`);
    }
    // A file which was read for the presentation has to be what it is used as: a path can point at any file, and what is added
    // to a presentation leaves with it. Content which was given as `data` is the caller's own to give
    const isOwnData = isDataUrl(media.source);
    if (isImage && !info) {
        const problem = `"${name}" is not an image of a kind which is recognized (PNG, JPEG, GIF, SVG, WebP, BMP, TIFF, EMF or WMF)`;
        if (!isOwnData)
            throw new Error(`Unable to use media: ${problem}. To use another kind of image, give its content as \`data\``);
        warnings.push(`${problem}, so PowerPoint may not show it`);
    }
    if (!isImage && !isOwnData && !looksLikeAudioOrVideo(bytes)) {
        throw new Error(`Unable to use media: "${name}" is not audio or video of a kind which is recognized (such as MP4, MOV, MP3, WAV, WMV and WebM). To use another kind, give its content as \`data\``);
    }
    // Apps disagree on whether to turn a photo as its EXIF data says. The slide does that instead, so the note has to go
    if (info?.orientation && info.orientationOffset !== undefined) {
        // NOTE: `slice()` of a `Buffer` is not a copy, and the file belongs to whoever loaded it
        const copy = new Uint8Array(bytes);
        new DataView(copy.buffer, copy.byteOffset, copy.byteLength).setUint16(info.orientationOffset, 1, info.orientationIsLittleEndian);
        return { media, bytes: copy, info };
    }
    return { media, bytes, info };
}
/** Without data for this long (milliseconds), a download has failed */
const IDLE_TIMEOUT = 30000;
/** Files cannot be larger than this (bytes) */
const MAX_SIZE = 1024 ** 3;
/** The files which are read or downloaded for one presentation cannot be larger than this together (bytes) */
const MAX_TOTAL_SIZE = 2 * 1024 ** 3;
/** Number of files which are loaded at the same time */
const MAX_LOADS = 6;
const GB = 1024 ** 3;
const tooLarge = () => new Error(`the file is larger than ${MAX_SIZE / GB} GB`);
/** Count the bytes of a file which is read or downloaded */
function useBytes(limits, count) {
    limits.bytesLeft -= count;
    if (limits.bytesLeft < 0)
        throw new Error(`the files of the presentation are larger than ${MAX_TOTAL_SIZE / GB} GB together`);
}
/** Like `Promise.all()` of `items.map(task)`, with no more than `limit` tasks at the same time */
async function mapWithLimit(items, limit, task) {
    const results = new Array(items.length);
    let next = 0;
    let hasFailed = false;
    const work = async () => {
        while (next < items.length && !hasFailed) {
            const idx = next++;
            try {
                results[idx] = await task(items[idx]);
            }
            catch (ex) {
                hasFailed = true;
                throw ex;
            }
        }
    };
    await Promise.all(Array.from({ length: Math.min(limit, items.length) }, work));
    return results;
}
/** @returns the content of a data URL, or `undefined` when the text is something else */
function dataUrlToBytes(source) {
    const url = splitDataUrl(source);
    if (!url)
        return undefined;
    const content = source.slice(url.start);
    if (url.isBase64)
        return base64ToBytes(content);
    // NOTE: Data which is not encoded works in browsers too, as long as it has no `#`
    let text = content;
    try {
        text = decodeURIComponent(content);
    }
    catch { /* A `%` which is not part of an encoded character: the data is not encoded */ }
    return new TextEncoder().encode(text);
}
async function loadBytes(source, loader, limits) {
    const data = dataUrlToBytes(source);
    if (data)
        return data;
    try {
        if (loader)
            return await toBytes(await loader(source));
        if (isNodeRuntime() && !/^https?:/i.test(source)) {
            // Dynamic import keeps `fs` out of browser builds (webpack cannot parse `node:` URLs, so it has to leave this one alone)
            const { readFile, stat } = await import(/* webpackIgnore: true */ 'node:fs/promises');
            const file = /^file:/i.test(source) ? new URL(source) : source;
            // NOTE: Reading a pipe or a device may never end, and a folder is not a file either
            const stats = await stat(file);
            if (!stats.isFile())
                throw new Error('it is not a file');
            if (stats.size > MAX_SIZE)
                throw tooLarge();
            useBytes(limits, stats.size);
            return await readFile(file, { signal: limits.signal });
        }
        return await download(source, limits);
    }
    catch (ex) {
        // `fetch` hides the useful part (DNS failure, refused connection, etc.) in `cause`
        const error = ex;
        throw new Error(`Unable to load media: "${source}" (${error.cause?.message || error.message || String(ex)})`);
    }
}
async function toBytes(content) {
    if (content instanceof Uint8Array)
        return content;
    if (content instanceof ArrayBuffer)
        return new Uint8Array(content);
    if (typeof Blob !== 'undefined' && content instanceof Blob)
        return new Uint8Array(await content.arrayBuffer());
    const data = typeof content === 'string' ? dataUrlToBytes(content) : undefined;
    if (data)
        return data;
    // NOTE: Text is not repeated here, as it could be the content of a file
    const kind = typeof content === 'string' ? 'text which is not a data URL (to use text as an SVG image, return `new TextEncoder().encode(text)`)' : content === null || typeof content !== 'object' ? describe(content) : `an object of type ${Object.prototype.toString.call(content).slice(8, -1)}`;
    throw new Error(`\`loadMedia\` should return a Uint8Array, ArrayBuffer, Blob or data URL, not ${kind}`);
}
async function download(url, limits) {
    const controller = new AbortController();
    let timer;
    let isIdle = false;
    const restartTimer = () => {
        clearTimeout(timer);
        timer = setTimeout(() => {
            isIdle = true;
            controller.abort();
        }, IDLE_TIMEOUT);
    };
    // Another file of the presentation could not be used, so there is no need for this one
    const stop = () => controller.abort();
    limits.signal.addEventListener('abort', stop);
    try {
        if (limits.signal.aborted)
            stop();
        restartTimer();
        const res = await fetch(url, { signal: controller.signal });
        if (!res.ok)
            throw new Error(`HTTP ${res.status} ${res.statusText}`.trim());
        if (Number(res.headers?.get('content-length')) > MAX_SIZE)
            throw tooLarge();
        const reader = res.body?.getReader?.();
        if (!reader) {
            const bytes = new Uint8Array(await res.arrayBuffer());
            if (bytes.length > MAX_SIZE)
                throw tooLarge();
            useBytes(limits, bytes.length);
            return bytes;
        }
        const chunks = [];
        let size = 0;
        for (;;) {
            restartTimer();
            const { done, value } = await reader.read();
            if (done)
                break;
            size += value.length;
            if (size > MAX_SIZE)
                throw tooLarge();
            useBytes(limits, value.length);
            chunks.push(value);
        }
        const bytes = new Uint8Array(size);
        let offset = 0;
        for (const chunk of chunks) {
            bytes.set(chunk, offset);
            offset += chunk.length;
        }
        return bytes;
    }
    catch (ex) {
        // Nothing more is needed of a download which has failed
        controller.abort();
        if (isIdle)
            throw new Error(`no data for ${IDLE_TIMEOUT / 1000} seconds`);
        throw ex;
    }
    finally {
        clearTimeout(timer);
        limits.signal.removeEventListener('abort', stop);
    }
}
function base64ToBytes(base64) {
    if (typeof Buffer !== 'undefined')
        return Buffer.from(base64, 'base64');
    const binary = atob(base64);
    const bytes = new Uint8Array(binary.length);
    for (let idx = 0; idx < binary.length; idx++)
        bytes[idx] = binary.charCodeAt(idx);
    return bytes;
}
/** Create the PNG that is shown by apps without support for SVG */
async function createSvgFallback(media, bytes, info) {
    if (isNodeRuntime() || typeof document === 'undefined')
        return base64ToBytes(SVG_PLACEHOLDER.slice(SVG_PLACEHOLDER.indexOf(',') + 1));
    const url = URL.createObjectURL(new Blob([bytes], { type: 'image/svg+xml' }));
    try {
        const image = new Image();
        await new Promise((resolve, reject) => {
            image.onload = resolve;
            image.onerror = () => reject(new Error('the image could not be decoded'));
            image.src = url;
        });
        // SVG images are sharp at any size, so make small ones larger
        const [width, height] = [info.width || image.width || 300, info.height || image.height || 150];
        const scale = Math.max(1, Math.min(8, 1200 / Math.max(width, height)));
        const canvas = document.createElement('canvas');
        canvas.width = Math.min(4096, Math.round(width * scale));
        canvas.height = Math.min(4096, Math.round(height * scale));
        canvas.getContext('2d')?.drawImage(image, 0, 0, canvas.width, canvas.height);
        const png = canvas.toDataURL('image/png');
        return base64ToBytes(png.slice(png.indexOf(',') + 1));
    }
    catch (ex) {
        throw new Error(`Unable to create the preview of SVG image: "${getName(media.source)}" (${ex.message})`);
    }
    finally {
        URL.revokeObjectURL(url);
    }
}

/** @param degrees - clockwise, around 0, 0 */
function rotatePoint({ x, y }, degrees) {
    const angle = (degrees * Math.PI) / 180;
    return { x: x * Math.cos(angle) - y * Math.sin(angle), y: x * Math.sin(angle) + y * Math.cos(angle) };
}
const flatten$1 = (objects) => objects.flatMap(obj => (obj.type === 'group' ? flatten$1(obj.children) : [obj]));
function createContext(slide, media, settings) {
    // PowerPoint wants the id of media to match its relationships, so other objects have to skip those
    const reserved = new Set(flatten$1(slide._objects).map(obj => (obj.type === 'media' ? mediaShapeId(obj.linkRelId) : 0)));
    let lastId = 1;
    const nextShapeId = () => {
        do
            lastId++;
        while (reserved.has(lastId));
        return lastId;
    };
    return { ...settings, slide, rels: [...slide._rels], media, nextShapeId, placed: new Map(), duplicates: new Set(), links: new Map() };
}
/** Link an image to the slide, unless it already is. @returns relationship id */
function addImageRelation$1(ctx, media) {
    const existing = ctx.rels.findIndex(rel => rel.type === 'image' && rel.media.source === media.source);
    return existing >= 0 ? existing + 1 : ctx.rels.push({ type: 'image', media });
}
/** Link the original of an SVG image, of which another relationship has the fallback. @returns relationship id */
function addSvgRelation(ctx, fallbackRelId) {
    const existing = ctx.rels.findIndex(rel => rel.type === 'svg' && rel.fallbackRelId === fallbackRelId);
    return existing >= 0 ? existing + 1 : ctx.rels.push({ type: 'svg', fallbackRelId });
}
// Links ============================================================================================
const JUMPS = { next: 'nextslide', previous: 'previousslide', first: 'firstslide', last: 'lastslide', end: 'endshow' };
const mediaShapeId = (linkRelId) => linkRelId + 2;
/**
 * Check where a link goes. Presentations are often made from content written by others,
 * so links which run a script or open a local file are only created when the presentation says so (`pptx.linkSchemes`)
 * @returns the address to use, or `undefined` when the link is not allowed
 */
function toLinkTarget(ctx, value) {
    // Line-breaks, tabs and the like are not part of an address
    const url = [...String(value)].filter(char => char.charCodeAt(0) >= 0x20).join('').trim();
    const allowed = ctx.linkSchemes.map(scheme => String(scheme).toLowerCase().replace(/:$/, ''));
    // Apps skip spaces when they look for the scheme, so these cannot be used to hide one
    const visible = url.replace(/ /g, '');
    const found = /^([a-z][a-z0-9+.-]*):/i.exec(visible)?.[1];
    // Windows paths start with the letter of a drive, and anything without a scheme is a file next to the presentation
    const scheme = found === undefined || found.length === 1 ? 'file' : found.toLowerCase();
    // A web address without `https://` is what people write
    if (scheme === 'file' && /^www\.[^\s/\\]+\.[a-z]{2,}/i.test(url) && allowed.includes('https'))
        return `https://${url}`;
    // NOTE: What is written is what was checked: the scheme without spaces in it
    if (allowed.includes(scheme))
        return scheme === 'file' ? url : `${found ?? ''}${url.slice(url.indexOf(':'))}`;
    const hint = scheme === 'file'
        ? 'Use a full address such as \'https://example.com\', or add \'file\' to `pptx.linkSchemes` to allow links to files'
        : `Add '${scheme}' to \`pptx.linkSchemes\` to allow it`;
    warn(`The link to ${describe(url)} was left out, as only these kinds of links are allowed: ${allowed.join(', ')}. ${hint}`);
    return undefined;
}
/** Whether a link is going to be created for these options */
function isLinkAllowed(ctx, hyperlink) {
    if (!hyperlink)
        return false;
    return !!hyperlink.slide || !hyperlink.url || toLinkTarget(ctx, hyperlink.url) !== undefined;
}
/** Create a link, and the relationship it refers to. Links to the same target share one */
function hyperlinkXml(ctx, hyperlink, ...children) {
    if (!hyperlink)
        return '';
    const { url, slide, action } = hyperlink;
    const tooltip = hyperlink.tooltip === undefined || hyperlink.tooltip === null ? undefined : String(hyperlink.tooltip);
    if (action && !url && !slide) {
        const jump = JUMPS[oneOf(action, ['next', 'previous', 'first', 'last', 'end'], 'next', 'hyperlink.action')];
        return el('a:hlinkClick', { 'r:id': '', action: `ppaction://hlinkshowjump?jump=${jump}`, tooltip }, ...children);
    }
    const target = slide ? undefined : toLinkTarget(ctx, url);
    if (!slide && target === undefined)
        return '';
    const key = slide ? `slide ${Number(slide)}` : `url ${String(target)}`;
    const relId = ctx.links.get(key) ?? ctx.rels.push(slide ? { type: 'slide', slide: Number(slide) } : { type: 'hyperlink', url: String(target) });
    ctx.links.set(key, relId);
    return el('a:hlinkClick', { 'r:id': `rId${relId}`, action: slide ? 'ppaction://hlinksldjump' : undefined, tooltip }, ...children);
}

/** Reads the path data of SVG images (the `d` of a `<path>`), so drawings and icons can be shapes */
/** A drawing of an icon has a few hundred characters, and a detailed map some thousands */
const MAX_LENGTH = 200000;
const MAX_POINTS = 20000;
/** Number of values which each command takes */
const VALUES = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 };
const EXAMPLE = 'Use the path data of an SVG image, such as \'M 0 0 L 10 0 L 10 10 Z\'';
/**
 * Curves which together are an arc of an ellipse, as SVG describes one: by its ends
 * @see https://www.w3.org/TR/SVG2/implnote.html#ArcImplementationNotes
 */
function arcToCurves([x1, y1], rx, ry, rotation, isLarge, isClockwise, [x2, y2]) {
    const angle = (rotation * Math.PI) / 180;
    const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
    // Half of the way between the ends, as seen by the ellipse
    const [dx, dy] = [(x1 - x2) / 2, (y1 - y2) / 2];
    const [px, py] = [cos * dx + sin * dy, -sin * dx + cos * dy];
    // An ellipse which is too small to reach both ends is made larger
    const scale = Math.sqrt(Math.max(1, (px * px) / (rx * rx) + (py * py) / (ry * ry)));
    const [a, b] = [Math.abs(rx) * scale, Math.abs(ry) * scale];
    const numerator = a * a * b * b - a * a * py * py - b * b * px * px;
    const factor = (isLarge === isClockwise ? -1 : 1) * Math.sqrt(Math.max(0, numerator) / (a * a * py * py + b * b * px * px));
    const [cx, cy] = [(factor * a * py) / b, (-factor * b * px) / a];
    const center = [cos * cx - sin * cy + (x1 + x2) / 2, sin * cx + cos * cy + (y1 + y2) / 2];
    const start = Math.atan2((py - cy) / b, (px - cx) / a);
    let sweep = Math.atan2((-py - cy) / b, (-px - cx) / a) - start;
    if (isClockwise && sweep < 0)
        sweep += 2 * Math.PI;
    if (!isClockwise && sweep > 0)
        sweep -= 2 * Math.PI;
    // A curve follows a quarter of a circle closely, and less of it even better
    const count = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-9));
    const step = sweep / count;
    const handle = (4 / 3) * Math.tan(step / 4);
    const at = (theta, direction) => {
        const [x, y] = [a * (Math.cos(theta) - direction * handle * Math.sin(theta)), b * (Math.sin(theta) + direction * handle * Math.cos(theta))];
        return [cos * x - sin * y + center[0], sin * x + cos * y + center[1]];
    };
    return Array.from({ length: count }, (_, idx) => {
        const [from, to] = [start + idx * step, start + (idx + 1) * step];
        return [at(from, 1), at(to, -1), idx === count - 1 ? [x2, y2] : at(to, 0)];
    });
}
/** How positions of the drawing become inches of the shape */
function readViewBox(viewBox, size) {
    if (viewBox === undefined || viewBox === null)
        return { left: 0, top: 0, scaleX: 1, scaleY: 1 };
    const box = Array.isArray(viewBox) ? viewBox.map(Number) : [];
    const [left, top, width, height] = box.length === 2 ? [0, 0, ...box] : box;
    if (![2, 4].includes(box.length) || !box.every(Number.isFinite) || !(width > 0 && height > 0)) {
        throw new Error(`\`viewBox\` should be the width and height of the drawing, such as [24, 24], or the four numbers of the \`viewBox\` of an SVG image, not ${describe(viewBox)}`);
    }
    return { left, top, scaleX: size.width / width, scaleY: size.height / height };
}
/**
 * Read `svgPath`
 * @param viewBox - part of the drawing which is stretched over the shape. Without one, positions are inches
 * @param size - size of the shape (inches)
 * @returns points in inches from the top left corner of the shape
 */
function readSvgPath(path, viewBox, size) {
    if (typeof path !== 'string' || !path.trim())
        throw new Error(`\`svgPath\` should be text, not ${describe(path)}. ${EXAMPLE}`);
    if (path.length > MAX_LENGTH)
        throw new Error(`\`svgPath\` cannot have more than ${MAX_LENGTH} characters, and this one has ${path.length}`);
    const { left, top, scaleX, scaleY } = readViewBox(viewBox, size);
    const toPoint = ([x, y]) => ({ x: (x - left) * scaleX, y: (y - top) * scaleY });
    const points = [];
    const add = (point) => {
        if (points.length >= MAX_POINTS)
            throw new Error(`\`svgPath\` cannot have more than ${MAX_POINTS} lines and curves`);
        points.push(point);
    };
    const cubic = (first, second, end) => {
        const [{ x: x1, y: y1 }, { x: x2, y: y2 }] = [toPoint(first), toPoint(second)];
        add({ ...toPoint(end), curve: { type: 'cubic', x1, y1, x2, y2 } });
    };
    let pos = 0;
    const skip = () => {
        while (pos < path.length && /[\s,]/.test(path[pos]))
            pos++;
    };
    const NUMBER = /[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/y;
    const readNumber = (command) => {
        skip();
        NUMBER.lastIndex = pos;
        const match = NUMBER.exec(path);
        if (!match)
            throw new Error(`\`svgPath\` should have ${VALUES[command.toUpperCase()]} numbers after each "${command}", but has ${describe(path.slice(pos, pos + 12))} at position ${pos}. ${EXAMPLE}`);
        pos = NUMBER.lastIndex;
        return Number(match[0]);
    };
    /** The two choices of an arc are often written without anything in between: `a5 5 0 015 5` */
    const readFlag = (command) => {
        skip();
        if (path[pos] !== '0' && path[pos] !== '1')
            throw new Error(`\`svgPath\` should have 0 or 1 for the two choices of "${command}", but has ${describe(path.slice(pos, pos + 12))} at position ${pos}`);
        return path[pos++] === '1';
    };
    let current = [0, 0];
    let start = [0, 0];
    /** Handle of the last curve, which the short forms (S and T) mirror */
    let handle;
    let command = '';
    for (skip(); pos < path.length; skip()) {
        if (/[a-zA-Z]/.test(path[pos])) {
            command = path[pos++];
            if (!(command.toUpperCase() in VALUES))
                throw new Error(`\`svgPath\` has an unknown command "${command}" at position ${pos - 1}. ${EXAMPLE}`);
        }
        else if (!command)
            throw new Error(`\`svgPath\` should start with "M" and a position. ${EXAMPLE}`);
        // More numbers after a move are lines
        else if (command.toUpperCase() === 'Z')
            throw new Error(`\`svgPath\` has ${describe(path.slice(pos, pos + 12))} after "${command}" at position ${pos}, where a command should be. ${EXAMPLE}`);
        if (points.length === 0 && command.toUpperCase() !== 'M')
            throw new Error(`\`svgPath\` should start with "M" and a position, not "${command}". ${EXAMPLE}`);
        const kind = command.toUpperCase();
        const isRelative = command !== kind;
        const [baseX, baseY] = isRelative ? current : [0, 0];
        const readPosition = () => [baseX + readNumber(command), baseY + readNumber(command)];
        let nextHandle;
        switch (kind) {
            case 'M':
                current = start = readPosition();
                add({ ...toPoint(current), moveTo: true });
                command = isRelative ? 'l' : 'L';
                break;
            case 'L':
                current = readPosition();
                add(toPoint(current));
                break;
            case 'H':
                current = [baseX + readNumber(command), current[1]];
                add(toPoint(current));
                break;
            case 'V':
                current = [current[0], baseY + readNumber(command)];
                add(toPoint(current));
                break;
            case 'C':
            case 'S': {
                const first = kind === 'C' ? readPosition() : handle?.kind === 'C' ? [2 * current[0] - handle.at[0], 2 * current[1] - handle.at[1]] : current;
                const second = readPosition();
                const end = readPosition();
                cubic(first, second, end);
                nextHandle = { kind: 'C', at: second };
                current = end;
                break;
            }
            case 'Q':
            case 'T': {
                const control = kind === 'Q' ? readPosition() : handle?.kind === 'Q' ? [2 * current[0] - handle.at[0], 2 * current[1] - handle.at[1]] : current;
                const end = readPosition();
                const { x: x1, y: y1 } = toPoint(control);
                add({ ...toPoint(end), curve: { type: 'quadratic', x1, y1 } });
                nextHandle = { kind: 'Q', at: control };
                current = end;
                break;
            }
            case 'A': {
                const [rx, ry, rotation] = [readNumber(command), readNumber(command), readNumber(command)];
                const [isLarge, isClockwise] = [readFlag(command), readFlag(command)];
                const end = readPosition();
                // Without a radius it is a line, and without a distance it is nothing
                if (rx === 0 || ry === 0)
                    add(toPoint(end));
                else if (end[0] !== current[0] || end[1] !== current[1])
                    for (const curve of arcToCurves(current, rx, ry, rotation, isLarge, isClockwise, end))
                        cubic(...curve);
                current = end;
                break;
            }
            default:
                add({ close: true });
                current = start;
                // Whatever follows starts where the outline started, as SVG does
                skip();
                if (pos < path.length && !/[mM]/.test(path[pos]))
                    add({ ...toPoint(current), moveTo: true });
        }
        handle = nextHandle;
    }
    if (points.length < 2)
        throw new Error(`\`svgPath\` should have at least one line or curve. ${EXAMPLE}`);
    return points;
}

/**
 * Validates what users add to slides, and stores it in a form that is easy to export.
 * IMPORTANT: Options are copied before anything is changed, as users may share them between objects
 */
/** Add to all warnings and errors of a task which slide they are about */
const scoped = (slide, task) => within(slide._getLabel, task);
/**
 * Check options, and copy them so changing them later has no effect on what has been added
 * @param where - what the options belong to. EX: `addText()`
 */
function prepare(options, type, where, reported = new Set()) {
    const source = toOptions(options, where);
    checkOptions(source, type, where, reported);
    const copy = clone(source);
    // `null` is how JSON says that there is no value
    for (const key of Object.keys(copy))
        if (copy[key] === null)
            Reflect.deleteProperty(copy, key);
    for (const key of ['x', 'y', 'w', 'h']) {
        if (copy[key] !== undefined && !isCoord(copy[key]))
            throw new Error(`${where} \`${key}\` is not a position or size: ${describe(copy[key])}. ${COORD_HINT}`);
    }
    if ('hyperlink' in copy)
        copy.hyperlink = toHyperlink(copy.hyperlink);
    return copy;
}
function toHyperlink(value) {
    if (value === undefined || value === null)
        return undefined;
    const hyperlink = typeof value === 'string' ? { url: value } : value;
    if (!isPlainObject(hyperlink) || (!hyperlink.url && !hyperlink.slide && !hyperlink.action)) {
        throw new Error('`hyperlink` requires `url`, `slide` or `action`. Ex: `{ url: \'https://example.com\' }`');
    }
    if (hyperlink.url !== undefined && typeof hyperlink.url !== 'string')
        throw new Error(`\`hyperlink.url\` should be text, not ${describe(hyperlink.url)}`);
    if (hyperlink.slide !== undefined && hyperlink.slide !== null) {
        const number = Number(hyperlink.slide);
        if (!Number.isInteger(number) || number < 1)
            throw new Error(`\`hyperlink.slide\` should be the number of a slide (1 is the first), not ${describe(hyperlink.slide)}`);
        return { ...hyperlink, slide: number };
    }
    return hyperlink;
}
/** @returns relationship id */
const addRelation = (slide, relation) => slide._rels.push(relation);
/** Link an image to a slide, unless it already is */
function addImageRelation(slide, media) {
    const existing = slide._rels.findIndex(rel => rel.type === 'image' && rel.media.source === media.source);
    return existing >= 0 ? existing + 1 : addRelation(slide, { type: 'image', media });
}
// Names ============================================================================================
const DEFAULT_NAMES = { chart: 'Chart', connector: 'Connector', group: 'Group', image: 'Image', media: 'Media', table: 'Table', text: 'Text' };
/** Number of objects of a type, including the ones in groups */
const countObjects = (objects, type) => objects.reduce((count, obj) => count + (obj.type === type ? 1 : 0) + (obj.type === 'group' ? countObjects(obj.children, type) : 0), 0);
function getObjectName(slide, type, name, label = DEFAULT_NAMES[type]) {
    if (name !== undefined && name !== null && name !== '')
        return String(name);
    return `${label} ${countObjects(slide._objects, type) + 1}`;
}
/** What an object tells people who cannot see it */
function getDescription({ altText, decorative } = {}) {
    return { altText: decorative || altText === undefined || altText === null ? undefined : String(altText), decorative: decorative ? true : undefined };
}
// Text and shapes ==================================================================================
/**
 * Convert the text formats accepted by the API to a list of runs. Every line of a text becomes a run of its own
 * @param options - options of the text as a whole
 * @param where - what the text belongs to. Options which do not exist are only reported when this is known
 */
function toTextRuns(text, options = {}, where, reported) {
    // A single `{ text, options }` is fine too
    const list = isPlainObject(text) ? [text] : text;
    const items = Array.isArray(list)
        ? list.map(item => (isPlainObject(item) ? item : { text: item }))
        // NOTE: Links use the color of the theme unless they have one of their own, which is the case here
        : [{ text: text, options: options.color ? { color: options.color } : {} }];
    return items.flatMap(item => {
        if (typeof item.text === 'object' && item.text !== null) {
            throw new Error(`${where ?? 'Text'}: \`text\` should be text or a number, not ${describe(item.text)}. Ex: [{ text: 'Hello ', options: { bold: true } }, { text: 'world' }]`);
        }
        if (where && reported)
            checkTextItem(item, 'TextProps', where, reported);
        const itemOptions = where ? prepare(item.options, 'TextPropsOptions', `${where} text \`options\``, reported) : clone(item.options ?? {});
        const lines = String(item.text ?? '').split(/\r\n|\r|\n/);
        // A line-break at the end only ends this line: what follows determines whether there is another one
        const endsWithBreak = lines.length > 1 && lines[lines.length - 1] === '';
        if (endsWithBreak)
            lines.pop();
        return lines.flatMap((line, idx) => {
            // A vertical tab is the line break within a paragraph of Word and PowerPoint, which text copied from them has
            const parts = line.split('\u000B');
            return parts.map((part, partIdx) => ({
                text: part,
                options: {
                    ...itemOptions,
                    breakLine: partIdx === parts.length - 1 && (idx < lines.length - 1 || endsWithBreak || itemOptions.breakLine),
                    softBreakBefore: partIdx > 0 || (idx === 0 && itemOptions.softBreakBefore),
                },
            }));
        });
    });
}
function addText(slide, text, options, where = 'addText()', type = 'TextPropsOptions') {
    scoped(slide, () => {
        const reported = new Set();
        const opts = prepare(options, type, where, reported);
        if (opts.shape)
            opts.shape = toShapeName(opts.shape);
        if (opts.shape === 'line' || opts.line)
            opts.line = completeLine(opts.line);
        slide._objects.push({
            type: 'text',
            shape: opts.shape ?? 'rect',
            runs: toTextRuns(text, opts, where, reported),
            options: opts,
            placeholder: opts.placeholder,
            objectName: getObjectName(slide, 'text', opts.objectName),
            ...getDescription(opts),
        });
    });
}
function addShape(slide, shape, options, where = 'addShape()') {
    scoped(slide, () => {
        const shapeName = toShapeName(shape);
        const opts = prepare(options, 'ShapeProps', where);
        if (shapeName === 'line' || opts.line)
            opts.line = completeLine(opts.line);
        const hasPath = opts.svgPath !== undefined && opts.svgPath !== null;
        if (shapeName === 'custGeom' && hasPath) {
            // A mistake in the drawing is found here, where the call is. Its size is not known before the file is created
            readSvgPath(opts.svgPath, opts.viewBox, { width: 1, height: 1 });
            if (opts.points)
                warn('`points` is ignored, as there is a `svgPath`');
        }
        else if (shapeName === 'custGeom' && (!Array.isArray(opts.points) || opts.points.length === 0)) {
            throw new Error(`${where}: a \`custGeom\` shape requires \`points\` or a \`svgPath\`. Ex: { points: [{ x: 0, y: 0 }, { x: 2, y: 1 }, { x: 0, y: 2 }, { close: true }] } or { svgPath: 'M 0 0 L 2 1 L 0 2 Z' }`);
        }
        slide._objects.push({
            type: 'text',
            shape: shapeName,
            runs: null,
            options: { ...opts, x: opts.x ?? 1, y: opts.y ?? 1, w: opts.w ?? 1, h: opts.h ?? 1 },
            objectName: getObjectName(slide, 'text', opts.objectName, 'Shape'),
            ...getDescription(opts),
        });
    });
}
/** What people call the most common shapes, in lower case */
const SHAPE_ALIASES = new Map([
    ['rectangle', 'rect'], ['square', 'rect'], ['roundedrectangle', 'roundRect'], ['roundedrect', 'roundRect'], ['circle', 'ellipse'], ['oval', 'ellipse'],
    ['arrow', 'rightArrow'], ['star', 'star5'], ['righttriangle', 'rtTriangle'], ['cylinder', 'can'], ['callout', 'wedgeRectCallout'],
]);
function toShapeName(shape) {
    if (SHAPE_NAMES.includes(shape))
        return shape;
    // The names of PowerPoint are picky about capitals, and not always what a shape is known as
    const lower = typeof shape === 'string' ? shape.toLowerCase().replace(/[\s_-]/g, '') : undefined;
    const name = lower === undefined ? undefined : SHAPE_ALIASES.get(lower) ?? SHAPE_NAMES.find(item => item.toLowerCase() === lower);
    if (name)
        return name;
    const hint = typeof shape === 'string' ? closest(shape, SHAPE_NAMES) : undefined;
    throw new Error(`Unknown shape: ${describe(shape)}.${hint ? ` Did you mean "${hint}"?` : ''} Use one of \`pptx.ShapeType\`, such as \`pptx.ShapeType.rect\``);
}
/** Lines need a color to be visible. A color by itself is a line too */
function completeLine(line) {
    const props = typeof line === 'string' ? { color: line } : line ?? {};
    return inherit(props.gradient || props.pattern ? {} : { color: DEF_SHAPE_LINE_COLOR }, props);
}
// Images and media =================================================================================
/** Check `path` and `data`, and find out what kind of file it is */
function toMediaSource(where, { path, data }, kind, extn) {
    if (!path && !data)
        throw new Error(`${where} requires either \`path\` or \`data\``);
    const extension = typeof extn === 'string' && extn ? `.${extn.replace(/^\./, '')}` : undefined;
    if (data)
        return { source: data, ...getMediaType(kind, extension ?? getDataType(data, where)) };
    if (typeof path !== 'string')
        throw new Error(`${where} \`path\` should be text, not ${describe(path)}. Ex: { path: 'images/photo.png' }`);
    // Data in `path` is a common mistake, and easy to recognize
    if (isDataUrl(path) && /^data:/i.test(path))
        return { source: path, ...getMediaType(kind, extension ?? getDataType(path, where)) };
    return { source: path, ...getMediaType(kind, extension ?? path) };
}
function addImage(slide, options, where = 'addImage()') {
    scoped(slide, () => {
        // NOTE: `data` can be several megabytes, so leave it out of the copied options
        const { path, data, ...rest } = toOptions(options, where);
        const media = toMediaSource(where, { path, data }, 'image');
        const opts = prepare(rest, 'ImageProps', where);
        if (opts.sizing && !['contain', 'cover', 'crop'].includes(opts.sizing?.type))
            throw new Error(`${where} \`sizing.type\` should be \`contain\`, \`cover\` or \`crop\`. Ex: { sizing: { type: 'cover', w: 4, h: 3 } }`);
        if (opts.shape)
            opts.shape = toShapeName(opts.shape);
        if (opts.shape === 'custGeom')
            throw new Error(`${where} \`shape\` cannot be \`custGeom\``);
        if (opts.line)
            opts.line = completeLine(opts.line);
        slide._objects.push({
            type: 'image',
            relId: addImageRelation(slide, media),
            options: opts,
            placeholder: opts.placeholder,
            objectName: getObjectName(slide, 'image', opts.objectName),
            ...getDescription(opts),
        });
    });
}
function addMedia(slide, options, where = 'addMedia()') {
    scoped(slide, () => {
        const { path, data, cover, ...rest } = toOptions(options, where);
        const opts = prepare(rest, 'MediaProps', where);
        const { link, extn, x, y, w, h } = opts;
        // The image shown until the media plays: data, or a path like the ones of images
        const coverMedia = toMediaSource(`${where} \`cover\``, isDataUrl(cover ?? PLAY_BUTTON) ? { data: cover ?? PLAY_BUTTON } : { path: cover }, 'image');
        let type = opts.type;
        if (type === undefined) {
            const hint = extn ? `.${extn}` : data ? getDataType(data, where) : typeof path === 'string' ? path : '';
            type = link && !path && !data ? 'online' : getMediaKind(hint);
            if (!type)
                throw new Error(`${where} requires a \`type\`, as it is not clear from the file name: \`audio\`, \`video\` or \`online\``);
        }
        const base = { type: 'media', mediaType: type, options: { x, y, w, h }, objectName: getObjectName(slide, 'media', opts.objectName), ...getDescription(opts) };
        if (type === 'online') {
            if (!link)
                throw new Error(`${where} requires \`link\` for online videos. Ex: { type: 'online', link: 'https://www.youtube.com/embed/[...]' }`);
            if (typeof link !== 'string' || !/^https?:\/\//i.test(link))
                throw new Error(`${where} \`link\` should be the web address of a video (https://[...]), not ${describe(link)}`);
            const linkRelId = addRelation(slide, { type: 'onlineVideo', url: link });
            slide._objects.push({ ...base, linkRelId, coverRelId: addRelation(slide, { type: 'image', media: coverMedia }) });
        }
        else {
            if (type !== 'audio' && type !== 'video')
                throw new Error(`${where} \`type\` should be \`audio\`, \`video\` or \`online\`, not ${describe(type)}`);
            const media = toMediaSource(where, { path, data }, type, extn);
            // PowerPoint 2010 and later use the 2nd relationship, older versions the 1st one
            const linkRelId = addRelation(slide, { type, media });
            const mediaRelId = addRelation(slide, { type: 'media', media });
            slide._objects.push({ ...base, linkRelId, mediaRelId, coverRelId: addRelation(slide, { type: 'image', media: coverMedia }) });
        }
    });
}
// Charts ===========================================================================================
function addChart(slide, type, data, options, where = 'addChart()') {
    scoped(slide, () => {
        // The data of a combo chart is part of its first argument, so options usually are the 2nd one
        const source = Array.isArray(type) ? options ?? data : options;
        const opts = prepare(source, 'ChartOptions', where);
        const objectName = getObjectName(slide, 'chart', opts.objectName);
        const chart = within(`"${objectName}"`, () => normalizeChart(type, Array.isArray(type) ? undefined : data, opts, slide._presLayout));
        chart.name = objectName;
        slide._objects.push({
            type: 'chart',
            relId: addRelation(slide, { type: 'chart', chart }),
            options: { x: opts.x, y: opts.y, w: opts.w, h: opts.h },
            placeholder: opts.placeholder,
            objectName,
            ...getDescription(opts),
        });
    });
}
// Tables ===========================================================================================
/** A table larger than this is a mistake, and takes minutes to create */
const MAX_CELLS$1 = 100000;
/** Convert the cell formats accepted by the API to a single one */
function toTableRows(rows, where = 'addTable()') {
    if (!Array.isArray(rows) || rows.length === 0 || rows.some(row => !Array.isArray(row))) {
        throw new Error(`${where} requires an array of rows, which are arrays of cells. Ex: \`slide.addTable([['A1', 'B1'], ['A2', { text: 'B2', options: { bold: true } }]])\``);
    }
    if (rows.reduce((count, row) => count + row.length, 0) > MAX_CELLS$1)
        throw new Error(`${where}: a table cannot have more than ${MAX_CELLS$1} cells`);
    const reported = new Set();
    return rows.map(row => row.map(cell => {
        // A number which is not one (the result of 0 / 0, or of a missing value) would be the text "NaN" on the slide
        if (typeof cell === 'number' && !Number.isFinite(cell) && !reported.has('not a number')) {
            reported.add('not a number');
            warn(`${where}: a cell is ${cell}, which is not a number. Such cells are left empty`);
        }
        const { text, options: cellOptions } = isPlainObject(cell) ? cell : { text: typeof cell === 'number' && !Number.isFinite(cell) ? '' : cell ?? '' };
        if (isPlainObject(cell))
            checkTextItem(cell, 'TableCell', `${where} cell`, reported);
        const opts = prepare(cellOptions, 'TableCellProps', `${where} cell \`options\``, reported);
        return { runs: toTextRuns(text, opts, `${where} cell`, reported), options: opts };
    }));
}
/** Check the options of a table. NOTE: Unlike other objects, tables are split over slides before they are added */
const toTableOptions = (options, where = 'addTable()') => prepare(options, 'TableProps', where);
/** @param columnCount - number of columns of the whole table, when this is a part of it */
function addTable(slide, rows, options, isContinued = false, columnCount) {
    slide._objects.push({
        type: 'table',
        rows,
        options,
        isContinued,
        columnCount,
        placeholder: options.placeholder,
        objectName: getObjectName(slide, 'table', options.objectName),
        ...getDescription(options),
    });
}
// Connectors =======================================================================================
const CONNECTOR_TYPES = ['straight', 'elbow', 'curved'];
const CONNECTOR_SIDES = ['top', 'right', 'bottom', 'left'];
function addConnector(slide, options, where = 'addConnector()') {
    scoped(slide, () => {
        const opts = prepare(options, 'ConnectorProps', where);
        for (const key of ['from', 'to']) {
            const end = opts[key];
            const isPoint = isPlainObject(end) && isCoord(end.x) && isCoord(end.y);
            if (!isPoint && (typeof end !== 'string' || !end)) {
                throw new Error(`${where} \`${key}\` should be the \`objectName\` of an object, or a position. Ex: \`{ from: 'Plan', to: { x: 4, y: 2 } }\``);
            }
        }
        if (opts.type && !CONNECTOR_TYPES.includes(opts.type))
            throw new Error(`${where} \`type\` should be one of: ${CONNECTOR_TYPES.join(', ')}`);
        for (const side of [opts.fromSide, opts.toSide]) {
            if (side && !CONNECTOR_SIDES.includes(side))
                throw new Error(`${where} \`fromSide\` and \`toSide\` should be one of: ${CONNECTOR_SIDES.join(', ')}`);
        }
        slide._objects.push({
            type: 'connector',
            options: { ...opts, line: completeLine(opts.line) },
            objectName: getObjectName(slide, 'connector', opts.objectName),
            ...getDescription(opts),
        });
    });
}
// Groups ===========================================================================================
/** Move everything added by `build` into a group */
function addGroup(slide, build, options, where = 'addGroup()') {
    scoped(slide, () => {
        if (typeof build !== 'function')
            throw new Error(`${where} requires a function which adds the objects. Ex: \`slide.addGroup(group => group.addShape(…).addText(…))\``);
        const opts = prepare(options, 'GroupProps', where);
        const objectName = getObjectName(slide, 'group', opts.objectName);
        const start = slide._objects.length;
        let children;
        try {
            build(slide);
        }
        finally {
            // Also when adding one of them fails, so the others do not end up on the slide itself
            children = slide._objects.splice(start);
        }
        if (children.some(obj => obj.type === 'table' || obj.placeholder))
            throw new Error(`${where}: tables and placeholders cannot be part of a group`);
        if (children.length > 0)
            slide._objects.push({ type: 'group', children, rotate: toNumber(opts.rotate, 'rotate'), objectName, ...getDescription(opts) });
    });
}
// Slide masters ====================================================================================
const PLACEHOLDER_TYPES = ['title', 'body', 'pic', 'chart', 'tbl', 'media'];
/** Other names people use for them */
const PLACEHOLDER_ALIASES = { image: 'pic', picture: 'pic', table: 'tbl', text: 'body' };
function toPlaceholderType(type) {
    if (PLACEHOLDER_TYPES.includes(type))
        return type;
    const alias = typeof type === 'string' ? new Map(Object.entries(PLACEHOLDER_ALIASES)).get(type.toLowerCase()) : undefined;
    if (alias)
        return alias;
    throw new Error(`defineSlideMaster(): unknown placeholder \`type\`: ${describe(type)}. Use one of \`pptx.PlaceholderType\`: ${PLACEHOLDER_TYPES.join(', ')}`);
}
function addMasterObjects(layout, objects = []) {
    const where = 'defineSlideMaster()';
    if (!Array.isArray(objects))
        throw new Error(`${where} \`objects\` should be an array. Ex: [{ text: { text: 'Confidential', options: { x: 0.5, y: 5.1 } } }]`);
    objects.forEach((object, idx) => scoped(layout, () => {
        if (!isPlainObject(object))
            throw new Error(`${where}: object ${idx + 1} should be an object such as \`{ text: { text: 'Hello', options: { x: 1, y: 1 } } }\`, not ${describe(object)}`);
        if ('chart' in object)
            addChart(layout, object.chart.type, object.chart.data, object.chart.options, `${where} \`chart\``);
        else if ('image' in object)
            addImage(layout, object.image, `${where} \`image\``);
        else if ('line' in object)
            addShape(layout, 'line', object.line, `${where} \`line\``);
        else if ('rect' in object)
            addShape(layout, 'rect', object.rect, `${where} \`rect\``);
        else if ('shape' in object)
            addShape(layout, object.shape.type, object.shape.options, `${where} \`shape\``);
        else if ('text' in object) {
            const text = object.text.text;
            addText(layout, Array.isArray(text) || isPlainObject(text) ? text : [{ text }], object.text.options, `${where} \`text\``);
        }
        else if ('placeholder' in object) {
            const { name, type, ...options } = toOptions(object.placeholder.options, `${where} \`placeholder\``);
            const text = object.placeholder.text;
            if (!name)
                throw new Error(`${where}: placeholders require a \`name\`. Ex: { placeholder: { options: { name: 'body', type: 'body', x: 0.5, y: 1.2, w: 9, h: 3.5 }, text: 'Click to add text' } }`);
            if (layout._placeholders.has(name))
                throw new Error(`${where}: there already is a placeholder named "${name}"`);
            const placeholderType = type === undefined || type === null ? undefined : toPlaceholderType(type);
            // NOTE: `name` and `type` are checked here, the other options are the ones of a text
            addText(layout, text ?? '', { ...options, objectName: options.objectName ?? name }, `${where} \`placeholder\``);
            const placeholder = layout._objects[layout._objects.length - 1];
            if (placeholder.type !== 'text')
                return;
            placeholder.placeholderInfo = { name, type: placeholderType, idx: 100 + idx, hasPrompt: !!text };
            layout._placeholders.set(name, placeholder);
        }
        else {
            const key = Object.keys(object)[0];
            const hint = key ? closest(key, ['chart', 'image', 'line', 'rect', 'shape', 'text', 'placeholder']) : undefined;
            throw new Error(`${where}: unknown object: "${Object.keys(object).join(', ')}".${hint ? ` Did you mean \`${hint}\`?` : ''} Use one of: chart, image, line, rect, shape, text, placeholder`);
        }
    }));
}
// Backgrounds ======================================================================================
/** Check a background, and find the image it uses (if any) */
function toBackground(value, where) {
    if (value === undefined || value === null)
        return {};
    // A color by itself is a background too
    const { path, data, ...rest } = typeof value === 'string' ? { color: value } : toOptions(value, where);
    const background = prepare(rest, 'BackgroundProps', where);
    return {
        // NOTE: `data` is kept as it was given, as it can be several megabytes
        background: { ...background, ...(path === undefined ? {} : { path }), ...(data === undefined ? {} : { data }) },
        media: path || data ? toMediaSource(where, { path, data }, 'image') : undefined,
    };
}

/** A table with more columns than this is a mistake, and would take minutes to create */
const MAX_COLUMNS = 1000;
/** Inches */
const MAX_COLUMN_WIDTH = 1000;
/** Every position of a table gets a cell in the file, also the ones which its rows leave out */
const MAX_CELLS = 100000;
/** Number of columns or rows a cell covers */
function toSpan(value, option) {
    if (value === undefined || value === null)
        return 1;
    const span = Math.floor(Number(value));
    if (span >= 1)
        return span;
    warn(`Invalid \`${option}\`: ${describe(value)}. It should be a number of 1 or more, so it is ignored`);
    return 1;
}
/**
 * Determine the column of every cell, as rows do not include the cells covered by a `rowspan` of earlier rows
 *
 * EX: (A0:rowspan=3, B1:rowspan=2, C1:colspan=2)
 *
 *	/------|------|------|------\
 *	|  A0  |  B0  |  C0  |  D0  |
 *	|      |  B1  |  C1         |
 *	|      |      |  C2  |  D2  |
 *	\------|------|------|------/
 */
function createGrid(rows) {
    /** Number of rows each column is still covered for */
    const covered = [];
    let columnCount = 1;
    const gridRows = rows.map((row, rowIdx) => {
        let col = 0;
        const cells = row.map(cell => {
            while (covered[col] > 0)
                col++;
            let colspan = toSpan(cell.options.colspan, 'colspan');
            if (!(col + colspan <= MAX_COLUMNS))
                throw new Error(`A table cannot have more than ${MAX_COLUMNS} columns. Check row ${rowIdx + 1}, where a cell has \`colspan\` ${describe(cell.options.colspan ?? 1)}`);
            const rowspan = Math.min(toSpan(cell.options.rowspan, 'rowspan'), rows.length - rowIdx);
            // A cell cannot cover a column which is taken by a cell above it
            for (let idx = 1; idx < colspan; idx++) {
                if (!(covered[col + idx] > 0))
                    continue;
                warn(`Row ${rowIdx + 1} has a cell with \`colspan\` ${colspan} which overlaps a cell above it with a \`rowspan\`. It is limited to ${idx}`);
                colspan = idx;
            }
            const gridCell = { cell, col, colspan, rowspan };
            for (let idx = 0; idx < colspan; idx++)
                covered[col + idx] = rowspan;
            col += colspan;
            return gridCell;
        });
        columnCount = Math.max(columnCount, covered.length);
        for (let idx = 0; idx < covered.length; idx++)
            if (covered[idx] > 0)
                covered[idx]--;
        return cells;
    });
    if (rows.length * columnCount > MAX_CELLS)
        throw new Error(`A table cannot have more than ${MAX_CELLS} cells, and this one has ${rows.length} rows of ${columnCount} columns`);
    return { rows: gridRows, columnCount };
}
/**
 * Get the width of each column
 * @param width - width of the table, in the same unit as `scale` results in
 * @param scale - converts inches
 */
function getColumnWidths(colW, columnCount, width, scale = 1) {
    return getOwnColumnWidths(colW, columnCount)?.map(value => value * scale) ?? Array.from({ length: columnCount }, () => width / columnCount);
}
/** @returns the widths which `colW` gives the columns (inches), or `undefined` when they share the width of the table instead */
function getOwnColumnWidths(colW, columnCount) {
    if (colW === undefined || colW === null)
        return undefined;
    const widths = Array.isArray(colW) ? colW.map(Number) : [Number(colW)];
    // One width is the width of every column, which cannot be nothing
    if (widths.some(value => !(value >= 0 && value <= MAX_COLUMN_WIDTH)) || (widths.length === 1 && widths[0] === 0)) {
        warn(`Invalid \`colW\`: ${describe(colW)}. Use the width of every column in inches, such as [2, 1.5, 1.5], or one width for all of them. Using equal widths`);
        return undefined;
    }
    if (widths.length === 1)
        return Array.from({ length: columnCount }, () => widths[0]);
    if (widths.length !== columnCount) {
        warn(`\`colW\` has ${widths.length} widths, but the table has ${columnCount} columns. Using equal widths`);
        return undefined;
    }
    return widths;
}
/**
 * Number of columns, without the warnings which `createGrid()` has about the cells
 * @param known - number of columns of the table which these rows are a part of
 */
const countColumns = (rows, known = 0) => Math.max(known, muted(() => createGrid(rows).columnCount));
/** Get the 4 sides (top, right, bottom, left) of a border */
function getBorders(border) {
    if (!border)
        return [null, null, null, null];
    return Array.isArray(border) ? [0, 1, 2, 3].map(side => border[side] || null) : [border, border, border, border];
}
/**
 * Width of a table (inches). Without one, it ends at the right margin of the slide
 * @param x - position of the table, when it does not come from its options
 * @param columnCount - makes this the width which the table has in the file: widths of columns (`colW`) come before the width of the table
 */
function getTableWidth(options, presLayout, slideLayout, x = options.x, columnCount) {
    const columnWidths = columnCount ? muted(() => getOwnColumnWidths(options.colW, columnCount)) : undefined;
    if (columnWidths)
        return columnWidths.reduce((sum, value) => sum + value, 0);
    if (options.w)
        return Math.abs(coordToEmu(options.w, 'X', presLayout)) / EMU;
    const [, right, , left] = getTableMargins(options, slideLayout);
    return Math.max(1, (presLayout.width - coordToEmu(x, 'X', presLayout, left)) / EMU - right);
}
/** Space to keep free around a table (inches) */
function getTableMargins(options, slideLayout) {
    return toSides(options.slideMargin ?? slideLayout?._margin, DEF_SLIDE_MARGIN_IN);
}

/** Creates the XML of text: body properties, paragraphs and runs */
const ANCHORS = { top: 't', middle: 'ctr', bottom: 'b' };
const ALIGNMENTS = { left: 'l', center: 'ctr', right: 'r', justify: 'just' };
/** Other words for the same thing, as `center` and `middle` are easy to mix up */
const ALIGN_ALIASES = { middle: 'center', centre: 'center', justified: 'justify' };
const VALIGN_ALIASES = { center: 'middle', centre: 'middle' };
/** Distance between bullet and text (points) */
const DEF_BULLET_INDENT = 27;
/** Indentation per level when there is no bullet, same as PowerPoint */
const LEVEL_INDENT = 457200;
const DEF_BULLET = '•';
/** Largest font size of PowerPoint (points) */
const MAX_FONT_SIZE = 4000;
/** Largest space before, after and between lines (points) */
const MAX_SPACING = 1584;
const UNDERLINES = ['dash', 'dashHeavy', 'dashLong', 'dashLongHeavy', 'dbl', 'dotDash', 'dotDashHeavy', 'dotDotDash', 'dotDotDashHeavy', 'dotted', 'dottedHeavy', 'heavy', 'none', 'sng', 'wavy', 'wavyDbl', 'wavyHeavy'];
const NUMBER_TYPES = [
    'alphaLcParenBoth', 'alphaLcParenR', 'alphaLcPeriod', 'alphaUcParenBoth', 'alphaUcParenR', 'alphaUcPeriod', 'arabicParenBoth', 'arabicParenR', 'arabicPeriod', 'arabicPlain',
    'romanLcParenBoth', 'romanLcParenR', 'romanLcPeriod', 'romanUcParenBoth', 'romanUcParenR', 'romanUcPeriod',
];
const VERTICAL = ['eaVert', 'horz', 'mongolianVert', 'vert', 'vert270', 'wordArtVert', 'wordArtVertRtl'];
/** @returns `l`, `ctr`, `r` or `just` */
function alignXml(align) {
    const alias = typeof align === 'string' && hasOwn(ALIGN_ALIASES, align) ? ALIGN_ALIASES[align] : align;
    const name = oneOf(alias, ['left', 'center', 'right', 'justify'], undefined, 'align');
    return name && ALIGNMENTS[name];
}
/** @returns `t`, `ctr` or `b` */
function anchorXml(valign) {
    const alias = typeof valign === 'string' && hasOwn(VALIGN_ALIASES, valign) ? VALIGN_ALIASES[valign] : valign;
    const name = oneOf(alias, ['top', 'middle', 'bottom'], undefined, 'valign');
    return name && ANCHORS[name];
}
/** @returns font size in hundredths of a point */
function fontSizeXml(fontSize) {
    // The smallest size would be there without being seen, so nothing at all is not corrected to that
    if (typeof fontSize === 'number' && fontSize <= 0) {
        warn(`\`fontSize\` should be 1 to ${MAX_FONT_SIZE} points, so ${fontSize} is ignored`);
        return undefined;
    }
    const size = toNumber(fontSize, 'fontSize', [1, MAX_FONT_SIZE]);
    return size === undefined ? undefined : Math.round(size * 100);
}
/** Fonts are set for all scripts, as the text decides which one applies */
const fontXml$1 = (fontFace) => fontFace !== undefined && fontFace !== null && fontFace !== '' && ['latin', 'ea', 'cs'].map(script => el(`a:${script}`, { typeface: String(fontFace) }));
/** Names which fonts give to their weights, as in `Figtree SemiBold`. 400 is the regular face, and 700 is the bold of `bold: true` */
const WEIGHT_NAMES = { 100: 'Thin', 200: 'ExtraLight', 300: 'Light', 500: 'Medium', 600: 'SemiBold', 800: 'ExtraBold', 900: 'Black' };
/** Name of the font face for `fontWeight`: `Figtree` and `600` give `Figtree SemiBold` */
function weightFace(opts) {
    const { fontFace, fontWeight, bold } = opts;
    if (fontWeight === undefined || fontWeight === null)
        return { face: fontFace, bold };
    const weight = toNumber(fontWeight, 'fontWeight', [100, 900]);
    if (weight === undefined)
        return { face: fontFace, bold };
    const rounded = Math.round(weight / 100) * 100;
    if (rounded !== weight)
        warn(`\`fontWeight\` is ${weight}. Use 100, 200, 300, 400, 500, 600, 700, 800 or 900`);
    if (fontFace === undefined || fontFace === null || fontFace === '') {
        if (rounded !== 400 && rounded !== 700)
            warn(`\`fontWeight: ${rounded}\` needs a \`fontFace\`, because a weight such as semibold is the name of a font face. It is ignored`);
        return { face: fontFace, bold: rounded >= 700 ? true : rounded === 400 ? false : bold };
    }
    if (rounded === 400)
        return { face: fontFace, bold: false };
    if (rounded === 700)
        return { face: fontFace, bold: true };
    return { face: `${String(fontFace)} ${WEIGHT_NAMES[rounded] ?? ''}`.trim(), bold: false };
}
// Runs =============================================================================================
/** Create run properties: `a:rPr` for runs, `a:endParaRPr` for empty lines, and `a:defRPr` for defaults */
function runPropsXml(ctx, tag, opts) {
    const { underline, strike } = opts;
    const { face, bold } = weightFace(opts);
    const hyperlink = tag === 'a:rPr' && isLinkAllowed(ctx, opts.hyperlink) ? opts.hyperlink : undefined;
    const underlineStyle = underline && typeof underline === 'object'
        ? oneOf(underline.style, UNDERLINES, 'sng', 'underline.style')
        : underline ? 'sng' : underline === false ? 'none' : undefined;
    const charSpacing = toNumber(opts.charSpacing, 'charSpacing', [-MAX_FONT_SIZE, MAX_FONT_SIZE]);
    const baseline = toNumber(opts.baseline, 'baseline', [-1e3, 1000]);
    const attrs = {
        lang: String(opts.lang ?? ctx.lang),
        sz: fontSizeXml(opts.fontSize),
        b: toBoolean(bold),
        i: toBoolean(opts.italic),
        u: underlineStyle ?? (hyperlink ? 'sng' : undefined),
        strike: strike === true ? 'sngStrike' : strike === false ? 'noStrike' : oneOf(strike, ['sngStrike', 'dblStrike', 'noStrike'], undefined, 'strike'),
        // IMPORTANT: Kerning undoes the effect of character spacing
        kern: charSpacing ? 0 : undefined,
        spc: charSpacing ? Math.round(charSpacing * 100) : undefined,
        baseline: baseline ? Math.round(baseline * 1000) : opts.subscript ? -4e4 : opts.superscript ? 30000 : undefined,
    };
    const fill = opts.textFill ? fillXml(opts.textFill) : opts.color || opts.transparency ? solidFillXml(opts.color ?? 'tx1', opts.transparency) : '';
    // Links have the color of the theme, unless this extension tells otherwise
    const linkColor = fill && '<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>';
    return el(tag, attrs, opts.outline && el('a:ln', { w: pointsToEmu(toNumber(opts.outline.size, 'outline.size', [0, MAX_SPACING], 0.75)) }, solidFillXml(opts.outline.color ?? 'FFFFFF')), fill, opts.glow && el('a:effectLst', null, glowXml(opts.glow)), opts.highlight && el('a:highlight', null, colorXml(opts.highlight)), typeof underline === 'object' && underline?.color && el('a:uFill', null, solidFillXml(underline.color)), fontXml$1(face), hyperlinkXml(ctx, hyperlink, linkColor));
}
// Paragraphs =======================================================================================
/** More tab stops than this do not fit on a line */
const MAX_TAB_STOPS = 100;
function bulletXml(bullet, level) {
    if (bullet === undefined || bullet === null)
        return { xml: '' };
    if (bullet === false)
        return { marL: level * LEVEL_INDENT, indent: 0, xml: '<a:buNone/>' };
    const options = typeof bullet === 'object' ? bullet : {};
    const indent = pointsToEmu(toNumber(options.indent, 'bullet.indent', [0, 1000], DEF_BULLET_INDENT));
    if (options.continued)
        return { marL: indent * (level + 1), indent: 0, xml: '<a:buNone/>' };
    let character = DEF_BULLET;
    if (options.characterCode) {
        const code = parseInt(options.characterCode, 16);
        if (/^[0-9a-f]{4,6}$/i.test(options.characterCode) && code <= 0x10ffff)
            character = String.fromCodePoint(code);
        else
            warn(`Invalid \`bullet.characterCode\`: "${String(options.characterCode)}". Use a hexadecimal Unicode value, such as '25BA'`);
    }
    return {
        marL: indent * (level + 1),
        indent: -indent,
        xml: [
            options.color ? el('a:buClr', null, colorXml(options.color)) : '',
            oneOf(options.type, ['bullet', 'number'], 'bullet', 'bullet.type') === 'number'
                ? '<a:buFont typeface="+mj-lt"/>' + el('a:buAutoNum', {
                    type: oneOf(options.numberType, NUMBER_TYPES, 'arabicPeriod', 'bullet.numberType'),
                    startAt: Math.round(toNumber(options.numberStartAt, 'bullet.numberStartAt', [1, 32767], 1)),
                })
                : '<a:buFont typeface="Arial"/>' + el('a:buChar', { char: character }),
        ].join(''),
    };
}
/** Create paragraph properties. The order of elements is fixed: PowerPoint ignores anything out of order */
function paragraphPropsXml(tag, opts, level, ...children) {
    const bullet = bulletXml(opts.bullet, level);
    const isParagraph = tag === 'a:pPr';
    const attrs = {
        marL: bullet.marL,
        lvl: isParagraph && level > 0 ? level : undefined,
        indent: bullet.indent,
        algn: alignXml(opts.align),
        rtl: opts.rtlMode || undefined,
    };
    const spacing = (name, option) => {
        const points = toNumber(opts[option], option, [0, MAX_SPACING]);
        return points !== undefined && el(name, null, val('a:spcPts', Math.round(points * 100)));
    };
    const multiple = opts.lineSpacing ? undefined : toNumber(opts.lineSpacingMultiple, 'lineSpacingMultiple', [0, 132]);
    const allStops = Array.isArray(opts.tabStops) ? opts.tabStops : [];
    if (allStops.length > MAX_TAB_STOPS)
        warn(`\`tabStops\` has ${allStops.length} positions, of which the first ${MAX_TAB_STOPS} are used`);
    const tabStops = allStops.slice(0, MAX_TAB_STOPS);
    const xml = el(tag, attrs, opts.lineSpacing ? spacing('a:lnSpc', 'lineSpacing') : !!multiple && el('a:lnSpc', null, val('a:spcPct', Math.round(multiple * 100000))), spacing('a:spcBef', 'paraSpaceBefore'), spacing('a:spcAft', 'paraSpaceAfter'), bullet.xml, tabStops.length > 0 && el('a:tabLst', null, tabStops.map(stop => el('a:tab', {
        pos: inchToEmu(toNumber(stop?.position, 'tabStops.position', [0, 200], 0)),
        algn: oneOf(stop?.alignment, ['l', 'r', 'ctr', 'dec'], 'l', 'tabStops.alignment'),
    }))), ...children);
    return isParagraph && xml === '<a:pPr/>' ? '' : xml;
}
const getLevel = (opts) => Math.min(8, Math.max(0, Math.round(Number(opts.indentLevel) || 0)));
/** Default style of a placeholder, at every level */
function listStyleXml(ctx, opts) {
    // The bullets of the slide master only apply when asked for
    const options = { ...opts, bullet: opts.bullet ?? false, hyperlink: undefined };
    return el('a:lstStyle', null, Array.from({ length: 9 }, (_, level) => paragraphPropsXml(`a:lvl${level + 1}pPr`, options, level, runPropsXml(ctx, 'a:defRPr', options))));
}
/** Group runs into paragraphs. Besides line-breaks, a bullet or another alignment also starts a new one */
function toParagraphs(runs, defaultAlign) {
    const paragraphs = [];
    let current;
    for (const run of runs) {
        const { align, bullet } = run.options;
        const previous = current?.[current.length - 1].options;
        // A paragraph has the alignment of its first text. Text without characters only ends the line it is on, so it does not decide
        const lead = current?.find(item => item.text !== '') ?? current?.find(item => item.options.align !== undefined);
        const isOtherAlign = !!lead && (run.text !== '' || align !== undefined) && (align ?? defaultAlign) !== (lead.options.align ?? defaultAlign);
        if (!current || !previous || previous.breakLine || bullet || isOtherAlign)
            paragraphs.push(current = []);
        current.push(run);
    }
    return paragraphs.length > 0 ? paragraphs : [[{ text: '', options: {} }]];
}
/**
 * Create `a:p` elements
 * @param defaults - options applying to all runs, unless they have their own
 */
function paragraphsXml(ctx, runs, defaults) {
    // Line-breaks belong to a single run, and links have the color of the theme unless they have their own
    const textDefaults = { ...defaults, breakLine: undefined, softBreakBefore: undefined };
    const linkDefaults = { ...textDefaults, color: undefined, transparency: undefined };
    return toParagraphs(runs, defaults.align).map(paragraph => {
        const items = paragraph.map(({ text, options }) => {
            const isLink = isLinkAllowed(ctx, options.hyperlink ?? defaults.hyperlink);
            return { text, options: inherit(isLink ? linkDefaults : textDefaults, options) };
        });
        // The paragraph has the look of the first text which has characters
        const first = (items.find(item => item.text !== '') ?? items[0]).options;
        const last = items[items.length - 1].options;
        return el('a:p', null, paragraphPropsXml('a:pPr', first, getLevel(first)), items.map(({ text, options }, idx) => [
            idx > 0 && options.softBreakBefore && el('a:br', null, runPropsXml(ctx, 'a:rPr', { ...options, hyperlink: undefined })),
            // Empty lines get their height from `endParaRPr` below
            text !== '' && el('a:r', null, runPropsXml(ctx, 'a:rPr', options), textEl('a:t', text)),
        ]), el('a:endParaRPr', { lang: String(last.lang ?? ctx.lang), sz: fontSizeXml(last.fontSize) }, fontXml$1(weightFace(last).face)));
    }).join('');
}
/** Create a paragraph without text, which every text body needs at least one of */
const emptyParagraphXml = (ctx) => el('a:p', null, el('a:endParaRPr', { lang: ctx.lang }));
// Body =============================================================================================
/**
 * @param isPlaceholder - placeholders only override what is set, as they inherit everything else
 * @param fontScale - how much smaller the text has to be to fit its box (0-1), for `fit: 'shrink'`
 */
function bodyPropsXml(opts, isPlaceholder, fontScale = 1) {
    const hasMargin = opts.margin !== undefined && opts.margin !== null;
    const [top, right, bottom, left] = toSides(opts.margin, [0, 0, 0, 0]).map(pointsToEmu);
    const columns = toNumber(opts.columns, 'columns', [1, 16]);
    const columnSpacing = toNumber(opts.columnSpacing, 'columnSpacing', [0, MAX_SPACING]);
    const fit = oneOf(opts.fit, ['none', 'shrink', 'resize'], 'none', 'fit');
    const attrs = {
        vert: oneOf(opts.vert, VERTICAL, undefined, 'vert'),
        wrap: opts.wrap === false ? 'none' : isPlaceholder ? undefined : 'square',
        ...(hasMargin ? { lIns: left, tIns: top, rIns: right, bIns: bottom } : {}),
        rtlCol: isPlaceholder ? undefined : 0,
        numCol: columns === undefined ? undefined : Math.round(columns),
        spcCol: columnSpacing === undefined ? undefined : pointsToEmu(columnSpacing),
        anchor: anchorXml(opts.valign) ?? (isPlaceholder ? undefined : 'ctr'),
    };
    // PowerPoint only works out the scale when the text is edited: until then, it uses this one
    const autofit = el('a:normAutofit', { fontScale: fontScale < 1 ? Math.round(fontScale * 100) * 1000 : undefined });
    return el('a:bodyPr', attrs, fit === 'shrink' ? autofit : fit === 'resize' ? '<a:spAutoFit/>' : '');
}

/** "No Style, No Grid": some apps draw a grid when there is no style at all */
const TABLE_STYLE = '<a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId>';
/** Margins of at least 1 are points, smaller ones are inches */
function cellMarginToEmu(margin) {
    const sides = toSides(margin, DEF_CELL_MARGIN_IN);
    const toEmu = sides.some(side => side >= 1) ? pointsToEmu : inchToEmu;
    // NOTE: Text cannot start before its cell does
    return sides.map(side => Math.max(0, toEmu(side)));
}
/**
 * Create `a:tbl`
 * @param width - width of the table, unless there are column widths (EMU)
 * @param height - height to share by the rows, unless there are row heights. 0 makes rows as small as their text allows
 */
function tableXml(ctx, { rows, options, columnCount: known = 0 }, width, height) {
    const grid = createGrid(rows);
    // Every part of a table which continues on other slides has the columns of the whole table
    const columnCount = Math.max(grid.columnCount, known);
    const columnWidths = getColumnWidths(options.colW, columnCount, width, inchToEmu(1)).map(Math.round);
    const rowHeights = rows.map((_, idx) => {
        const rowH = toNumber(Array.isArray(options.rowH) ? options.rowH[idx] : options.rowH, 'rowH', [0, 100]);
        return rowH ? inchToEmu(rowH) : Math.round(height / rows.length);
    });
    // Text has the color of the slide, unless the table or the cell has one
    const defaults = inherit({ fontSize: DEF_FONT_SIZE, color: ctx.slide.color }, options);
    const emptyText = el('a:txBody', null, '<a:bodyPr/><a:lstStyle/>', emptyParagraphXml(ctx));
    // Every position needs a cell, including the ones covered by another cell. Rows which are too short get cells which look like the others
    const cells = rows.map(() => new Array(columnCount).fill(el('a:tc', null, emptyText, cellPropsXml(defaults))));
    grid.rows.forEach((row, rowIdx) => row.forEach(gridCell => {
        const { cell, col, colspan, rowspan } = gridCell;
        const opts = inherit(defaults, cell.options);
        const props = cellPropsXml(opts);
        for (let down = 0; down < rowspan; down++) {
            for (let right = 0; right < colspan; right++) {
                const attrs = spanAttrs(gridCell, down, right);
                const isCovered = down > 0 || right > 0;
                cells[rowIdx + down][col + right] = el('a:tc', attrs, isCovered ? emptyText : el('a:txBody', null, '<a:bodyPr/><a:lstStyle/>', paragraphsXml(ctx, cell.runs, opts)), props);
            }
        }
    }));
    return {
        xml: el('a:tbl', null, el('a:tblPr', { rtl: options.rtlMode ? true : undefined, firstRow: options.headerRow ? true : undefined, firstCol: options.headerColumn ? true : undefined }, TABLE_STYLE), el('a:tblGrid', null, columnWidths.map(w => el('a:gridCol', { w }))), cells.map((row, idx) => el('a:tr', { h: rowHeights[idx] }, row))),
        width: columnWidths.reduce((sum, value) => sum + value, 0),
        height: rowHeights.reduce((sum, value) => sum + value, 0),
    };
}
function spanAttrs({ colspan, rowspan }, down, right) {
    return {
        rowSpan: down === 0 && rowspan > 1 ? rowspan : undefined,
        gridSpan: right === 0 && colspan > 1 ? colspan : undefined,
        hMerge: right > 0 ? 1 : undefined,
        vMerge: down > 0 ? 1 : undefined,
    };
}
function cellPropsXml(opts) {
    const [marT, marR, marB, marL] = cellMarginToEmu(opts.margin);
    const [top, right, bottom, left] = getBorders(opts.border);
    const hasBorder = !!opts.border;
    const textDirection = oneOf(opts.textDirection, ['horz', 'vert', 'vert270', 'wordArtVert'], 'horz', 'textDirection');
    // IMPORTANT: The order of borders matters
    const borders = hasBorder && [['lnL', left], ['lnR', right], ['lnT', top], ['lnB', bottom]];
    return el('a:tcPr', {
        marL,
        marR,
        marT,
        marB,
        vert: textDirection === 'horz' ? undefined : textDirection,
        anchor: anchorXml(opts.valign),
    }, borders && borders.map(([name, border]) => {
        const { color = DEF_CELL_BORDER.color } = border ?? {};
        const type = border ? oneOf(border.type, ['none', 'dash', 'solid'], DEF_CELL_BORDER.type, 'border.type') : 'none';
        const pt = toNumber(border?.pt, 'border.pt', [0, 1584], DEF_CELL_BORDER.pt);
        if (type === 'none' || pt <= 0)
            return el(`a:${name}`, { w: 0 }, '<a:noFill/>');
        return el(`a:${name}`, { w: pointsToEmu(pt), cap: 'flat', cmpd: 'sng', algn: 'ctr' }, solidFillXml(color), val('a:prstDash', type === 'dash' ? 'sysDash' : 'solid'));
    }), fillXml(opts.fill));
}

/**
 * Splits tables which are too long for a slide.
 * Text can only be measured by PowerPoint itself, so this relies on estimates (which `autoPageCharWeight` and `autoPageLineWeight` can adjust)
 */
/** Average number of characters which fit in a width equal to the font size */
const CHARS_PER_EM = 2.3;
/** Height of a line, as percentage of the font size (inches per point) */
const LINE_HEIGHT = 1.67;
const POINTS_PER_INCH = 72;
/** Characters of most East Asian scripts are twice as wide */
const WIDE_CHARS = /[ᄀ-ᅟ⺀-꓏가-힣豈-﫿︰-﹯＀-｠￠-￦]/;
/** Space between the title of a slide and a table which continues below it (inches) */
const TITLE_GAP = 0.15;
/**
 * Where a table starts on the slides which continue it (inches): at the top margin, or below the title when the slide master has one.
 * These slides repeat the title of the first one, and the table should not be on top of it
 */
function getNextY(startY, marginTop, presLayout, slideLayout) {
    const title = [...slideLayout?._placeholders.values() ?? []].find(({ placeholderInfo }) => placeholderInfo?.type === 'title');
    if (!title)
        return marginTop;
    const bottom = (coordToEmu(title.options.y, 'Y', presLayout) + Math.abs(coordToEmu(title.options.h, 'Y', presLayout))) / EMU;
    // A table which is next to the title, or above it, has nothing to avoid
    if (!(bottom > marginTop) || startY < bottom)
        return marginTop;
    return Math.min(startY, bottom + TITLE_GAP);
}
function paginateTable(rows, options, presLayout, slideLayout) {
    const slideHeight = presLayout.height / EMU;
    const margins = getTableMargins(options, slideLayout);
    const startY = coordToEmu(options.y, 'Y', presLayout, margins[0]) / EMU;
    const nextY = clamp(options.autoPageSlideStartY, 0, slideHeight, getNextY(startY, margins[0], presLayout, slideLayout));
    const maxHeight = options.h ? Math.abs(coordToEmu(options.h, 'Y', presLayout)) / EMU : Infinity;
    const getCapacity = (pageIdx) => Math.min(maxHeight, slideHeight - margins[2] - (pageIdx === 0 ? startY : nextY));
    const grid = createGrid(rows);
    const width = getTableWidth(options, presLayout, slideLayout);
    const ownWidths = getOwnColumnWidths(options.colW, grid.columnCount);
    const columnWidths = ownWidths ?? getColumnWidths(undefined, grid.columnCount, width);
    const measured = grid.rows.map(row => row.map(cell => measureCell(cell, options, columnWidths)));
    const minHeights = rows.map((_, idx) => clamp(Array.isArray(options.rowH) ? options.rowH[idx] : options.rowH, 0, 100, 0));
    const heights = getRowHeights(measured, minHeights);
    let headerCount = options.autoPageRepeatHeader ? Math.round(clamp(options.autoPageHeaderRows, 0, rows.length, 1)) : 0;
    // A header ends where its cells do: half a cell cannot be repeated
    for (let idx = 0; idx < headerCount; idx++)
        for (const { rowspan } of grid.rows[idx])
            headerCount = Math.max(headerCount, idx + rowspan);
    // When everything is a header, there is nothing to continue
    if (headerCount >= rows.length)
        headerCount = 0;
    let headerHeight = heights.slice(0, headerCount).reduce((sum, height) => sum + height, 0);
    // A header which takes most of a slide leaves no room for the rows it is the header of
    if (headerCount > 0 && headerHeight > getCapacity(1) / 2) {
        const [header, room] = [headerHeight, getCapacity(1)].map(inches => Math.round(inches * 100) / 100);
        warn(`The header of the table is about ${header} inches high, and slides have ${room} inches for the table, so it is not repeated. Use a smaller \`fontSize\`, less text in the header, or fewer \`autoPageHeaderRows\``);
        headerCount = 0;
        headerHeight = 0;
    }
    const pages = [{ rows: [], minHeights: [] }];
    let available = getCapacity(0);
    let isEmpty = true;
    const addRow = (row, height, minHeight) => {
        const page = pages[pages.length - 1];
        page.rows.push(row);
        page.minHeights.push(minHeight);
        available -= height;
        isEmpty = false;
    };
    const addPage = () => {
        pages.push({ rows: rows.slice(0, headerCount), minHeights: minHeights.slice(0, headerCount) });
        available = getCapacity(pages.length - 1) - headerHeight;
        isEmpty = true;
    };
    const nextPageSize = getCapacity(1) - headerHeight;
    for (let idx = 0; idx < rows.length;) {
        // Rows connected by a `rowspan` stay together when possible
        const end = getBlockEnd(grid.rows, idx);
        const blockHeight = heights.slice(idx, end).reduce((sum, height) => sum + height, 0);
        const isHeader = idx < headerCount;
        // NOTE: The start of a page has to accept something, otherwise there is no end to this
        if (blockHeight > available && !isEmpty && !isHeader && (blockHeight <= nextPageSize || available <= 0))
            addPage();
        if (blockHeight <= available || isHeader) {
            for (let row = idx; row < end; row++)
                addRow(rows[row], heights[row], minHeights[row]);
        }
        else if (end - idx === 1 && measured[idx].length > 0) {
            splitRow(measured[idx], minHeights[idx]);
        }
        else {
            for (let row = idx; row < end; row++) {
                const isSplit = heights[row] > available && !isEmpty;
                if (isSplit)
                    addPage();
                addRow(isSplit ? continueSpans(measured, idx, row) : rows[row], heights[row], minHeights[row]);
            }
        }
        idx = end;
    }
    /** Spread the lines of a row over as many pages as needed */
    function splitRow(cells, minHeight) {
        const positions = cells.map(() => 0);
        const isDone = () => cells.every((cell, idx) => positions[idx] >= cell.lines.length);
        while (!isDone()) {
            const parts = cells.map((cell, idx) => {
                const start = positions[idx];
                let height = cell.margins;
                let count = 0;
                while (start + count < cell.lines.length && height + cell.lines[start + count].height <= available)
                    height += cell.lines[start + count++].height;
                return { start, count, height };
            });
            if (parts.every(part => part.count === 0)) {
                if (!isEmpty) {
                    addPage();
                    continue;
                }
                // A table which starts low on its slide has more room on the next ones, so only one line stays here (a table needs a row).
                // Otherwise not even a single line fits on a slide of its own, and more slides would not help
                const most = available < nextPageSize ? 1 : Infinity;
                parts.forEach((part, idx) => {
                    const { lines, margins } = cells[idx];
                    part.count = Math.min(most, lines.length - part.start);
                    part.height = lines.slice(part.start, part.start + part.count).reduce((sum, line) => sum + line.height, margins);
                });
            }
            parts.forEach((part, idx) => (positions[idx] += part.count));
            // The last part makes the row as high as it has to be
            const rest = isDone() ? minHeight : 0;
            addRow(cells.map((cell, idx) => {
                const { start, count } = parts[idx];
                return { ...cell.cell, runs: toRuns(cell.lines.slice(start, start + count), cell.options.bullet, countNumbered(cell.lines.slice(0, start), cell.options.bullet)) };
            }), Math.max(rest, ...parts.map(part => part.height)), rest);
            if (!isDone())
                addPage();
        }
    }
    return pages.map((page, idx) => ({
        rows: page.rows,
        columnCount: grid.columnCount,
        options: {
            ...options,
            // Rows only share the height when there is a single page, as the last one is not full
            ...(pages.length > 1 ? { h: undefined } : {}),
            ...(idx > 0 ? { y: nextY, headerRow: options.headerRow && headerCount > 0 } : {}),
            w: options.w ?? width,
            // Widths which cannot be used were reported once, which is enough
            colW: ownWidths,
            rowH: Array.isArray(options.rowH) ? page.minHeights : options.rowH,
        },
    }));
}
/**
 * Estimate how high a table is (inches), going by its text and the minimum height of its rows
 * @param width - width which the columns share when they have none of their own, when it is not what the options say (inches)
 * @param columnCount - number of columns of the whole table, when this is a part of it
 */
function estimateTableHeight(rows, options, presLayout, slideLayout, width, columnCount = 0) {
    const grid = createGrid(rows);
    const columnWidths = getColumnWidths(options.colW, Math.max(grid.columnCount, columnCount), width ?? getTableWidth(options, presLayout, slideLayout));
    const measured = grid.rows.map(row => row.map(cell => measureCell(cell, options, columnWidths)));
    const minHeights = rows.map((_, idx) => clamp(Array.isArray(options.rowH) ? options.rowH[idx] : options.rowH, 0, 100, 0));
    const height = getRowHeights(measured, minHeights).reduce((sum, value) => sum + value, 0);
    return Math.max(height, options.h ? Math.abs(coordToEmu(options.h, 'Y', presLayout)) / EMU : 0);
}
/**
 * Estimate how high a text is (inches)
 * @param options - options of the text as a whole
 * @param width - space the lines have (inches)
 * @param scale - size of the characters, compared to their font size
 */
function estimateTextHeight(runs, options, width, defaultSize, scale = 1) {
    return estimateTextSize(runs, options, width, defaultSize, scale).h;
}
/** Text boxes have wider characters on average than the numbers and short words of tables */
const TEXT_BOX_CHAR_WEIGHT = -0.2;
/** Space which a bullet and the indent of its text take up (inches) */
const BULLET_INDENT = 0.375;
/**
 * Estimate the space which the text of a text box needs (inches): the width of its longest line, and the height of all lines
 * @param width - space the lines have (inches)
 * @param scale - size of the characters, compared to their font size
 */
function estimateTextSize(runs, options, width, defaultSize, scale = 1) {
    const hasBullet = runs.some(run => run.options.bullet ?? options.bullet);
    const indent = hasBullet ? BULLET_INDENT : 0;
    const defaultFontSize = toFontSize(options.fontSize, defaultSize);
    // NOTE: A bullet of the box as a whole is for every paragraph, while a bullet of a run starts one
    const items = runs.map(run => ({ text: run.text, options: inherit({ fontSize: options.fontSize }, run.options) }));
    const lines = toLines(items, defaultFontSize, Math.max(0.1, (width - indent) / scale), { autoPageCharWeight: TEXT_BOX_CHAR_WEIGHT });
    const widest = Math.max(0, ...lines.map(line => line.pieces.reduce((sum, piece, idx) => {
        const text = idx === line.pieces.length - 1 ? piece.text.trimEnd() : piece.text;
        return sum + (measureText(text) * toFontSize(piece.run.options.fontSize, defaultFontSize)) / (CHARS_PER_EM + TEXT_BOX_CHAR_WEIGHT) / POINTS_PER_INCH;
    }, 0)));
    const paragraphs = 1 + runs.filter((run, idx) => idx < runs.length - 1 && (run.options.breakLine || runs[idx + 1].options.bullet)).length;
    const exact = clamp(options.lineSpacing, 0, 1584, 0) / POINTS_PER_INCH;
    const multiple = clamp(options.lineSpacingMultiple, 0, 132, 1) || 1;
    const text = lines.reduce((sum, line) => sum + (exact || line.height * multiple), 0);
    const between = (clamp(options.paraSpaceBefore, 0, 1584, 0) + clamp(options.paraSpaceAfter, 0, 1584, 0)) / POINTS_PER_INCH;
    return { w: Math.min(width, widest * scale + indent), h: (text + paragraphs * between) * scale };
}
function measureCell(gridCell, tableOptions, columnWidths) {
    const options = inherit(inherit({ fontSize: DEF_FONT_SIZE }, tableOptions), gridCell.cell.options);
    const [top, right, bottom, left] = cellMarginToEmu(options.margin).map(emu => emu / EMU);
    const width = columnWidths.slice(gridCell.col, gridCell.col + gridCell.colspan).reduce((sum, value) => sum + value, 0);
    // The default margins are part of the estimated number of characters
    const lines = toLines(gridCell.cell.runs, toFontSize(options.fontSize, DEF_FONT_SIZE), Math.max(0.1, width - Math.max(0, left + right - 0.2)), tableOptions);
    return { ...gridCell, options, lines, margins: top + bottom, height: top + bottom + lines.reduce((sum, line) => sum + line.height, 0) };
}
/** Font size (points) as it ends up in the file */
const toFontSize = (value, fallback) => clamp(value, 1, MAX_FONT_SIZE, fallback);
/** Break text into the lines it has in a column of this width (inches) */
function toLines(runs, defaultSize, width, options) {
    const charsPerEm = CHARS_PER_EM + clamp(options.autoPageCharWeight, -1, 1, 0);
    const lineHeight = (LINE_HEIGHT + clamp(options.autoPageLineWeight, -1, 1, 0)) / 100;
    const maxWidth = width * POINTS_PER_INCH;
    const lines = [];
    let pieces = [];
    let used = 0;
    const endLine = () => {
        const size = Math.max(...pieces.map(piece => toFontSize(piece.run.options.fontSize, defaultSize)));
        lines.push({ pieces, height: size * lineHeight });
        pieces = [];
        used = 0;
    };
    let startsParagraph = true;
    let lead;
    for (const run of runs.length > 0 ? runs : [{ text: '', options: {} }]) {
        if (pieces.length > 0 && (run.options.bullet || run.options.softBreakBefore))
            endLine();
        if (run.options.bullet)
            startsParagraph = true;
        if (startsParagraph || !lead)
            lead = run;
        const charWidth = toFontSize(run.options.fontSize, defaultSize) / charsPerEm;
        for (const word of splitWords(run.text, Math.max(1, Math.floor(maxWidth / charWidth)))) {
            const wordWidth = measureText(word) * charWidth;
            if (pieces.length > 0 && used + measureText(word.trimEnd()) * charWidth > maxWidth)
                endLine();
            const last = pieces[pieces.length - 1];
            if (last?.run === run)
                last.text += word;
            else
                pieces.push({ run, text: word, endsLine: false, startsParagraph, lead });
            startsParagraph = false;
            used += wordWidth;
        }
        if (run.options.breakLine) {
            pieces[pieces.length - 1].endsLine = true;
            endLine();
            startsParagraph = true;
        }
    }
    if (pieces.length > 0)
        endLine();
    return lines;
}
function measureText(text) {
    let width = 0;
    for (const char of text)
        width += WIDE_CHARS.test(char) ? 2 : 1;
    return width;
}
/** Split text after its spaces. Words which are too long for a line are broken as well */
function splitWords(text, maxLength) {
    const words = text.match(/\S+\s*|\s+/g) ?? [''];
    return words.flatMap(word => {
        if (measureText(word.trimEnd()) <= maxLength)
            return [word];
        // NOTE: A word can be as long as a book, so every character is looked at once
        const parts = [];
        let [part, width] = ['', 0];
        for (const char of word) {
            const charWidth = measureText(char);
            if (part && width + charWidth > maxLength) {
                parts.push(part);
                part = '';
                width = 0;
            }
            part += char;
            width += charWidth;
        }
        return [...parts, part];
    });
}
const isNumbered = (bullet) => typeof bullet === 'object' && bullet?.type === 'number';
/**
 * Count the items of the numbered list which these lines end with
 * @param inherited - bullet of the text as a whole, for paragraphs without their own
 */
function countNumbered(lines, inherited) {
    let count = 0;
    for (const { pieces } of lines) {
        for (const { run, startsParagraph } of pieces) {
            if (startsParagraph)
                count = isNumbered(run.options.bullet ?? inherited) ? count + 1 : 0;
        }
    }
    return count;
}
/** What a paragraph gets from the text it starts with */
const PARAGRAPH_OPTIONS = ['align', 'indentLevel', 'lineSpacing', 'lineSpacingMultiple', 'paraSpaceAfter', 'paraSpaceBefore', 'rtlMode', 'tabStops'];
/**
 * Reverse of `toLines()`, for some of the lines
 * @param inherited - bullet of the text as a whole, for paragraphs without their own
 * @param numbersBefore - number of items which the numbered list has before these lines, when they go on with it
 */
function toRuns(lines, inherited, numbersBefore = 0) {
    const result = [];
    for (const { pieces } of lines) {
        for (const piece of pieces) {
            const last = result[result.length - 1];
            if (last?.run === piece.run && !last.endsLine)
                Object.assign(last, { text: last.text + piece.text, endsLine: piece.endsLine });
            else
                result.push({ ...piece });
        }
    }
    let isSameList = true;
    return result.map(({ run, text, endsLine, startsParagraph, lead }, idx) => {
        const options = { ...run.options, breakLine: endsLine };
        const bullet = lead.options.bullet ?? inherited;
        const own = typeof bullet === 'object' && bullet !== null ? bullet : {};
        if (idx === 0 && !startsParagraph) {
            // The rest of a paragraph which began on the slide before looks the same
            if (run !== lead)
                for (const key of PARAGRAPH_OPTIONS)
                    Object.assign(options, { [key]: options[key] ?? lead.options[key] });
            // And the rest of a list item is not a new item
            const continued = { ...own, continued: true };
            if (bullet)
                options.bullet = continued;
        }
        else if (startsParagraph) {
            isSameList && (isSameList = isNumbered(bullet));
            // A numbered list goes on with the number which follows
            if (isSameList && numbersBefore > 0)
                options.bullet = { ...own, numberStartAt: Math.round(clamp(own.numberStartAt, 1, 32767, 1)) + numbersBefore };
        }
        return { text, options };
    });
}
function getRowHeights(rows, minHeights) {
    const heights = rows.map((row, idx) => Math.max(minHeights[idx], ...row.filter(cell => cell.rowspan === 1).map(cell => cell.height)));
    // PowerPoint makes the last row higher when a cell needs more space than its rows have
    rows.forEach((row, idx) => row.forEach(({ rowspan, height }) => {
        const total = heights.slice(idx, idx + rowspan).reduce((sum, value) => sum + value, 0);
        if (rowspan > 1 && height > total)
            heights[idx + rowspan - 1] += height - total;
    }));
    return heights;
}
/** @returns index of the first row after `start` which no cell extends to */
function getBlockEnd(rows, start) {
    let end = start + 1;
    for (let idx = start; idx < end; idx++)
        for (const { rowspan } of rows[idx])
            end = Math.max(end, idx + rowspan);
    return end;
}
/** Get the cells of a row, including what is left of the cells which started on the previous page */
function continueSpans(rows, blockStart, rowIdx) {
    const cells = rows[rowIdx].map(({ cell, col }) => ({ cell, col }));
    for (let idx = blockStart; idx < rowIdx; idx++) {
        for (const { cell, col, rowspan } of rows[idx]) {
            const rest = idx + rowspan - rowIdx;
            if (rest > 0)
                cells.push({ col, cell: { runs: [], options: { ...cell.options, rowspan: rest } } });
        }
    }
    return cells.sort((a, b) => a.col - b.col).map(({ cell }) => cell);
}

/** Creates connectors: lines between two objects, which PowerPoint keeps attached when one of them moves */
/** Shapes having a connection site in the middle of each side, in this order */
const SITES = ['top', 'left', 'bottom', 'right'];
const CLOCKWISE = ['top', 'right', 'bottom', 'left'];
/** @returns the side which is where `side` would be after turning it (degrees, clockwise, to the nearest quarter turn) */
const turnSide = (side, degrees) => CLOCKWISE[(((CLOCKWISE.indexOf(side) + Math.round(degrees / 90)) % 4) + 4) % 4];
const FOUR_SITES = [
    'rect', 'roundRect', 'diamond', 'foldedCorner', 'plaque', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartInternalStorage',
    'flowChartPredefinedProcess', 'flowChartPreparation', 'flowChartProcess', 'flowChartTerminator',
];
/** These have another site between every two of them */
const EIGHT_SITES = ['ellipse', 'flowChartConnector', 'flowChartOr', 'flowChartSummingJunction'];
/** Distance between an object and a line which goes around it */
const DETOUR = EMU / 4;
const MIN_SIZE = 12700;
const PRESETS = { straight: 'straightConnector1', elbow: 'bentConnector', curved: 'curvedConnector' };
function createConnector(ctx, { options, objectName }, identity) {
    const from = findTarget(ctx, options.from, objectName);
    const to = findTarget(ctx, options.to, objectName);
    const { fromSide, toSide, start, end } = getConnectorEnds(from, to, options);
    // A line leaves in the direction its side faces, which is another one for an object which is turned
    const { transform, preset, adjust } = route(options.type ?? 'straight', start, end, turnSide(fromSide, from.rotate ?? 0), turnSide(toSide, to.rotate ?? 0));
    const xml = el('p:cxnSp', null, el('p:nvCxnSpPr', null, identity, el('p:cNvCxnSpPr', null, siteXml('a:stCxn', from, fromSide), siteXml('a:endCxn', to, toSide)), '<p:nvPr/>'), el('p:spPr', null, transform, el('a:prstGeom', { prst: preset }, el('a:avLst', null, adjust !== undefined && el('a:gd', { name: 'adj1', fmla: `val ${adjust}` }))), lineXml(options.line ?? {})));
    return { xml, box: { x: Math.min(start.x, end.x), y: Math.min(start.y, end.y), w: Math.abs(end.x - start.x), h: Math.abs(end.y - start.y) } };
}
/** Where a line starts and ends, and the sides of the objects which it leaves from and arrives at (EMU) */
function getConnectorEnds(from, to, options) {
    const fromSide = options.fromSide ?? getFacingSide(from, to);
    const toSide = options.toSide ?? getFacingSide(to, from);
    return { fromSide, toSide, start: getSidePoint(from, fromSide), end: getSidePoint(to, toSide) };
}
/**
 * The corners of a line, as PowerPoint draws it (EMU). Straight lines have two. Elbow lines turn at right angles, in the way `route()` sets them up.
 * Curved lines are drawn through the same corners, rounded off, so they are returned as a smoothed version of them
 */
function getConnectorPath(type, start, end, fromSide, toSide) {
    if (type === 'straight')
        return [start, end];
    const isVertical = (side) => side === 'top' || side === 'bottom';
    const startsVertical = isVertical(fromSide);
    const [dx, dy] = [end.x - start.x, end.y - start.y];
    const along = startsVertical ? dy : dx;
    // A bend in the direction which the line leaves in: one turn, or two when it arrives in the same direction (three parts)
    let corners;
    if (startsVertical === isVertical(toSide)) {
        let middle = along / 2;
        if (fromSide === toSide) {
            const isForward = fromSide === 'right' || fromSide === 'bottom';
            middle = isForward ? Math.max(0, along) + DETOUR : Math.min(0, along) - DETOUR;
        }
        corners = startsVertical
            ? [start, { x: start.x, y: start.y + middle }, { x: end.x, y: start.y + middle }, end]
            : [start, { x: start.x + middle, y: start.y }, { x: start.x + middle, y: end.y }, end];
    }
    else {
        corners = [start, startsVertical ? { x: start.x, y: end.y } : { x: end.x, y: start.y }, end];
    }
    if (type === 'elbow')
        return corners;
    // Corner cutting (Chaikin) comes close to the curve
    let path = corners;
    for (let round = 0; round < 3; round++) {
        path = [path[0], ...path.slice(0, -1).flatMap((point, idx) => {
                const next = path[idx + 1];
                return [{ x: point.x * 0.75 + next.x * 0.25, y: point.y * 0.75 + next.y * 0.25 }, { x: point.x * 0.25 + next.x * 0.75, y: point.y * 0.25 + next.y * 0.75 }];
            }), path[path.length - 1]];
    }
    return path;
}
function findTarget(ctx, target, name) {
    if (typeof target === 'string') {
        const placed = ctx.placed.get(target);
        if (placed) {
            if (ctx.duplicates.has(target))
                warn(`${name} refers to "${target}", which is the \`objectName\` of more than one object. It is attached to the first one`);
            return placed;
        }
        const names = [...ctx.placed.keys()];
        const hint = closest(target, names);
        throw new Error(`${name} refers to "${target}", but there is no object with this \`objectName\`.${hint ? ` Did you mean "${hint}"?` : ''} (available: ${listNames(names) || 'none'})`);
    }
    const layout = ctx.slide._presLayout;
    return { box: { x: coordToEmu(target.x, 'X', layout), y: coordToEmu(target.y, 'Y', layout), w: 0, h: 0 } };
}
/** Side of an object which is closest to another one */
function getFacingSide(target, { box: other }) {
    const { box } = target;
    // The sides of an object which is turned are somewhere else
    if ((target.rotate ?? 0) % 360 !== 0) {
        const center = { x: other.x + other.w / 2, y: other.y + other.h / 2 };
        const distance = (side) => {
            const point = getSidePoint(target, side);
            return Math.hypot(point.x - center.x, point.y - center.y);
        };
        return SITES.reduce((best, side) => (distance(side) < distance(best) ? side : best));
    }
    const gapX = Math.max(other.x - (box.x + box.w), box.x - (other.x + other.w));
    const gapY = Math.max(other.y - (box.y + box.h), box.y - (other.y + other.h));
    if (gapX >= gapY)
        return other.x + other.w / 2 >= box.x + box.w / 2 ? 'right' : 'left';
    return other.y + other.h / 2 >= box.y + box.h / 2 ? 'bottom' : 'top';
}
function getSidePoint({ box, rotate = 0 }, side) {
    const center = { x: box.x + box.w / 2, y: box.y + box.h / 2 };
    const offset = { top: { x: 0, y: -box.h / 2 }, right: { x: box.w / 2, y: 0 }, bottom: { x: 0, y: box.h / 2 }, left: { x: -box.w / 2, y: 0 } }[side];
    // Sides rotate together with their object
    const { x, y } = rotatePoint(offset, rotate);
    return { x: Math.round(center.x + x), y: Math.round(center.y + y) };
}
/** Attach the line. This only works for objects of which the connection sites are known */
function siteXml(tag, { id, obj, frame }, side) {
    if (id === undefined || (obj?.type !== 'text' && obj?.type !== 'image'))
        return '';
    const shape = obj.type === 'text' ? obj.shape : obj.options.shape ?? (obj.options.rounding ? 'ellipse' : 'rect');
    // Sites belong to the frame of the shape. A photo which is stored on its side has a frame which is turned within its box
    const { flipH, flipV } = frame ?? obj.options;
    const own = turnSide(side, -(frame?.rotate ?? 0));
    const isMirrored = own === 'top' || own === 'bottom' ? flipV : flipH;
    const idx = (SITES.indexOf(own) + (isMirrored ? 2 : 0)) % 4;
    if (FOUR_SITES.includes(shape))
        return el(tag, { id, idx });
    if (EIGHT_SITES.includes(shape))
        return el(tag, { id, idx: idx * 2 });
    return '';
}
/**
 * Determine which shape the line has, and how to mirror and rotate it.
 * Connectors start in the top left corner going right, and end in the bottom right corner
 */
function route(type, start, end, fromSide, toSide) {
    const isVertical = (side) => side === 'top' || side === 'bottom';
    const [dx, dy] = [end.x - start.x, end.y - start.y];
    const transformXml = (x, y, w, h, attrs) => el('a:xfrm', { rot: attrs.rot, flipH: attrs.flipH || undefined, flipV: attrs.flipV || undefined }, el('a:off', { x: Math.round(x), y: Math.round(y) }), el('a:ext', { cx: w, cy: h }));
    if (type === 'straight') {
        return { preset: PRESETS.straight, transform: transformXml(Math.min(start.x, end.x), Math.min(start.y, end.y), Math.abs(dx), Math.abs(dy), { flipH: dx < 0, flipV: dy < 0 }) };
    }
    const startsVertical = isVertical(fromSide);
    // One bend is enough when the line ends in another direction
    const preset = `${PRESETS[type]}${startsVertical === isVertical(toSide) ? 3 : 2}`;
    // Along the direction in which the line starts, and across
    const along = startsVertical ? dy : dx;
    const across = startsVertical ? dx : dy;
    let length = Math.abs(along);
    // Lines between the same side of two objects go around them
    let adjust;
    if (fromSide === toSide) {
        const isForward = fromSide === 'right' || fromSide === 'bottom';
        const detour = isForward ? Math.max(0, along) + DETOUR : Math.min(0, along) - DETOUR;
        length = Math.max(MIN_SIZE, length);
        adjust = percentToXml((detour / (along < 0 ? -length : length)) * 100);
    }
    if (!startsVertical) {
        return { preset, adjust, transform: transformXml(Math.min(start.x, end.x), Math.min(start.y, end.y), length, Math.abs(across), { flipH: along < 0, flipV: across < 0 }) };
    }
    // Rotate by a quarter turn around the center, as PowerPoint does
    const center = { x: start.x + dx / 2, y: start.y + dy / 2 };
    const isDown = along >= 0;
    return {
        preset,
        adjust,
        transform: transformXml(center.x - length / 2, center.y - Math.abs(across) / 2, length, Math.abs(across), { rot: (isDown ? 90 : 270) * 60000, flipV: isDown ? across > 0 : across < 0 }),
    };
}

/** Creates the XML of everything that can be on a slide */
const hasPosition = ({ x, y, w, h }) => [x, y, w, h].some(value => value !== undefined && value !== null);
/**
 * Position of an object. Anything missing comes from its placeholder (if any), and then from the defaults (inches)
 * @param mirror - is told whether the width or height is negative, which is how a line says that it goes left or up
 */
function getBox(ctx, options, placeholder, defaults, mirror) {
    const layout = ctx.slide._presLayout;
    const inherited = placeholder?.options ?? {};
    const get = (key) => coordToEmu(options[key] ?? inherited[key] ?? defaults[key], key === 'x' || key === 'w' ? 'X' : 'Y', layout);
    const box = { x: get('x'), y: get('y'), w: get('w'), h: get('h') };
    // IMPORTANT: Files with a negative size do not open
    if (mirror)
        Object.assign(mirror, { flipH: box.w < 0, flipV: box.h < 0 });
    if (box.w < 0)
        Object.assign(box, { x: box.x + box.w, w: -box.w });
    if (box.h < 0)
        Object.assign(box, { y: box.y + box.h, h: -box.h });
    return box;
}
function getPlaceholder(ctx, name) {
    if (!name)
        return undefined;
    const placeholders = ctx.slide._slideLayout?._placeholders;
    const placeholder = placeholders?.get(name);
    if (!placeholder) {
        const names = [...placeholders?.keys() ?? []];
        const hint = closest(String(name), names);
        warn(`Unknown placeholder: "${name}"${hint ? `. Did you mean "${hint}"?` : ''} (${names.length > 0 ? `available: ${listNames(names)}` : 'the slide master has none: add `masterName` to `addSlide()`'})`);
    }
    return placeholder;
}
function placeholderXml$1(placeholder, isLayout = false) {
    const info = placeholder?.placeholderInfo;
    return info ? el('p:ph', { type: info.type, idx: info.idx, hasCustomPrompt: (isLayout && info.hasPrompt) || undefined }) : '';
}
/** Create `p:cNvPr`, which identifies and describes an object */
function identityXml(ctx, id, obj, options = {}) {
    return el('p:cNvPr', { id, name: obj.objectName, descr: obj.altText }, options.isMedia && '<a:hlinkClick r:id="" action="ppaction://media"/>', hyperlinkXml(ctx, options.hyperlink), obj.decorative && el('a:extLst', null, el('a:ext', { uri: '{C183D7F6-B498-43B3-948B-1728B52AA6E4}' }, el('adec:decorative', { 'xmlns:adec': NS.adec, val: 1 }))));
}
function transformXml(tag, box, options = {}) {
    // Apps write angles from 0 to 360 degrees, so that is what they are sure to read
    const rotate = wrapDegrees(toNumber(options.rotate, 'rotate') ?? 0);
    return el(tag, { rot: rotate ? degreesToXml(rotate) : undefined, flipH: options.flipH ? true : undefined, flipV: options.flipV ? true : undefined }, el('a:off', { x: box.x, y: box.y }), el('a:ext', { cx: box.w, cy: box.h }));
}
/** Create a list of objects, in their original order */
function objectsXml(ctx, objects) {
    return finishObjects(objects, objects.map(obj => prepareObject(ctx, obj)));
}
/**
 * Create an object, or at least find out where it is.
 * Connectors need the position of other objects, including the ones added later and the ones in groups.
 * That is why they are created last, and groups (which can have connectors) wait for them
 * @returns creates what is left
 */
function prepareObject(ctx, obj) {
    const create = (item, id, task) => {
        const result = within(`"${item.objectName}"`, () => task(id, item));
        if (ctx.placed.has(item.objectName))
            ctx.duplicates.add(item.objectName);
        else
            ctx.placed.set(item.objectName, { id, box: result.box, obj: item, rotate: getRotation(item), frame: result.frame });
        return result;
    };
    if (obj.type === 'connector')
        return () => create(obj, ctx.nextShapeId(), (id, item) => createConnector(ctx, item, identityXml(ctx, id, item)));
    if (obj.type === 'group') {
        const id = ctx.nextShapeId();
        const children = obj.children.map(child => prepareObject(ctx, child));
        return () => create(obj, id, (_, item) => createGroup(ctx, id, item, finishObjects(item.children, children)));
    }
    const result = create(obj, obj.type === 'media' ? mediaShapeId(obj.linkRelId) : ctx.nextShapeId(), (id, item) => {
        switch (item.type) {
            case 'chart': return createChart(ctx, id, item);
            case 'image': return createImage(ctx, id, item);
            case 'media': return createMedia(ctx, id, item);
            case 'table': return createTable(ctx, id, item);
            case 'text': return createShape(ctx, id, item);
        }
    });
    return () => result;
}
/** Create what `prepareObject()` left for later: first groups, as connectors can be attached to them */
function finishObjects(objects, pending) {
    const results = [];
    objects.forEach((obj, idx) => {
        if (obj.type !== 'connector')
            results[idx] = pending[idx]();
    });
    objects.forEach((obj, idx) => {
        if (obj.type === 'connector')
            results[idx] = pending[idx]();
    });
    return results;
}
function getRotation(obj) {
    const rotate = obj.type === 'group' ? obj.rotate : obj.type === 'text' || obj.type === 'image' ? obj.options.rotate : 0;
    return Number.isFinite(Number(rotate)) ? Number(rotate) : 0;
}
// Text and shapes ==================================================================================
function createShape(ctx, id, obj) {
    const { options: opts, runs, shape } = obj;
    const isLayout = !!obj.placeholderInfo;
    const placeholder = isLayout ? obj : getPlaceholder(ctx, obj.placeholder);
    const isLine = shape === 'line' || /Connector\d$/.test(shape);
    const mirror = { flipH: false, flipV: false };
    // A line from right to left, or from bottom to top, is the mirror image of one which goes the usual way.
    // Other shapes are the same shape wherever their size is measured from: mirrored text would be upside down
    const box = getBox(ctx, opts, placeholder, { x: 0, y: 0, w: '75%', h: isLine ? 0 : 0.3 }, isLine ? mirror : undefined);
    const transform = { rotate: opts.rotate, flipH: !!opts.flipH !== mirror.flipH, flipV: !!opts.flipV !== mirror.flipV };
    // Placeholders on a slide inherit their look from the slide layout
    const isInherited = !!placeholder && !isLayout;
    // A link belongs to the text, unless there is a shape to click on
    const isButton = runs === null || !!opts.shape;
    const textOptions = isButton ? { ...opts, hyperlink: undefined } : opts;
    const xml = el('p:sp', null, el('p:nvSpPr', null, identityXml(ctx, id, obj, { hyperlink: isButton ? opts.hyperlink : undefined }), el('p:cNvSpPr', { txBox: (!placeholder && runs !== null && (opts.isTextBox ?? !opts.shape)) || undefined }, placeholder && '<a:spLocks noGrp="1"/>'), el('p:nvPr', null, placeholderXml$1(placeholder, isLayout))), el('p:spPr', null, (!isInherited || hasPosition(opts) || opts.rotate || opts.flipH || opts.flipV) && transformXml('a:xfrm', box, transform), (!isInherited || opts.shape) && geometryXml(shape, opts, box), opts.fill ? fillXml(opts.fill) : !isInherited && '<a:noFill/>', opts.line && lineXml(opts.line), opts.shadow && shadowXml(opts.shadow, DEF_TEXT_SHADOW)), runs && el('p:txBody', null, bodyPropsXml(opts, !!placeholder, opts.fit === 'shrink' && !placeholder ? getFontScale(runs, opts, box) : 1), isLayout ? listStyleXml(ctx, opts) : '<a:lstStyle/>', paragraphsXml(ctx, runs, isLayout ? {} : { ...textOptions, color: opts.color ?? (placeholder ? undefined : ctx.slide.color) })));
    return { xml, box };
}
/** Default space between the edge of a text box and its text (points) */
const TEXT_MARGIN = [3.6, 7.2, 3.6, 7.2];
/** Font size of text without one (points) */
const TEXT_FONT_SIZE = 18;
/**
 * Estimate how much smaller text has to be to fit its box
 * @returns 1 when it fits, down to 0.25
 */
function getFontScale(runs, opts, box) {
    const [top, right, bottom, left] = toSides(opts.margin, TEXT_MARGIN).map(points => points / 72);
    const [width, height] = [box.w / EMU - left - right, box.h / EMU - top - bottom];
    // Sideways text is measured the other way around, which is not worth an estimate
    if (!(width > 0 && height > 0) || (opts.vert && opts.vert !== 'horz') || opts.wrap === false)
        return 1;
    for (let percent = 100; percent > 25; percent -= 5) {
        if (estimateTextHeight(runs, opts, width, TEXT_FONT_SIZE, percent / 100) <= height)
            return percent / 100;
    }
    return 0.25;
}
/**
 * Shapes with corners which `rectRadius` makes round, and the name of the value which does so.
 * PowerPoint asks to repair a file in which a shape with two values has only one of them, so the second one comes along with its default
 */
const ROUND_GUIDES = new Map([['roundRect', ['adj']], ['round1Rect', ['adj']], ['plaque', ['adj']], ['round2SameRect', ['adj1', 0]], ['round2DiagRect', ['adj1', 0]], ['snipRoundRect', ['adj1', 16667]]]);
/** Shapes which are part of a circle, from one angle to another */
const ARC_SHAPES = ['arc', 'blockArc', 'chord', 'pie'];
function geometryXml(shape, options, box) {
    const hasPath = options.svgPath !== undefined && options.svgPath !== null;
    if (shape === 'custGeom')
        return customGeometryXml(hasPath ? readSvgPath(options.svgPath, options.viewBox, { width: box.w / EMU, height: box.h / EMU }) : options.points ?? [], box);
    if (hasPath)
        warn(`\`svgPath\` has no effect on the shape \`${shape}\`. Use it with \`custGeom\``);
    const radius = toNumber(options.rectRadius, 'rectRadius', [0, 1000]);
    // A rectangle with round corners is a shape of its own
    const preset = shape === 'rect' && radius ? 'roundRect' : shape;
    const guides = [];
    const roundGuide = ROUND_GUIDES.get(preset);
    if (radius && roundGuide) {
        const [name, second] = roundGuide;
        guides.push([name, Math.min(50000, Math.round((radius * EMU * 100000) / Math.max(1, Math.min(box.w, box.h))))]);
        if (second !== undefined)
            guides.push(['adj2', second]);
    }
    else if (radius)
        warn(`\`rectRadius\` has no effect on the shape \`${shape}\`. Use it with: rect, ${[...ROUND_GUIDES.keys()].join(', ')}`);
    const { angleRange, arcThicknessRatio } = options;
    const hasThickness = preset === 'blockArc' && arcThicknessRatio !== undefined && arcThicknessRatio !== null;
    if ((angleRange !== undefined && angleRange !== null) || hasThickness) {
        // Without angles, a `blockArc` is the upper half of a circle
        const angles = Array.isArray(angleRange) ? angleRange.map(Number) : hasThickness && (angleRange === undefined || angleRange === null) ? [180, 0] : [];
        if (!ARC_SHAPES.includes(preset))
            warn(`\`angleRange\` has no effect on the shape \`${shape}\`. Use it with: ${ARC_SHAPES.join(', ')}`);
        else if (angles.length !== 2 || !angles.every(Number.isFinite))
            warn(`\`angleRange\` should be two angles in degrees, such as [270, 0], not ${describe(angleRange)}. It is ignored`);
        else {
            guides.push(['adj1', degreesToXml(wrapDegrees(angles[0]))], ['adj2', degreesToXml(wrapDegrees(angles[1]))]);
            if (hasThickness)
                guides.push(['adj3', Math.round(toNumber(arcThicknessRatio, 'arcThicknessRatio', [0, 1], 0.5) * 50000)]);
        }
    }
    return el('a:prstGeom', { prst: preset }, el('a:avLst', null, guides.map(([name, value]) => el('a:gd', { name, fmla: `val ${value}` }))));
}
/** Create the outline of a shape from points, which are relative to the top left corner of the shape */
function customGeometryXml(points, box) {
    const size = { width: box.w, height: box.h };
    if (!Array.isArray(points))
        throw new Error(`\`points\` should be an array of points, not ${describe(points)}`);
    const path = points.map((point, idx) => {
        const at = (value, axis) => {
            if (!isCoord(value))
                throw new Error(`\`points[${idx}]\` has an invalid position: ${describe(value)}. Use inches from the top left corner of the shape (1.5), or a percentage of its size ('50%')`);
            return coordToEmu(value, axis, size);
        };
        const pointXml = (x, y) => el('a:pt', { x: at(x, 'X'), y: at(y, 'Y') });
        if (!isPlainObject(point))
            throw new Error(`\`points[${idx}]\` should be an object such as { x: 1, y: 2 } or { close: true }, not ${describe(point)}`);
        if ('close' in point)
            return '<a:close/>';
        const end = pointXml(point.x, point.y);
        if (!('curve' in point) || !point.curve)
            return el(('moveTo' in point && point.moveTo) || idx === 0 ? 'a:moveTo' : 'a:lnTo', null, end);
        const { curve } = point;
        switch (curve.type) {
            case 'arc': return el('a:arcTo', { wR: at(curve.wR, 'X'), hR: at(curve.hR, 'Y'), stAng: degreesToXml(curve.stAng), swAng: degreesToXml(curve.swAng) });
            case 'cubic': return el('a:cubicBezTo', null, pointXml(curve.x1, curve.y1), pointXml(curve.x2, curve.y2), end);
            case 'quadratic': return el('a:quadBezTo', null, pointXml(curve.x1, curve.y1), end);
            default: throw new Error(`\`points[${idx}]\` has an unknown kind of curve: ${describe(curve.type)} (options: arc, cubic, quadratic)`);
        }
    });
    return el('a:custGeom', null, '<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>', el('a:pathLst', null, el('a:path', { w: Math.max(1, box.w), h: Math.max(1, box.h) }, path)));
}
/** Placeholders without content need to be on the slide, otherwise PowerPoint does not show their prompt */
function emptyPlaceholderXml(ctx, placeholder) {
    const isText = ['body', 'title'].includes(placeholder.placeholderInfo?.type ?? '');
    return el('p:sp', null, el('p:nvSpPr', null, identityXml(ctx, ctx.nextShapeId(), { ...placeholder, altText: undefined }), '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>', el('p:nvPr', null, placeholderXml$1(placeholder))), '<p:spPr/>', isText && el('p:txBody', null, '<a:bodyPr/><a:lstStyle/>', emptyParagraphXml(ctx)));
}
/**
 * Create the title of a slide which has no place for one. It is above the slide, so only screen readers and the outline show it.
 * NOTE: PowerPoint does the same for "Add Hidden Slide Title"
 */
function hiddenTitleXml(ctx, title) {
    const height = EMU / 2;
    return el('p:sp', null, el('p:nvSpPr', null, el('p:cNvPr', { id: ctx.nextShapeId(), name: 'Title' }), '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>', '<p:nvPr><p:ph type="title"/></p:nvPr>'), el('p:spPr', null, transformXml('a:xfrm', { x: 0, y: -height * 1.5, w: ctx.slide._presLayout.width, h: height }), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'), el('p:txBody', null, bodyPropsXml({}, false), '<a:lstStyle/>', paragraphsXml(ctx, [{ text: title, options: {} }], { fontSize: 18 })));
}
// Images and media =================================================================================
/** Pixels per inch, for images without a size */
const PPI$1 = 96;
/**
 * How to show a photo the way it was taken, by its EXIF orientation: mirror it, and then turn it (degrees, clockwise).
 * `sides` tells which side people see (left, top, right, bottom as 0-3) for each side of the file
 */
const ORIENTATIONS = new Map([
    [2, { rotate: 0, flipH: true, sides: [2, 1, 0, 3] }],
    [3, { rotate: 180, sides: [2, 3, 0, 1] }],
    [4, { rotate: 0, flipV: true, sides: [0, 3, 2, 1] }],
    [5, { rotate: 90, flipV: true, sides: [1, 0, 3, 2] }],
    [6, { rotate: 90, sides: [1, 2, 3, 0] }],
    [7, { rotate: 270, flipV: true, sides: [3, 2, 1, 0] }],
    [8, { rotate: 270, sides: [3, 0, 1, 2] }],
]);
/** Shapes which look the same after a quarter turn and in a mirror, apart from their size */
const UPRIGHT_SHAPES = ['rect', 'roundRect', 'ellipse'];
const cropXml = (crop) => (crop ? el('a:srcRect', { l: percentToXml(crop[0] * 100), t: percentToXml(crop[1] * 100), r: percentToXml(crop[2] * 100), b: percentToXml(crop[3] * 100) }) : '');
function createImage(ctx, id, obj) {
    const { options: opts, relId } = obj;
    const layout = ctx.slide._presLayout;
    const rel = ctx.rels[relId - 1];
    const file = 'media' in rel ? ctx.media.get(rel.media) : undefined;
    const placeholder = getPlaceholder(ctx, obj.placeholder);
    // NOTE: Apps disagree on turning photos by themselves, so the file no longer asks for it and the slide does it instead
    let turn = ORIENTATIONS.get(file?.orientation ?? 1);
    const shape = opts.shape ?? (opts.rounding ? 'ellipse' : 'rect');
    if (turn && !UPRIGHT_SHAPES.includes(shape)) {
        // The shape is turned together with the photo, which only goes unnoticed for shapes without a direction
        warn(`The image is a photo which is stored on its side, and with the shape \`${shape}\` that is how it is shown. Save it again with an image editor to turn it, or use \`rect\`, \`roundRect\` or \`ellipse\``);
        turn = undefined;
    }
    const isSideways = !!turn && turn.rotate % 180 !== 0;
    // The image as people see it, in EMU
    const pixels = file?.width && file.height ? (isSideways ? [file.height, file.width] : [file.width, file.height]) : undefined;
    const natural = pixels && { w: (pixels[0] / PPI$1) * EMU, h: (pixels[1] / PPI$1) * EMU };
    const [w, h] = [opts.w ?? placeholder?.options.w, opts.h ?? placeholder?.options.h];
    const size = { w: Math.abs(coordToEmu(w, 'X', layout, 1)), h: Math.abs(coordToEmu(h, 'Y', layout, 1)) };
    if (natural && (w === undefined || h === undefined)) {
        const scale = w !== undefined ? size.w / natural.w : h !== undefined ? size.h / natural.h : Math.min(1, layout.width / natural.w, layout.height / natural.h);
        if (w === undefined)
            size.w = Math.round(natural.w * scale);
        if (h === undefined)
            size.h = Math.round(natural.h * scale);
    }
    const box = { ...getBox(ctx, opts, placeholder, { x: 0, y: 0, w: 1, h: 1 }), ...size };
    // An image fills its placeholder, like it does in PowerPoint. Stretching would change its proportions
    const sizing = opts.sizing ?? (placeholder && opts.w === undefined && opts.h === undefined ? { type: 'cover' } : undefined);
    const visible = sizing ? applySizing(ctx, sizing, box, natural) : undefined;
    const crop = visible && turn ? turn.sides.map(side => visible[side]) : visible;
    // Apps which support SVG show the original instead of its fallback
    const svg = file?.svg && svgBlipXml(ctx, relId);
    // The frame of a photo lying on its side is turned as well, around the center of where the photo ends up
    const frame = isSideways ? { x: box.x + Math.round((box.w - box.h) / 2), y: box.y + Math.round((box.h - box.w) / 2), w: box.h, h: box.w } : box;
    const isMirrored = !!opts.flipH !== !!opts.flipV;
    const transform = {
        rotate: (toNumber(opts.rotate, 'rotate') ?? 0) + (turn ? (isMirrored ? -turn.rotate : turn.rotate) : 0),
        flipH: !!opts.flipH !== !!turn?.flipH,
        flipV: !!opts.flipV !== !!turn?.flipV,
    };
    const transparency = toNumber(opts.transparency, 'transparency', [0, 100]);
    const xml = el('p:pic', null, el('p:nvPicPr', null, identityXml(ctx, id, obj, { hyperlink: opts.hyperlink }), el('p:cNvPicPr', null, el('a:picLocks', { noGrp: placeholder ? 1 : undefined, noChangeAspect: 1 })), el('p:nvPr', null, placeholderXml$1(placeholder))), el('p:blipFill', null, el('a:blip', { 'r:embed': `rId${relId}` }, !!transparency && el('a:alphaModFix', { amt: percentToXml(100 - transparency) }), svg), cropXml(crop), '<a:stretch><a:fillRect/></a:stretch>'), el('p:spPr', null, transformXml('a:xfrm', frame, transform), geometryXml(shape, { rectRadius: opts.rectRadius }, frame), opts.line && lineXml(opts.line), opts.shadow && shadowXml(opts.shadow, DEF_TEXT_SHADOW)));
    return { xml, box, frame: { rotate: turn ? transform.rotate - (toNumber(opts.rotate, 'rotate') ?? 0) : 0, flipH: transform.flipH, flipV: transform.flipV } };
}
/** Refer to the original of an SVG image, next to the PNG which other apps show */
function svgBlipXml(ctx, fallbackRelId) {
    return el('a:extLst', null, el('a:ext', { uri: '{96DAC541-7B7A-43D3-8B79-37D633B846F1}' }, el('asvg:svgBlip', { 'xmlns:asvg': 'http://schemas.microsoft.com/office/drawing/2016/SVG/main', 'r:embed': `rId${addSvgRelation(ctx, fallbackRelId)}` })));
}
/** Part of an image to leave out, so what is left has the proportions of a box */
function getCoverCrop(box, image) {
    if (!(box.w > 0 && box.h > 0 && image.w > 0 && image.h > 0))
        return undefined;
    const [scaleX, scaleY] = [box.w / image.w, box.h / image.h];
    const scale = Math.max(scaleX, scaleY);
    const [cropX, cropY] = [(1 - scaleX / scale) / 2, (1 - scaleY / scale) / 2];
    return [cropX, cropY, cropX, cropY];
}
/**
 * Fit the image into the box, which is modified when the image does not fill it
 * @returns part of the image to leave out
 */
function applySizing(ctx, sizing, box, natural) {
    const layout = ctx.slide._presLayout;
    const full = natural ?? { w: box.w, h: box.h };
    const size = (value, axis, fallback) => Math.abs(coordToEmu(value, axis, layout, fallback / EMU));
    if (sizing.type === 'crop') {
        if (!(box.w > 0 && box.h > 0))
            return undefined;
        // The part to show cannot be outside of the image
        const x = Math.min(box.w, Math.max(0, coordToEmu(sizing.x, 'X', layout)));
        const y = Math.min(box.h, Math.max(0, coordToEmu(sizing.y, 'Y', layout)));
        const part = { x, y, w: Math.min(box.w - x, size(sizing.w, 'X', box.w)), h: Math.min(box.h - y, size(sizing.h, 'Y', box.h)) };
        if (!(part.w > 0 && part.h > 0)) {
            warn(`\`sizing\` leaves nothing of the image: ${describe(sizing)}. \`x\`, \`y\`, \`w\` and \`h\` are the part to show (inches), within the size of the image (\`w\` and \`h\` of the image itself). It is ignored`);
            return undefined;
        }
        const crop = [part.x / box.w, part.y / box.h, (box.w - part.x - part.w) / box.w, (box.h - part.y - part.h) / box.h];
        Object.assign(box, { w: part.w, h: part.h });
        return crop;
    }
    if (sizing.w !== undefined && sizing.w !== null)
        box.w = size(sizing.w, 'X', box.w);
    if (sizing.h !== undefined && sizing.h !== null)
        box.h = size(sizing.h, 'Y', box.h);
    if (sizing.type === 'cover')
        return getCoverCrop(box, full);
    if (!(full.w > 0 && full.h > 0))
        return undefined;
    const scale = Math.min(box.w / full.w, box.h / full.h);
    const [w, h] = [Math.round(full.w * scale), Math.round(full.h * scale)];
    Object.assign(box, { x: box.x + Math.round((box.w - w) / 2), y: box.y + Math.round((box.h - h) / 2), w, h });
    return undefined;
}
function createMedia(ctx, id, obj) {
    const box = getBox(ctx, obj.options, undefined, { x: 0, y: 0, w: 3.2, h: 0 });
    if (obj.options.h === undefined)
        box.h = Math.round(box.w * 9 / 16);
    const cover = ctx.rels[obj.coverRelId - 1];
    const coverFile = 'media' in cover ? ctx.media.get(cover.media) : undefined;
    if (coverFile?.orientation)
        warn('The `cover` is a photo which is stored on its side, and that is how it is shown. Save it again with an image editor to turn it');
    const crop = coverFile?.width && coverFile.height ? getCoverCrop(box, { w: coverFile.width, h: coverFile.height }) : undefined;
    const isOnline = obj.mediaType === 'online';
    const link = el(obj.mediaType === 'audio' ? 'a:audioFile' : 'a:videoFile', { 'r:link': `rId${obj.linkRelId}` });
    const embed = !isOnline && el('p:extLst', null, el('p:ext', { uri: '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}' }, el('p14:media', { 'xmlns:p14': NS.p14, 'r:embed': `rId${obj.mediaRelId}` })));
    const xml = el('p:pic', null, el('p:nvPicPr', null, identityXml(ctx, id, obj, { isMedia: !isOnline }), '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>', el('p:nvPr', null, link, embed)), el('p:blipFill', null, el('a:blip', { 'r:embed': `rId${obj.coverRelId}` }, coverFile?.svg && svgBlipXml(ctx, obj.coverRelId)), cropXml(crop), '<a:stretch><a:fillRect/></a:stretch>'), el('p:spPr', null, transformXml('a:xfrm', box), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'));
    return { xml, box };
}
// Charts and tables ================================================================================
function frameXml(ctx, id, obj, box, uri, content) {
    const placeholder = obj.placeholder ? ctx.slide._slideLayout?._placeholders.get(obj.placeholder) : undefined;
    return el('p:graphicFrame', null, el('p:nvGraphicFramePr', null, identityXml(ctx, id, obj), '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>', el('p:nvPr', null, placeholderXml$1(placeholder))), transformXml('p:xfrm', box), el('a:graphic', null, el('a:graphicData', { uri }, content)));
}
function createChart(ctx, id, obj) {
    const box = getBox(ctx, obj.options, getPlaceholder(ctx, obj.placeholder), { x: 1, y: 1, w: '50%', h: ctx.slide._presLayout.height / EMU / 2 });
    return { xml: frameXml(ctx, id, obj, box, NS.c, el('c:chart', { 'xmlns:c': NS.c, 'r:id': `rId${obj.relId}` })), box };
}
function createTable(ctx, id, obj) {
    const layout = ctx.slide._presLayout;
    const placeholder = getPlaceholder(ctx, obj.placeholder);
    const [top, right, , left] = getTableMargins(obj.options, ctx.slide._slideLayout);
    // Without a width, a table ends at the right margin of the slide
    const x = coordToEmu(obj.options.x ?? placeholder?.options.x, 'X', layout, left) / EMU;
    const box = getBox(ctx, obj.options, placeholder, { x: left, y: top, w: Math.max(1, layout.width / EMU - x - right), h: 0 });
    const { xml, width, height } = tableXml(ctx, obj, box.w, box.h);
    const actual = { ...box, w: width, h: height };
    return { xml: frameXml(ctx, id, obj, actual, 'http://schemas.openxmlformats.org/drawingml/2006/table', xml), box: actual };
}
// Groups ===========================================================================================
const flatten = (objects) => objects.flatMap(obj => (obj.type === 'group' ? [obj, ...flatten(obj.children)] : [obj]));
function createGroup(ctx, id, obj, children) {
    // The group is as large as its content, so children keep the position they have on the slide
    const x = Math.min(...children.map(({ box }) => box.x));
    const y = Math.min(...children.map(({ box }) => box.y));
    const w = Math.max(...children.map(({ box }) => box.x + box.w)) - x;
    const h = Math.max(...children.map(({ box }) => box.y + box.h)) - y;
    const rotate = getRotation(obj);
    // Connectors outside of the group need to know where its content ends up
    if (rotate) {
        const center = { x: x + w / 2, y: y + h / 2 };
        const content = new Set(flatten(obj.children));
        ctx.placed.forEach(child => {
            if (!content.has(child.obj))
                return;
            const { box } = child;
            const moved = rotatePoint({ x: box.x + box.w / 2 - center.x, y: box.y + box.h / 2 - center.y }, rotate);
            child.box = { ...box, x: Math.round(center.x + moved.x - box.w / 2), y: Math.round(center.y + moved.y - box.h / 2) };
            child.rotate += rotate;
        });
    }
    const xml = el('p:grpSp', null, el('p:nvGrpSpPr', null, identityXml(ctx, id, obj), '<p:cNvGrpSpPr/><p:nvPr/>'), el('p:grpSpPr', null, el('a:xfrm', { rot: wrapDegrees(rotate) ? degreesToXml(wrapDegrees(rotate)) : undefined }, el('a:off', { x, y }), el('a:ext', { cx: w, cy: h }), el('a:chOff', { x, y }), el('a:chExt', { cx: w, cy: h }))), children.map(child => child.xml));
    return { xml, box: { x, y, w, h } };
}

/** Default text styles, which apply to anything without a style of its own */
const INDENTS = [342900, 285750, 228600];
const at = (items, idx) => items[Math.min(idx, items.length - 1)];
/** Create `a:lvl1pPr` to `a:lvl9pPr` */
function levelStylesXml({ align = 'l', font, sizes, bullets, spaceBefore }, levels = 9) {
    const prefix = font === 'major' ? '+mj' : '+mn';
    return Array.from({ length: levels }, (_, level) => {
        const indent = bullets ? at(INDENTS, level) : undefined;
        return el(`a:lvl${level + 1}pPr`, {
            marL: level * 457200 + (bullets ? INDENTS[0] : 0),
            indent: indent && -indent,
            algn: align,
            defTabSz: 914400,
            rtl: 0,
            eaLnBrk: 1,
            latinLnBrk: 0,
            hangingPunct: 1,
        }, spaceBefore !== undefined && el('a:spcBef', null, val('a:spcPct', spaceBefore * 1000)), bullets ? '<a:buFont typeface="Arial" pitchFamily="34" charset="0"/>' + el('a:buChar', { char: at(bullets, level) }) : spaceBefore !== undefined && '<a:buNone/>', el('a:defRPr', { sz: at(sizes, level) * 100, kern: 1200 }, '<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>', ['lt', 'ea', 'cs'].map((script, idx) => el(['a:latin', 'a:ea', 'a:cs'][idx], { typeface: `${prefix}-${script}` }))));
    }).join('');
}
function masterTextStylesXml() {
    return el('p:txStyles', null, el('p:titleStyle', null, levelStylesXml({ align: 'ctr', font: 'major', sizes: [44], spaceBefore: 0 }, 1)), el('p:bodyStyle', null, levelStylesXml({ font: 'minor', sizes: [32, 28, 24, 20], bullets: ['•', '–', '•', '–', '»', '•'], spaceBefore: 20 })), el('p:otherStyle', null, '<a:defPPr><a:defRPr lang="en-US"/></a:defPPr>', levelStylesXml({ font: 'minor', sizes: [18] })));
}

/** Creates slides, and the slide layouts and master they are based on */
const ROOT_NAMESPACES$2 = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p };
const ROOT_GROUP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const COLOR_MAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>';
const INHERIT_COLOR_MAP = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
/** Background of the theme. Without it, some apps show gray */
const THEME_BACKGROUND = '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>';
function backgroundXml(ctx) {
    const { background, _backgroundMedia: media, _presLayout: layout } = ctx.slide;
    if (media) {
        const relId = addImageRelation$1(ctx, media);
        const file = ctx.media.get(media);
        const transparency = toNumber(background?.transparency, 'background.transparency', [0, 100]);
        if (file.orientation)
            warn('The background is a photo which is stored on its side, and that is how it is shown. Save it again with an image editor to turn it');
        // An image with other proportions than the slide loses its sides, instead of being stretched
        const isCover = oneOf(background?.sizing, ['cover', 'stretch'], 'cover', 'background.sizing') === 'cover';
        const crop = isCover && file.width && file.height ? getCoverCrop({ w: layout.width, h: layout.height }, { w: file.width, h: file.height }) : undefined;
        return el('p:bg', null, el('p:bgPr', null, el('a:blipFill', { dpi: 0, rotWithShape: 1 }, el('a:blip', { 'r:embed': `rId${relId}` }, !!transparency && el('a:alphaModFix', { amt: percentToXml(100 - transparency) }), file.svg && svgBlipXml(ctx, relId)), crop?.some(side => side > 0.0005) && cropXml(crop), '<a:stretch><a:fillRect/></a:stretch>'), '<a:effectLst/>'));
    }
    const fill = fillXml(background);
    return fill && el('p:bg', null, el('p:bgPr', null, fill, '<a:effectLst/>'));
}
/** A slide number consists of 3 objects: one for the slide, its slide layout and the slide master */
const SLIDE_NUMBER_IDX = { master: 4, layout: 12, slide: 12 };
function slideNumberXml(ctx, props, kind, text) {
    if (!props)
        return '';
    const layout = ctx.slide._presLayout;
    const [slideWidth, slideHeight] = [layout.width / EMU, layout.height / EMU];
    const box = {
        x: coordToEmu(props.x, 'X', layout, slideWidth - 1.2),
        y: coordToEmu(props.y, 'Y', layout, slideHeight - 0.5),
        w: coordToEmu(props.w, 'X', layout, 0.9),
        h: coordToEmu(props.h, 'Y', layout, 0.35),
    };
    // Without a position, it is in the bottom right corner
    const align = alignXml(props.align) ?? (props.x === undefined ? 'r' : 'l');
    const style = { ...props, fontSize: props.fontSize ?? 12 };
    return el('p:sp', null, el('p:nvSpPr', null, el('p:cNvPr', { id: ctx.nextShapeId(), name: 'Slide Number' }), '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>', el('p:nvPr', null, el('p:ph', { type: 'sldNum', sz: 'quarter', idx: SLIDE_NUMBER_IDX[kind] }))), el('p:spPr', null, transformXml('a:xfrm', box), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'), el('p:txBody', null, bodyPropsXml({ margin: props.margin, valign: props.valign ?? 'middle' }, false), el('a:lstStyle', null, el('a:lvl1pPr', { algn: align === 'just' ? 'l' : align }, runPropsXml(ctx, 'a:defRPr', style))), el('a:p', null, el('a:fld', { id: '{F7021451-1387-4CA6-816F-3879F97B5CBC}', type: 'slidenum' }, el('a:rPr', { lang: ctx.lang }), textEl('a:t', text)), el('a:endParaRPr', { lang: ctx.lang }))));
}
function slideContentXml(ctx, name, background, slideNumber) {
    const { _slideLayout: layout } = ctx.slide;
    const title = ctx.slide.title === undefined || ctx.slide.title === null ? '' : String(ctx.slide.title);
    const placeholders = [...layout?._placeholders.entries() ?? []];
    const objects = [...ctx.slide._objects];
    // The title comes first, so it is also the first thing which is read out
    const titlePlaceholder = placeholders.find(([, placeholder]) => placeholder.placeholderInfo?.type === 'title')?.[0];
    const hasTitle = !title || objects.some(obj => obj.placeholder !== undefined && obj.placeholder === titlePlaceholder);
    if (!hasTitle && titlePlaceholder !== undefined) {
        const titleObject = { type: 'text', shape: 'rect', runs: toTextRuns(title), options: {}, placeholder: titlePlaceholder, objectName: titlePlaceholder };
        objects.unshift(titleObject);
    }
    const hiddenTitle = !hasTitle && titlePlaceholder === undefined && hiddenTitleXml(ctx, title);
    const filled = new Set(objects.map(obj => obj.placeholder));
    const empty = placeholders.filter(([key]) => !filled.has(key)).map(([, placeholder]) => emptyPlaceholderXml(ctx, placeholder));
    return el('p:cSld', { name }, background, el('p:spTree', null, ROOT_GROUP, hiddenTitle, objectsXml(ctx, objects).map(({ xml }) => xml), empty, slideNumber));
}
function createSlideXml(ctx, props) {
    const content = slideContentXml(ctx, undefined, backgroundXml(ctx), slideNumberXml(ctx, props.slideNumber, 'slide', String(props.number)));
    return XML_HEADER + el('p:sld', { ...ROOT_NAMESPACES$2, show: props.hidden ? 0 : undefined }, content, INHERIT_COLOR_MAP, transitionXml(props.transition));
}
function createLayoutXml(ctx, slideNumber) {
    const layout = ctx.slide;
    const background = backgroundXml(ctx) || (layout._name === DEF_MASTER_NAME ? THEME_BACKGROUND : '');
    return XML_HEADER + el('p:sldLayout', { ...ROOT_NAMESPACES$2, preserve: 1 }, slideContentXml(ctx, layout._name, background, slideNumberXml(ctx, slideNumber, 'layout', '‹#›')), INHERIT_COLOR_MAP);
}
/** @param layoutRelIds - relationship ids of the slide layouts */
function createMasterXml(ctx, slideNumber, layoutRelIds) {
    return XML_HEADER + el('p:sldMaster', ROOT_NAMESPACES$2, slideContentXml(ctx, undefined, THEME_BACKGROUND, slideNumberXml(ctx, slideNumber, 'master', '‹#›')), COLOR_MAP, 
    // These ids have to be unique among the ones of slide layouts and masters
    el('p:sldLayoutIdLst', null, layoutRelIds.map((relId, idx) => el('p:sldLayoutId', { id: 2147483649 + idx, 'r:id': `rId${relId}` }))), el('p:hf', { sldNum: slideNumber ? undefined : 0, hdr: 0, ftr: 0, dt: 0 }), masterTextStylesXml());
}
// Transitions ======================================================================================
const SIDES = { left: 'l', right: 'r', up: 'u', down: 'd' };
const CORNERS = { leftUp: 'lu', rightUp: 'ru', leftDown: 'ld', rightDown: 'rd' };
const AXES = { horizontal: 'horz', vertical: 'vert' };
const IN_OUT = { in: 'in', out: 'out' };
/** Directions by type. The first one is the default */
const TRANSITIONS = {
    blinds: AXES,
    checker: AXES,
    circle: null,
    comb: AXES,
    cover: { ...SIDES, ...CORNERS },
    cut: null,
    diamond: null,
    dissolve: null,
    fade: null,
    morph: null,
    newsflash: null,
    plus: null,
    pull: { ...SIDES, ...CORNERS },
    push: SIDES,
    random: null,
    randomBar: AXES,
    split: IN_OUT,
    strips: CORNERS,
    wedge: null,
    wheel: null,
    wipe: SIDES,
    zoom: IN_OUT,
};
function transitionXml(transition) {
    if (!transition)
        return '';
    const options = typeof transition === 'string' ? { type: transition } : transition;
    const { type, direction, speed, advanceOnClick = true } = options;
    // NOTE: The type becomes the name of an element, so it has to be one of these and nothing else
    if (typeof type !== 'string' || !hasOwn(TRANSITIONS, type)) {
        const hint = typeof type === 'string' ? closest(type, Object.keys(TRANSITIONS)) : undefined;
        throw new Error(`Unknown transition: ${describe(type)}.${hint ? ` Did you mean "${hint}"?` : ''} (options: ${Object.keys(TRANSITIONS).join(', ')})`);
    }
    const directions = TRANSITIONS[type];
    const names = Object.keys(directions ?? {});
    const dir = directions && direction ? directions[oneOf(direction, names, names[0], 'transition.direction')] : undefined;
    const advanceAfter = toNumber(options.advanceAfter, 'transition.advanceAfter', [0, 86400]);
    const duration = toNumber(options.duration, 'transition.duration', [0, 60]);
    const attrs = {
        spd: { slow: 'slow', medium: 'med', fast: 'fast' }[oneOf(speed, ['slow', 'medium', 'fast'], 'medium', 'transition.speed')],
        advClick: advanceOnClick ? undefined : 0,
        advTm: advanceAfter === undefined ? undefined : Math.round(advanceAfter * 1000),
    };
    const isMorph = type === 'morph';
    const milliseconds = duration === undefined ? undefined : Math.round(duration * 1000);
    // Older versions do not have this effect, so they fade instead
    const fallback = el('p:transition', attrs, isMorph ? '<p:fade/>' : el(`p:${type}`, { dir }));
    if (!isMorph && milliseconds === undefined)
        return fallback;
    const morphOption = { object: 'byObject', word: 'byWord', character: 'byChar' }[oneOf(options.morphBy, ['object', 'word', 'character'], 'object', 'transition.morphBy')];
    const namespaces = { 'xmlns:mc': NS.mc, 'xmlns:p14': NS.p14, ...(isMorph ? { 'xmlns:p159': NS.p159 } : {}) };
    return el('mc:AlternateContent', namespaces, el('mc:Choice', { Requires: isMorph ? 'p159' : 'p14' }, el('p:transition', { ...attrs, 'p14:dur': milliseconds }, isMorph ? el('p159:morph', { option: morphOption }) : el(`p:${type}`, { dir }))), el('mc:Fallback', null, fallback));
}

/** Creates speaker notes, and the master they are based on */
const ROOT_NAMESPACES$1 = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p };
/** Size of a page (7.5 x 10 inches) */
const NOTES_SIZE = { width: 6858000, height: 9144000 };
const FIELD_ID = '{CE5E9CC1-C706-0F49-92D6-E571CC5EEA8F}';
function placeholderXml(id, name, placeholder, shapeProps, textBody) {
    const isSlideImage = placeholder.type === 'sldImg';
    return el('p:sp', null, el('p:nvSpPr', null, el('p:cNvPr', { id, name }), el('p:cNvSpPr', null, el('a:spLocks', isSlideImage ? { noGrp: 1, noRot: 1, noChangeAspect: 1 } : { noGrp: 1 })), el('p:nvPr', null, el('p:ph', placeholder))), el('p:spPr', null, shapeProps), textBody && el('p:txBody', null, textBody));
}
const boxXml = (x, y, w, h) => el('a:xfrm', null, el('a:off', { x, y }), el('a:ext', { cx: w, cy: h })) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
function createNotesMasterXml(presLayout) {
    // The preview has the proportions of a slide
    const maxImage = { w: 5486400, h: 3086100 };
    const scale = Math.min(maxImage.w / presLayout.width, maxImage.h / presLayout.height);
    const [imageW, imageH] = [Math.round(presLayout.width * scale), Math.round(presLayout.height * scale)];
    return XML_HEADER + el('p:notesMaster', ROOT_NAMESPACES$1, el('p:cSld', null, THEME_BACKGROUND, el('p:spTree', null, ROOT_GROUP, placeholderXml(2, 'Slide Image Placeholder 1', { type: 'sldImg', idx: 2 }, boxXml(Math.round((NOTES_SIZE.width - imageW) / 2), 1.25 * EMU, imageW, imageH) + '<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>', ''), placeholderXml(3, 'Notes Placeholder 2', { type: 'body', sz: 'quarter', idx: 3 }, boxXml(685800, 4400550, 5486400, 3600450), '<a:bodyPr/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p>'), placeholderXml(4, 'Slide Number Placeholder 3', { type: 'sldNum', sz: 'quarter', idx: 5 }, boxXml(3884613, 8685213, 2971800, 458787), '<a:bodyPr anchor="b"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>' +
        `<a:p><a:fld id="${FIELD_ID}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`))), COLOR_MAP, el('p:notesStyle', null, levelStylesXml({ font: 'minor', sizes: [12] })));
}
function createNotesXml(notes, slideNumber, lang) {
    const paragraphs = notes.split(/\r\n|\r|\n/).map(line => el('a:p', null, line && el('a:r', null, el('a:rPr', { lang }), textEl('a:t', line)), el('a:endParaRPr', { lang })));
    return XML_HEADER + el('p:notes', ROOT_NAMESPACES$1, el('p:cSld', null, el('p:spTree', null, ROOT_GROUP, placeholderXml(2, 'Slide Image Placeholder 1', { type: 'sldImg' }, '', ''), placeholderXml(3, 'Notes Placeholder 2', { type: 'body', idx: 1 }, '', `<a:bodyPr/><a:lstStyle/>${paragraphs.join('')}`), placeholderXml(4, 'Slide Number Placeholder 3', { type: 'sldNum', sz: 'quarter', idx: 5 }, '', `<a:bodyPr/><a:lstStyle/><a:p><a:fld id="${FIELD_ID}" type="slidenum"><a:rPr lang="en-US"/><a:t>${slideNumber}</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`))), INHERIT_COLOR_MAP);
}

/** Creates the files which describe the presentation as a whole, and how its files relate to each other */
const ROOT_NAMESPACES = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p };
const OFFICE = 'application/vnd.openxmlformats-officedocument';
/** Files which are the same in every presentation */
const STATIC_FILES = {
    'ppt/presProps.xml': XML_HEADER + el('p:presentationPr', ROOT_NAMESPACES),
    'ppt/viewProps.xml': XML_HEADER + el('p:viewPr', ROOT_NAMESPACES, '<p:gridSpacing cx="76200" cy="76200"/>'),
    'ppt/tableStyles.xml': XML_HEADER + el('a:tblStyleLst', { 'xmlns:a': NS.a, def: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' }),
};
/** Types of XML files, by the start of their path */
const CONTENT_TYPES = [
    ['docProps/app', `${OFFICE}.extended-properties+xml`],
    ['docProps/core', 'application/vnd.openxmlformats-package.core-properties+xml'],
    ['ppt/charts/', `${OFFICE}.drawingml.chart+xml`],
    ['ppt/notesMasters/', `${OFFICE}.presentationml.notesMaster+xml`],
    ['ppt/notesSlides/', `${OFFICE}.presentationml.notesSlide+xml`],
    ['ppt/presProps', `${OFFICE}.presentationml.presProps+xml`],
    ['ppt/presentation', `${OFFICE}.presentationml.presentation.main+xml`],
    ['ppt/slideLayouts/', `${OFFICE}.presentationml.slideLayout+xml`],
    ['ppt/slideMasters/', `${OFFICE}.presentationml.slideMaster+xml`],
    ['ppt/slides/', `${OFFICE}.presentationml.slide+xml`],
    ['ppt/tableStyles', `${OFFICE}.presentationml.tableStyles+xml`],
    ['ppt/theme/', `${OFFICE}.theme+xml`],
    ['ppt/viewProps', `${OFFICE}.presentationml.viewProps+xml`],
];
/** @param paths - every file of the package */
function createContentTypesXml(paths, media) {
    const defaults = new Map([
        ['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
        ['xml', 'application/xml'],
        ['xlsx', `${OFFICE}.spreadsheetml.sheet`],
        ...media.map(({ extn, contentType }) => [extn, contentType]),
    ]);
    const overrides = paths.filter(path => path.endsWith('.xml')).map(path => {
        const type = CONTENT_TYPES.find(([start]) => path.startsWith(start))?.[1];
        return type && el('Override', { PartName: `/${path}`, ContentType: type });
    });
    return XML_HEADER + el('Types', { xmlns: NS.contentTypes }, [...defaults].map(([extn, type]) => el('Default', { Extension: extn, ContentType: type })), overrides);
}
/** Create a `.rels` file, in which the ids are the position in the list */
function createRelsXml(relations) {
    return XML_HEADER + el('Relationships', { xmlns: NS.relationships }, relations.map(({ type, target, isExternal }, idx) => el('Relationship', {
        Id: `rId${idx + 1}`,
        Type: type.startsWith('http') ? type : `${NS.r}/${type}`,
        Target: target,
        TargetMode: isExternal ? 'External' : undefined,
    })));
}
const ROOT_RELS = createRelsXml([
    { type: 'officeDocument', target: 'ppt/presentation.xml' },
    { type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' },
    { type: 'extended-properties', target: 'docProps/app.xml' },
]);
/**
 * Determine what a slide links to
 * @param chartNumber - number of the chart (and its workbook) in the package
 */
function toPackageRelation(rel, rels, media, slideCount, chartNumber) {
    switch (rel.type) {
        case 'chart':
            return { type: 'chart', target: `../charts/chart${chartNumber(rel)}.xml` };
        case 'hyperlink':
            return { type: 'hyperlink', target: rel.url, isExternal: true };
        case 'onlineVideo':
            return { type: 'video', target: rel.url, isExternal: true };
        case 'slide':
            if (!(rel.slide >= 1 && rel.slide <= slideCount))
                throw new Error(`A \`hyperlink\` goes to slide ${rel.slide}, but there ${slideCount === 1 ? 'is 1 slide' : `are ${slideCount} slides`}`);
            return { type: 'slide', target: `../slides/slide${rel.slide}.xml` };
        case 'svg': {
            const fallback = rels[rel.fallbackRelId - 1];
            const svg = 'media' in fallback ? media.get(fallback.media).svg : undefined;
            return { type: 'image', target: `../${svg?.target ?? ''}` };
        }
        case 'media':
            return { type: 'http://schemas.microsoft.com/office/2007/relationships/media', target: `../${media.get(rel.media).target}` };
        default:
            return { type: rel.type, target: `../${media.get(rel.media).target}` };
    }
}
// Presentation =====================================================================================
/** Ids of slides start here, as required by PowerPoint */
const FIRST_SLIDE_ID = 256;
function createPresentationXml({ presLayout, rtlMode, firstSlideNumber, lang, slideRelIds, notesMasterRelId, sections }) {
    // NOTE: Ids come from the content, so the same presentation always results in the same file
    const sectionsXml = sections.length > 0 && el('p:extLst', null, el('p:ext', { uri: '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}' }, el('p14:sectionLst', { 'xmlns:p14': NS.p14 }, sections.map(({ title, slides }, idx) => el('p14:section', { name: title, id: `{${toUuid(`section ${idx}: ${title}`)}}` }, el('p14:sldIdLst', null, slides.map(slide => el('p14:sldId', { id: FIRST_SLIDE_ID + slide }))))))));
    return XML_HEADER + el('p:presentation', { ...ROOT_NAMESPACES, firstSlideNum: firstSlideNumber === 1 ? undefined : firstSlideNumber, rtl: rtlMode || undefined, saveSubsetFonts: 1, autoCompressPictures: 0 }, '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>', notesMasterRelId && el('p:notesMasterIdLst', null, el('p:notesMasterId', { 'r:id': `rId${notesMasterRelId}` })), slideRelIds.length > 0 && el('p:sldIdLst', null, slideRelIds.map((relId, idx) => el('p:sldId', { id: FIRST_SLIDE_ID + idx, 'r:id': `rId${relId}` }))), el('p:sldSz', { cx: presLayout.width, cy: presLayout.height }), el('p:notesSz', { cx: NOTES_SIZE.width, cy: NOTES_SIZE.height }), el('p:defaultTextStyle', null, el('a:defPPr', null, el('a:defRPr', { lang })), levelStylesXml({ font: 'minor', sizes: [18] })), sectionsXml);
}
// Document properties ==============================================================================
function createAppXml({ company }, counts) {
    return XML_HEADER + el('Properties', { xmlns: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties' }, textEl('Application', 'Microsoft Office PowerPoint'), textEl('Slides', counts.slides), textEl('Notes', counts.notes), textEl('HiddenSlides', counts.hidden), textEl('Company', company), textEl('AppVersion', '16.0000'));
}
function createCoreXml(metadata) {
    const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    const revision = Math.max(1, Math.round(Number(metadata.revision)) || 1);
    return XML_HEADER + el('cp:coreProperties', {
        'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
        'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
        'xmlns:dcterms': 'http://purl.org/dc/terms/',
        'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
    }, textEl('dc:title', metadata.title), textEl('dc:subject', metadata.subject), textEl('dc:creator', metadata.author), metadata.keywords && textEl('cp:keywords', metadata.keywords), metadata.description && textEl('dc:description', metadata.description), textEl('cp:lastModifiedBy', metadata.author), textEl('cp:revision', revision), textEl('dcterms:created', now, { 'xsi:type': 'dcterms:W3CDTF' }), textEl('dcterms:modified', now, { 'xsi:type': 'dcterms:W3CDTF' }), metadata.category && textEl('cp:category', metadata.category));
}

/** Tag and default of the colors of a theme */
const THEME_COLORS = {
    dark1: ['dk1', '000000'],
    light1: ['lt1', 'FFFFFF'],
    dark2: ['dk2', '44546A'],
    light2: ['lt2', 'E7E6E6'],
    accent1: ['accent1', '4472C4'],
    accent2: ['accent2', 'ED7D31'],
    accent3: ['accent3', 'A5A5A5'],
    accent4: ['accent4', 'FFC000'],
    accent5: ['accent5', '5B9BD5'],
    accent6: ['accent6', '70AD47'],
    hyperlink: ['hlink', '0563C1'],
    followedHyperlink: ['folHlink', '954F72'],
};
/** Follow the colors of the operating system, such as high contrast modes */
const SYSTEM_COLORS = { dark1: 'windowText', light1: 'window' };
/** Fonts for text which the main font does not support, by script */
const SCRIPT_FONTS = 'Ethi:Nyala|Beng:Vrinda|Gujr:Shruti|Knda:Tunga|Guru:Raavi|Cans:Euphemia|Cher:Plantagenet Cherokee|Yiii:Microsoft Yi Baiti|Tibt:Microsoft Himalaya|' +
    'Thaa:MV Boli|Deva:Mangal|Telu:Gautami|Taml:Latha|Syrc:Estrangelo Edessa|Orya:Kalinga|Mlym:Kartika|Laoo:DokChampa|Sinh:Iskoola Pota|Mong:Mongolian Baiti|' +
    'Uigh:Microsoft Uighur|Geor:Sylfaen|Armn:Arial|Bugi:Leelawadee UI|Bopo:Microsoft JhengHei|Java:Javanese Text|Lisu:Segoe UI|Mymr:Myanmar Text|Nkoo:Ebrima|' +
    'Olck:Nirmala UI|Osma:Ebrima|Phag:Phagspa|Syrn:Estrangelo Edessa|Syrj:Estrangelo Edessa|Syre:Estrangelo Edessa|Sora:Nirmala UI|Tale:Microsoft Tai Le|' +
    'Talu:Microsoft New Tai Lue|Tfng:Ebrima';
const TITLE_FONTS = 'Jpan:游ゴシック Light|Hang:맑은 고딕|Hans:等线 Light|Hant:新細明體|Arab:Times New Roman|Hebr:Times New Roman|Thai:Angsana New|Khmr:MoolBoran|Viet:Times New Roman|';
const BODY_FONTS = 'Jpan:游ゴシック|Hang:맑은 고딕|Hans:等线|Hant:新細明體|Arab:Arial|Hebr:Arial|Thai:Cordia New|Khmr:DaunPenh|Viet:Arial|';
function fontXml(tag, font, scriptFonts) {
    return el(tag, null, el('a:latin', { typeface: font }), '<a:ea typeface=""/><a:cs typeface=""/>', (scriptFonts + SCRIPT_FONTS).split('|').map(item => {
        const [script, typeface] = item.split(':');
        return el('a:font', { script, typeface });
    }));
}
const HEX_COLOR = /^[0-9A-F]{6}$/;
const FILL = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
/** Create a gradient between 3 variations of a color. EX: `lumMod:110 satMod:105` */
function gradientXml(...stops) {
    return el('a:gradFill', { rotWithShape: 1 }, el('a:gsLst', null, stops.map((stop, idx) => el('a:gs', { pos: idx * 50000 }, el('a:schemeClr', { val: 'phClr' }, stop.split(' ').map(item => {
        const [name, percent] = item.split(':');
        return el(`a:${name}`, { val: Number(percent) * 1000 });
    }))))), '<a:lin ang="5400000" scaled="0"/>');
}
/** Looks which users can pick in PowerPoint. This is the one of its default theme */
const FORMATS = el('a:fmtScheme', { name: 'Office' }, el('a:fillStyleLst', null, FILL, gradientXml('lumMod:110 satMod:105 tint:67', 'lumMod:105 satMod:103 tint:73', 'lumMod:105 satMod:109 tint:81'), gradientXml('satMod:103 lumMod:102 tint:94', 'satMod:110 lumMod:100 shade:100', 'lumMod:99 satMod:120 shade:78')), el('a:lnStyleLst', null, [6350, 12700, 19050].map(w => el('a:ln', { w, cap: 'flat', cmpd: 'sng', algn: 'ctr' }, FILL, '<a:prstDash val="solid"/><a:miter lim="800000"/>'))), '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst>' +
    '<a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw>' +
    '</a:effectLst></a:effectStyle></a:effectStyleLst>', el('a:bgFillStyleLst', null, FILL, '<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>', gradientXml('tint:93 satMod:150 shade:98 lumMod:102', 'tint:98 satMod:130 shade:90 lumMod:103', 'shade:63 satMod:120')));
/** @returns the colors which were given for the theme, if any */
function getCustomColors(theme) {
    const colors = isPlainObject(theme) ? theme.colors : undefined;
    return isPlainObject(colors) ? colors : {};
}
/** @returns hex value of every color, by the name which is used to refer to it */
function getThemeColors(theme) {
    const names = { dk1: 'tx1', lt1: 'bg1', dk2: 'tx2', lt2: 'bg2' };
    return Object.fromEntries(Object.entries(THEME_COLORS).map(([key, [tag, defaultColor]]) => {
        const custom = parseColor$1(getCustomColors(theme)[key]) ?? '';
        return [names[tag] ?? tag, HEX_COLOR.test(custom) ? custom : defaultColor];
    }));
}
/** @returns the text of an option of the theme, or what is used without it */
function toText(value, name, fallback) {
    if (value === undefined || value === null)
        return fallback;
    if (typeof value === 'string' && value.trim())
        return value.trim();
    warn(`\`${name}\` should be text, not ${describe(value)}. Using "${fallback}"`);
    return fallback;
}
function createThemeXml(source = {}) {
    return within('`pptx.theme`', () => {
        if (!isPlainObject(source))
            throw new Error(`It should be an object such as \`{ headFontFace: 'Georgia', colors: { accent1: '2F6FED' } }\`, not ${describe(source)}`);
        const theme = source;
        checkOptions(theme, 'ThemeProps', 'theme');
        const custom = getCustomColors(theme);
        if (theme.colors !== undefined && theme.colors !== custom)
            warn(`\`colors\` should be an object such as \`{ accent1: '2F6FED' }\`, not ${describe(theme.colors)}. It is ignored`);
        const name = toText(theme.name, 'name', 'Office Theme');
        const colors = Object.entries(THEME_COLORS).map(([key, [tag, defaultColor]]) => {
            const value = custom[key];
            if (value === undefined || value === null || value === '') {
                return el(`a:${tag}`, null, key in SYSTEM_COLORS ? el('a:sysClr', { val: SYSTEM_COLORS[key], lastClr: defaultColor }) : el('a:srgbClr', { val: defaultColor }));
            }
            const color = parseColor$1(value) ?? '';
            if (!HEX_COLOR.test(color))
                warn(`\`colors.${key}\` is not a color: ${describe(value)}. Using "${defaultColor}" (use 6-digit hex like 'FF3399')`);
            return el(`a:${tag}`, null, el('a:srgbClr', { val: HEX_COLOR.test(color) ? color : defaultColor }));
        });
        return XML_HEADER + el('a:theme', { 'xmlns:a': NS.a, name }, el('a:themeElements', null, el('a:clrScheme', { name }, colors), el('a:fontScheme', { name }, fontXml('a:majorFont', toText(theme.headFontFace, 'headFontFace', 'Calibri Light'), TITLE_FONTS), fontXml('a:minorFont', toText(theme.bodyFontFace, 'bodyFontFace', 'Calibri'), BODY_FONTS)), FORMATS), '<a:objectDefaults/><a:extraClrSchemeLst/>');
    });
}

/** Turns a presentation into a .pptx file, which is a ZIP archive of XML files and media */
/**
 * Create the archive. Nothing in the presentation is modified, so it can be exported as often as needed
 * @param onWarning - receives the warnings, also when another presentation is created at the same time with another handler
 */
async function createPackage(pres, onWarning) {
    const media = new MediaStore();
    if (pres.loadMedia !== null && pres.loadMedia !== undefined && typeof pres.loadMedia !== 'function') {
        throw new Error(`\`pptx.loadMedia\` should be a function which returns the content of a file, such as \`async (path) => new Uint8Array(await (await fetch(path)).arrayBuffer())\`, not ${describe(pres.loadMedia)}`);
    }
    await media.load([...pres.layouts, ...pres.slides], pres.loadMedia);
    const { files, charts } = pinned(onWarning, () => {
        media.warnings.forEach(warn);
        return createParts(pres, media);
    });
    const workbooks = await Promise.all(charts.map(async ({ chart }) => await createWorkbook(chart)));
    // NOTE: Apps recognise the file type by the first entries, so their order is not arbitrary
    const zip = new JSZip__default.default();
    const options = { createFolders: false };
    zip.file('[Content_Types].xml', createContentTypesXml([...files.keys()], media.all()), options);
    zip.file('_rels/.rels', ROOT_RELS, options);
    files.forEach((content, path) => zip.file(path, content, options));
    media.addToZip(zip);
    workbooks.forEach((bytes, idx) => zip.file(`ppt/embeddings/Microsoft_Excel_Worksheet${idx + 1}.xlsx`, bytes, { ...options, compression: 'STORE' }));
    return zip;
}
/** Create the XML files. This is done in one go, so nothing else gets a turn while warnings go to the handler of this presentation */
function createParts(pres, media) {
    const { layouts, metadata, presLayout, sections, slides } = pres;
    const firstNumber = Math.round(clamp(pres.firstSlideNumber, 0, 9999, 1));
    const settings = { lang: pres.lang, linkSchemes: pres.linkSchemes };
    const files = new Map(Object.entries(STATIC_FILES));
    const charts = [];
    /**
     * Add the relationships of a slide. Its XML has to be created first, as this adds some
     * @param label - what warnings call the slide
     */
    const addRels = (path, ctx, others, label) => {
        const chartNumber = (rel) => (rel.type === 'chart' ? charts.push({ chart: rel.chart, label: `${label}, "${rel.chart.name ?? 'Chart'}"` }) : 0);
        files.set(path, createRelsXml([...ctx.rels.map(rel => toPackageRelation(rel, ctx.rels, media, slides.length, chartNumber)), ...others]));
    };
    // Slide numbers only work when the slide layout and slide master have them as well
    const numberOfSlide = slides.map(slide => slide.slideNumber ?? slide._slideLayout.slideNumber);
    const numberOfLayout = layouts.map(layout => layout.slideNumber ?? slides.find(slide => slide._slideLayout === layout && slide.slideNumber)?.slideNumber);
    const numberOfMaster = numberOfLayout.find(Boolean);
    const slidesWithNotes = slides.flatMap((slide, idx) => (slide._notes ? [idx] : []));
    const notesRelation = (idx) => (slidesWithNotes.includes(idx) ? [{ type: 'notesSlide', target: `../notesSlides/notesSlide${idx + 1}.xml` }] : []);
    // NOTE: Warnings and errors tell which slide they are about
    slides.forEach((slide, idx) => within(`Slide ${idx + 1}`, () => {
        const ctx = createContext(slide, media, settings);
        files.set(`ppt/slides/slide${idx + 1}.xml`, createSlideXml(ctx, { number: firstNumber + idx, hidden: slide.hidden, transition: slide.transition, slideNumber: numberOfSlide[idx] }));
        addRels(`ppt/slides/_rels/slide${idx + 1}.xml.rels`, ctx, [
            { type: 'slideLayout', target: `../slideLayouts/slideLayout${layouts.indexOf(slide._slideLayout) + 1}.xml` },
            ...notesRelation(idx),
        ], `Slide ${idx + 1}`);
    }));
    layouts.forEach((layout, idx) => within(layout._getLabel, () => {
        const ctx = createContext(layout, media, settings);
        files.set(`ppt/slideLayouts/slideLayout${idx + 1}.xml`, createLayoutXml(ctx, numberOfLayout[idx]));
        addRels(`ppt/slideLayouts/_rels/slideLayout${idx + 1}.xml.rels`, ctx, [{ type: 'slideMaster', target: '../slideMasters/slideMaster1.xml' }], layout._getLabel());
    }));
    const master = { _name: '', _rels: [], _objects: [], _presLayout: presLayout, _getLabel: () => 'Slide master' };
    files.set('ppt/slideMasters/slideMaster1.xml', createMasterXml(createContext(master, media, settings), numberOfMaster, layouts.map((_, idx) => idx + 1)));
    files.set('ppt/slideMasters/_rels/slideMaster1.xml.rels', createRelsXml([
        ...layouts.map((_, idx) => ({ type: 'slideLayout', target: `../slideLayouts/slideLayout${idx + 1}.xml` })),
        { type: 'theme', target: '../theme/theme1.xml' },
    ]));
    const theme = createThemeXml(pres.theme);
    files.set('ppt/theme/theme1.xml', theme);
    if (slidesWithNotes.length > 0) {
        files.set('ppt/notesMasters/notesMaster1.xml', createNotesMasterXml(presLayout));
        // IMPORTANT: Every master needs a theme of its own
        files.set('ppt/notesMasters/_rels/notesMaster1.xml.rels', createRelsXml([{ type: 'theme', target: '../theme/theme2.xml' }]));
        files.set('ppt/theme/theme2.xml', theme);
    }
    for (const idx of slidesWithNotes) {
        files.set(`ppt/notesSlides/notesSlide${idx + 1}.xml`, createNotesXml(slides[idx]._notes, firstNumber + idx, pres.lang));
        files.set(`ppt/notesSlides/_rels/notesSlide${idx + 1}.xml.rels`, createRelsXml([
            { type: 'notesMaster', target: '../notesMasters/notesMaster1.xml' },
            { type: 'slide', target: `../slides/slide${idx + 1}.xml` },
        ]));
    }
    // The first relationships are the slide master and the slides
    files.set('ppt/presentation.xml', createPresentationXml({
        presLayout,
        rtlMode: pres.rtlMode,
        firstSlideNumber: firstNumber,
        lang: pres.lang,
        slideRelIds: slides.map((_, idx) => idx + 2),
        notesMasterRelId: slidesWithNotes.length > 0 ? slides.length + 2 : undefined,
        sections: sections.map(section => ({ title: section.title, slides: section.slides.map(slide => slides.indexOf(slide)) })),
    }));
    files.set('ppt/_rels/presentation.xml.rels', createRelsXml([
        { type: 'slideMaster', target: 'slideMasters/slideMaster1.xml' },
        ...slides.map((_, idx) => ({ type: 'slide', target: `slides/slide${idx + 1}.xml` })),
        ...(slidesWithNotes.length > 0 ? [{ type: 'notesMaster', target: 'notesMasters/notesMaster1.xml' }] : []),
        ...['presProps', 'viewProps', 'tableStyles'].map(name => ({ type: name, target: `${name}.xml` })),
        { type: 'theme', target: 'theme/theme1.xml' },
    ]));
    files.set('docProps/app.xml', createAppXml(metadata, { slides: slides.length, notes: slidesWithNotes.length, hidden: slides.filter(slide => slide.hidden).length }));
    files.set('docProps/core.xml', createCoreXml(metadata));
    charts.forEach(({ chart, label }, idx) => {
        files.set(`ppt/charts/chart${idx + 1}.xml`, within(label, () => createChartXml(chart, pres.lang)));
        files.set(`ppt/charts/_rels/chart${idx + 1}.xml.rels`, createRelsXml([{ type: 'package', target: `../embeddings/Microsoft_Excel_Worksheet${idx + 1}.xlsx` }]));
    });
    return { files, charts };
}

/**
 * Finds objects which are probably not where they were meant to be: outside of the slide, too small for their text, or on top of each other.
 * Text can only be measured by PowerPoint itself, so these are estimates which err on the side of saying nothing
 */
/** Differences smaller than this are rounding (inches) */
const TOLERANCE = 0.02;
const format = (inches) => {
    const rounded = Math.round(inches * 100) / 100;
    return `${rounded} ${rounded === 1 ? 'inch' : 'inches'}`;
};
/** The space a turned object takes up */
function getBounds(frame, degrees) {
    const angle = (degrees * Math.PI) / 180;
    const [cos, sin] = [Math.abs(Math.cos(angle)), Math.abs(Math.sin(angle))];
    const [w, h] = [frame.w * cos + frame.h * sin, frame.w * sin + frame.h * cos];
    return { x: frame.x + (frame.w - w) / 2, y: frame.y + (frame.h - h) / 2, w, h };
}
/** Whether something is drawn for a fill or line */
function isDrawn(value) {
    if (!value)
        return false;
    return typeof value === 'string' || (value.type !== 'none' && Number(value.transparency ?? 0) < 100);
}
/** Shapes thinner than this (inches) are lines and rules, which cross other things on purpose */
const MIN_SHAPE_SIZE = 0.2;
/** Font sizes which were set for the labels of a chart (points) */
function chartFontSizes(slide, relId) {
    const rel = slide._rels[relId - 1];
    if (rel?.type !== 'chart')
        return [];
    const sizes = [rel.chart.options, ...rel.chart.parts.map(part => part.options)].flatMap(options => Object.entries(options ?? {}).filter(([key]) => key.endsWith('FontSize')).map(([, value]) => Number(value)));
    return sizes.filter(size => size > 0);
}
/** Whether a straight line goes through the inside of a box (inches). A margin keeps lines which touch the edge of an object out of it */
function crosses(a, b, box) {
    const MARGIN = 0.05;
    const [left, top, right, bottom] = [box.x + MARGIN, box.y + MARGIN, box.x + box.w - MARGIN, box.y + box.h - MARGIN];
    if (right <= left || bottom <= top)
        return false;
    // Liang-Barsky: the part of the line (0 to 1) which is inside each pair of sides
    let [start, end] = [0, 1];
    const [dx, dy] = [b.x - a.x, b.y - a.y];
    for (const [p, q] of [[-dx, a.x - left], [dx, right - a.x], [-dy, a.y - top], [dy, bottom - a.y]]) {
        if (p === 0) {
            if (q < 0)
                return false;
            continue;
        }
        const t = q / p;
        if (p < 0)
            start = Math.max(start, t);
        else
            end = Math.min(end, t);
    }
    return end - start > 0.02;
}
/** Text below this size (points) is hard to read in a room */
const MIN_FONT_SIZE = 10;
/** How much larger text can be than its estimate */
const TEXT_ALLOWANCE = 1.15;
/**
 * The space which the text of a box without a fill or line takes up, as that is all people see of it.
 * A wide box with a few centered words, for example, only looks as wide as those words
 * @returns `undefined` when the box itself shows, or when its text cannot be estimated
 */
function getTextBounds(obj, frame) {
    const { options } = obj;
    if (!obj.runs || isDrawn(options.fill) || isDrawn(options.line) || options.shadow || options.glow)
        return undefined;
    if (Number(options.rotate) || (options.vert && options.vert !== 'horz') || options.wrap === false || options.rtlMode || options.columns || obj.placeholder)
        return undefined;
    const [top, right, bottom, left] = toSides(options.margin, TEXT_MARGIN).map(points => points / 72);
    const inner = { w: frame.w - left - right, h: frame.h - top - bottom };
    if (!(inner.w > 0 && inner.h > 0))
        return undefined;
    const text = estimateTextSize(obj.runs, options, inner.w, TEXT_FONT_SIZE);
    const [w, h] = [Math.min(inner.w, text.w * TEXT_ALLOWANCE), Math.min(inner.h, text.h * TEXT_ALLOWANCE)];
    // Paragraphs can have their own alignment, so text which is not all on the same side takes the full width
    const aligns = new Set(obj.runs.map(run => run.options.align ?? options.align ?? 'left'));
    const [align] = aligns;
    const isFullWidth = aligns.size > 1 || align === 'justify';
    const x = isFullWidth ? 0 : align === 'center' ? (inner.w - w) / 2 : align === 'right' ? inner.w - w : 0;
    const y = options.valign === 'top' ? 0 : options.valign === 'bottom' ? inner.h - h : (inner.h - h) / 2;
    return { x: frame.x + left + x, y: frame.y + top + y, w: isFullWidth ? inner.w : w, h };
}
function checkLayout(slides, layouts = []) {
    // What a slide master shows is on all of its slides, so it is checked once. Placeholders hold sample text, which is not what slides show
    const used = layouts.filter(layout => slides.some(slide => slide._slideLayout === layout));
    // What is wrong with the options themselves is reported when they are added, and when the file is created
    return muted(() => [
        ...used.flatMap(layout => checkSlide({ ...layout, _presLayout: slides[0]._presLayout, _objects: layout._objects.filter(obj => !(obj.type === 'text' && obj.placeholderInfo)) }).map(issue => ({ ...issue, master: layout._name }))),
        ...slides.flatMap((slide, idx) => checkSlide(slide).map(issue => ({ ...issue, slide: idx + 1 }))),
    ]);
}
function checkSlide(slide) {
    const [width, height] = [slide._presLayout.width / EMU, slide._presLayout.height / EMU];
    const issues = [];
    const content = [];
    /** Shapes without text: often backgrounds and cards, so they only count when they are partly on top of content, and not around it */
    const shapes = [];
    const boundsOf = ({ cx, cy, w, h, angle }) => getBounds({ x: cx - w / 2, y: cy - h / 2, w, h }, angle);
    /**
     * The objects of a list, with the turns of the groups applied. A group turns around the center of the box around its objects,
     * which are already where their own groups turned them, so groups in groups are exact
     */
    const leavesOf = (objects) => objects.flatMap((obj) => {
        if (obj.type === 'connector')
            return [];
        if (obj.type === 'group') {
            const leaves = leavesOf(obj.children);
            const angle = Number(obj.rotate) || 0;
            const boxes = leaves.flatMap(leaf => (leaf.item ? [boundsOf(leaf.item)] : []));
            if (!angle || boxes.length === 0)
                return leaves;
            const [left, top] = [Math.min(...boxes.map(box => box.x)), Math.min(...boxes.map(box => box.y))];
            const [cx, cy] = [(left + Math.max(...boxes.map(box => box.x + box.w))) / 2, (top + Math.max(...boxes.map(box => box.y + box.h))) / 2];
            const radians = (angle * Math.PI) / 180;
            return leaves.map(leaf => {
                if (!leaf.item)
                    return { ...leaf, isTurned: true };
                const [dx, dy] = [leaf.item.cx - cx, leaf.item.cy - cy];
                return { ...leaf, isTurned: true, item: { ...leaf.item, angle: leaf.item.angle + angle, cx: cx + dx * Math.cos(radians) - dy * Math.sin(radians), cy: cy + dx * Math.sin(radians) + dy * Math.cos(radians) } };
            });
        }
        const frame = getFrame(slide, obj);
        if (!frame)
            return [];
        const angle = obj.type === 'text' || obj.type === 'image' ? Number(obj.options.rotate) || 0 : 0;
        const item = frame.w !== undefined && frame.h !== undefined ? { cx: frame.x + frame.w / 2, cy: frame.y + frame.h / 2, w: frame.w, h: frame.h, angle } : undefined;
        return [{ obj, frame, item, isTurned: false }];
    });
    const leaves = leavesOf(slide._objects);
    const visit = ({ obj, frame, item, isTurned }) => {
        const hasText = obj.type === 'text' && !!obj.runs?.some(run => run.text.trim());
        const hasSize = item !== undefined;
        // What a turned group does to the text inside is not estimated, so the box of the text is used
        const textBounds = obj.type === 'text' && hasText && hasSize && !isTurned ? getTextBounds(obj, frame) : undefined;
        const bounds = textBounds ?? (item ? boundsOf(item) : frame);
        // Outside of the slide. Shapes without text are often decoration, which may well be cut off by the edge of the slide on purpose
        if (!obj.decorative && (obj.type !== 'text' || hasText)) {
            const [right, bottom] = [bounds.x + (bounds.w ?? 0), bounds.y + (bounds.h ?? 0)];
            const sides = [
                bounds.x < -TOLERANCE && `starts ${format(-bounds.x)} left of the slide`,
                bounds.y < -TOLERANCE && `starts ${format(-bounds.y)} above the slide`,
                right > width + TOLERANCE && `ends ${format(right - width)} past the right side of the slide (which is ${format(width)} wide)`,
                bottom > height + TOLERANCE && `ends ${format(bottom - height)} below the slide (which is ${format(height)} high)`,
            ].filter(Boolean);
            const isLongTable = obj.type === 'table' && bottom > height + TOLERANCE;
            const advice = !isLongTable
                ? 'Change its position (`x`, `y`) or size (`w`, `h`)'
                : obj.options.autoPage
                    ? 'Its rows are too high to split over slides: use a smaller `fontSize`, lower rows (`rowH`) or less text'
                    : 'Use `autoPage: true` to continue the table on more slides, or a smaller `fontSize`';
            if (sides.length > 0)
                issues.push({ severity: 'warning', rule: 'off-slide', object: obj.objectName, message: `It ${sides.join(', and ')}. ${advice}` });
        }
        // Text which is too small to read on a screen in a room. Only sizes which were asked for are looked at
        if (obj.type === 'text' && obj.runs && hasText) {
            const sizes = obj.runs.filter(run => run.text.trim()).map(run => Number(run.options.fontSize ?? obj.options.fontSize)).filter(size => size > 0);
            const smallest = sizes.length > 0 ? Math.min(...sizes) : undefined;
            if (smallest !== undefined && smallest < MIN_FONT_SIZE) {
                issues.push({ severity: 'tip', rule: 'small-text', object: obj.objectName, message: `Its text is ${smallest} points, which is hard to read when presented. Use ${MIN_FONT_SIZE} points or more, or less text` });
            }
        }
        // The same for the cells of a table, and the labels of a chart
        const smallCells = obj.type === 'table'
            ? obj.rows.flat().flatMap(cell => cell.runs?.filter(run => run.text.trim()).map(run => Number(run.options.fontSize ?? cell.options.fontSize ?? obj.options.fontSize)) ?? []).filter(size => size > 0)
            : obj.type === 'chart' ? chartFontSizes(slide, obj.relId) : [];
        if (smallCells.length > 0 && Math.min(...smallCells) < MIN_FONT_SIZE) {
            issues.push({ severity: 'tip', rule: 'small-text', object: obj.objectName, message: `Its ${obj.type === 'table' ? 'text' : 'labels'} are ${Math.min(...smallCells)} points, which is hard to read when presented. Use ${MIN_FONT_SIZE} points or more, or less text` });
        }
        // Text which needs more space than its box has
        if (obj.type === 'text' && obj.runs && hasText && obj.options.h !== undefined && frame.w !== undefined && frame.h !== undefined) {
            const { options } = obj;
            const [top, right, bottom, left] = toSides(options.margin, TEXT_MARGIN).map(points => points / 72);
            const isMeasurable = options.fit !== 'shrink' && options.fit !== 'resize' && options.wrap !== false && (!options.vert || options.vert === 'horz') && !obj.placeholder;
            const needed = isMeasurable ? estimateTextSize(obj.runs, options, frame.w - left - right, TEXT_FONT_SIZE).h + top + bottom : 0;
            // NOTE: The estimate can be off by a line, which a box for a few lines can hide
            if (needed > frame.h * 1.25 + 0.1) {
                issues.push({
                    severity: 'warning',
                    rule: 'text-overflow',
                    object: obj.objectName,
                    message: `Its text needs about ${format(needed)}, but the box is ${format(frame.h)} high. Make the box larger, the text shorter or \`fontSize\` smaller, or use \`fit: 'shrink'\``,
                });
            }
        }
        // Shapes without text are backgrounds, lines and so on, which belong below or on top of other things
        if ((obj.type !== 'text' || hasText) && bounds.w !== undefined && bounds.h !== undefined)
            content.push({ obj, frame: bounds });
        else if (obj.type === 'text' && !obj.decorative && bounds.w !== undefined && bounds.h !== undefined && Math.min(bounds.w, bounds.h) >= MIN_SHAPE_SIZE)
            shapes.push({ obj, frame: bounds });
    };
    // What the slide master shows lies below the objects of the slide: they should not be partly on top of it, but its own overlaps are reported once, for the master
    if (slide._slideLayout && slide._slideLayout !== slide) {
        for (const leaf of leavesOf(slide._slideLayout._objects.filter(obj => !(obj.type === 'text' && obj.placeholderInfo)))) {
            const { obj, item } = leaf;
            const hasText = obj.type === 'text' && !!obj.runs?.some(run => run.text.trim());
            if (!item || obj.decorative || (obj.type === 'text' && !hasText) || obj.type === 'table')
                continue;
            content.push({ obj, frame: (obj.type === 'text' && !leaf.isTurned && getTextBounds(obj, boundsOf(item))) || boundsOf(item), fromMaster: true });
        }
    }
    leaves.forEach(visit);
    // Content partly on top of other content. One inside another is how a caption on an image is made, so that is fine
    content.forEach((item, idx) => {
        if (item.fromMaster)
            return;
        for (const other of content.slice(0, idx)) {
            const [a, b] = [item.frame, other.frame];
            const overlapW = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
            const overlapH = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
            if (overlapW <= TOLERANCE || overlapH <= TOLERANCE)
                continue;
            const smallest = Math.min(a.w * a.h, b.w * b.h);
            const share = smallest > 0 ? (overlapW * overlapH) / smallest : 0;
            if (share < 0.15 || share > 0.9)
                continue;
            issues.push({
                severity: 'tip',
                rule: 'overlap',
                object: item.obj.objectName,
                message: `It is partly on top of "${other.obj.objectName}" (${Math.round(share * 100)}% of the smaller one). Move or resize one of them, unless this is intended`,
            });
            break;
        }
    });
    // A shape which is a quarter to three quarters on top of text, a picture, chart or table is rarely on purpose. Shapes on shapes, shapes around content, and slight overlaps are fine
    shapes.forEach((item) => {
        for (const other of content) {
            if (other.obj.decorative)
                continue;
            const [a, b] = [item.frame, other.frame];
            const overlapW = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
            const overlapH = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
            if (overlapW <= TOLERANCE || overlapH <= TOLERANCE)
                continue;
            const share = (overlapW * overlapH) / Math.min(a.w * a.h, b.w * b.h);
            if (share < 0.25 || share > 0.75)
                continue;
            issues.push({
                severity: 'tip',
                rule: 'overlap',
                object: item.obj.objectName,
                message: `It is partly on top of "${other.obj.objectName}" (${Math.round(share * 100)}% of the smaller one). Move or resize one of them, unless this is intended, and use \`decorative: true\` for shapes which are meant to lie behind other things`,
            });
            break;
        }
    });
    // Lines between objects. Elbow lines are followed along their corners, and curved ones along a smoothed version of them
    const connectors = (function flatten(objects) {
        return objects.flatMap(obj => (obj.type === 'group' ? flatten(obj.children) : obj.type === 'connector' ? [obj] : []));
    })(slide._objects);
    const byName = new Map();
    for (const leaf of leaves)
        if (leaf.item && !byName.has(leaf.obj.objectName))
            byName.set(leaf.obj.objectName, leaf);
    const targetOf = (point) => {
        if (typeof point === 'string') {
            const leaf = byName.get(point);
            return leaf?.item && { name: point, target: { box: { x: (leaf.item.cx - leaf.item.w / 2) * EMU, y: (leaf.item.cy - leaf.item.h / 2) * EMU, w: leaf.item.w * EMU, h: leaf.item.h * EMU }, rotate: leaf.item.angle } };
        }
        return isCoord(point?.x) && isCoord(point?.y)
            ? { target: { box: { x: coordToEmu(point.x, 'X', slide._presLayout), y: coordToEmu(point.y, 'Y', slide._presLayout), w: 0, h: 0 } } }
            : undefined;
    };
    for (const connector of connectors) {
        const [from, to] = [targetOf(connector.options.from), targetOf(connector.options.to)];
        if (!from || !to || connector.decorative)
            continue;
        const { start, end, fromSide, toSide } = getConnectorEnds(from.target, to.target, connector.options);
        const [a, b] = [{ x: start.x / EMU, y: start.y / EMU }, { x: end.x / EMU, y: end.y / EMU }];
        // Lines which run off the slide on purpose, like rules to the edge, are marked as decoration
        if ([a, b].some(point => point.x < -TOLERANCE || point.y < -TOLERANCE || point.x > width + TOLERANCE || point.y > height + TOLERANCE)) {
            issues.push({ severity: 'tip', rule: 'off-slide', object: connector.objectName, message: `The line starts or ends outside of the slide (which is ${format(width)} wide and ${format(height)} high). Change the position of what it joins, or use \`decorative: true\` when it is meant to run off the slide` });
        }
        // A line leaves in the direction its side faces, which is another one for an object which is turned
        const turned = (side, degrees = 0) => ['top', 'right', 'bottom', 'left'][((['top', 'right', 'bottom', 'left'].indexOf(side) + Math.round(degrees / 90)) % 4 + 4) % 4];
        const path = getConnectorPath(connector.options.type ?? 'straight', start, end, turned(fromSide, from.target.rotate), turned(toSide, to.target.rotate)).map(point => ({ x: point.x / EMU, y: point.y / EMU }));
        if (path.some(point => point.x < -TOLERANCE || point.y < -TOLERANCE || point.x > width + TOLERANCE || point.y > height + TOLERANCE) && path.length > 2) {
            issues.push({ severity: 'tip', rule: 'off-slide', object: connector.objectName, message: `The ${connector.options.type} line goes outside of the slide on its way (the slide is ${format(width)} wide and ${format(height)} high). Move the objects it joins, or choose other \`fromSide\` and \`toSide\`` });
        }
        const crossed = content.find(({ obj, frame }) => !obj.decorative && obj.objectName !== from.name && obj.objectName !== to.name && path.slice(1).some((point, idx) => crosses(path[idx], point, frame)));
        if (crossed) {
            issues.push({
                severity: 'tip',
                rule: 'overlap',
                object: connector.objectName,
                message: `The line goes through "${crossed.obj.objectName}". Move one of them, or choose another \`fromSide\` and \`toSide\`${connector.options.type === 'elbow' ? '' : ', or use an `elbow` line'}, unless this is intended`,
            });
        }
    }
    return issues;
}
/** Pixels per inch of an image which has no size of its own on the slide */
const PPI = 96;
const naturalSizes = new Map();
/**
 * Size (inches) of an image file on this computer: the start of the file is read, which has the size. Nothing for URLs, for other runtimes than Node.js,
 * and for files which do not exist (yet), which includes files which a `mediaLoader` serves
 */
function getFileSize(source) {
    if (/^https?:/i.test(source) || !isNodeRuntime())
        return undefined;
    const key = `file:${source}`;
    if (naturalSizes.has(key))
        return naturalSizes.get(key) ?? undefined;
    let size = null;
    try {
        const fs = process.getBuiltinModule?.('node:fs');
        if (fs) {
            const handle = fs.openSync(/^file:/i.test(source) ? new URL(source) : source, 'r');
            try {
                const buffer = new Uint8Array(65536);
                const read = fs.readSync(handle, buffer, 0, buffer.length, 0);
                const info = readImageInfo(buffer.subarray(0, read));
                if (info?.width && info.height) {
                    const [w, h] = (info.orientation ?? 1) >= 5 ? [info.height, info.width] : [info.width, info.height];
                    size = { w: w / PPI, h: h / PPI };
                }
            }
            finally {
                fs.closeSync(handle);
            }
        }
    }
    catch {
        size = null;
    }
    if (naturalSizes.size > 200)
        naturalSizes.clear();
    naturalSizes.set(key, size);
    return size ?? undefined;
}
/** Size (inches) of an image given as a base64 `data` URL, and `undefined` for any other */
function getNaturalSize(slide, relId) {
    const rel = slide._rels[relId - 1];
    const source = rel && 'media' in rel ? rel.media.source : undefined;
    if (typeof source !== 'string')
        return undefined;
    if (!source.startsWith('data:'))
        return getFileSize(source);
    // The start of the file has what is needed, so a large picture is not decoded over and over
    const key = `${source.length}:${source.slice(0, 400)}`;
    if (naturalSizes.has(key))
        return naturalSizes.get(key) ?? undefined;
    let size = null;
    const match = /^data:[^;,]*(?:;[^;,]*)*;base64,([\s\S]*)$/.exec(source);
    if (match) {
        try {
            const info = readImageInfo(Uint8Array.from(atob(match[1].slice(0, 400000)), char => char.charCodeAt(0)));
            if (info?.width && info.height) {
                const [w, h] = (info.orientation ?? 1) >= 5 ? [info.height, info.width] : [info.width, info.height];
                size = { w: w / PPI, h: h / PPI };
            }
        }
        catch {
            size = null;
        }
    }
    if (naturalSizes.size > 200)
        naturalSizes.clear();
    naturalSizes.set(key, size);
    return size ?? undefined;
}
/** Where an object is, as far as its options tell */
function getFrame(slide, obj) {
    if (obj.type === 'connector')
        return undefined;
    const layout = slide._presLayout;
    // A slide master is its own layout
    const slideLayout = slide._slideLayout ?? slide;
    const placeholder = obj.placeholder ? slideLayout._placeholders.get(obj.placeholder)?.options : undefined;
    const options = obj.options;
    const get = (key, fallback) => {
        const value = options[key] ?? placeholder?.[key] ?? fallback;
        return isCoord(value) ? coordToEmu(value, key === 'x' || key === 'w' ? 'X' : 'Y', layout) / EMU : undefined;
    };
    let frame;
    switch (obj.type) {
        case 'text':
            frame = { x: get('x', 0) ?? 0, y: get('y', 0) ?? 0, w: get('w', obj.runs ? '75%' : undefined), h: get('h') };
            break;
        case 'image': {
            frame = { x: get('x', 0) ?? 0, y: get('y', 0) ?? 0, w: get('w'), h: get('h') };
            // An image without a size has the size of its file, as far as a picture in the code (`data`) tells. A file which `path` refers to is only read when the presentation is created
            const natural = frame.w === undefined || frame.h === undefined ? getNaturalSize(slide, obj.relId) : undefined;
            if (natural) {
                const scale = frame.w !== undefined ? Math.abs(frame.w) / natural.w : frame.h !== undefined ? Math.abs(frame.h) / natural.h : Math.min(1, layout.width / EMU / natural.w, layout.height / EMU / natural.h);
                frame = { ...frame, w: frame.w ?? natural.w * scale, h: frame.h ?? natural.h * scale };
            }
            break;
        }
        case 'chart':
            frame = { x: get('x', 1) ?? 1, y: get('y', 1) ?? 1, w: get('w', '50%'), h: get('h', '50%') };
            break;
        case 'media': {
            const w = get('w', 3.2) ?? 3.2;
            frame = { x: get('x', 0) ?? 0, y: get('y', 0) ?? 0, w, h: get('h') ?? Math.abs(w) * 9 / 16 };
            break;
        }
        case 'table': {
            const [top, , , left] = getTableMargins(obj.options, slideLayout);
            const columnCount = countColumns(obj.rows, obj.columnCount);
            // The width of the table itself, of its placeholder, or what is left of the slide
            const shared = get('w') ?? getTableWidth(obj.options, layout, slideLayout, options.x ?? placeholder?.x);
            frame = {
                x: get('x', left) ?? left,
                y: get('y', top) ?? top,
                w: getTableWidth({ ...obj.options, w: Math.abs(shared) }, layout, slideLayout, undefined, columnCount),
                h: estimateTableHeight(obj.rows, obj.options, layout, slideLayout, Math.abs(shared), columnCount),
            };
            break;
        }
    }
    // A negative size means that the object extends to the other side
    if (frame.w !== undefined && frame.w < 0)
        Object.assign(frame, { x: frame.x + frame.w, w: -frame.w });
    if (frame.h !== undefined && frame.h < 0)
        Object.assign(frame, { y: frame.y + frame.h, h: -frame.h });
    return frame;
}

/**
 * Finds content which is hard to use with a screen reader or low vision
 * @see https://support.microsoft.com/office/rules-for-the-accessibility-checker-651e08f2-0fc3-4e10-aaca-74b4a67101c1
 */
/** Names of sections which say nothing about their content, such as the ones PowerPoint comes up with */
const DEFAULT_SECTION_NAME = /^(default section|untitled section|section \d+)$/i;
/** Symbols, such as a colored dot, have nothing to read */
const READABLE = /[\p{L}\p{N}]/u;
/** A description which is the name of a file, and nothing else */
const FILE_NAME = /^\S+\.(bmp|gif|jpe?g|png|svg|tiff?|webp|mp[34]|mov|wav)$/i;
/**
 * `pptx.decorativeShapes`: shapes and connectors without text or a description are decoration, so they need no `altText` one by one.
 * Safe to repeat, and only ever adds `decorative`
 */
function markDecorativeShapes(slides, layouts, enabled) {
    if (!enabled)
        return;
    const mark = (obj) => {
        if (obj.type === 'group')
            return obj.children.forEach(mark);
        const isShape = (obj.type === 'text' && !getText(obj.runs)) || obj.type === 'connector';
        if (isShape && !obj.decorative && !obj.altText?.trim())
            obj.decorative = true;
    };
    for (const holder of [...slides, ...layouts])
        holder._objects.forEach(mark);
}
function checkAccessibility(slides, layouts, sections, theme) {
    const colors = getThemeColors(theme);
    const titles = slides.map(getTitle);
    // What a slide master shows is on all of its slides, so it is reported once
    const used = layouts.filter(layout => slides.some(slide => slide._slideLayout === layout));
    // What is wrong with the options themselves is reported when they are added, and when the file is created
    return muted(() => [
        ...checkSections(sections),
        ...used.flatMap(layout => checkMaster(layout, colors).map(issue => ({ ...issue, master: layout._name }))),
        ...slides.flatMap((slide, idx) => [
            ...checkTitle(titles, idx),
            ...slide._objects.flatMap((obj, position) => checkObject(obj, slide, colors, false, () => getBackdrop(slide, position))),
        ].map(issue => ({ ...issue, slide: idx + 1 }))),
    ]);
}
/**
 * The color behind an object without a fill of its own: the one of the slide, as long as nothing else is below the object
 * @param position - of the object on its slide
 * @returns `undefined` when there is more than one color, or when there is no telling
 */
function getBackdrop(slide, position) {
    const background = slide.background ?? slide._slideLayout.background;
    if (background?.path || background?.data)
        return undefined;
    const color = background ? getOpaqueColor(background) : 'bg1';
    const [width, height] = [slide._presLayout.width / EMU, slide._presLayout.height / EMU];
    /** @returns left, top, right and bottom. What the options do not tell is taken to be as large as it can be */
    const getArea = (obj) => {
        if (obj.type === 'connector')
            return undefined;
        const frame = obj.type === 'group' ? undefined : getFrame(slide, obj);
        const isTurned = obj.type !== 'group' && 'rotate' in obj.options && !!Number(obj.options.rotate);
        if (!frame || isTurned)
            return [0, 0, width, height];
        return [frame.x, frame.y, frame.w === undefined ? width : frame.x + frame.w, frame.h === undefined ? height : frame.y + frame.h];
    };
    /** Whether an object hides the slide below it. Text and shapes only do so when they are filled */
    const isSolid = (obj) => {
        if (obj.type === 'connector')
            return false;
        if (obj.type !== 'text')
            return true;
        if (obj.placeholderInfo)
            return false;
        const inherited = obj.placeholder ? slide._slideLayout._placeholders.get(obj.placeholder)?.options.fill : undefined;
        return isDrawn(obj.options.fill ?? inherited);
    };
    const own = getArea(slide._objects[position]);
    if (!own || color === undefined)
        return undefined;
    const isCovered = [...slide._slideLayout._objects, ...slide._objects.slice(0, position)].some(other => {
        const area = isSolid(other) ? getArea(other) : undefined;
        return !!area && area[0] < own[2] && own[0] < area[2] && area[1] < own[3] && own[1] < area[3];
    });
    return isCovered ? undefined : color;
}
function checkSections(sections) {
    const titles = sections.map(({ title }) => title);
    return sections.flatMap(({ title, isDefault }, idx) => {
        if (isDefault) {
            return [{ severity: 'error', rule: 'section-name', message: 'Some slides are not in a section, which is where people using a screen reader get lost. Add them with `addSlide({ sectionTitle })`, after `addSection()`' }];
        }
        if (DEFAULT_SECTION_NAME.test(title))
            return [{ severity: 'error', rule: 'section-name', message: `Section "${title}" needs a name which describes its slides` }];
        if (titles.indexOf(title) < idx)
            return [{ severity: 'tip', rule: 'section-name', message: `There is more than one section named "${title}"` }];
        return [];
    });
}
const getText = (runs) => (runs ?? []).map(({ text }) => text).join(' ').trim();
function getTitle(slide) {
    const placeholder = [...slide._slideLayout._placeholders].find(([, { placeholderInfo }]) => placeholderInfo?.type === 'title')?.[0];
    const obj = placeholder === undefined ? undefined : slide._objects.find(item => item.placeholder === placeholder);
    return obj ? (obj.type === 'text' ? getText(obj.runs) : '') : String(slide.title ?? '').trim();
}
function checkTitle(titles, idx) {
    if (!titles[idx])
        return [{ severity: 'error', rule: 'slide-title', message: 'The slide has no title. Set `slide.title`, or fill the title placeholder of its slide master' }];
    const first = titles.indexOf(titles[idx]);
    return first < idx ? [{ severity: 'tip', rule: 'slide-title', message: `Slide ${first + 1} has the same title` }] : [];
}
/**
 * What a slide master shows is the background of its slides: people see it, but screen readers skip it.
 * So it needs to be readable, while a description is of no use there
 */
function checkMaster(layout, colors) {
    const objects = layout._objects.filter(obj => !(obj.type === 'text' && obj.placeholderInfo));
    const issues = objects.flatMap(obj => checkObject(obj, layout, colors, true));
    // Text, and anything which was given a description, was probably meant to be read
    const unread = objects.filter(obj => !obj.decorative && (obj.altText?.trim() || (obj.type === 'text' && READABLE.test(getText(obj.runs))) || obj.type === 'chart'));
    if (unread.length > 0) {
        const names = unread.slice(0, 3).map(obj => `"${obj.objectName}"`).join(', ') + (unread.length > 3 ? ` and ${unread.length - 3} more` : '');
        issues.push({ severity: 'tip', rule: 'master-content', message: `Screen readers skip what is on a slide master (${names}). Add it to the slides themselves when it is more than decoration, or use a placeholder` });
    }
    return issues;
}
/**
 * @param isBackground - whether the object is part of a slide master
 * @param getBehind - gives the color behind the object, when that is known
 */
function checkObject(obj, slide, colors, isBackground = false, getBehind) {
    const object = obj.objectName;
    const issues = [];
    const report = (severity, rule, message) => {
        issues.push({ severity, rule, object, message });
    };
    // Tables are read cell by cell, and text speaks for itself
    const needsDescription = !isBackground && obj.type !== 'table' && !obj.decorative && !(obj.type === 'text' && getText(obj.runs));
    // Groups are described as a whole, or by what they contain
    if (obj.type === 'group' && !obj.decorative && !obj.altText)
        return obj.children.flatMap(child => checkObject(child, slide, colors, isBackground));
    // What is in a group with a description is not read, but people still have to be able to see it
    if (obj.type === 'group')
        issues.push(...obj.children.flatMap(child => checkObject(child, slide, colors, true)).filter(({ rule }) => rule === 'contrast'));
    if (needsDescription && !obj.altText?.trim())
        report('error', 'alt-text', 'Describe it with `altText`, or use `decorative: true` when it has no meaning');
    else if (!isBackground && obj.altText && FILE_NAME.test(obj.altText.trim()))
        report('error', 'alt-text', `\`altText\` should describe what it shows, instead of being a file name: "${obj.altText}"`);
    /** Color behind the object: `null` until it is asked for, as most text has a fill or is not checked at all */
    let behind = null;
    /** @param defaultSize - font size of text without one (points) */
    const checkContrast = (runs, fill, defaults, defaultSize) => {
        // Without a fill, what is behind the object shows
        const hasFill = !!fill && !(typeof fill === 'object' && fill.type === 'none');
        if (!hasFill && behind === null)
            behind = getBehind?.();
        const background = hasFill ? getOpaqueColor(fill) : behind ?? undefined;
        const ratios = background === undefined ? [] : (runs ?? []).filter(({ text }) => READABLE.test(text)).flatMap(({ options }) => {
            const { fontSize = defaultSize, bold, hyperlink, textFill, transparency } = inherit(defaults, options);
            // Links have the color of the theme, unless the link itself has another one
            const color = hyperlink ? options.color ?? 'hlink' : options.color ?? defaults.color ?? slide.color ?? 'tx1';
            const [front, back] = [toRgb(color, colors), toRgb(background, colors)];
            if (!front || !back || textFill || transparency)
                return [];
            // The limits of WCAG 2 (level AA)
            return [{ ratio: getContrast(front, back), limit: fontSize >= 18 || (bold && fontSize >= 14) ? 3 : 4.5 }];
        });
        const worst = ratios.filter(({ ratio, limit }) => ratio < limit).sort((a, b) => a.ratio - b.ratio)[0];
        if (worst)
            report('warning', 'contrast', `Text and background have a contrast of ${worst.ratio.toFixed(1)}:1, which should be ${worst.limit}:1 or more`);
    };
    if (obj.type === 'text') {
        // Text in a placeholder looks like the placeholder, unless it has its own options
        const inherited = (obj.placeholder ? slide._slideLayout?._placeholders.get(obj.placeholder)?.options : undefined) ?? {};
        const options = inherit(inherited, obj.options);
        // A link of a shape is for the shape as a whole, so its text keeps its own color
        const isButton = obj.runs === null || !!obj.options.shape;
        checkContrast(obj.runs, options.fill, isButton ? { ...options, hyperlink: undefined } : options, TEXT_FONT_SIZE);
    }
    if (obj.type === 'table') {
        const cells = obj.rows.flat();
        // NOTE: The rest of a table has the header of its first part, or none when that is not repeated
        if (!obj.options.headerRow && !obj.isContinued && !isBackground)
            report('error', 'table-header', 'Use `headerRow: true` when the first row has headings');
        if (cells.some(({ options }) => Number(options.colspan) > 1 || Number(options.rowspan) > 1))
            report('warning', 'table-structure', 'Merged cells make it hard to keep track of the position in a table');
        for (const cell of cells) {
            const count = issues.length;
            const options = inherit(obj.options, cell.options);
            checkContrast(cell.runs, options.fill, options, DEF_FONT_SIZE);
            if (issues.length > count)
                break;
        }
    }
    return issues;
}
/** @returns the color when it is the only one, and nothing shines through */
function getOpaqueColor(fill) {
    if (!fill || typeof fill === 'string')
        return fill || undefined;
    return fill.gradient || fill.pattern || fill.transparency || fill.type === 'none' ? undefined : fill.color;
}
/** Contrast ratio as defined by WCAG 2, from 1 to 21 */
function getContrast(a, b) {
    const [light, dark] = [a, b]
        .map(color => color.map(part => (part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4)))
        .map(([red, green, blue]) => 0.2126 * red + 0.7152 * green + 0.0722 * blue)
        .sort((first, second) => second - first);
    return (light + 0.05) / (dark + 0.05);
}

class Slide {
    constructor(_presLayout, _slideLayout, 
    /** Create a slide which comes after another one, and continues the tables of `origin` */
    _continue, _getLabel, 
    /** The slide of which this one continues the tables */
    _origin) {
        this._presLayout = _presLayout;
        this._slideLayout = _slideLayout;
        this._continue = _continue;
        this._getLabel = _getLabel;
        this._origin = _origin;
        // Internals
        this._name = '';
        this._rels = [];
        this._objects = [];
        this._notes = '';
        /** Slides continuing the tables of this one */
        this._continuations = [];
        this.newAutoPagedSlides = [];
    }
    get background() {
        return this._background ?? this._origin?.background;
    }
    set background(value) {
        const { background, media } = within(this._getLabel, () => toBackground(value, '`background`'));
        this._background = background;
        this._ownBackgroundMedia = media;
    }
    get _backgroundMedia() {
        return this._background ? this._ownBackgroundMedia : this._origin?._backgroundMedia;
    }
    get color() {
        return this._color ?? this._origin?.color;
    }
    set color(color) {
        this._color = color ?? undefined;
    }
    get hidden() {
        return this._hidden ?? this._origin?.hidden ?? false;
    }
    set hidden(hidden) {
        this._hidden = hidden === undefined || hidden === null ? undefined : !!hidden;
    }
    get slideNumber() {
        return this._slideNumber ?? this._origin?.slideNumber;
    }
    set slideNumber(slideNumber) {
        within(this._getLabel, () => checkOptions(slideNumber, 'SlideNumberProps', '`slideNumber`'));
        this._slideNumber = clone(slideNumber) ?? undefined;
    }
    get title() {
        if (this._title !== undefined || !this._origin)
            return this._title;
        // Titles tell slides apart, so the slides which continue a table are numbered
        const title = this._origin.title ?? this._origin._getTitleText();
        return title ? `${title} (${this._origin._continuations.indexOf(this) + 2})` : undefined;
    }
    set title(title) {
        this._title = title === undefined || title === null ? undefined : String(title);
    }
    get transition() {
        return this._transition ?? this._origin?.transition;
    }
    set transition(transition) {
        within(this._getLabel, () => checkOptions(transition, 'TransitionProps', '`transition`'));
        this._transition = clone(transition) ?? undefined;
    }
    /** Text in the title placeholder of the slide master, if there is any */
    _getTitleText() {
        const placeholder = [...this._slideLayout._placeholders].find(([, { placeholderInfo }]) => placeholderInfo?.type === 'title')?.[0];
        const obj = placeholder === undefined ? undefined : this._objects.find(item => item.placeholder === placeholder);
        return obj?.type === 'text' ? (obj.runs ?? []).map(({ text }) => text).join(' ').trim() || undefined : undefined;
    }
    addChart(type, data, options) {
        addChart(this, type, data, options);
        return this;
    }
    addConnector(options) {
        addConnector(this, options);
        return this;
    }
    addGroup(build, options) {
        addGroup(this, build, options);
        return this;
    }
    addImage(options) {
        addImage(this, options);
        return this;
    }
    addMedia(options) {
        addMedia(this, options);
        return this;
    }
    addNotes(notes) {
        if (notes === undefined || notes === null)
            return this;
        this._notes += (this._notes ? '\n' : '') + String(notes);
        return this;
    }
    addShape(shapeName, options) {
        addShape(this, shapeName, options);
        return this;
    }
    addTable(rows, options) {
        within(this._getLabel, () => {
            const opts = toTableOptions(options);
            const cells = toTableRows(rows);
            opts.headerRow ?? (opts.headerRow = opts.autoPageRepeatHeader);
            const [page, ...nextPages] = opts.autoPage ? paginateTable(cells, opts, this._presLayout, this._slideLayout) : [{ rows: cells, options: opts }];
            addTable(this, page.rows, page.options, false, page.columnCount);
            // Tables next to each other continue on the same slides, while a table below another one needs slides of its own
            const isTaken = nextPages.some((next, idx) => this._continuations[idx]?.hasTableAt(next));
            const first = isTaken ? this._continuations.length : 0;
            this.newAutoPagedSlides = nextPages.map(({ rows: nextRows, options: nextOptions }, idx) => {
                const position = first + idx;
                const slide = this._continuations[position] ?? this._continue(this._continuations[position - 1] ?? this, this);
                this._continuations[position] = slide;
                addTable(slide, nextRows, nextOptions, true, page.columnCount);
                return slide;
            });
        });
        return this;
    }
    /** Whether a table would be (partly) on top of one this slide already has, going by their left and right sides */
    hasTableAt(table) {
        const getSides = ({ options, rows, columnCount }) => {
            const left = coordToEmu(options.x, 'X', this._presLayout, getTableMargins(options, this._slideLayout)[3]);
            return [left, left + getTableWidth(options, this._presLayout, this._slideLayout, options.x, countColumns(rows, columnCount)) * EMU];
        };
        const [left, right] = getSides(table);
        return this._objects.some(obj => {
            if (obj.type !== 'table')
                return false;
            const [otherLeft, otherRight] = getSides(obj);
            return left < otherRight && otherLeft < right;
        });
    }
    addText(text, options) {
        addText(this, text, options);
        return this;
    }
}

/** Reads HTML tables, including how they look */
let canvas;
const colors = new Map();
/** Let the browser tell what a color is, as CSS has many ways to write one (`oklch()`, `color-mix()` and so on) */
function parseColor(color) {
    const simple = /^rgba?\(([\d.]+), ([\d.]+), ([\d.]+)(?:, ([\d.]+))?\)$/.exec(color);
    if (simple)
        return simple.slice(1).filter(part => part !== undefined).map(Number);
    let parts = colors.get(color);
    if (parts)
        return parts;
    canvas ?? (canvas = document.createElement('canvas').getContext?.('2d', { willReadFrequently: true }));
    if (canvas) {
        canvas.clearRect(0, 0, 1, 1);
        canvas.fillStyle = '#000';
        canvas.fillStyle = color;
        canvas.fillRect(0, 0, 1, 1);
        const [red, green, blue, alpha] = canvas.getImageData(0, 0, 1, 1).data;
        // NOTE: The colors of a pixel are multiplied by its alpha, which loses precision for very transparent ones
        parts = [red, green, blue, alpha / 255];
    }
    else {
        parts = (color.match(/[\d.]+/g) ?? []).map(Number);
    }
    if (colors.size < 1000)
        colors.set(color, parts);
    return parts;
}
/** Convert CSS colors such as `rgb(1, 2, 3)` to hex. Alpha becomes a transparency */
function readColor(color) {
    const [red = 0, green = 0, blue = 0, alpha = 1] = parseColor(color).map(value => (Number.isFinite(value) ? value : 0));
    return {
        color: [red, green, blue].map(value => Math.min(255, Math.max(0, Math.round(value))).toString(16).padStart(2, '0')).join('').toUpperCase(),
        transparency: Math.round((1 - alpha) * 100),
    };
}
/**
 * Backgrounds are transparent by default, in which case the one of the row or table shows.
 * One which is partly transparent is a layer on top of the ones below it, such as the light gray of every other row
 */
function readBackground(cell, table) {
    // Color and alpha of the layers so far, from the top
    let [red, green, blue, alpha] = [0, 0, 0, 0];
    for (let element = cell; element && alpha < 0.995; element = element === table ? null : element.parentElement) {
        const [layerRed = 0, layerGreen = 0, layerBlue = 0, layerAlpha = 1] = parseColor(getComputedStyle(element).backgroundColor).map(value => (Number.isFinite(value) ? value : 0));
        // What shows of this layer is what the layers on top of it let through
        const share = Math.min(1, Math.max(0, layerAlpha)) * (1 - alpha);
        if (share <= 0)
            continue;
        const [above, total] = [alpha, alpha + share];
        const blend = (top, below) => (top * above + below * share) / total;
        red = blend(red, layerRed);
        green = blend(green, layerGreen);
        blue = blend(blue, layerBlue);
        alpha = total;
    }
    const transparency = Math.round((1 - alpha) * 100);
    if (transparency >= 100)
        return undefined;
    const color = [red, green, blue].map(value => Math.min(255, Math.max(0, Math.round(value))).toString(16).padStart(2, '0')).join('').toUpperCase();
    return transparency > 0 ? { color, transparency } : { color };
}
function readCellOptions(cell, table) {
    const style = getComputedStyle(cell);
    // NOTE: A pixel becomes a point everywhere, so the proportions of the table remain the same
    const toPoints = (value) => Math.round((parseFloat(value) || 0) * 100) / 100;
    const align = { center: 'center', right: 'right', end: style.direction === 'rtl' ? 'left' : 'right', justify: 'justify' }[style.textAlign] ?? 'left';
    const valign = { top: 'top', bottom: 'bottom' }[style.verticalAlign] ?? 'middle';
    const sides = ['top', 'right', 'bottom', 'left'];
    const border = sides.map((side) => {
        const lineStyle = style.getPropertyValue(`border-${side}-style`);
        const pt = toPoints(style.getPropertyValue(`border-${side}-width`));
        if (pt === 0 || lineStyle === 'none' || lineStyle === 'hidden')
            return { type: 'none' };
        return { type: ['dashed', 'dotted'].includes(lineStyle) ? 'dash' : 'solid', pt, color: readColor(style.getPropertyValue(`border-${side}-color`)).color };
    });
    return {
        align,
        valign,
        border,
        bold: style.fontWeight === 'bold' || Number(style.fontWeight) >= 500,
        italic: style.fontStyle === 'italic',
        color: readColor(style.color).color,
        colspan: cell.colSpan,
        rowspan: cell.rowSpan,
        fill: readBackground(cell, table),
        fontFace: style.fontFamily.split(',')[0].replace(/["']/g, '').trim() || undefined,
        fontSize: toPoints(style.fontSize) || undefined,
        margin: toMargin(sides.map(side => toPoints(style.getPropertyValue(`padding-${side}`)))),
    };
}
/** Margins below 1 are taken as inches, so convert those */
function toMargin(points) {
    return (points.some(value => value >= 1) ? points : points.map(value => value / 72));
}
function readHtmlTable(table) {
    const element = typeof table === 'string' ? document.getElementById(table.replace(/^#/, '')) : table;
    if (!(element instanceof HTMLTableElement))
        throw new Error(`tableToSlides(): there is no table with id "${String(table)}"`);
    // The header comes first and the footer last, whatever their position in the document is
    const headerRows = element.tHead ? [...element.tHead.rows] : [];
    const footerRows = element.tFoot ? [...element.tFoot.rows] : [];
    const bodyRows = [...element.rows].filter(row => !headerRows.includes(row) && !footerRows.includes(row));
    const htmlRows = [...headerRows, ...bodyRows, ...footerRows].filter(row => row.cells.length > 0);
    if (htmlRows.length === 0)
        throw new Error('tableToSlides(): the table has no cells');
    // Columns are measured in the row which shows most of them: the first one which is complete and has the most cells
    const getSpan = (row) => [...row.cells].reduce((sum, cell) => sum + cell.colSpan, 0);
    const columnCount = Math.max(...htmlRows.map(getSpan));
    const measured = htmlRows.reduce((best, row) => (getSpan(row) === columnCount && (getSpan(best) < columnCount || row.cells.length > best.cells.length) ? row : best));
    const columns = [...measured.cells].flatMap(cell => {
        const [minWidth, fixedWidth] = [Number(cell.dataset.pptxMinWidth) || undefined, Number(cell.dataset.pptxWidth) || undefined];
        return Array.from({ length: cell.colSpan }, () => ({ width: cell.offsetWidth / cell.colSpan, minWidth, fixedWidth }));
    });
    // Without a `<thead>`, a first row of nothing but `<th>` is the header
    const isHeading = headerRows.length === 0 && htmlRows.length > 1 && [...htmlRows[0].cells].every(cell => cell.tagName === 'TH');
    return {
        rows: htmlRows.map(row => [...row.cells].map(cell => ({ text: cell.innerText ?? cell.textContent ?? '', options: readCellOptions(cell, element) }))),
        // NOTE: Rows without cells are left out, so they do not count
        headerRows: isHeading ? 1 : headerRows.filter(row => row.cells.length > 0).length,
        columns,
    };
}
/** Give columns their share of the width (inches) */
function toColumnWidths(columns, width) {
    // Columns with a width of their own leave the rest to the others
    const others = columns.filter(column => column.fixedWidth === undefined);
    const rest = Math.max(0, width - columns.reduce((sum, column) => sum + (column.fixedWidth ?? 0), 0));
    // NOTE: Tables which are not visible have no width at all
    const total = others.reduce((sum, column) => sum + column.width, 0);
    return columns.map(column => column.fixedWidth ?? Math.max(column.minWidth ?? 0, rest * (total > 0 ? column.width / total : 1 / others.length)));
}

/**
 * PPTForge: Create PowerPoint (pptx) presentations with JavaScript
 *
 * @license MIT - see the LICENSE file for copyright and permission notices
 */
const MIME_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
/** @returns a language which files can hold, such as `fr-FR` */
function toLanguage(value) {
    if (value === undefined || value === null || value === '')
        return 'en-US';
    const tag = typeof value === 'string' ? value.trim().replace(/_/g, '-') : '';
    if (/^[a-z]{2,3}(-[a-z0-9]{2,8})*$/i.test(tag))
        return tag;
    warn(`\`pptx.lang\` is not a language: ${describe(value)}. Use a code such as 'fr-FR'. Using 'en-US'`);
    return 'en-US';
}
class PPTForge {
    /** Called with every warning, instead of writing it to the console */
    static get onWarning() {
        return getWarningHandler() ?? null;
    }
    static set onWarning(handler) {
        setWarningHandler(handler);
    }
    constructor() {
        this.AlignH = AlignH;
        this.AlignV = AlignV;
        this.ChartType = ChartType;
        this.OutputType = OutputType;
        this.PlaceholderType = PlaceholderType;
        this.SchemeColor = SchemeColor;
        this.ShapeType = ShapeType;
        this.version = version;
        this.title = 'Presentation';
        this.subject = '';
        this.author = 'PPTForge';
        this.company = '';
        this.keywords = '';
        this.category = '';
        this.description = '';
        this.revision = '1';
        this.rtlMode = false;
        this.firstSlideNumber = 1;
        this.theme = {};
        this.lang = 'en-US';
        this.decorativeShapes = false;
        this.linkSchemes = ['http', 'https', 'mailto', 'tel'];
        this.loadMedia = null;
        this._onWarning = null;
        this._slides = [];
        this._sections = [];
        this._slideLayouts = [];
        /** Available sizes (inches) */
        this._layouts = new Map([
            ['LAYOUT_4x3', { name: 'LAYOUT_4x3', width: 10, height: 7.5 }],
            ['LAYOUT_16x9', { name: 'LAYOUT_16x9', width: 10, height: 5.625 }],
            ['LAYOUT_16x10', { name: 'LAYOUT_16x10', width: 10, height: 6.25 }],
            ['LAYOUT_WIDE', { name: 'LAYOUT_WIDE', width: 13 + 1 / 3, height: 7.5 }],
        ]);
        /** Current size, shared by all slides: always update this object instead of replacing it */
        this._presLayout = { name: '', width: 0, height: 0 };
        /** Insert a slide after another one, using the same slide master and section. It looks like the slide it continues */
        this.continueSlide = (previous, origin) => {
            const slide = this.createSlide(previous._slideLayout, origin);
            this._slides.splice(this._slides.indexOf(previous) + 1, 0, slide);
            const section = this._sections.find(item => item.slides.includes(previous));
            section?.slides.splice(section.slides.indexOf(previous) + 1, 0, slide);
            return slide;
        };
        this.slides = this._slides;
        this.layout = DEF_LAYOUT;
        this._slideLayouts.push(this.createSlideLayout(DEF_MASTER_NAME));
    }
    /** Called with the warnings of this presentation, instead of the handler of all presentations */
    get onWarning() {
        return this._onWarning;
    }
    set onWarning(handler) {
        this._onWarning = toWarningHandler(handler);
    }
    /** Report something about the presentation as a whole */
    warn(message) {
        pinned(this._onWarning, () => warn(message));
    }
    /** Report the options of a call which do not exist */
    check(...args) {
        pinned(this._onWarning, () => checkOptions(...args));
    }
    get layout() {
        return this._presLayout.name;
    }
    set layout(name) {
        const layout = this._layouts.get(name);
        if (!layout) {
            const hint = closest(String(name), this._layouts.keys());
            throw new Error(`Unknown layout: ${describe(name)}.${hint ? ` Did you mean "${hint}"?` : ''} Available layouts: ${[...this._layouts.keys()].join(', ')} (use \`defineLayout()\` to add more)`);
        }
        Object.assign(this._presLayout, { name, width: Math.round(layout.width * EMU), height: Math.round(layout.height * EMU) });
    }
    get presLayout() {
        const { name, width, height } = this._presLayout;
        return { name, width: width / EMU, height: height / EMU };
    }
    // Slides ==========================================================================================
    addSlide(props) {
        // The name of a slide master by itself is fine too
        const { masterName, sectionTitle, title } = typeof props === 'string' ? { masterName: props } : toOptions(props, 'addSlide()');
        this.check(props, 'AddSlideProps', 'addSlide()');
        let slideLayout = this._slideLayouts[0];
        if (masterName) {
            const found = this._slideLayouts.find(layout => layout._name === masterName);
            const names = this._slideLayouts.slice(1).map(layout => layout._name);
            if (found)
                slideLayout = found;
            else
                this.warn(`addSlide(): there is no slide master with title "${masterName}" (${names.length > 0 ? `available: ${listNames(names)}` : 'use `defineSlideMaster()` to add one'}). Using the default one`);
        }
        const slide = this.createSlide(slideLayout);
        slide.title = title;
        this._slides.push(slide);
        const section = this._sections.find(item => item.title === sectionTitle);
        if (sectionTitle && !section) {
            const titles = this._sections.filter(item => !item.isDefault).map(item => item.title);
            this.warn(`addSlide(): there is no section with title "${sectionTitle}" (${titles.length > 0 ? `available: ${listNames(titles)}` : 'use `addSection()` to add one'})`);
        }
        if (section)
            section.slides.push(slide);
        else if (this._sections.length > 0)
            this.getDefaultSection().slides.push(slide);
        return slide;
    }
    createSlide(slideLayout, origin) {
        const slide = new Slide(this._presLayout, slideLayout, this.continueSlide, () => `Slide ${this.getOrderedSlides().indexOf(slide) + 1}`, origin);
        setWarningOwner(slide._getLabel, () => this._onWarning);
        return slide;
    }
    addSection(props) {
        const example = 'Ex: `pptx.addSection({ title: \'Charts\' })`';
        const { title, order } = typeof props === 'string' ? { title: props } : toOptions(props, 'addSection()');
        this.check(props, 'SectionProps', 'addSection()');
        if (!title)
            throw new Error(`addSection() requires a \`title\`. ${example}`);
        if (this._sections.some(item => item.title === title && !item.isDefault))
            this.warn(`addSection(): there already is a section with title "${title}". Slides are added to the first one`);
        // All slides have to be in a section, including the ones added before
        if (this._sections.length === 0 && this._slides.length > 0)
            this.getDefaultSection().slides.push(...this._slides);
        const position = Math.round(toNumber(order, 'order', [0, this._sections.length], this._sections.length));
        this._sections.splice(position, 0, { title: String(title), isDefault: false, slides: [] });
    }
    /** Get the section for slides which are added without one */
    getDefaultSection() {
        const last = this._sections[this._sections.length - 1];
        if (last?.isDefault)
            return last;
        const section = { title: `Default-${this._sections.filter(item => item.isDefault).length + 1}`, isDefault: true, slides: [] };
        this._sections.push(section);
        return section;
    }
    defineLayout(props) {
        const example = 'Ex: `pptx.defineLayout({ name: \'A4\', width: 11.69, height: 8.27 })`';
        const { name, width, height } = toOptions(props, 'defineLayout()');
        this.check(props, 'LayoutProps', 'defineLayout()');
        if (!name)
            throw new Error(`defineLayout() requires a \`name\`. ${example}`);
        // PowerPoint does not open presentations outside of this range
        if (![width, height].every(size => Number(size) >= 1 && Number(size) <= 56))
            throw new Error(`defineLayout() \`width\` and \`height\` should be 1 to 56 inches. ${example}`);
        this._layouts.set(String(name), { name: String(name), width: Number(width), height: Number(height) });
        // The layout in use follows its new size
        if (this._presLayout.name === String(name))
            this.layout = String(name);
    }
    defineSlideMaster(props) {
        const { title, background, margin, objects, slideNumber } = toOptions(props, 'defineSlideMaster()');
        if (!title)
            throw new Error('defineSlideMaster() requires a `title`. Ex: `pptx.defineSlideMaster({ title: \'CONTENT\', background: { color: \'FFFFFF\' }, objects: [] })`');
        if (this._slideLayouts.some(layout => layout._name === title))
            throw new Error(`defineSlideMaster(): there already is a slide master with title "${title}"`);
        const layout = this.createSlideLayout(String(title));
        within(layout._getLabel, () => {
            // NOTE: Objects are checked one by one, as each kind has its own options
            checkOptions({ ...props, objects: undefined }, 'SlideMasterProps', 'defineSlideMaster()');
            const { background: checked, media } = toBackground(background, 'defineSlideMaster() `background`');
            layout._margin = clone(margin);
            layout.slideNumber = clone(slideNumber);
            layout.background = checked;
            layout._backgroundMedia = media;
            addMasterObjects(layout, objects);
        });
        this._slideLayouts.push(layout);
    }
    /** NOTE: What users know as slide master is a slide layout of the one and only master in the file */
    createSlideLayout(name) {
        const layout = { _name: name, _rels: [], _objects: [], _presLayout: this._presLayout, _placeholders: new Map(), _getLabel: () => `Slide master "${name}"` };
        setWarningOwner(layout._getLabel, () => this._onWarning);
        return layout;
    }
    tableToSlides(table, props) {
        if (typeof document === 'undefined') {
            throw new Error('tableToSlides() reads a table from a web page, so it needs a browser. Without one, use `slide.addTable(rows, { autoPage: true })`');
        }
        this.check(props, 'TableToSlidesProps', 'tableToSlides()');
        const { addImage, addShape, addTable, addText, masterSlideName, ...options } = toOptions(props, 'tableToSlides()');
        const { rows, headerRows, columns } = readHtmlTable(table);
        const slide = this.addSlide({ masterName: masterSlideName });
        const width = getTableWidth(options, this._presLayout, slide._slideLayout);
        slide.addTable(rows, { headerRow: headerRows > 0, autoPageHeaderRows: headerRows, colW: toColumnWidths(columns, width), ...options, w: width, autoPage: options.autoPage ?? true });
        for (const item of [slide, ...slide.newAutoPagedSlides]) {
            if (addImage)
                item.addImage(addImage);
            if (addShape)
                item.addShape(addShape.shapeName, addShape.options);
            if (addTable)
                item.addTable(addTable.rows, addTable.options);
            if (addText)
                item.addText(addText.text, addText.options);
        }
    }
    checkAccessibility() {
        markDecorativeShapes(this.getOrderedSlides(), this._slideLayouts, this.decorativeShapes === true);
        return checkAccessibility(this.getOrderedSlides(), this._slideLayouts, this._sections, this.theme);
    }
    checkLayout() {
        markDecorativeShapes(this.getOrderedSlides(), this._slideLayouts, this.decorativeShapes === true);
        return checkLayout(this.getOrderedSlides(), this._slideLayouts);
    }
    /** PowerPoint shows slides by section, so this has to be their actual order too */
    getOrderedSlides() {
        return this._sections.length > 0 ? this._sections.flatMap(section => section.slides) : this._slides;
    }
    // Export ==========================================================================================
    async write(props) {
        // The type by itself is fine too
        const { outputType, compression } = typeof props === 'string' ? { outputType: props } : toOptions(props, 'write()');
        this.check(props, 'WriteProps', 'write()');
        const type = (outputType ?? 'blob');
        if (typeof type !== 'string' || !hasOwn(OutputType, type)) {
            throw new Error(`Unknown \`outputType\`: ${describe(type)} (options: ${Object.keys(OutputType).join(', ')}). Ex: \`await pptx.write({ outputType: 'nodebuffer' })\``);
        }
        const zip = await this.createZip();
        return await zip.generateAsync({ type, mimeType: MIME_TYPE, compression: compression === false ? 'STORE' : 'DEFLATE' });
    }
    async writeFile(props) {
        // The name of the file by itself is fine too
        const { fileName = 'Presentation.pptx', compression } = typeof props === 'string' ? { fileName: props } : toOptions(props, 'writeFile()');
        this.check(props, 'WriteFileProps', 'writeFile()');
        if (typeof fileName !== 'string' || !fileName)
            throw new Error(`writeFile() \`fileName\` should be text, not ${describe(fileName)}. Ex: \`await pptx.writeFile({ fileName: 'report.pptx' })\``);
        const name = /\.pptx$/i.test(fileName) ? fileName : `${fileName}.pptx`;
        if (isNodeRuntime()) {
            const data = await this.write({ outputType: 'nodebuffer', compression });
            // Dynamic import keeps `fs` out of browser builds (webpack cannot parse `node:` URLs, so it has to leave this one alone)
            const { writeFile } = await import(/* webpackIgnore: true */ 'node:fs/promises');
            await writeFile(name, data);
            return name;
        }
        const url = URL.createObjectURL(await this.write({ compression }));
        const link = document.createElement('a');
        link.style.display = 'none';
        // SharePoint opens links by itself otherwise
        link.dataset.interception = 'off';
        link.href = url;
        link.download = name;
        document.body.append(link);
        link.click();
        // Firefox still needs the URL for a moment
        setTimeout(() => {
            URL.revokeObjectURL(url);
            link.remove();
        }, 1000);
        return name;
    }
    async stream(props) {
        const { compression } = toOptions(props, 'stream()');
        const zip = await this.createZip();
        const source = zip.generateInternalStream({ type: 'uint8array', compression: compression === false ? 'STORE' : 'DEFLATE' });
        return new ReadableStream({
            start(controller) {
                source
                    .on('data', chunk => {
                    controller.enqueue(chunk);
                    // Wait for `pull()` when chunks are created faster than they are read
                    if ((controller.desiredSize ?? 0) <= 0)
                        source.pause();
                })
                    .on('error', error => controller.error(error))
                    .on('end', () => controller.close());
            },
            pull() {
                source.resume();
            },
            cancel() {
                source.pause();
            },
        });
    }
    async createZip() {
        const { title, subject, author, company, keywords, category, description, revision } = this;
        // NOTE: Files are loaded first, and by then another presentation may have set the handler of all presentations to its own
        const onWarning = this._onWarning ?? getWarningHandler() ?? 'console';
        markDecorativeShapes(this.getOrderedSlides(), this._slideLayouts, this.decorativeShapes === true);
        return await createPackage({
            metadata: { title, subject, author, company, keywords, category, description, revision },
            theme: this.theme,
            rtlMode: this.rtlMode,
            firstSlideNumber: this.firstSlideNumber,
            lang: pinned(onWarning, () => toLanguage(this.lang)),
            linkSchemes: Array.isArray(this.linkSchemes) ? this.linkSchemes : [],
            loadMedia: this.loadMedia,
            presLayout: this._presLayout,
            slides: this.getOrderedSlides(),
            layouts: this._slideLayouts,
            sections: this._sections,
        }, onWarning);
    }
}
// Values for options, available on both the class (`PPTForge.ChartType.bar`) and its instances (`pptx.ChartType.bar`)
PPTForge.AlignH = AlignH;
PPTForge.AlignV = AlignV;
PPTForge.ChartType = ChartType;
PPTForge.OutputType = OutputType;
PPTForge.PlaceholderType = PlaceholderType;
PPTForge.SchemeColor = SchemeColor;
PPTForge.ShapeType = ShapeType;

module.exports = PPTForge;

PPTForge.default = PPTForge;
