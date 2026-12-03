const INLINE_TOKEN_RE = /(discrepancy\s+[\d.]+\s*CBM|\bTare mismatch\b|Gross\s*<=\s*Net|\bMissing\s+(?:Gross|Net)\s+Weight\b|\bZero\s+CBM\b|\bHigh\s+ratio\b|\bOutlier\b|\bRow\s+\d+(?:\s*&\s*\d+)?|\brow\(s\)\s+\d+(?:,\s*\d+)*|'[^']+'|"[^"]+")/gi;

const ROSE_FAULT_RE = /^(?:discrepancy|Tare mismatch|Gross\s*<=\s*Net|Missing\s+(?:Gross|Net)\s+Weight|Zero\s+CBM|High\s+ratio|Outlier)/i;

function detectCategory(text, fallbackCategory, fallbackBadgeClass) {
    if (/unrecognized\s+sheet|\bsheet\s+['"]/i.test(text)) {
        return {
            category: 'Sheet',
            badgeClass: 'bg-indigo-500/20 text-indigo-300 border border-indigo-400/30',
        };
    }
    if (/hs\s*code|hs\.code/i.test(text)) {
        return {
            category: 'HS Code',
            badgeClass: 'bg-amber-500/20 text-amber-300 border border-amber-400/30',
        };
    }
    if (/description\s+fallback|col_static/i.test(text)) {
        return {
            category: 'Description',
            badgeClass: 'bg-amber-500/20 text-amber-300 border border-amber-400/30',
        };
    }
    if (/cbm/i.test(text)) {
        return {
            category: 'CBM',
            badgeClass: 'bg-sky-500/20 text-sky-300 border border-sky-400/30',
        };
    }
    if (/discount|折扣/i.test(text)) {
        return {
            category: 'Discount',
            badgeClass: 'bg-amber-500/20 text-amber-300 border border-amber-400/30',
        };
    }
    if (/weight|tare|gross\s*<=\s*net/i.test(text)) {
        return {
            category: 'Weight',
            badgeClass: 'bg-orange-500/20 text-orange-300 border border-orange-400/30',
        };
    }
    if (/header\s+detection|missing\s+required.*column|\bheader\b/i.test(text)) {
        return {
            category: 'Header',
            badgeClass: 'bg-purple-500/20 text-purple-300 border border-purple-400/30',
        };
    }
    if (/blueprint|template|config/i.test(text)) {
        return {
            category: 'Blueprint',
            badgeClass: 'bg-indigo-500/20 text-indigo-300 border border-indigo-400/30',
        };
    }
    return {
        category: fallbackCategory,
        badgeClass: fallbackBadgeClass,
    };
}

function classifySegment(token) {
    if (ROSE_FAULT_RE.test(token)) {
        return 'text-rose-300 font-semibold';
    }
    if (/^(?:Row|row\(s\))/i.test(token)) {
        return 'text-sky-300 font-semibold font-mono';
    }
    if (
        (token.startsWith("'") && token.endsWith("'")) ||
        (token.startsWith('"') && token.endsWith('"'))
    ) {
        return 'px-1.5 py-0.5 rounded bg-slate-800 text-amber-300 font-mono text-[11px]';
    }
    return '';
}

function tokenizeLine(line) {
    const segments = [];
    let lastIndex = 0;
    for (const match of line.matchAll(INLINE_TOKEN_RE)) {
        const index = match.index ?? 0;
        if (index > lastIndex) {
            segments.push({ text: line.slice(lastIndex, index), cls: '' });
        }
        const token = match[0];
        segments.push({ text: token, cls: classifySegment(token) });
        lastIndex = index + token.length;
    }
    if (lastIndex < line.length) {
        segments.push({ text: line.slice(lastIndex), cls: '' });
    }
    return segments.length > 0 ? segments : [{ text: line, cls: '' }];
}

export function formatNotices(messages, options = {}) {
    const fallbackCategory = options.fallbackCategory ?? 'Notice';
    const fallbackBadgeClass =
        options.fallbackBadgeClass ?? 'bg-amber-500/20 text-amber-300 border border-amber-400/30';
    const raw = Array.isArray(messages) ? messages : [];
    return raw.map((msg) => {
        let text = String(msg ?? '').trim();
        let tableTag = '';

        const tableMatch = text.match(/^\[(Table\s+\d+)\]\s*/i);
        if (tableMatch) {
            tableTag = tableMatch[1];
            text = text.slice(tableMatch[0].length);
        }

        const { category, badgeClass } = detectCategory(text, fallbackCategory, fallbackBadgeClass);

        text = text
            .replace(/^(?:Warning|Error):\s*/i, '')
            .replace(/^Ignored\s+CBM\s+Warnings:\s*(?:CBM\s+Errors:\s*)?/i, '')
            .replace(/^CBM\s+Errors:\s*/i, '')
            .replace(/^Ignored:\s*/i, '')
            .trim();

        const rawLines = text
            .split(/\n+|\s+(?=Row\s+\d+)/)
            .map((line) => line.trim())
            .filter(Boolean);

        const lines = (rawLines.length > 0 ? rawLines : [text]).map(tokenizeLine);

        return {
            tableTag,
            category,
            badgeClass,
            lines,
        };
    });
}

export function formatErrors(messages) {
    return formatNotices(messages, {
        fallbackCategory: 'Error',
        fallbackBadgeClass: 'bg-rose-500/20 text-rose-300 border border-rose-400/30',
    });
}
