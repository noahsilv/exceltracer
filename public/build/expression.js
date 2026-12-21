const roles = {
    IF: ['Condition', 'When true', 'When false'], SUMIF: ['Range', 'Criteria', 'Sum range'],
    INDEX: ['Reference', 'Row', 'Column', 'Area'], OFFSET: ['Reference', 'Rows', 'Columns', 'Height', 'Width'],
    XLOOKUP: ['Lookup value', 'Lookup array', 'Return array', 'If missing', 'Match mode', 'Search mode'],
    VLOOKUP: ['Lookup value', 'Table', 'Column', 'Match mode']
};
// Split only at operators outside strings, sheet names, tables, arrays and parentheses.
// Unsupported syntax remains selectable as the original source text.
export function expression(formula) {
    const body = formula.startsWith('=') ? 1 : 0;
    function read(lo, hi, depth) {
        while (lo < hi && /\s/.test(formula[lo]))
            lo++;
        while (hi > lo && /\s/.test(formula[hi - 1]))
            hi--;
        const raw = formula.slice(lo, hi);
        const leaf = { text: raw || '(omitted)', start: lo, end: hi };
        // Excel permits 64 nested functions. Allow for operators between
        // calls while still bounding recursion on malformed input.
        if (depth > 128 || !raw)
            return leaf;
        let quote = '', bracket = 0, braces = 0, paren = 0, open = -1, close = -1;
        let priority = 99;
        const operators = [];
        const commas = [];
        for (let i = lo; i < hi; i++) {
            const ch = formula[i];
            if (quote) {
                if (ch === quote) {
                    if (formula[i + 1] === ch)
                        i++;
                    else
                        quote = '';
                }
                continue;
            }
            // A table header can contain apostrophes, quotes, commas, braces
            // and operators. Within brackets a single quote escapes a special
            // character rather than opening a quoted worksheet name.
            if (bracket) {
                if (ch === "'" && /[\[\]'#@]/.test(formula[i + 1]))
                    i++;
                else if (ch === '[')
                    bracket++;
                else if (ch === ']')
                    bracket--;
                continue;
            }
            if (ch === '"' || ch === "'") {
                quote = ch;
                continue;
            }
            if (ch === '[') {
                bracket++;
                continue;
            }
            if (ch === ']')
                return leaf;
            if (ch === '{')
                braces++;
            if (ch === '}')
                braces--;
            if (braces)
                continue;
            if (ch === '(') {
                if (paren++ === 0 && open < 0)
                    open = i;
                continue;
            }
            if (ch === ')') {
                if (--paren === 0 && close < 0)
                    close = i;
                continue;
            }
            if (paren === 1 && ch === ',')
                commas.push(i);
            if (paren !== 0)
                continue;
            // Do not split a literal Excel error at the slash within it.
            if (ch === '#') {
                const token = /^#(?:DIV\/0!|N\/A)/i.exec(formula.slice(i, i + 7))?.[0];
                if (token) {
                    i += token.length - 1;
                    continue;
                }
            }
            const op = /^(<>|<=|>=|[=<>&+*/^-])/.exec(formula.slice(i, i + 2))?.[0];
            if (!op)
                continue;
            if (op === '+' || op === '-') {
                let previous = i - 1;
                while (previous >= lo && /\s/.test(formula[previous]))
                    previous--;
                if (previous < lo || /[=(,+*/^<>&-]/.test(formula[previous]) ||
                    (/[Ee]/.test(formula[i - 1]) && /(?:^|[^\w.])(?:\d+(?:\.\d*)?|\.\d+)E$/i.test(formula.slice(lo, i))))
                    continue;
            }
            const p = /^[<>=]/.test(op) ? 1 : op === '&' ? 2 : /[+-]/.test(op) ? 3 : /[*\/]/.test(op) ? 4 : 5;
            if (p < priority)
                operators.length = 0;
            if (p <= priority) {
                operators.push({ at: i, op });
                priority = p;
            }
            i += op.length - 1;
        }
        if (quote || paren || bracket || braces)
            return leaf;
        // Retain each run at a single depth, including short ones. Explicit
        // parentheses, functions and other precedence levels remain children.
        // The source spans also preserve the exact operator between each pair.
        if (operators.length > 1) {
            const same = operators.every(item => item.op === operators[0].op);
            const children = [read(lo, operators[0].at, depth + 1)];
            for (let i = 0; i < operators.length; i++) {
                const { at, op } = operators[i];
                const child = read(at + op.length, operators[i + 1]?.at ?? hi, depth + 1);
                if (!same)
                    child.role = op;
                children.push(child);
            }
            return { ...leaf, kind: 'binary', text: same ? operators[0].op : 'Expression', children };
        }
        if (operators.length) {
            const { at, op } = operators[operators.length - 1];
            return { ...leaf, kind: 'binary', text: op, children: [read(lo, at, depth + 1), read(at + op.length, hi, depth + 1)] };
        }
        if ((raw[0] === '+' || raw[0] === '-') && raw.length > 1) {
            return { ...leaf, kind: 'unary', text: raw[0], children: [read(lo + 1, hi, depth + 1)] };
        }
        const name = formula.slice(lo, open);
        if (open >= lo && close === hi - 1 && (!name || /^[\w.]+$/.test(name))) {
            if (!name)
                return { ...leaf, kind: 'group', children: [read(open + 1, close, depth + 1)] };
            const ends = [...commas, close];
            const children = close === open + 1 ? [] : ends.map((end, i) => ({
                ...read(i ? ends[i - 1] + 1 : open + 1, end, depth + 1), role: roles[name.toUpperCase()]?.[i] || 'Argument ' + (i + 1)
            }));
            return { ...leaf, kind: 'call', text: name, children };
        }
        return leaf;
    }
    return read(body, formula.length, 0);
}
