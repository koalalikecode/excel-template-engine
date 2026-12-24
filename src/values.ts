/**
 * Reading values from the data and turning them into something a cell can hold.
 */
import { ERROR_MESSAGES } from './constants';

/** Longest text Excel accepts in a cell. A longer one makes it report a damaged file. */
export const MAX_TEXT_LENGTH = 32767;

/**
 * Read a path such as "a.b", "a[0].b" or 'a["b c"]'. A key that contains dots is found too when it is
 * given as it is.
 */
export function getPath(source: unknown, path: string): unknown {
    const read = (value: unknown, key: string): unknown => {
        if (value === null || value === undefined || key === '__proto__') return undefined;
        const found = (value as Record<string, unknown>)[key];
        return typeof found === 'function' ? undefined : found;
    };

    const direct = read(source, path);
    if (direct !== undefined) return direct;

    let value = source;
    for (const [part, , quoted, index] of path.matchAll(/[^.[\]]+|\[(?:(["'])(.*?)\1|([^\]]*))\]/g)) {
        value = read(value, quoted ?? index ?? part);
    }
    return value;
}

/**
 * Reduce a value to text, a finite number, a boolean, a valid date, an array or an object. Whatever
 * Excel has no way to store becomes ''.
 */
export function simplify(value: unknown): unknown {
    if (typeof value === 'number') return Number.isFinite(value) ? value : '';
    if (typeof value === 'bigint') return Number.isSafeInteger(Number(value)) ? Number(value) : String(value);
    if (value === null || value === undefined || typeof value === 'function' || typeof value === 'symbol') return '';
    if (typeof value !== 'object') return value;
    if (value instanceof Date) return isNaN(value.getTime()) ? '' : value;

    const { toNumber, toJSON } = value as { toNumber?: unknown; toJSON?: unknown };
    // Decimal, Prisma.Decimal, big.js, bignumber.js, Long...
    if (typeof toNumber === 'function') {
        const number: unknown = toNumber.call(value);
        if (typeof number === 'number') return simplify(number);
    }
    // dayjs, moment, Luxon...
    if (typeof toJSON === 'function') {
        const json: unknown = toJSON.call(value);
        return json !== null && typeof json === 'object' ? json : simplify(json);
    }
    return value;
}

export function stringify(value: unknown): string {
    try {
        return JSON.stringify(value, (_key, item) => (typeof item === 'bigint' ? simplify(item) : item)) ?? '';
    } catch {
        return `#ERROR: ${ERROR_MESSAGES.NOT_SERIALIZABLE}`;
    }
}

/** Drop the noise of binary fractions (0.1 + 0.2 = 0.30000000000000004). Excel keeps 15 digits as well. */
export function roundNoise(value: number): number {
    return Number.isInteger(value) ? value : Number(value.toPrecision(15));
}

/** Text of a value inside a longer string */
export function toText(input: unknown): string {
    const value = simplify(input);
    if (typeof value === 'number') return String(roundNoise(value));
    const date = typeof value === 'string' ? parseIsoDate(value) : value;
    if (date instanceof Date) {
        // Excel cells have no time zone and ExcelJS writes them in UTC, so text uses UTC as well.
        const [day, time] = date.toISOString().split(/[T.]/);
        return time === '00:00:00' ? day : `${day} ${time}`;
    }
    return typeof value === 'object' ? stringify(value) : String(value);
}

/** Decimal notation only: Number() also reads "Infinity", "0x1F" and "0b1" */
const NUMBER = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?$/i;

/** Number held by a string, or NaN */
export function parseNumber(text: string): number {
    const trimmed = text.trim();
    const number = NUMBER.test(trimmed) ? Number(trimmed) : NaN;
    return Number.isFinite(number) ? number : NaN;
}

export function isNumericText(input: unknown): boolean {
    const value = simplify(input);
    return typeof value === 'string' && !isNaN(parseNumber(value));
}

/** Number held by a value; numeric strings count, anything else is NaN */
export function toNumber(input: unknown): number {
    const value = simplify(input);
    if (typeof value === 'number') return value;
    return typeof value === 'string' ? parseNumber(value) : NaN;
}

const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/;

/**
 * Parse a strict ISO date (e.g. "2024-01-15", "2024-01-15T10:30:00Z") to the day and time as written.
 * Cells have no time zone, so converting to one would show another hour, or even another day.
 */
export function parseIsoDate(text: string): Date | null {
    const match = ISO_DATE.exec(text);
    if (!match) return null;
    const [year, month, day, hour, minute, second] = match.slice(1, 7).map((part) => Number(part ?? 0));
    const date = new Date(Date.UTC(year, month - 1, day, hour, minute, second, Number((match[7] ?? '').slice(0, 3).padEnd(3, '0'))));

    // Date.UTC accepts February 30 and moves it to March
    const isReal = date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day
        && date.getUTCHours() === hour && date.getUTCMinutes() === minute && date.getUTCSeconds() === second;
    return isReal ? date : null;
}

/** Cut text to what a cell can hold and replace characters that XML does not allow */
export function cleanText(text: string, maxLength = MAX_TEXT_LENGTH): string {
    return text
        .slice(0, maxLength)
        .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]|[\uFFFE\uFFFF]/g, '\uFFFD');
}
