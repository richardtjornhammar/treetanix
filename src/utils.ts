export function normalizeSeq(value: unknown): string {
    const text = String(value ?? '');
    const match = text.match(/\d+/);
    return match ? String(parseInt(match[0], 10)) : '';
}
