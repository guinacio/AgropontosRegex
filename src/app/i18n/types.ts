type Values = Record<string, string | number | undefined> & { datum?: string; field?: string }
/** A strong part and an optional quiet one. */
export type FindingText = Record<string, (v: Values) => [string, string?]>

type Widen<T> = T extends string ? string : T extends number ? number : T extends (...a: infer A) => infer R ? (...a: A) => (R extends string ? string : R) : T extends FindingText ? T : { [K in keyof T]: Widen<T[K]> }
export type Catalog = Widen<typeof import('./pt-BR.ts').pt>
