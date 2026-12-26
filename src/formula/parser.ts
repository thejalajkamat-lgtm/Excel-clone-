export type FormulaNode =
  | { kind: "literal"; value: string | number | boolean }
  | { kind: "reference"; address: string; sheet?: string }
  | { kind: "range"; start: string; end: string; sheet?: string }
  | { kind: "unary"; operator: string; value: FormulaNode }
  | { kind: "binary"; operator: string; left: FormulaNode; right: FormulaNode }
  | { kind: "call"; name: string; args: FormulaNode[] };

type Token = { kind: "number" | "string" | "identifier" | "operator" | "eof"; text: string };

const CELL_PATTERN = /^\$?[A-Z]{1,3}\$?[1-9]\d*$/i;
const SHEET_PREFIX_PATTERN = /^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!(?=[A-Za-z$])/i;

function tokenize(source: string): Token[] {
  const tokens: Token[] = [];
  let index = 0;
  while (index < source.length) {
    const rest = source.slice(index);
    const space = /^\s+/.exec(rest);
    if (space) {
      index += space[0].length;
      continue;
    }
    const sheet = SHEET_PREFIX_PATTERN.exec(rest);
    if (sheet) {
      const name = (sheet[1] ?? sheet[2]).replace(/''/g, "'");
      tokens.push({ kind: "identifier", text: `${name}!` });
      index += sheet[0].length;
      continue;
    }
    const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?/i.exec(rest);
    if (number) {
      tokens.push({ kind: "number", text: number[0] });
      index += number[0].length;
      continue;
    }
    if (rest[0] === '"') {
      let value = "";
      index += 1;
      let closed = false;
      while (index < source.length) {
        if (source[index] === '"') {
          if (source[index + 1] === '"') {
            value += '"';
            index += 2;
            continue;
          }
          index += 1;
          closed = true;
          break;
        }
        value += source[index];
        index += 1;
      }
      if (!closed) throw new Error("Unclosed text literal");
      tokens.push({ kind: "string", text: value });
      continue;
    }
    const identifier = /^\$?[A-Z]{1,3}\$?[1-9]\d*|^[A-Z_][A-Z\d_.]*/i.exec(rest);
    if (identifier) {
      tokens.push({ kind: "identifier", text: identifier[0] });
      index += identifier[0].length;
      continue;
    }
    const operator = /^(?:<=|>=|<>|[()+\-*/^&=<>:,%;])/i.exec(rest);
    if (operator) {
      tokens.push({ kind: "operator", text: operator[0] });
      index += operator[0].length;
      continue;
    }
    throw new Error(`Unexpected character at position ${index + 1}`);
  }
  tokens.push({ kind: "eof", text: "" });
  return tokens;
}

class Parser {
  private index = 0;
  constructor(private readonly tokens: Token[]) {}

  private get current(): Token {
    return this.tokens[this.index];
  }

  private take(text?: string): Token {
    const token = this.current;
    if (text !== undefined && token.text !== text) throw new Error(`Expected '${text}'`);
    this.index += 1;
    return token;
  }

  private at(text: string): boolean {
    return this.current.text === text;
  }

  parse(): FormulaNode {
    const value = this.comparison();
    if (this.current.kind !== "eof") throw new Error(`Unexpected token '${this.current.text}'`);
    return value;
  }

  private comparison(): FormulaNode {
    let left = this.concat();
    while (["=", "<>", "<", ">", "<=", ">="].includes(this.current.text)) {
      const operator = this.take().text;
      left = { kind: "binary", operator, left, right: this.concat() };
    }
    return left;
  }

  private concat(): FormulaNode {
    let left = this.additive();
    while (this.current.text === "&") {
      const operator = this.take().text;
      left = { kind: "binary", operator, left, right: this.additive() };
    }
    return left;
  }

  private additive(): FormulaNode {
    let left = this.multiplicative();
    while (["+", "-"].includes(this.current.text)) {
      const operator = this.take().text;
      left = { kind: "binary", operator, left, right: this.multiplicative() };
    }
    return left;
  }

  private multiplicative(): FormulaNode {
    let left = this.power();
    while (["*", "/"].includes(this.current.text)) {
      const operator = this.take().text;
      left = { kind: "binary", operator, left, right: this.power() };
    }
    return left;
  }

  private power(): FormulaNode {
    const left = this.unary();
    if (this.current.text === "^") {
      this.take();
      return { kind: "binary", operator: "^", left, right: this.power() };
    }
    return left;
  }

  private unary(): FormulaNode {
    if (["+", "-"].includes(this.current.text)) {
      const operator = this.take().text;
      return { kind: "unary", operator, value: this.unary() };
    }
    let value = this.primary();
    while (this.current.text === "%") {
      this.take();
      value = { kind: "binary", operator: "/", left: value, right: { kind: "literal", value: 100 } };
    }
    return value;
  }

  private cellRef(token: Token): string {
    if (token.kind !== "identifier" || !CELL_PATTERN.test(token.text)) {
      throw new Error(`Expected a cell reference, found '${token.text}'`);
    }
    return token.text;
  }

  /** Parses [Sheet!]A1[:B2] or a function call or a name. Assumes an identifier is current. */
  private referenceOrCall(): FormulaNode {
    const first = this.take();
    if (first.text.endsWith("!")) {
      const sheet = first.text.slice(0, -1);
      const start = this.cellRef(this.take());
      if (this.current.text === ":") {
        this.take(":");
        const endToken = this.take();
        const end = endToken.text.endsWith("!") ? this.cellRef(this.take()) : this.cellRef(endToken);
        return { kind: "range", start, end, sheet };
      }
      return { kind: "reference", address: start, sheet };
    }
    const name = first.text;
    if (this.current.text === "(") {
      this.take("(");
      const args: FormulaNode[] = [];
      if (!this.at(")")) {
        do {
          args.push(this.comparison());
          if (!this.at(",")) break;
          this.take(",");
        } while (true);
      }
      this.take(")");
      return { kind: "call", name: name.toUpperCase(), args };
    }
    if (CELL_PATTERN.test(name)) {
      if (this.current.text === ":") {
        this.take(":");
        const end = this.cellRef(this.take());
        return { kind: "range", start: name, end };
      }
      return { kind: "reference", address: name };
    }
    if (name.toUpperCase() === "TRUE") return { kind: "literal", value: true };
    if (name.toUpperCase() === "FALSE") return { kind: "literal", value: false };
    throw new Error(`Unknown name '${name}'`);
  }

  private primary(): FormulaNode {
    if (this.current.text === "(") {
      this.take("(");
      const value = this.comparison();
      this.take(")");
      return value;
    }
    if (this.current.kind === "number") return { kind: "literal", value: Number(this.take().text) };
    if (this.current.kind === "string") return { kind: "literal", value: this.take().text };
    if (this.current.kind === "identifier") return this.referenceOrCall();
    throw new Error(`Expected a value, found '${this.current.text}'`);
  }
}

export function parseFormula(source: string): FormulaNode {
  return new Parser(tokenize(source.trim().replace(/^=/, ""))).parse();
}
