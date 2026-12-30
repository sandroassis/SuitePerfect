/**
 * Brazilian Portuguese (PT-BR) Excel formula localization layer for SuitePerfect Sheets.
 *
 * Translates official Excel PT-BR function names (e.g. `=SOMA(A1:G17)`,
 * `=SE(A1>10; "Sim"; "Não")`, `=PROCV(...)`, `=CONT.SE(...)`) to canonical
 * English OOXML formulas for Univer's engine and `.xlsx`/`.spsheet` storage,
 * and translates canonical formulas back to PT-BR for display and editing.
 *
 * Input is case-insensitive and accent-insensitive (`=media(A1:A5)` and
 * `=MÉDIA(A1:A5)` both resolve to `=AVERAGE(A1:A5)`), while output uses the
 * canonical uppercase PT-BR spelling (`MÉDIA`).
 */

/**
 * Canonical English Excel function name -> official Brazilian Portuguese name.
 * Every entry is 1-to-1 so round-tripping EN <-> PT-BR is lossless.
 */
export const EN_TO_PTBR_FUNCTIONS: Readonly<Record<string, string>> = {
  // ---- Math & Trig ----
  SUM: 'SOMA',
  SUMIF: 'SOMASE',
  SUMIFS: 'SOMASES',
  SUMPRODUCT: 'SOMARPRODUTO',
  SUMSQ: 'SOMAQUAD',
  SUMX2MY2: 'SOMAX2DY2',
  SUMX2PY2: 'SOMAX2SY2',
  SUMXMY2: 'SOMAXMY2',
  PRODUCT: 'MULT',
  QUOTIENT: 'QUOCIENTE',
  MOD: 'MOD',
  ABS: 'ABS',
  SIGN: 'SINAL',
  SQRT: 'RAIZ',
  SQRTPI: 'RAIZPI',
  POWER: 'POTÊNCIA',
  EXP: 'EXP',
  LN: 'LN',
  LOG: 'LOG',
  LOG10: 'LOG10',
  FACT: 'FATORIAL',
  FACTDOUBLE: 'FATDUPLO',
  COMBIN: 'COMBIN',
  COMBINA: 'COMBINA',
  GCD: 'MDC',
  LCM: 'MMC',
  INT: 'INT',
  TRUNC: 'TRUNCAR',
  ROUND: 'ARRED',
  ROUNDUP: 'ARREDONDAR.PARA.CIMA',
  ROUNDDOWN: 'ARREDONDAR.PARA.BAIXO',
  MROUND: 'MARRED',
  CEILING: 'TETO',
  'CEILING.MATH': 'TETO.MAT',
  FLOOR: 'ARREDMULTB',
  'FLOOR.MATH': 'ARREDMULTB.MAT',
  EVEN: 'PAR',
  ODD: 'ÍMPAR',
  RAND: 'ALEATÓRIO',
  RANDBETWEEN: 'ALEATÓRIOENTRE',
  RANDARRAY: 'MATRIZALEATÓRIA',
  SEQUENCE: 'SEQUÊNCIA',
  SUBTOTAL: 'SUBTOTAL',
  AGGREGATE: 'AGREGAR',
  PI: 'PI',
  DEGREES: 'GRAUS',
  RADIANS: 'RADIANOS',
  SIN: 'SEN',
  COS: 'COS',
  TAN: 'TAN',
  ASIN: 'ASEN',
  ACOS: 'ACOS',
  ATAN: 'ATAN',
  ATAN2: 'ATAN2',
  SINH: 'SENH',
  COSH: 'COSH',
  TANH: 'TANH',
  ROMAN: 'ROMANO',
  ARABIC: 'ARÁBICO',
  BASE: 'BASE',
  DECIMAL: 'DECIMAL',
  MDETERM: 'MATRIZ.DETERM',
  MINVERSE: 'MATRIZ.INVERSO',
  MMULT: 'MATRIZ.MULT',
  MUNIT: 'MUNIT',

  // ---- Logical ----
  IF: 'SE',
  IFS: 'SES',
  IFERROR: 'SEERRO',
  IFNA: 'SENÃODISP',
  SWITCH: 'PARÂMETRO',
  AND: 'E',
  OR: 'OU',
  NOT: 'NÃO',
  XOR: 'XOR',
  TRUE: 'VERDADEIRO',
  FALSE: 'FALSO',
  LET: 'LET',
  LAMBDA: 'LAMBDA',

  // ---- Statistical ----
  AVERAGE: 'MÉDIA',
  AVERAGEA: 'MÉDIAA',
  AVERAGEIF: 'MÉDIASE',
  AVERAGEIFS: 'MÉDIASES',
  COUNT: 'CONT.NÚM',
  COUNTA: 'CONT.VALORES',
  COUNTBLANK: 'CONTAR.VAZIO',
  COUNTIF: 'CONT.SE',
  COUNTIFS: 'CONT.SES',
  MAX: 'MÁXIMO',
  MAXA: 'MÁXIMOA',
  MAXIFS: 'MÁXIMOSES',
  MIN: 'MÍNIMO',
  MINA: 'MÍNIMOA',
  MINIFS: 'MÍNIMOSES',
  MEDIAN: 'MED',
  MODE: 'MODO',
  'MODE.SNGL': 'MODO.ÚNICO',
  'MODE.MULT': 'MODO.MULT',
  LARGE: 'MAIOR',
  SMALL: 'MENOR',
  RANK: 'ORDEM',
  'RANK.EQ': 'ORDEM.EQ',
  'RANK.AVG': 'ORDEM.MÉD',
  PERCENTILE: 'PERCENTIL',
  'PERCENTILE.INC': 'PERCENTIL.INC',
  'PERCENTILE.EXC': 'PERCENTIL.EXC',
  QUARTILE: 'QUARTIL',
  'QUARTILE.INC': 'QUARTIL.INC',
  'QUARTILE.EXC': 'QUARTIL.EXC',
  STDEV: 'DESVPAD',
  'STDEV.S': 'DESVPAD.A',
  'STDEV.P': 'DESVPAD.P',
  STDEVP: 'DESVPADP',
  VAR: 'VAR',
  'VAR.S': 'VAR.A',
  'VAR.P': 'VAR.P',
  VARP: 'VARP',
  CORREL: 'CORREL',
  COVAR: 'COVAR',
  SLOPE: 'INCLINAÇÃO',
  INTERCEPT: 'INTERCEPÇÃO',
  FORECAST: 'PREVISÃO',
  'FORECAST.LINEAR': 'PREVISÃO.LINEAR',
  TREND: 'TENDÊNCIA',
  GROWTH: 'CRESCIMENTO',
  FREQUENCY: 'FREQÜÊNCIA',
  GEOMEAN: 'MÉDIA.GEOMÉTRICA',
  HARMEAN: 'MÉDIA.HARMÔNICA',
  TRIMMEAN: 'MÉDIA.INTERNA',
  AVEDEV: 'DESV.MÉDIO',
  DEVSQ: 'DESVQ',
  PERMUT: 'PERMUT',
  PROB: 'PROB',
  STANDARDIZE: 'PADRONIZAR',
  SKEW: 'DISTORÇÃO',
  KURT: 'CURT',

  // ---- Lookup & Reference ----
  VLOOKUP: 'PROCV',
  HLOOKUP: 'PROCH',
  XLOOKUP: 'PROCX',
  LOOKUP: 'PROC',
  XMATCH: 'CORRESPX',
  MATCH: 'CORRESP',
  INDEX: 'ÍNDICE',
  OFFSET: 'DESLOC',
  INDIRECT: 'INDIRETO',
  ADDRESS: 'ENDEREÇO',
  ROW: 'LIN',
  ROWS: 'LINS',
  COLUMN: 'COL',
  COLUMNS: 'COLS',
  CHOOSE: 'ESCOLHER',
  TRANSPOSE: 'TRANSPOR',
  HYPERLINK: 'HIPERLINK',
  AREAS: 'ÁREAS',
  FILTER: 'FILTRO',
  SORT: 'CLASSIFICAR',
  SORTBY: 'CLASSIFICARPOR',
  UNIQUE: 'ÚNICO',
  TAKE: 'PEGAR',
  DROP: 'DESCARTAR',
  CHOOSECOLS: 'ESCOLHERCOLS',
  CHOOSEROWS: 'ESCOLHERLINS',
  HSTACK: 'EMPILHARH',
  VSTACK: 'EMPILHARV',
  TOCOL: 'PARACOL',
  TOROW: 'PARALIN',
  WRAPCOLS: 'QUEBRARCOLS',
  WRAPROWS: 'QUEBRARLINS',
  EXPAND: 'EXPANDIR',
  FORMULATEXT: 'FÓRMULATEXTO',

  // ---- Text ----
  LEFT: 'ESQUERDA',
  RIGHT: 'DIREITA',
  MID: 'EXT.TEXTO',
  LEN: 'NÚM.CARACT',
  FIND: 'PROCURAR',
  SEARCH: 'LOCALIZAR',
  REPLACE: 'MUDAR',
  SUBSTITUTE: 'SUBSTITUIR',
  CONCAT: 'CONCAT',
  CONCATENATE: 'CONCATENAR',
  TEXTJOIN: 'UNIRTEXTO',
  TEXT: 'TEXTO',
  VALUE: 'VALOR',
  NUMBERVALUE: 'VALOR.NÚMERO',
  UPPER: 'MAIÚSCULA',
  LOWER: 'MINÚSCULA',
  PROPER: 'PRI.MAIÚSCULA',
  TRIM: 'ARRUMAR',
  CLEAN: 'TIRAR',
  REPT: 'REPT',
  EXACT: 'EXATO',
  CHAR: 'CARACT',
  CODE: 'CÓDIGO',
  UNICHAR: 'CARACTUNICODE',
  UNICODE: 'UNICODE',
  FIXED: 'DEF.NÚM.DEC',
  DOLLAR: 'MOEDA',
  T: 'T',
  TEXTBEFORE: 'TEXTOANTES',
  TEXTAFTER: 'TEXTODEPOIS',
  TEXTSPLIT: 'DIVIDIRTEXTO',
  VALUETOTEXT: 'VALORTEXTO',
  ARRAYTOTEXT: 'MATRIZPARATEXTO',

  // ---- Date & Time ----
  TODAY: 'HOJE',
  NOW: 'AGORA',
  DATE: 'DATA',
  DATEVALUE: 'DATA.VALOR',
  TIME: 'TEMPO',
  TIMEVALUE: 'VALOR.TEMPO',
  YEAR: 'ANO',
  MONTH: 'MÊS',
  DAY: 'DIA',
  HOUR: 'HORA',
  MINUTE: 'MINUTO',
  SECOND: 'SEGUNDO',
  WEEKDAY: 'DIA.DA.SEMANA',
  WEEKNUM: 'NÚMSEMANA',
  ISOWEEKNUM: 'NÚMSEMANAISO',
  EDATE: 'DATAM',
  EOMONTH: 'FIMMÊS',
  DATEDIF: 'DATADIF',
  DAYS: 'DIAS',
  DAYS360: 'DIAS360',
  NETWORKDAYS: 'DIATRABALHOTOTAL',
  'NETWORKDAYS.INTL': 'DIATRABALHOTOTAL.INTL',
  WORKDAY: 'DIATRABALHO',
  'WORKDAY.INTL': 'DIATRABALHO.INTL',
  YEARFRAC: 'FRAÇÃOANO',

  // ---- Financial ----
  PMT: 'PGTO',
  IPMT: 'IPGTO',
  PPMT: 'PPGTO',
  PV: 'VP',
  FV: 'VF',
  NPV: 'VPL',
  XNPV: 'XVPL',
  IRR: 'TIR',
  XIRR: 'XTIR',
  MIRR: 'MTIR',
  RATE: 'TAXA',
  NPER: 'NPER',
  EFFECT: 'EFETIVA',
  NOMINAL: 'NOMINAL',
  SLN: 'DPD',
  SYD: 'SDA',
  DB: 'BD',
  DDB: 'BDD',
  CUMIPMT: 'PGTOJURACUM',
  CUMPRINC: 'PGTOCAPACUM',

  // ---- Information ----
  ISBLANK: 'ÉCÉL.VAZIA',
  ISERR: 'ÉERRO',
  ISERROR: 'ÉERROS',
  ISNA: 'É.NÃO.DISP',
  ISNUMBER: 'ÉNÚM',
  ISTEXT: 'ÉTEXTO',
  ISNONTEXT: 'É.NÃO.TEXTO',
  ISLOGICAL: 'ÉLÓGICO',
  ISFORMULA: 'ÉFÓRMULA',
  ISREF: 'ÉREF',
  ISEVEN: 'ÉPAR',
  ISODD: 'ÉIMPAR',
  TYPE: 'TIPO',
  N: 'N',
  NA: 'NÃO.DISP',
  ERROR: 'ERRO',
  'ERROR.TYPE': 'TIPO.ERRO',
  CELL: 'CÉL',
  INFO: 'INFORMAÇÃO',
  SHEET: 'PLAN',
  SHEETS: 'PLANS',

  // ---- Database ----
  DSUM: 'BDSOMA',
  DAVERAGE: 'BDMÉDIA',
  DCOUNT: 'BDCONTAR',
  DCOUNTA: 'BDCONTARA',
  DMAX: 'BDMÁX',
  DMIN: 'BDMÍN',
  DGET: 'BDEXTRAIR',
  DPRODUCT: 'BDMULTIPL',
  DSTDEV: 'BDEST',
  DSTDEVP: 'BDDESVPA',
  DVAR: 'BDVAREST',
  DVARP: 'BDVARP',
}

/** Strip diacritics and uppercase for accent-insensitive PT-BR matching. */
function foldKey(name: string): string {
  return name
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
}

/** Folded PT-BR name -> canonical English name. */
const PTBR_FOLDED_TO_EN: ReadonlyMap<string, string> = (() => {
  const map = new Map<string, string>()
  for (const [en, pt] of Object.entries(EN_TO_PTBR_FUNCTIONS)) {
    const folded = foldKey(pt)
    if (!map.has(folded)) {
      map.set(folded, en)
    }
  }
  // Extra common Brazilian aliases users type
  const extraAliases: Record<string, string> = {
    SEERRO: 'IFERROR',
    FREQUENCIA: 'FREQUENCY',
    MEDIA: 'AVERAGE',
    MAXIMO: 'MAX',
    MINIMO: 'MIN',
    INDICE: 'INDEX',
    NAO: 'NOT',
    MES: 'MONTH',
    UNICO: 'UNIQUE',
    POTENCIA: 'POWER',
    ALEATORIO: 'RAND',
    ALEATORIOENTRE: 'RANDBETWEEN',
    ENDERECO: 'ADDRESS',
    PARAMETRO: 'SWITCH',
    NUMERO: 'VALUE',
    'CONT.NUM': 'COUNT',
    'NUM.CARACT': 'LEN',
    MAIUSCULA: 'UPPER',
    MINUSCULA: 'LOWER',
    'PRI.MAIUSCULA': 'PROPER',
    'ECEL.VAZIA': 'ISBLANK',
    EERRO: 'ISERR',
    EERROS: 'ISERROR',
    ENUM: 'ISNUMBER',
    ETEXTO: 'ISTEXT',
    EFORMULA: 'ISFORMULA',
    ELOGICO: 'ISLOGICAL',
    'NAO.DISP': 'NA',
    'E.NAO.DISP': 'ISNA',
    'SENAO.DISP': 'IFNA',
    SENAODISP: 'IFNA',
    SEQUENCIA: 'SEQUENCE',
    TENDENCIA: 'TREND',
    PREVISAO: 'FORECAST',
    INCLINACAO: 'SLOPE',
    INTERCEPCAO: 'INTERCEPT',
    FRACAOANO: 'YEARFRAC',
    FIMMES: 'EOMONTH',
    BDMEDIA: 'DAVERAGE',
    BDMAX: 'DMAX',
    BDMIN: 'DMIN',
  }
  for (const [alias, en] of Object.entries(extraAliases)) {
    const folded = foldKey(alias)
    if (!map.has(folded)) {
      map.set(folded, en)
    }
  }
  return map
})()

const PTBR_STORAGE_KEY = 'suiteperfect.ptbrFormulas'

function readInitialPtBrMode(): boolean {
  try {
    const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(PTBR_STORAGE_KEY) : null
    if (raw === '0' || raw === 'false') return false
    if (raw === '1' || raw === 'true') return true
  } catch {
    // non-browser or restricted storage
  }
  return true
}

let ptBrFormulaMode = readInitialPtBrMode()
const ptBrListeners = new Set<() => void>()

/** Whether SuitePerfect displays and edits spreadsheet formulas in PT-BR. */
export function isPtBrFormulaMode(): boolean {
  return ptBrFormulaMode
}

export function setPtBrFormulaMode(enabled: boolean): void {
  if (ptBrFormulaMode === enabled) return
  ptBrFormulaMode = enabled
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(PTBR_STORAGE_KEY, enabled ? '1' : '0')
    }
  } catch {
    // ignore storage errors
  }
  for (const listener of ptBrListeners) listener()
}

export function onPtBrFormulaModeChange(listener: () => void): () => void {
  ptBrListeners.add(listener)
  return () => ptBrListeners.delete(listener)
}

const isIdentStart = (ch: string | undefined): boolean =>
  ch !== undefined && /[\p{L}_]/u.test(ch)

const isIdentPart = (ch: string | undefined): boolean =>
  ch !== undefined && /[\p{L}\p{N}_.]/u.test(ch)

/**
 * Walks a formula outside double-quoted strings, single-quoted sheet names,
 * and bracketed references, rewriting function identifiers (tokens immediately
 * followed by `(`) and optionally argument separators.
 */
function transformFormulaTokens(
  formula: string,
  mapFunctionName: (rawName: string) => string,
  mapSeparator?: (ch: string, inArray: boolean) => string,
): string {
  if (!formula.startsWith('=')) return formula
  let out = '='
  let braces = 0
  let brackets = 0
  let i = 1
  while (i < formula.length) {
    const ch = formula[i]!
    // Preserve double-quoted strings and single-quoted sheet names verbatim.
    if (ch === '"' || ch === "'") {
      let end = i + 1
      while (end < formula.length) {
        if (formula[end] === ch) {
          if (formula[end + 1] !== ch) break
          end += 1
        }
        end += 1
      }
      out += formula.slice(i, end + 1)
      i = end + 1
      continue
    }
    if (ch === '[') brackets += 1
    else if (ch === ']') brackets = Math.max(0, brackets - 1)
    if (brackets > 0) {
      out += ch
      i += 1
      continue
    }
    if (ch === '{') braces += 1
    else if (ch === '}') braces = Math.max(0, braces - 1)

    // Identifier token (possible function name if immediately followed by `(`)
    if (isIdentStart(ch) && !isIdentPart(formula[i - 1])) {
      let end = i + 1
      while (end < formula.length && isIdentPart(formula[end])) end += 1
      const token = formula.slice(i, end)
      // Look ahead past optional whitespace? In Excel formulas, `FUNC(` has no
      // space before `(`, and sheet refs have `!`. Only rewrite when followed by `(`.
      if (formula[end] === '(') {
        out += mapFunctionName(token)
      } else {
        out += token
      }
      i = end
      continue
    }

    out += mapSeparator ? mapSeparator(ch, braces > 0) : ch
    i += 1
  }
  return out
}

/**
 * Translates a canonical English formula into PT-BR Excel notation for display/editing.
 * Example: `=IF(SUM(A1:G17)>10, "Sim", "Não")` -> `=SE(SOMA(A1:G17)>10; "Sim"; "Não")`
 *
 * When `rewriteSeparators` is false (e.g. `formulaToLocal` already converted `,` -> `;`),
 * only function names are translated.
 */
export function formulaToPtBr(formula: string, rewriteSeparators = true): string {
  if (!ptBrFormulaMode || !formula.startsWith('=')) return formula
  return transformFormulaTokens(
    formula,
    (rawName) => {
      const upper = rawName.toUpperCase()
      return EN_TO_PTBR_FUNCTIONS[upper] ?? rawName
    },
    rewriteSeparators
      ? (ch, inArray) => (ch === ',' ? (inArray ? '\\' : ';') : ch)
      : undefined,
  )
}

/**
 * Translates a PT-BR Excel formula into canonical English notation for Univer/OOXML.
 * Example: `=soma(A1:G17)` -> `=SUM(A1:G17)`
 * Example: `=SE(MÉDIA(A1:A10)>5; "OK"; "Baixo")` -> `=IF(AVERAGE(A1:A10)>5, "OK", "Baixo")`
 *
 * Canonical English formulas and commas are preserved so pasted English formulas
 * continue to work seamlessly.
 */
export function formulaFromPtBr(formula: string, rewriteSeparators = true): string {
  if (!ptBrFormulaMode || !formula.startsWith('=')) return formula
  return transformFormulaTokens(
    formula,
    (rawName) => {
      const folded = foldKey(rawName)
      const en = PTBR_FOLDED_TO_EN.get(folded)
      if (en) return en
      return rawName
    },
    rewriteSeparators
      ? (ch, inArray) => {
          if (ch === ';') return inArray ? ';' : ','
          if (ch === '\\' && inArray) return ','
          return ch
        }
      : undefined,
  )
}
