import { FORMULA_FUNCTION_REGISTRATIONS } from './formula-function-registry.ts'

const categories = new Map(FORMULA_FUNCTION_REGISTRATIONS.map(function_ => [function_.name, function_.category]))
const aggregateMath = new Set(['AGGREGATE', 'SUBTOTAL', 'SUM', 'PRODUCT', 'SUMPRODUCT', 'SUMSQ', 'SUMX2MY2', 'SUMX2PY2', 'SUMXMY2', 'SERIESSUM', 'GCD', 'LCM', 'MULTINOMIAL', 'MDETERM', 'MMULT', 'MINVERSE', 'MUNIT', 'RANDARRAY', 'SEQUENCE'])
const scalarInformation = new Set(['ISBLANK', 'ISERR', 'ISERROR', 'ISEVEN', 'ISLOGICAL', 'ISNA', 'ISNONTEXT', 'ISNUMBER', 'ISODD', 'ISTEXT', 'ERROR.TYPE', 'NA'])
const aggregateFinancial = new Set(['FVSCHEDULE', 'IRR', 'MIRR', 'NPV', 'XNPV', 'XIRR'])
const aggregateText = new Set(['ARRAYTOTEXT', 'CONCAT', 'CONCATENATE', 'TEXTJOIN', 'TEXTSPLIT', 'REGEXEXTRACT', 'EUROCONVERT'])
const scalarLogical = new Set(['NOT'])
const aggregateEngineering = new Set(['IMSUM', 'IMPRODUCT'])
const scalarStatistics = /^(?:BETA\.|BINOM\.|CHISQ\.|CONFIDENCE\.|EXPON\.|F\.|FISHER(?:INV)?$|GAMMA(?:LN(?:\.PRECISE)?|\.|$)|GAUSS$|HYPGEOM\.|LOGNORM\.|NEGBINOM\.|NORM\.|PERMUT(?:ATIONA)?$|PHI$|POISSON\.|STANDARDIZE$|T\.|WEIBULL\.)/
const aliases = new Set(['BETADIST', 'BETAINV', 'BINOMDIST', 'CHIDIST', 'CHIINV', 'CONFIDENCE', 'CRITBINOM', 'EXPONDIST', 'FDIST', 'FINV', 'GAMMADIST', 'GAMMAINV', 'HYPGEOMDIST', 'LOGNORMDIST', 'LOGINV', 'NEGBINOMDIST', 'NORMDIST', 'NORMINV', 'NORMSDIST', 'NORMSINV', 'POISSON', 'TDIST', 'TINV', 'WEIBULL'])
/** Only elementwise arguments expand. Data blocks, criteria blocks, holidays,
 * lambda bodies, reference-producing functions and aggregates retain their shape. */
export function formulaBroadcastArguments(name: string, count: number): number[] {
  const all = () => Array.from({ length: count }, (_, index) => index), category = categories.get(name)
  if (name === 'INDEX' && count >= 2 && count <= 4) return all().slice(1)
  if (name === 'SUMIF' || name === 'COUNTIF' || name === 'AVERAGEIF') return count > 1 ? [1] : []
  if (name === 'SUMIFS' || name === 'AVERAGEIFS') return all().filter(index => index >= 2 && index % 2 === 0)
  if (name === 'COUNTIFS') return all().filter(index => index % 2 === 1)
  if (['LARGE', 'SMALL', 'PERCENTILE', 'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE', 'QUARTILE.INC', 'QUARTILE.EXC'].includes(name)) return count > 1 ? [1] : []
  if (['PERCENTRANK', 'PERCENTRANK.INC', 'PERCENTRANK.EXC'].includes(name)) return all().filter(index => index > 0)
  if (['RANK', 'RANK.EQ', 'RANK.AVG'].includes(name)) return all().filter(index => index === 0 || index === 2)
  if (name === 'MATCH' || name === 'VLOOKUP' || name === 'HLOOKUP' || name === 'XMATCH' || name === 'XLOOKUP' || name === 'LOOKUP') return count ? [0] : []
  if (name === 'WORKDAY' || name === 'NETWORKDAYS' || name === 'WORKDAY.INTL' || name === 'NETWORKDAYS.INTL') return all().filter(index => index < (name.endsWith('.INTL') ? 3 : 2))
  if (category === 'date' || category === 'engineering' && !aggregateEngineering.has(name) || category === 'math' && !aggregateMath.has(name)
    || category === 'financial' && !aggregateFinancial.has(name) || category === 'text' && !aggregateText.has(name)
    || category === 'information' && scalarInformation.has(name) || category === 'logical' && scalarLogical.has(name)
    || category === 'statistical' && scalarStatistics.test(name) && !name.endsWith('.TEST') || aliases.has(name)) return all()
  return []
}
