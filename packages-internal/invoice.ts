/**
 * Decimal representation of a validated, non-negative invoice input.
 */
interface Decimal {
  /**
   * Integer digits of the amount before applying the decimal scale.
   */
  coefficient: bigint
  /**
   * Power of ten by which to multiply the coefficient.
   */
  exponent: number
}

/**
 * Shared by the AI template and plugin. Round each line before summing.
 */
export function calculateInvoice(
  items: { quantity: number; unitPrice: number }[],
  taxRate = 0,
  prefix = '',
  groupThousands = false,
) {
  const formatCents = (cents: bigint) =>
    prefix
    + formatDecimal({ coefficient: cents, exponent: -2 }, 2, groupThousands)
  let subtotal = 0n
  const lines = items.map(item => {
    const price = decimal(item.unitPrice)
    const quantity = decimal(item.quantity)
    const cents = round(
      price.coefficient * quantity.coefficient,
      price.exponent + quantity.exponent + 2,
    )
    subtotal += cents
    return {
      amount: formatCents(cents),
      unitPrice: prefix + formatDecimal(price, 2, groupThousands),
    }
  })
  const rate = decimal(taxRate)
  const tax = round(subtotal * rate.coefficient, rate.exponent)
  const total = subtotal + tax
  if (total > Number.MAX_SAFE_INTEGER) {
    throw new RangeError('Invoice amount exceeds safe integer cents')
  }
  return {
    lines,
    subtotal: formatCents(subtotal),
    tax: formatCents(tax),
    total: formatCents(total),
    taxLabel:
      taxRate > 0
        ? `Tax (${formatDecimal({ ...rate, exponent: rate.exponent + 2 }, 0)}%)`
        : 'Tax',
  }
}

/**
 * Split a non-negative number into decimal digits and a base-ten exponent.
 */
function decimal(value: number): Decimal {
  const [mantissa, exponent = '0'] = String(value).split('e')
  const [whole, fraction = ''] = mantissa.split('.')
  return {
    coefficient: BigInt(whole + fraction),
    exponent: Number(exponent) - fraction.length,
  }
}

/**
 * Move the decimal point without converting through a binary float.
 */
function formatDecimal(
  { coefficient, exponent }: Decimal,
  minimumFractionDigits: number,
  groupThousands = false,
) {
  const digits = String(coefficient)
  const point = digits.length + exponent
  const whole = point <= 0 ? '0' : digits.slice(0, point).padEnd(point, '0')
  const fraction = (
    '0'.repeat(Math.max(0, -point)) + digits.slice(Math.max(0, point))
  )
    .replace(/0+$/, '')
    .padEnd(minimumFractionDigits, '0')
  const integer = groupThousands ? BigInt(whole).toLocaleString('en-US') : whole
  return fraction ? `${integer}.${fraction}` : integer
}

/**
 * Round a non-negative scaled coefficient to the nearest integer, with ties rounded up.
 */
function round(coefficient: bigint, exponent: number) {
  if (exponent >= 0) {
    return coefficient * 10n ** BigInt(exponent)
  }
  const divisor = 10n ** BigInt(-exponent)
  return (coefficient + divisor / 2n) / divisor
}
