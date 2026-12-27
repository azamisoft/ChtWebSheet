// Payment at the end of a period has timing 0, at the start timing 1.
// Use discounted factors when growth is large. expm1/log1p retain small
// interest amounts that disappear in (1 + rate) ** periods - 1.
export function annuityPayment(rate, periods, present, future, timing) {
  if (!rate) return -(present + future) / periods;
  const due = 1 + timing * rate;
  if (rate > 0) {
    const x = -periods * Math.log1p(rate);
    const amount = future === -present ? -present * Math.expm1(x) : present + future * Math.exp(x);
    return -amount / (due * (-Math.expm1(x) / rate));
  }
  const power = periods * Math.log1p(rate);
  const growth = rate > -1 ? Math.expm1(power) : (1 + rate) ** periods - 1;
  const amount =
    rate > -1 && power < -0.5 ? future + present * Math.exp(power) : future + present + present * growth;
  return -amount / (due * (growth / rate));
}

export function annuityValue(rate, periods, payment, amount, timing, discount) {
  if (!rate) return -(amount + payment * periods);
  const power = discount ? -periods : periods;
  const growth = rate > -1 ? Math.expm1(power * Math.log1p(rate)) : (1 + rate) ** power - 1;
  const cash = payment * (1 + timing * rate);
  // Combine the initial balance and cash stream before compounding.
  const flow = amount * rate + (discount ? -cash : cash);
  if (flow === 0) return -amount;
  if (growth < -0.5 && rate > -1) {
    // For large discounts, 1 + growth can round to zero.
    const factor = Math.exp(power * Math.log1p(rate));
    return -amount * factor - (cash * (discount ? -growth : growth)) / rate;
  }
  return -(amount + flow * (growth / rate));
}

// Fraction of the principal paid between two payment dates. Shift the
// powers to the end for positive rates to avoid intermediate overflow.
function fraction(rate, periods, from, to) {
  if (to === from) return 0;
  if (!rate) return (to - from) / periods;
  if (rate <= -1) {
    const base = 1 + rate;
    return (base ** to - base ** from) / (base ** periods - 1);
  }
  const log = Math.log1p(rate);
  const shift = rate > 0 ? to - periods : from;
  const scale = rate > 0 ? -log : log;
  return Math.exp(shift * log) * (Math.expm1((to - from) * scale) / Math.expm1(periods * scale));
}

export function interestPayment(rate, period, periods, present, future, timing) {
  if (rate === 0 || (timing && period === 1)) return 0;
  if (period === 1) return -present * rate;
  const paid = fraction(rate, periods, 0, period - 1);
  const left = fraction(rate, periods, period - 1, periods);
  return (-(present * left - future * paid) * rate) / (1 + timing * rate);
}

export function principalPayments(rate, periods, present, future, timing, first, last) {
  const share = fraction(rate, periods, first - 1, last);
  const advance = timing && first === 1 ? present * rate : 0;
  return -((present + future) * share + advance) / (1 + timing * rate);
}

// Sum 1 - exp(-j * log) for consecutive j starting at 'start'. The second
// half has the same sequence shifted by 'half' periods. Combining halves
// uses logarithmic work and never subtracts two almost equal balances.
function remainingFactors(log, start, count) {
  if (count === 1) return -Math.expm1(-start * log);
  const half = Math.floor(count / 2);
  const shift = -Math.expm1(-half * log);
  const subtotal = remainingFactors(log, start, half);
  const tail = count % 2 ? -Math.expm1(-(start + count - 1) * log) : 0;
  return subtotal * (2 - shift) + half * shift + tail;
}

export function cumulativeInterest(rate, periods, present, timing, first, last) {
  const start = Math.max(first, 1 + timing);
  if (start > last) return 0;
  const log = Math.log1p(rate);
  const sum = remainingFactors(log, periods - last + 1, last - start + 1);
  return -present * (rate / (1 + timing * rate)) * (sum / -Math.expm1(-periods * log));
}
