// Preload for equivalence runs: a fixed clock and a seeded Math.random, so
// two engines given the same calls must write the same bytes.
const T = Date.UTC(2026, 0, 2, 3, 4, 5)
const Real = Date
class Fixed extends Real {
  constructor (...a) { if (a.length) super(...a); else super(T) }
  static now () { return T }
}
globalThis.Date = Fixed
let seed = 42
Math.random = () => (seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648
