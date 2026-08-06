/*
 * Prose helpers shared by the writer's error messages and the task pane's
 * disclosures. Pure; no Office dependency.
 *
 * One implementation deliberately: these two sides describe the same events —
 * which rows could not be keys, which columns were renamed — and had drifted to
 * two spellings of the same list, one with the serial comma and one without.
 */

/**
 * "a", "a and b", "a, b, and c".
 *
 * The separator is configurable because a list whose items already contain commas
 * (a renamed column reads `column C repeated the name “x”, exported as “y”`) needs
 * semicolons to stay readable. The serial comma is kept for that reason too:
 * `a; b; and c` is the right shape once the separator is not a comma.
 */
export function joinList(parts, separator = ", ") {
  if (parts.length <= 1) return parts.join("");
  // Two items take no separator, or a list of two reads "a, and b".
  if (parts.length === 2) return `${parts[0]} and ${parts[1]}`;
  return `${parts.slice(0, -1).join(separator)}${separator}and ${parts[parts.length - 1]}`;
}
