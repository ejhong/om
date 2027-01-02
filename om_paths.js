// Teaching tempo shared by the essay's ink drawings and the player's construction keys.
// Rows give semitones below home, seconds on the step, and whether it is a step of the key, which brings the floor up.
function omClimb(way) {
  const walk = (start, duration, key) => [0, 2, 4, 5, 7, 9, 11].map(n => [start + n, duration, key])
  const home = [0, 1.7, 0]
  switch (way) {
    case 1: return [...walk(-12, .085, 0), home]
    case 2: return [...walk(-12, .27, 1), home]
    case 3: return [...walk(-24, .22, 1), ...walk(-12, .085, 0), home]
    default: return [home]
  }
}
