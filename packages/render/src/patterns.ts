/**
 * 8×8 tiles for the 54 ECMA-376 preset patterns (ST_PresetPatternVal). The standard names the
 * patterns but does not define their bitmaps, so these are drawn from the names: percentages use an
 * ordered-dither threshold, the rest are hand-drawn. `#` is foreground, `.` is background.
 */

// Classic 8×8 ordered-dither (Bayer) thresholds, 0–63.
const BAYER = [
  [0, 32, 8, 40, 2, 34, 10, 42],
  [48, 16, 56, 24, 50, 18, 58, 26],
  [12, 44, 4, 36, 14, 46, 6, 38],
  [60, 28, 52, 20, 62, 30, 54, 22],
  [3, 35, 11, 43, 1, 33, 9, 41],
  [51, 19, 59, 27, 49, 17, 57, 25],
  [15, 47, 7, 39, 13, 45, 5, 37],
  [63, 31, 55, 23, 61, 29, 53, 21],
];

type Bits = boolean[][];

const grid = (f: (x: number, y: number) => boolean): Bits =>
  Array.from({ length: 8 }, (_, y) => Array.from({ length: 8 }, (_, x) => f(x, y)));

const art = (...rows: string[]): Bits => rows.map((r) => [...r].map((c) => c === "#"));

const percent = (p: number): Bits => {
  const threshold = Math.round((p / 100) * 64);
  return grid((x, y) => (BAYER[y]?.[x] ?? 64) < threshold);
};

const mod = (a: number, n: number) => ((a % n) + n) % n;

export const PATTERNS: Readonly<Record<string, Bits>> = {
  pct5: percent(5),
  pct10: percent(10),
  pct20: percent(20),
  pct25: percent(25),
  pct30: percent(30),
  pct40: percent(40),
  pct50: percent(50),
  pct60: percent(60),
  pct70: percent(70),
  pct75: percent(75),
  pct80: percent(80),
  pct90: percent(90),
  horz: grid((_, y) => y === 0),
  vert: grid((x) => x === 0),
  ltHorz: grid((_, y) => y % 4 === 0),
  ltVert: grid((x) => x % 4 === 0),
  dkHorz: grid((_, y) => y % 4 < 2),
  dkVert: grid((x) => x % 4 < 2),
  narHorz: grid((_, y) => y % 2 === 0),
  narVert: grid((x) => x % 2 === 0),
  dashHorz: grid((x, y) => (y === 0 && x < 4) || (y === 4 && x >= 4)),
  dashVert: grid((x, y) => (x === 0 && y < 4) || (x === 4 && y >= 4)),
  cross: grid((x, y) => x === 0 || y === 0),
  dnDiag: grid((x, y) => mod(x - y, 4) === 0),
  upDiag: grid((x, y) => mod(x + y, 4) === 0),
  ltDnDiag: grid((x, y) => mod(x - y, 8) === 0),
  ltUpDiag: grid((x, y) => mod(x + y, 8) === 0),
  dkDnDiag: grid((x, y) => mod(x - y, 4) < 2),
  dkUpDiag: grid((x, y) => mod(x + y, 4) < 2),
  wdDnDiag: grid((x, y) => mod(x - y, 8) < 3),
  wdUpDiag: grid((x, y) => mod(x + y, 8) < 3),
  dashDnDiag: grid((x, y) => mod(x - y, 4) === 0 && y % 4 < 2),
  dashUpDiag: grid((x, y) => mod(x + y, 4) === 0 && y % 4 < 2),
  diagCross: grid((x, y) => mod(x - y, 8) === 0 || mod(x + y, 8) === 0),
  smCheck: grid((x, y) => ((x >> 1) + (y >> 1)) % 2 === 0),
  lgCheck: grid((x, y) => ((x >> 2) + (y >> 2)) % 2 === 0),
  smGrid: grid((x, y) => x % 4 === 0 || y % 4 === 0),
  lgGrid: grid((x, y) => x === 0 || y === 0),
  dotGrid: grid((x, y) => (y === 0 && x % 2 === 0) || (x === 0 && y % 2 === 0)),
  smConfetti: art(
    "#.......",
    "....#...",
    "......#.",
    ".#......",
    ".....#..",
    "..#.....",
    "#......#",
    "...#....",
  ),
  lgConfetti: art(
    "##....#.",
    "##......",
    ".....##.",
    "#....##.",
    "...##...",
    "...##..#",
    "##.....#",
    "##......",
  ),
  horzBrick: grid((x, y) => y === 0 || y === 4 || (x === 0 && y < 4) || (x === 4 && y > 4)),
  diagBrick: art(
    "#.......",
    ".#......",
    "..#.....",
    "...#....",
    "....##..",
    "...#..#.",
    "..#....#",
    ".#......",
  ),
  solidDmnd: art(
    "...#....",
    "..###...",
    ".#####..",
    "#######.",
    ".#####..",
    "..###...",
    "...#....",
    "........",
  ),
  openDmnd: art(
    "...#....",
    "..#.#...",
    ".#...#..",
    "#.....#.",
    ".#...#..",
    "..#.#...",
    "...#....",
    "........",
  ),
  dotDmnd: art(
    "#.......",
    "........",
    "..#...#.",
    "........",
    "....#...",
    "........",
    "..#...#.",
    "........",
  ),
  plaid: art("#.#.#.#.", ".#.#.#.#", "#.#.#.#.", ".#.#.#.#", "####....", "####....", "####....", "####...."),
  sphere: art("..###...", ".#...#..", "#..#..#.", "#.###.#.", "#..#..#.", ".#...#..", "..###...", "........"),
  weave: art("#.......", ".#...#..", "..#.#...", "...#....", "....#...", "...#.#..", "..#...#.", ".#.....#"),
  divot: art("........", "...#....", "....#...", "...#....", "........", "#.......", ".......#", "#......."),
  shingle: art(
    "#......#",
    ".#....#.",
    "..####..",
    "........",
    "....#...",
    "....#...",
    "....#...",
    "........",
  ),
  wave: art("........", "...##...", "..#..#..", "##....##", "........", "........", "........", "........"),
  trellis: art(
    "##..##..",
    "##..##..",
    "..##..##",
    "..##..##",
    "##..##..",
    "##..##..",
    "..##..##",
    "..##..##",
  ),
  zigZag: art("#......#", ".#....#.", "..#..#..", "...##...", "#......#", ".#....#.", "..#..#..", "...##..."),
};
