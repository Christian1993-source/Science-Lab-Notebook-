export const presets = [
  "Stationary Source and Observer",
  "Approaching Source",
  "Receding Source",
  "Moving Observer",
  "Moving Source and Observer",
];
export function setup(index: number) {
  return {
    x: index === 2 ? 21 : -27,
    z: 0,
    ox: index === 2 ? -22 : 20,
    oz: 9,
    source: [0, 24, 24, 0, 20][index],
    listener: [0, 0, 0, 15, 12][index],
    sd: 1,
    od: -1,
    f: 700,
    c: 343,
    t: 0,
  };
}
export type State = ReturnType<typeof setup>;
export function measure(s: State) {
  const v = s.source * s.sd,
    u = s.listener * s.od;
  const dx = s.ox - s.x,
    dz = s.oz - s.z;
  const distance = Math.hypot(dx, dz);
  // Solve |observer(t) - source(t - delay)| = c * delay.
  const a = s.c * s.c - v * v;
  const delay =
    (dx * v + Math.sqrt(dx * dx * v * v + a * distance * distance)) / a;
  const nx = delay ? (dx + v * delay) / (s.c * delay) : 0;
  const vs = v * nx,
    vo = u * nx;
  return {
    v,
    u,
    distance,
    vs,
    vo,
    // A point crossing with relative motion has distinct one-sided limits.
    heard: !distance && v !== u ? null : (s.f * (s.c - vo)) / (s.c - vs),
    ahead: (s.c - s.source) / s.f,
    behind: (s.c + s.source) / s.f,
  };
}
export function advance(s: State, step: number) {
  const v = s.source * s.sd,
    u = s.listener * s.od;
  const limit = (x: number, speed: number) =>
    speed ? (Math.sign(speed) * 45 - x) / speed : Infinity;
  const boundary = Math.min(limit(s.x, v), limit(s.ox, u));
  const dt = Math.min(step, boundary);
  s.x += dt * v;
  s.ox += dt * u;
  s.t += dt;
  return dt === boundary;
}

// The road's positive x-axis points right, from stationary source A to B.
export const sourceA = 440;
export const sourceB = 540;
export const soundSpeed = 343;
export const equalVelocity =
  (soundSpeed * (sourceA - sourceB)) / (sourceA + sourceB);

export function driverReadings(velocity: number) {
  const heardA = (sourceA * (soundSpeed - velocity)) / soundSpeed;
  const heardB = (sourceB * (soundSpeed + velocity)) / soundSpeed;
  return { heardA, heardB, gap: Math.abs(heardA - heardB) };
}

// Keep the visual emission rate below 24 Hz on a 60 Hz display.
export function cyclesPerRing(f: number) {
  return f > 750 ? 64 : 32;
}
