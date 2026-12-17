import { clamp } from "three/src/math/MathUtils.js";
import { OrthographicCamera } from "three/src/cameras/OrthographicCamera.js";
import { Vector3 } from "three/src/math/Vector3.js";
import { BoxGeometry } from "three/src/geometries/BoxGeometry.js";
import { Matrix4 } from "three/src/math/Matrix4.js";
import { cyclesPerRing, measure, State } from "./physics";

const unitBox = new BoxGeometry();

// Orthographic scene, drawn on canvas so it also works on devices without WebGL.
export function draw(
  canvas: HTMLCanvasElement,
  s: State,
  top: boolean,
  waves: boolean,
  vectors: boolean,
) {
  const ctx = canvas.getContext("2d")!;
  const w = canvas.clientWidth,
    h = canvas.clientHeight;
  const ratio = Math.min(devicePixelRatio, 2);
  if (
    canvas.width !== Math.round(w * ratio) ||
    canvas.height !== Math.round(h * ratio)
  ) {
    canvas.width = Math.round(w * ratio);
    canvas.height = Math.round(h * ratio);
  }
  ctx.setTransform(ratio, 0, 0, ratio, 0, 0);
  const k = w / 108,
    depth = top ? 1 : 0.71;
  const camera = new OrthographicCamera(
    -54,
    54,
    h / 2 / k,
    -h / 2 / k,
    0.1,
    500,
  );
  camera.position.set(0, 100 * depth, 100 * Math.sqrt(1 - depth ** 2));
  camera.lookAt(0, 0, 0);
  camera.updateMatrixWorld();
  const projection = new Matrix4().multiplyMatrices(
    camera.projectionMatrix,
    camera.matrixWorldInverse,
  );
  function point(x: number, y: number, z: number): [number, number] {
    const p = new Vector3(x, y, z).applyMatrix4(projection);
    return [((1 + p.x) * w) / 2, ((1 - p.y) * h) / 2];
  }
  function oval(
    x: number,
    y: number,
    z: number,
    r: number,
    b: number,
    color: string,
  ) {
    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.ellipse(...point(x, y, z), r * k, b * k, 0, 0, 2 * Math.PI);
    ctx.fill();
  }
  function strip(
    x: number,
    z: number,
    width: number,
    length: number,
    color: string,
  ) {
    ctx.fillStyle = color;
    ctx.fillRect(...point(x, 0, z), width * k, length * k * depth);
  }
  const geometry = unitBox;
  const positions = geometry.attributes.position;
  function box(
    x: number,
    y: number,
    z: number,
    a: number,
    b: number,
    d: number,
    front: string,
    roof = front,
  ) {
    // Only the roof and near face of the camera.
    for (const face of top ? [2] : [4, 2]) {
      ctx.fillStyle = face === 2 ? roof : front;
      ctx.beginPath();
      for (const i of [0, 1, 3, 2]) {
        const n = face * 4 + i;
        ctx.lineTo(
          ...point(
            x + a * positions.getX(n),
            y + b * positions.getY(n),
            z + d * positions.getZ(n),
          ),
        );
      }
      ctx.closePath();
      ctx.fill();
    }
  }
  ctx.fillStyle = "#c6dfb2";
  ctx.fillRect(0, 0, w, h);
  for (let i = -60; i < 60; i += 12) strip(i, -80, 6, 160, "#ffffff12");
  strip(-55, -11, 110, 22, "#e9e6d9");
  for (let i = -54; i < 55; i += 4) strip(i, -11, 0.09, 22, "#c7c8bc");
  strip(-55, -7.5, 110, 15, "#a5aaa4");
  strip(-55, -7, 110, 14, "#515e6b");
  for (const side of [-1, 1]) strip(-55, side * 6.3, 110, 0.16, "#d5deda");
  for (let i = -55; i < 55; i += 8) strip(i, -0.12, 4, 0.24, "#ffe6a2");
  for (let i = -6; i < 6; i += 1.6) strip(32, i, 4, 0.85, "#ffffffa8");
  function tree(x: number, z: number, r: number) {
    oval(x + 1, 0, z + 1, r * 1.2, r * 0.72, "#344b4030");
    box(x, 1, z, 0.75, 2, 0.75, "#876342");
    oval(x, 3, z, r, r * 0.93, "#408461");
    oval(x - 0.4, 3.7, z - 0.4, r * 0.87, r * 0.8, "#61a46a");
    oval(x - 0.8, 4, z - 1, r * 0.56, r * 0.42, "#80ba72");
  }
  for (let i = 0; i < 30; i++) {
    const x = -55 + ((i * 43) % 111),
      z = 19 + ((i * 19) % 17);
    tree(x, i % 2 ? z : -z, 2.2 + (i % 4) * 0.42);
  }
  const { v, u } = measure(s);
  if (waves) {
    const period = cyclesPerRing(s.f) / s.f;
    ctx.lineWidth = Math.max(1.35, k * 0.22);
    for (let age = s.t % period; age < 0.42; age += period) {
      const radius = s.c * age * k;
      ctx.strokeStyle = "rgba(241,255,255," + 0.77 * (1 - age / 0.44) + ")";
      ctx.beginPath();
      ctx.ellipse(
        ...point(s.x - v * age, 0, s.z),
        radius,
        radius * depth,
        0,
        0,
        Math.PI * 2,
      );
      ctx.stroke();
      ctx.strokeStyle = "rgba(0,103,153," + 0.94 * (1 - age / 0.44) + ")";
      ctx.lineWidth *= 0.78;
      ctx.stroke();
      ctx.lineWidth /= 0.78;
    }
  }
  function van() {
    const { x, z, sd } = s;
    const X = (offset: number) => x + offset * sd;
    oval(x, 0, z + 0.65, 6.9, 2.1, "#12233355");
    box(X(-1.6), 2.9, z, 8.8, 5.6, 4.9, "#edf1f2", "#fff");
    box(X(4), 2, z, 3.5, 3.9, 4.5, "#f9faf9", "#e7eeee");
    box(X(5.83), 1.35, z, 1.0, 2.55, 4.5, "#edeff0", "#fff");
    box(X(4.2), 3.2, z, 2.4, 1.5, 4.6, "#18384a", "#244e62");
    box(X(3.46), 4.05, z, 2.06, 0.18, 4.5, "#f4f6f7", "#fafafa");
    if (!top) {
      box(X(0.05), 1.65, z + 2.51, 12.1, 0.8, 0.03, "#e33936");
      box(X(1.85), 3.35, z + 2.5, 0.1, 4.25, 0.05, "#bac9ce");
      box(X(-4.55), 4, z + 2.5, 1.52, 1.36, 0.08, "#1c4558");
      box(X(5.93), 2.15, z + 2.55, 0.65, 0.51, 0.06, "#ffd063");
      box(X(-5.8), 2.18, z + 2.55, 0.38, 0.78, 0.05, "#fc3434");
      box(X(0), 0.58, z + 2.53, 12.54, 0.45, 0.05, "#17354a");
    }
    box(X(-1.7), 3.75, z + 2.5, 2, 0.65, 0.12, "#d62e33");
    box(X(-1.7), 3.75, z + 2.5, 0.65, 2, 0.12, "#d62e33");
    box(X(-2), 5.77, z, 3, 0.12, 0.94, "#dc3540");
    box(X(-2), 5.78, z, 0.94, 0.12, 3, "#dc3540");
    box(X(2), 6, z, 0.94, 0.5, 3.9, "#192f41");
    for (const side of [-1, 1]) {
      const lit = Math.sin(s.t * 18) * side > 0;
      box(
        X(2),
        6.34,
        z + side * 1.05,
        1,
        0.44,
        1.78,
        lit ? "#ff4337" : "#177bca",
        lit ? "#ff8d6a" : "#39c4ff",
      );
    }
    if (!top)
      for (const offset of [-3.9, 4.1]) {
        const cx = X(offset);
        oval(cx, 1, z + 2.56, 1.18, 1.18, "#192532");
        oval(cx, 1, z + 2.56, 0.63, 0.63, "#d3dee3");
        oval(
          cx + 0.36 * Math.cos(x),
          1 + 0.47 * Math.sin(x),
          z + 2.56,
          0.15,
          0.15,
          "#576578",
        );
      }
  }
  function person() {
    const { ox: x, oz: z } = s;
    oval(x + 0.3, 0, z, 1.6, 0.65, "#172f393d");
    for (const side of [-1, 1]) {
      const stride = u ? Math.sin(s.t * 10) * 0.6 * side : 0;
      box(x + side * 0.5 + stride, 0.95, z, 0.73, 1.9, 0.83, "#20334c");
      box(x + side * 1.19, 2.99 - stride, z, 0.62, 1.35, 0.86, "#ea821f");
      box(x + side * 0.5 + stride, 0.22, z, 0.9, 0.46, 1.25, "#132337");
      oval(x + side * 1.24, 2.16 - stride, z, 0.4, 0.43, "#ad6644");
    }
    box(x, 2.83, z, 2.35, 2.25, 1.55, "#f29220", "#ffb737");
    oval(x, 4.77, z, 1.02, 1.1, "#b97550");
    oval(x, 5.32, z - 0.3, 1.1, top ? 1.1 : 0.78, "#352c2b");
    if (!top) box(x, 2.65, z + 0.81, 2.35, 0.32, 0.06, "#ffe9a9");
    if (!top) oval(x + s.od * 0.46, 4.57, z + 0.6, 0.14, 0.15, "#291f1c");
  }
  if (s.z < s.oz) {
    van();
    person();
  } else {
    person();
    van();
  }
  function mark(
    x: number,
    z: number,
    speed: number,
    label: string,
    color: string,
    above: boolean,
  ) {
    const [px, py] = point(x, 0, z);
    if (vectors && speed) {
      const sign = Math.sign(speed);
      const length = speed * k * 0.29;
      const offset = (label === "Source" ? 6.4 : 1.8) * k;
      const start = clamp(
        px + sign * offset,
        10 + Math.max(0, -length),
        w - 10 - Math.max(0, length),
      );
      const end = start + length;
      ctx.lineWidth = 3;
      ctx.strokeStyle = color;
      ctx.fillStyle = color;
      ctx.beginPath();
      ctx.moveTo(start, py);
      ctx.lineTo(end, py);
      ctx.stroke();
      ctx.beginPath();
      ctx.moveTo(end + sign * 7, py);
      ctx.lineTo(end, py - 5);
      ctx.lineTo(end, py + 5);
      ctx.fill();
    }
    ctx.font = "600 12px system-ui";
    ctx.textAlign = "center";
    const width = ctx.measureText(label).width + 20;
    const left = Math.min(w - width - 3, Math.max(3, px - width / 2));
    const y = Math.max(
      4,
      Math.min(h - (waves ? 59 : 28), py + (above ? -6 * k - 29 : 2 * k + 6)),
    );
    ctx.fillStyle = color;
    ctx.beginPath();
    ctx.roundRect(left, y, width, 24, 12);
    ctx.fill();
    ctx.fillStyle = "white";
    ctx.fillText(label, left + width / 2, y + 16);
  }
  mark(s.x, s.z, v, "Source", "#ae3037", s.z <= s.oz);
  mark(s.ox, s.oz, u, "Observer", "#143854", s.z > s.oz);
}
