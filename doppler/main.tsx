import { TwoSources } from "./TwoSources";
import React, { useState, useEffect, useRef } from "react";
import { createRoot } from "react-dom/client";
import {
  advance,
  cyclesPerRing,
  measure,
  presets,
  setup,
  State,
} from "./physics";
import { draw } from "./scene";

const fmt = (n: number) => n.toFixed(1);
const clamp = (n: number, a: number, b: number) => Math.max(a, Math.min(b, n));
type Sample = { t: number; f: number; heard: number };
function Graph({ samples, scope }: { samples: Sample[]; scope: boolean }) {
  const last = samples[samples.length - 1];
  const left = Math.max(0, last.t - 5);
  const low = scope
    ? -1.3
    : Math.floor(Math.min(...samples.flatMap((s) => [s.f, s.heard])) / 100) *
        100 -
      50;
  const high = scope
    ? 1.3
    : Math.ceil(Math.max(...samples.flatMap((s) => [s.f, s.heard])) / 100) *
        100 +
      50;
  const points = scope
    ? Array.from({ length: 601 }, (_, i) => i / 600)
    : samples.map((s) => (s.t - left) / 5);
  const y = (n: number) => 12 + (100 * (high - n)) / (high - low);
  return (
    <div>
      <b>{scope ? "Oscilloscope · 10 ms" : "Frequency over time · Hz"}</b>
      <svg
        viewBox="0 0 400 138"
        role="img"
        aria-label={scope ? "Instantaneous waveforms" : "Frequency history"}
      >
        {[0, 0.5, 1].map((t) => (
          <g key={t}>
            <path d={"M46 " + (12 + t * 100) + "h340"} stroke="#d8e3e6" />
            <text x="39" textAnchor="end" y={16 + t * 100}>
              {scope
                ? ["+1", "0", "−1"][2 * t]
                : Math.round(high - t * (high - low))}
            </text>
            <text x={46 + t * 340} y="132" textAnchor="middle">
              {scope ? t * 10 + " ms" : fmt(left + t * 5) + " s"}
            </text>
          </g>
        ))}
        {(["f", "heard"] as const).map((key) => (
          <polyline
            key={key}
            fill="none"
            stroke={key === "f" ? "#dc4545" : "#007b84"}
            strokeWidth="2"
            strokeDasharray={key === "f" ? "5 3" : undefined}
            points={points
              .map((p, i) =>
                [
                  46 + 340 * p,
                  y(
                    scope
                      ? Math.sin(2 * Math.PI * last[key] * p * 0.01)
                      : samples[i][key],
                  ),
                ].join(","),
              )
              .join(" ")}
          />
        ))}
      </svg>
    </div>
  );
}
function Ruler({ s }: { s: State }) {
  const [behind, setBehind] = useState(false);
  const [cursor, setCursor] = useState(0.5);
  const cycles = cyclesPerRing(s.f);
  const { behind: rear, ahead } = measure(s);
  const spacing = cycles * (behind ? rear : ahead);
  const scale = Math.ceil(spacing * 1.35);
  const span = cursor * scale;
  return (
    <section className="ruler">
      <div className="row">
        <b>Wavefront ruler</b>
        <select
          aria-label="Ruler side"
          value={behind ? "Behind" : "Ahead"}
          onChange={(e) => setBehind(e.target.value === "Behind")}
        >
          <option>Ahead</option>
          <option>Behind</option>
        </select>
      </div>
      <small>
        Along the road · Align the red cursor with the second blue line. The two
        lines are {cycles} wavelengths apart.
      </small>
      <div className="track">
        {Array.from({ length: 11 }, (_, i) => (
          <span key={i} style={{ left: i * 10 + "%" }}>
            {i % 2 === 0 ? fmt((scale * i) / 10) : ""}
          </span>
        ))}
        <i style={{ left: 0 }} />
        <i style={{ left: (spacing / scale) * 100 + "%" }} />
        <input
          type="range"
          aria-label="Ruler cursor"
          min="0"
          max="1"
          step=".0001"
          value={cursor}
          onChange={(e) => setCursor(+e.target.value)}
        />
      </div>
      Measured span · {span.toFixed(4)} m ÷ {cycles} ≈{" "}
      <b>{(span / cycles).toFixed(4)} m</b>
    </section>
  );
}
function Slider({
  label,
  value,
  min,
  max,
  unit,
  onChange,
}: {
  label: string;
  value: number;
  min: number;
  max: number;
  unit: string;
  onChange: (v: number) => void;
}) {
  const [entry, setEntry] = useState<string | null>(null);
  return (
    <div className="slider">
      <div className="row">
        <b>{label}</b>
        <label>
          <input
            aria-label={label}
            type="number"
            step="any"
            min={min}
            max={max}
            value={entry ?? value}
            onChange={(e) => {
              setEntry(e.target.value);
              const n = +e.target.value;
              if (n >= min && n <= max) onChange(n);
            }}
            onBlur={(e) => {
              onChange(clamp(+e.target.value, min, max));
              setEntry(null);
            }}
            onKeyDown={(e) => {
              if (e.key === "Enter") e.currentTarget.blur();
            }}
          />{" "}
          {unit}
        </label>
      </div>
      <input
        aria-label={label + " slider"}
        type="range"
        step="any"
        min={min}
        max={max}
        value={value}
        onChange={(e) => onChange(Math.round(+e.target.value * 100) / 100)}
      />
    </div>
  );
}
function makeAudio() {
  const context = new AudioContext();
  const gain = context.createGain();
  gain.gain.value = 0;
  const tone = context.createOscillator();
  // Pulse the siren's harmonics while retaining the measured fundamental.
  const harmonic = context.createOscillator();
  const pulse = context.createOscillator();
  const depth = context.createGain();
  const colour = context.createGain();
  const sirenGain = context.createGain();
  pulse.frequency.value = 2.4;
  depth.gain.value = 0.32;
  colour.gain.value = 0.35;
  sirenGain.gain.value = 0;
  pulse.connect(depth).connect(colour.gain);
  harmonic.connect(colour).connect(sirenGain).connect(gain);
  pulse.start();
  harmonic.start();
  tone.connect(gain).connect(context.destination);
  tone.start();
  return { context, tone, gain, harmonic, sirenGain };
}
function App() {
  const [problem, showProblem] = useState(false);
  const [attempt, setAttempt] = useState(0);
  const [scenario, setScenario] = useState(1);
  const [s, set] = useState(() => setup(1));
  const [playing, play] = useState(false);
  const [slow, setSlow] = useState(false);
  const [top, setTop] = useState(false);
  const [waves, setWaves] = useState(true);
  const [vectors, setVectors] = useState(true);
  const [graphs, setGraphs] = useState(false);
  const [math, setMath] = useState(false);
  const [ruler, setRuler] = useState(false);
  const [sound, setSound] = useState(false);
  const [volume, setVolume] = useState(0.22);
  const [siren, setSiren] = useState(false);
  const audio = useRef<ReturnType<typeof makeAudio> | null>(null);
  const canvas = useRef<HTMLCanvasElement>(null);
  const drag = useRef<{ source: boolean; dx: number; dz: number } | null>(null);
  const history = useRef<Sample[]>([]);
  const m = measure(s);
  const model = useRef(s);
  function replace(next: State) {
    model.current = next;
    set(next);
  }
  function restart(i: number) {
    showProblem(false);
    play(false);
    setScenario(i);
    history.current = [];
    replace(setup(i));
  }
  function edit(patch: Partial<State>) {
    history.current = [];
    replace({ ...model.current, ...patch, t: 0 });
  }
  function tick(dt: number) {
    const next = { ...model.current };
    if (advance(next, dt)) play(false);
    replace(next);
  }
  useEffect(() => {
    if (!playing) return;
    let frame = 0,
      previous = performance.now();
    function animate(now: number) {
      tick(clamp((now - previous) / 1000, 0, 0.08) * (slow ? 0.2 : 1));
      previous = now;
      frame = requestAnimationFrame(animate);
    }
    frame = requestAnimationFrame(animate);
    return () => cancelAnimationFrame(frame);
  }, [playing, slow]);
  useEffect(() => {
    const paint = () =>
      draw(canvas.current!, model.current, top, waves, vectors);
    const observer = new ResizeObserver(paint);
    observer.observe(canvas.current!);
    return () => observer.disconnect();
  }, [top, waves, vectors]);
  useEffect(
    () => draw(canvas.current!, s, top, waves, vectors),
    [s, top, waves, vectors],
  );
  useEffect(() => {
    const a = audio.current;
    if (!a) return;
    const time = a.context.currentTime;
    if (m.heard === null) {
      a.gain.gain.setTargetAtTime(0, time, 0.005);
      return;
    }
    a.harmonic.frequency.setTargetAtTime(2 * m.heard, time, 0.006);
    a.sirenGain.gain.setTargetAtTime(siren ? 1 : 0, time, 0.01);
    a.tone.frequency.setTargetAtTime(m.heard, time, 0.006);
    a.gain.gain.setTargetAtTime(sound ? volume * 0.3 : 0, time, 0.015);
  }, [sound, volume, siren, m.heard]);
  function coords(e: React.PointerEvent<HTMLCanvasElement>) {
    const r = e.currentTarget.getBoundingClientRect();
    return [
      ((e.clientX - r.left - r.width / 2) * 108) / r.width,
      ((e.clientY - r.top - r.height / 2) * 108) / r.width / (top ? 1 : 0.71),
    ];
  }
  function grab(e: React.PointerEvent<HTMLCanvasElement>) {
    const [x, z] = coords(e);
    const source =
      Math.hypot(x - s.x, z - s.z + 2) < Math.hypot(x - s.ox, z - s.oz + 2) ||
      (s.x === s.ox && s.z === s.oz && Math.abs(x - s.x) > 2);
    const dx = x - (source ? s.x : s.ox),
      dz = z - (source ? s.z : s.oz);
    if (Math.abs(dx) > (source ? 7 : 4) || dz < -8 || dz > 4) return;
    play(false);
    drag.current = { source, dx, dz };
    e.currentTarget.setPointerCapture(e.pointerId);
  }
  function move(e: React.PointerEvent<HTMLCanvasElement>) {
    if (!drag.current) return;
    const [x, z] = coords(e);
    const { source, dx, dz } = drag.current;
    const pos = clamp(x - dx, -45, 45);
    edit(
      source
        ? { x: pos, z: clamp(z - dz, -4, 4) }
        : { ox: pos, oz: clamp(z - dz, -16, 16) },
    );
  }
  function direction(key: "sd" | "od") {
    return (
      <div className="segments">
        {[-1, 1].map((d) => (
          <button
            key={d}
            aria-label={
              (key === "sd" ? "Ambulance" : "Observer") +
              (d === 1 ? " right" : " left")
            }
            aria-pressed={s[key] === d}
            onClick={() => edit({ [key]: d })}
          >
            {d === 1 ? "Right →" : "← Left"}
          </button>
        ))}
      </div>
    );
  }
  const samples = history.current;
  if (
    m.heard !== null &&
    (!samples.length || s.t > samples[samples.length - 1].t)
  )
    samples.push({ t: s.t, f: s.f, heard: m.heard });
  while (samples.length && samples[0].t < s.t - 5) samples.shift();
  const edge =
    (s.x * m.v > 0 && Math.abs(s.x) >= 44.99999) ||
    (s.ox * m.u > 0 && Math.abs(s.ox) >= 44.99999);
  return (
    <>
      <header>
        <div className="brand">
          <span className="logo">∿</span>
          <div>
            <small>IB PHYSICS SL · C.5</small>
            <h1>Doppler Effect Simulator</h1>
          </div>
        </div>
        <button
          onClick={() => {
            if (problem) {
              setAttempt((n) => n + 1);
              return;
            }
            restart(scenario);
            setSound(false);
            setSlow(false);
          }}
        >
          ↺ Reset
        </button>
      </header>
      <main>
        <nav>
          {presets.map((name, i) => (
            <button
              key={i}
              aria-pressed={!problem && i === scenario}
              onClick={() => restart(i)}
            >
              {name}
            </button>
          ))}
          <button
            aria-pressed={problem}
            onClick={() => {
              play(false);
              setSound(false);
              audio.current ??= makeAudio();
              void audio.current.context.resume();
              showProblem(true);
            }}
          >
            Two Sources · IB Problem
          </button>
        </nav>
        {problem && (
          <TwoSources key={attempt} context={audio.current!.context} />
        )}
        <div className="layout" hidden={problem}>
          <div className="left">
            <article>
              <div className="toolbar">
                <div className="segments">
                  <button aria-pressed={!top} onClick={() => setTop(false)}>
                    3D
                  </button>
                  <button aria-pressed={top} onClick={() => setTop(true)}>
                    2D top view
                  </button>
                </div>
                <label>
                  <input
                    type="checkbox"
                    checked={waves}
                    onChange={() => setWaves(!waves)}
                  />{" "}
                  Wavefronts
                </label>
                <label>
                  <input
                    type="checkbox"
                    checked={vectors}
                    onChange={() => setVectors(!vectors)}
                  />{" "}
                  Vectors
                </label>
              </div>
              <div className="viewport">
                <canvas
                  ref={canvas}
                  aria-label="Road with draggable ambulance and observer"
                  onPointerDown={grab}
                  onPointerMove={move}
                  onLostPointerCapture={() => (drag.current = null)}
                />
                <span className="time">{s.t.toFixed(2)} s</span>
                {waves && (
                  <span className="caption">
                    Representative waves · 1 ring per {cyclesPerRing(s.f)}{" "}
                    cycles
                  </span>
                )}
              </div>
              <div className="toolbar playback">
                <button
                  className="primary"
                  onClick={() => {
                    if (edge)
                      edit({ x: setup(scenario).x, ox: setup(scenario).ox });
                    play(!playing);
                  }}
                >
                  {playing ? "Ⅱ Pause" : edge ? "▶ Replay" : "▶ Play"}
                </button>
                <button
                  disabled={edge}
                  onClick={() => {
                    play(false);
                    tick(0.01);
                  }}
                >
                  Step +0.01 s
                </button>
                <button aria-pressed={slow} onClick={() => setSlow(!slow)}>
                  Slow 0.2×
                </button>
                <small>Drag either object to reposition.</small>
              </div>
            </article>
            <article className="metrics">
              {[
                ["Emitted", s.f, "Hz"],
                ["Observed", m.heard === null ? "—" : m.heard.toFixed(2), "Hz"],
                ["λ ahead", m.ahead.toFixed(4), "m"],
                ["λ behind", m.behind.toFixed(4), "m"],
                ["Distance", m.distance.toFixed(2), "m"],
              ].map(([name, value, unit]) => (
                <div key={name}>
                  <small>{name}</small>
                  <strong>
                    {value} <em>{unit}</em>
                  </strong>
                </div>
              ))}
            </article>
            <article className="tools">
              <div className="toolbar">
                <button aria-expanded={ruler} onClick={() => setRuler(!ruler)}>
                  Ruler
                </button>
                <button
                  aria-expanded={graphs}
                  onClick={() => setGraphs(!graphs)}
                >
                  Graphs
                </button>
                <button aria-expanded={math} onClick={() => setMath(!math)}>
                  Equation
                </button>
              </div>
              {ruler && <Ruler s={s} />}
              {m.heard === null && (
                <section>
                  At the exact crossing, the direction of arrival is undefined.
                  Move either object or advance one step.
                </section>
              )}
              {graphs && m.heard !== null && (
                <section>
                  <p className="legend">
                    – – Emitted <span>━━ Observed</span>
                  </p>
                  <div className="graphs">
                    <Graph samples={samples} scope />
                    <Graph samples={samples} scope={false} />
                  </div>
                </section>
              )}
              {math && m.heard !== null && (
                <section>
                  <b>Observed frequency</b>
                  <p>f′ = f (c − vₒ) / (c − vₛ)</p>
                  <p>
                    f′ = {s.f} × ({s.c} − ({m.vo.toFixed(6)})) / ({s.c} − (
                    {m.vs.toFixed(6)})) ≈ {m.heard.toFixed(2)} Hz
                  </p>
                  <small>
                    Positive components point along the sound ray. Velocities in
                    m/s are projected from the source at emission to the
                    observer at reception. Each edit starts a new
                    constant-velocity trial. Wavelengths are measured along the
                    road. Results use unrounded components.
                  </small>
                </section>
              )}
            </article>
          </div>
          <aside>
            <article>
              <h2>Variables</h2>
              <Slider
                label="Siren frequency"
                value={s.f}
                unit="Hz"
                min={200}
                max={1500}
                onChange={(f) => edit({ f })}
              />
              <Slider
                label="Ambulance"
                value={s.source}
                unit="m/s"
                min={0}
                max={60}
                onChange={(source) => edit({ source })}
              />
              {direction("sd")}
              <Slider
                label="Observer"
                value={s.listener}
                unit="m/s"
                min={0}
                max={50}
                onChange={(listener) => edit({ listener })}
              />
              {direction("od")}
              <Slider
                label="Speed of sound"
                value={s.c}
                unit="m/s"
                min={330}
                max={360}
                onChange={(c) => edit({ c })}
              />
            </article>
            <article>
              <div className="row">
                <h2>Observer audio</h2>
                <button
                  aria-pressed={sound}
                  onClick={() => {
                    audio.current ??= makeAudio();
                    audio.current.context.resume();
                    setSound(!sound);
                  }}
                >
                  {sound ? "Sound on" : "Sound off"}
                </button>
              </div>
              <div className="segments">
                <button aria-pressed={!siren} onClick={() => setSiren(false)}>
                  Pure tone
                </button>
                <button aria-pressed={siren} onClick={() => setSiren(true)}>
                  Siren
                </button>
              </div>
              <label className="volume">
                Volume{" "}
                <input
                  type="range"
                  aria-label="Volume"
                  min="0"
                  max="1"
                  step=".01"
                  value={volume}
                  onChange={(e) => setVolume(+e.target.value)}
                />
                {Math.round(volume * 100)}%
              </label>
            </article>
          </aside>
        </div>
      </main>
    </>
  );
}
createRoot(document.getElementById("root")!).render(<App />);
