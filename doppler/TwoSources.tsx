import React, { useState, useEffect, useRef } from "react";

import {
  sourceA as a,
  sourceB as b,
  soundSpeed as c,
  equalVelocity,
  driverReadings,
} from "./physics";

const limit = (x: number) => Math.max(-215, Math.min(215, x));

function speaker(context: AudioContext, side: number) {
  const oscillator = context.createOscillator();
  const gain = context.createGain();
  const pan = context.createStereoPanner();
  pan.pan.value = side;
  gain.gain.value = 0;
  oscillator.connect(gain).connect(pan).connect(context.destination);
  oscillator.frequency.value = driverReadings(equalVelocity).heardA;
  oscillator.start();
  return { oscillator, gain, pan };
}

export function TwoSources({ context }: { context: AudioContext }) {
  const [carVelocity, setCarVelocity] = useState(equalVelocity);
  const [position, setPosition] = useState(110);
  const [running, run] = useState(true);
  const [sound, enable] = useState(true);
  const [listen, select] = useState("Both");
  const [volume, setVolume] = useState(18);
  const [emitted, setEmitted] = useState(false);
  const [phase, setPhase] = useState(0);
  const tones = useRef<ReturnType<typeof speaker>[]>([]);
  const drag = useRef<{ offset: number; x: number; time: number } | null>(null);
  const location = useRef(110);
  const { heardA, heardB, gap } = driverReadings(carVelocity);
  const matched = gap < 0.001;
  const atEnd = position * Math.sign(carVelocity) >= 215;
  function place(x: number) {
    location.current = limit(x);
    setPosition(location.current);
  }
  useEffect(() => {
    const pair = [speaker(context, -0.85), speaker(context, 0.85)];
    tones.current = pair;
    return () => {
      for (const tone of pair) {
        tone.oscillator.stop();
        tone.pan.disconnect();
      }
    };
  }, [context]);
  useEffect(() => {
    tones.current.forEach(({ oscillator, gain }, i) => {
      const hz = emitted ? (i ? b : a) : i ? heardB : heardA;
      const audible =
        sound && (listen === "Both" || listen === (i ? "B" : "A"));
      oscillator.frequency.setTargetAtTime(hz, context.currentTime, 0.008);
      gain.gain.setTargetAtTime(
        audible ? volume * 0.002 : 0,
        context.currentTime,
        0.012,
      );
    });
  }, [sound, listen, volume, emitted, heardA, heardB, context]);
  const velocity = useRef(carVelocity);
  velocity.current = carVelocity;
  useEffect(() => {
    if (!running) return;
    let frame = 0,
      last = performance.now();
    function animate(now: number) {
      const v = velocity.current;
      const remaining = v
        ? (Math.sign(v) * 215 - location.current) / v
        : Infinity;
      const dt = Math.min(remaining, 0.08, Math.max(0, (now - last) / 1000));
      last = now;
      setPhase((t) => t + dt);
      if (!drag.current) {
        place(location.current + v * dt);
        if (dt === remaining) {
          run(false);
          return;
        }
      }
      frame = requestAnimationFrame(animate);
    }
    frame = requestAnimationFrame(animate);
    return () => cancelAnimationFrame(frame);
  }, [running]);
  function pointerX(e: React.PointerEvent<SVGGElement>) {
    const rect = e.currentTarget.ownerSVGElement!.getBoundingClientRect();
    return ((e.clientX - rect.left) * 720) / rect.width - 360;
  }
  function move(e: React.PointerEvent<SVGGElement>) {
    const start = drag.current;
    if (!start) return;
    const x = limit(pointerX(e) - start.offset);
    const elapsed = e.timeStamp - start.time;
    if (elapsed <= 0 || start.x === x) return;
    const displacement = x - start.x;
    const measured = (displacement * 1000) / elapsed;
    // The pointer may move faster than 60 m/s. Advance the fronts by the
    // simulated travel time for this displacement, even during manual steps.
    const v =
      Math.sign(measured) *
      Math.max(1, Math.min(60, Math.round(Math.abs(measured))));
    setPhase((t) => t + displacement / v);
    setCarVelocity(v);
    place(x);
    start.x = x;
    start.time = e.timeStamp;
  }
  function adjust(v: number) {
    setCarVelocity(v);
    if (location.current * Math.sign(v) >= 215) run(false);
  }
  return (
    <article className="challenge">
      <h2>Two sources, one pitch</h2>
      <p>
        The Doppler effect applies to both sound and light waves. A car moves at
        constant velocity toward source A and away from source B. The two
        stationary sources emit sound at 440 Hz and 540 Hz. The driver hears
        both sounds at the same frequency. Assume still air and a sound speed of{" "}
        {c} m/s.
      </p>
      <b>(b) (i) Explain which frequency is emitted by source A. [1]</b>
      <div className="toolbar">
        <button
          className="primary"
          onClick={() => {
            if (atEnd) place(0);
            run(!running);
          }}
        >
          {running ? "Pause" : atEnd ? "Replay" : "Play"}
        </button>
        <button
          aria-pressed={sound}
          onClick={() => {
            void context.resume();
            enable(!sound);
          }}
        >
          {sound ? "Sound on" : "Sound off"}
        </button>
        <div className="segments">
          {["A", "Both", "B"].map((name) => (
            <button
              key={name}
              aria-label={name === "Both" ? "Both sources" : "Source " + name}
              aria-pressed={listen === name}
              onClick={() => select(name)}
            >
              {name}
            </button>
          ))}
        </div>
        <label className="volume">
          Volume{" "}
          <input
            aria-label="Source volume"
            type="range"
            value={volume}
            onChange={(e) => setVolume(+e.target.value)}
          />
        </label>
      </div>
      <svg
        viewBox="0 0 720 165"
        aria-label="Draggable car between two stationary speakers"
        role="img"
      >
        <rect width="720" height="165" rx="14" fill="#e2f2f3" />
        <path d="M0 132H720" stroke="#465c6b" strokeWidth="12" />
        <path
          d="M0 132H720"
          stroke="#fff"
          strokeWidth="2"
          strokeDasharray="18 12"
        />
        {[65, 655].map((x, i) => (
          <g
            key={x}
            transform={"translate(" + x + " 0)"}
            fill={i ? "#a83430" : "#006c71"}
          >
            <text
              x="0"
              y="26"
              fontSize="17"
              fontWeight="bold"
              textAnchor="middle"
            >
              Source {i ? "B" : "A"}
            </text>
            <path d="M0 86V127" stroke="#355267" strokeWidth="6" />
            <circle cy="80" r="19" />
            <circle cy="80" r="9" fill="white" />
            <g
              transform={i ? "scale(-1 1)" : undefined}
              fill="none"
              stroke={i ? "#a83430" : "#006c71"}
              strokeWidth="2"
            >
              {Array.from({ length: 30 }, (_, j) => {
                const r =
                  ((j + (((phase * (i ? b : a)) / 32) % 1)) * c * 32) /
                  (i ? b : a);
                return (
                  <path
                    key={j}
                    opacity={
                      Math.min(
                        1,
                        Math.max(0, (560 - r) / 60),
                        Math.max(0, (r - 19) / 10),
                      ) *
                      (0.55 - r / 1500)
                    }
                    d={`M${r - 6} 49 q12 31 0 62`}
                  />
                );
              })}
            </g>
            <text y="158" fontSize="16" fontWeight="bold" textAnchor="middle">
              {i ? b : a} Hz
            </text>
          </g>
        ))}
        <g
          transform={"translate(" + position + " 0)"}
          style={{ cursor: "grab", touchAction: "none" }}
          onPointerDown={(e) => {
            e.currentTarget.setPointerCapture(e.pointerId);
            drag.current = {
              offset: pointerX(e) - position,
              x: position,
              time: e.timeStamp,
            };
            run(false);
          }}
          onPointerMove={move}
          onLostPointerCapture={() => {
            drag.current = null;
          }}
        >
          <rect x="289" y="4" width="142" height="124" fill="transparent" />
          {carVelocity !== 0 && (
            <path
              d="M401 38H319l11 -7m-11 7 11 7"
              transform={
                carVelocity > 0 ? "translate(720 0) scale(-1 1)" : undefined
              }
              stroke="#163749"
              strokeWidth="3"
              fill="none"
            />
          )}
          <text x="360" y="26" textAnchor="middle" fontSize="16">
            {Math.abs(carVelocity)} m/s
          </text>
          <g
            transform={
              carVelocity > 0 ? "translate(720 0) scale(-1 1)" : undefined
            }
          >
            <path
              d="M291 112V96Q291 88 303 86L326 82L346 60Q350 56 357 56H396Q402 56 406 63L422 84Q427 88 427 95V112Z"
              fill="#f4a622"
              stroke="#633f21"
              strokeWidth="2"
            />
            <path
              d="M336 81L353 62H370V81ZM375 62H396L408 81H375Z"
              fill="#234961"
            />
            <rect x="293" y="93" width="12" height="6" rx="2" fill="white" />
            {[319, 400].map((x) => (
              <g key={x}>
                <circle cx={x} cy="113" r="13" fill="#172e40" />
                <circle cx={x} cy="113" r="6" fill="#d4e4ef" />
              </g>
            ))}
          </g>
        </g>
      </svg>
      <div className="metrics">
        <div>
          <small>Driver hears A</small>
          <strong>{heardA.toFixed(2)} Hz</strong>
        </div>
        <div>
          <small>Driver hears B</small>
          <strong>{heardB.toFixed(2)} Hz</strong>
        </div>
        <div>
          <small>{matched ? "Difference · Equal pitch" : "Difference"}</small>
          <strong>{gap.toFixed(2)} Hz</strong>
        </div>
      </div>
      <div className="row">
        <label htmlFor="carSpeed">
          <b>
            {carVelocity === 0
              ? "At rest"
              : Math.abs(carVelocity) +
                " m/s toward " +
                (carVelocity < 0 ? "A" : "B")}
          </b>
        </label>
        <button
          onClick={() => {
            adjust(equalVelocity);
            place(110);
            setEmitted(false);
            select("Both");
            run(true);
          }}
        >
          Match pitches
        </button>
      </div>
      <input
        id="carSpeed"
        aria-label="Car velocity"
        type="range"
        min="-60"
        max="60"
        value={carVelocity}
        onChange={(e) => adjust(Number(e.target.value))}
      />
      <div className="row">
        <small>← −60 m/s</small>
        <button onClick={() => adjust(0)}>Stop car</button>
        <small>+60 m/s →</small>
      </div>
      <p>
        Drag the car to set its velocity (up to 60 m/s). Release to pause at
        that velocity. Use Stop car for zero velocity.
      </p>
      <div className="segments">
        <button aria-pressed={!emitted} onClick={() => setEmitted(false)}>
          What the driver hears
        </button>
        <button aria-pressed={emitted} onClick={() => setEmitted(true)}>
          Original sounds
        </button>
      </div>
      <p role="status">
        {matched
          ? `Both sounds reach the driver at ${heardA.toFixed(2)} Hz.`
          : carVelocity === 0
            ? "At rest, the driver hears the original frequencies."
            : carVelocity < 0
              ? "The driver approaches A and moves away from B."
              : "The driver approaches B and moves away from A."}
      </p>
      <section>
        <h3>Answer · Source A emits 440 Hz</h3>
        <p>
          In the problem, the car moves toward A, raising its perceived
          frequency, and away from B, lowering its perceived frequency. For the
          two pitches to meet, A must emit the lower frequency.
        </p>
        <details>
          <summary>Show calculations</summary>
          <p>
            Positive velocity points right, toward B. The car’s velocity is{" "}
            {carVelocity} m/s. The speed of sound is {c} m/s.
          </p>
          <p>
            From A · {a} × ({c} − ({carVelocity})) / {c} ≈ {heardA.toFixed(4)}{" "}
            Hz
          </p>
          <p>
            From B · {b} × ({c} + ({carVelocity})) / {c} ≈ {heardB.toFixed(4)}{" "}
            Hz
          </p>
          <p>
            The difference is calculated before rounding. |f′A − f′B| ≈{" "}
            {gap.toFixed(4)} Hz.
          </p>
          <p>
            Equal pitch requires {a}({c} − v) = {b}({c} + v), giving v ={" "}
            {equalVelocity} m/s ({Math.abs(equalVelocity)} m/s toward A). Both
            frequencies are 2 × {a} × {b} / ({a} + {b}) ≈{" "}
            {driverReadings(equalVelocity).heardA.toFixed(2)} Hz.
          </p>
        </details>
        <small>
          Speed of sound = 343 m/s · Diagram not to scale · Each wavefront
          represents 32 cycles.
        </small>
      </section>
    </article>
  );
}
