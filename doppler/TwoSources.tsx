import React, { useState } from "react";

export function TwoSources() {
  const [choice, choose] = useState<number | null>(null);
  const [speed, setSpeed] = useState(20);
  const [checked, check] = useState(false);
  const [running, run] = useState(false);
  const a = choice ?? 440;
  const b = 980 - a;
  const heardA = (a * (343 + speed)) / 343;
  const heardB = (b * (343 - speed)) / 343;
  const gap = Math.abs(heardA - heardB);
  const matched = gap < 0.001;
  return (
    <article className="challenge">
      <h2>Two sources, one pitch</h2>
      <p>
        The Doppler effect applies to both sound and light waves. A car moves at
        constant velocity toward source A and away from source B. The two
        stationary sources emit sound at 440 Hz and 540 Hz. The driver hears
        both sounds at the same frequency.
      </p>
      <svg
        viewBox="0 0 720 165"
        aria-label="Car moving left toward source A and away from source B"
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
              stroke="currentColor"
              color={i ? "#a83430" : "#006c71"}
              strokeWidth="3"
              fill="none"
            >
              <path d="M25 62Q37 80 25 98 M35 55Q52 80 35 105 M46 48Q68 80 46 112" />
            </g>
            {choice && (
              <text y="158" fontSize="15" textAnchor="middle">
                {i ? b : a} Hz
              </text>
            )}
          </g>
        ))}
        <g
          className={running ? "travelling" : ""}
          style={{ animationDuration: speed ? 220 / speed + "s" : "0s" }}
          onAnimationEnd={() => run(false)}
        >
          <path
            d="M401 38H319l11 -7m-11 7 11 7"
            stroke="#163749"
            strokeWidth="3"
            fill="none"
          />
          <text x="360" y="26" textAnchor="middle" fontSize="16">
            {speed} m/s
          </text>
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
      </svg>
      <small>Diagram not to scale · Speed of sound = 343 m/s</small>
      <h3>(b) (i) Explain which frequency is emitted by source A. [1]</h3>
      <div className="toolbar">
        {[440, 540].map((f) => (
          <button
            key={f}
            aria-pressed={choice === f}
            onClick={() => {
              choose(f);
              check(false);
            }}
          >
            {f} Hz
          </button>
        ))}
      </div>
      <textarea
        aria-label="Your explanation"
        rows={2}
        placeholder="Explain how the driver’s motion changes each pitch."
      />
      <button
        className="primary"
        disabled={!choice}
        onClick={() => check(true)}
      >
        Check frequency
      </button>
      {checked && (
        <p role="status">
          {choice === 440
            ? "Correct. The driver approaches A, so its pitch rises, and moves away from B, so its pitch falls. They can meet only if A emits the lower frequency, 440 Hz."
            : "Try again. Approaching A raises its pitch. If A already emits the higher frequency, what happens to the gap?"}
        </p>
      )}
      {choice && (
        <section>
          <h3>Find the speed that makes both pitches equal</h3>
          <div className="row">
            <label htmlFor="carSpeed">Car speed · {speed} m/s</label>
            <button disabled={!speed} onClick={() => run(!running)}>
              {running ? "Stop" : "Run car"}
            </button>
          </div>
          <input
            id="carSpeed"
            type="range"
            min="0"
            max="60"
            value={speed}
            onChange={(e) => {
              run(false);
              setSpeed(+e.target.value);
            }}
          />
          <div className="metrics">
            <div>
              <small>Heard from A</small>
              <strong>{heardA.toFixed(2)} Hz</strong>
            </div>
            <div>
              <small>Heard from B</small>
              <strong>{heardB.toFixed(2)} Hz</strong>
            </div>
            <div>
              <small>Difference</small>
              <strong>{gap.toFixed(2)} Hz</strong>
            </div>
          </div>
          {matched && (
            <p role="status">
              Equal pitch! At {speed} m/s both sounds reach the driver at{" "}
              {heardA.toFixed(2)} Hz.
            </p>
          )}
          <details>
            <summary>Show calculations</summary>
            <p>
              From A &nbsp; f′ = {a} × (343 + {speed}) / 343 ={" "}
              {heardA.toFixed(2)} Hz
            </p>
            <p>
              From B &nbsp; f′ = {b} × (343 − {speed}) / 343 ={" "}
              {heardB.toFixed(2)} Hz
            </p>
          </details>
        </section>
      )}
    </article>
  );
}
