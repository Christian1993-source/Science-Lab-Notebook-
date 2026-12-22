"use strict";
const get = id => document.getElementById(id);
const teal = "#008377", ink = "#153542", rust = "#c45822";
let waveStart = null;
const rad = Math.PI / 180;
let amplitude, lengthM, gravity, omega, period, shmPeriod, periodFactor;
let elapsed = 0, running = false, previous = 0, stopAt = null;
const steps = 4096;
const cycle = new Float64Array(steps/4 + 1);
const rates = new Float64Array(cycle.length);

// The arithmetic-geometric mean gives the finite-amplitude period.
// Integrate angle and angular velocity together so energy can be checked independently.
function calculate() {
  amplitude = get("angle").value * rad;
  lengthM = get("length").value / 100;
  gravity = get("gravity").value / 100;
  omega = Math.sqrt(gravity / lengthM);
  shmPeriod = 2 * Math.PI / omega;
  let a = 1, b = Math.cos(amplitude / 2);
  for (let i = 0; i < 6; i++) [a, b] = [(a + b) / 2, Math.sqrt(a * b)];
  periodFactor = 1/a;
  period = shmPeriod * periodFactor;

  const dt = period / steps;
  const accel = q => -gravity/lengthM * Math.sin(q);
  cycle[0] = amplitude;
  rates[0] = 0;
  for (let i = 1; i < cycle.length; i++) {
    const q = cycle[i-1], v = rates[i-1];
    const a1 = accel(q);
    const v2 = v + dt*a1/2, a2 = accel(q + dt*v/2);
    const v3 = v + dt*a2/2, a3 = accel(q + dt*v2/2);
    const v4 = v + dt*a3, a4 = accel(q + dt*v3);
    cycle[i] = q + dt*(v + 2*v2 + 2*v3 + v4)/6;
    rates[i] = v + dt*(a1 + 2*a2 + 2*a3 + a4)/6;
  }
  cycle[steps/4] = 0;
}

// Mirror a quarter-cycle. The derivative also changes sign on the return trip.
function motionAt(t) {
  const fraction = (t % period) / period;
  const half = Math.min(fraction,1-fraction);
  const sign = half > .25 ? -1 : 1;
  const direction = fraction > .5 ? -1 : 1;
  const phase = Math.min(half,.5-half)*steps;
  const i = Math.min(steps/4-1, Math.floor(phase));
  const u = phase-i;
  const dt = period/steps;
  // Cubic Hermite interpolation preserves the velocity at each sample.
  const delta = cycle[i+1]-cycle[i];
  const b = 3*delta - dt*(2*rates[i]+rates[i+1]);
  const c = dt*(rates[i]+rates[i+1])-2*delta;
  return {
    theta: sign*(cycle[i]+u*(dt*rates[i]+u*(b+u*c))),
    v: direction*lengthM*(rates[i]+u*(2*b+3*u*c)/dt)
  };
}

function angleAt(t) {
  return motionAt(t).theta;
}

function draw() {
  const state = stateAt(elapsed);
  scene(state);
  get("time").textContent = elapsed.toFixed(3)+" s";
  get("liveAngle").textContent = signed(state.theta/rad,1)+"°";
  get("liveX").textContent = pretty(state.x)+" m";
  lesson(state);
  if (view!=="shm") return;
  const limit = Math.max(Math.abs(amplitude),.02);
  const start = waveStart ?? Math.max(0,elapsed-1.75*period);
  const wave = plot("wave","t / s","θ / rad",start,start+2*period,-limit,limit);
  wave.curve(angleAt,teal);
  if (get("compare").checked) wave.curve(t=>amplitude*Math.cos(omega*t),rust,true);
  wave.marker(elapsed,state.theta,teal);
  if (get("analysis").selectedIndex===1) {
    const xmax = lengthM*limit, ymax = gravity*limit;
    const graph = plot("line","x / m","Tangential a / m s⁻²",-xmax,xmax,-ymax,ymax);
    graph.curve(x=>-gravity*Math.sin(x/lengthM),teal);
    if (get("compare").checked) graph.curve(x=>-gravity*x/lengthM,rust,true);
    graph.marker(state.x,state.a,teal);
  }
}

function periodPlot(id) {
  const slope = period**2 / lengthM;
  const ideal = 4*Math.PI**2/gravity;
  // Keep the same vertical scale across release angles at fixed gravity.
  const graph = plot(id,"L / m","T² / s²",0,2,0,3*ideal);
  graph.curve(l=>slope*l,teal);
  if (id==="ol" || get("compare").checked) graph.curve(l=>ideal*l,rust,true);
  for (const trial of matchingTrials()) {
    const c=graph.c;
    c.beginPath();
    c.arc(graph.x(trial.L),graph.y(trial.T**2),7,0,2*Math.PI);
    c.lineWidth=3;
    c.strokeStyle="#dd9400";
    c.stroke();
  }
  graph.marker(lengthM,period**2,ink,false);
  return slope;
}

// The constant slope requires a fixed release angle. The correction C comes
// from that angle alone, independent of g, length and the fitted slope.
function gravityFromSlope(slope) {
  const estimate = 4*Math.PI**2/slope;
  const corrected = estimate*periodFactor**2;
  return {estimate,corrected};
}

function analysis() {
  if (view==="overview") {
    const slope = periodPlot("ol");
    const {estimate,corrected} = gravityFromSlope(slope);
    get("squared").textContent = amplitude ? "T² = "+pretty(period**2)+" s²" : "T₀² limit";
    get("oslope").textContent = "Slope = "+slope.toPrecision(4)+" s²/m   ·   θ₀ = "+get("angle").value+"°";
    get("estimate").textContent = amplitude ?
      "4π²/slope ≈ "+pretty(estimate)+" m/s² · Corrected g = "+pretty(corrected)+" m/s²" :
      "Small-angle limit only. Release from a non-zero angle to measure T.";
    return;
  }
  if (view!=="shm") return;
  if (get("analysis").selectedIndex===1) {
    get("fit").textContent = "Slope at x = 0 · −ω₀² = −"+pretty(gravity/lengthM)+" s⁻²";
    get("guide").textContent = "x = Lθ. Near equilibrium the tangent has slope −g/L. As the amplitude grows, aₜ = −g sin(x/L) curves away from this line.";
    return;
  }
  const slope = periodPlot("line");
  const {estimate,corrected} = gravityFromSlope(slope);
  get("fit").textContent = amplitude ?
    "Slope "+slope.toPrecision(4)+" s²/m · SHM g ≈ "+pretty(estimate)+" m/s² · Corrected g = "+pretty(corrected)+" m/s²" :
    "Small-angle limit · No measured period at rest";
  get("guide").textContent = "At fixed release angle T² is proportional to L. The dark point is your length. The small-angle estimate 4π²/slope is low at large amplitudes. With C = T/T₀ = "+periodFactor.toFixed(6)+", the corrected value is g = 4π²C²/slope.";
}

function setRunning(value, end = null) {
  if (value) waveStart=null;
  if (testing && value) end=2*period;
  running = value && Boolean(amplitude);
  stopAt = running ? end : null;
  get("play").lastElementChild.textContent = running ? "Pause" : elapsed ? "Resume" : "Release";
  icon(get("play").firstChild,running?"pause":"play");
  if (testing && elapsed<2*period) studioMessage(running?"Testing two full cycles…":"Test paused",
    running?"Each light marks half a period. Watch for a beat at each turning point.":"Press Resume to finish the test.");
  get("play").classList.toggle("playing",running);
  get("once").setAttribute("aria-pressed",!testing && stopAt!==null);
  previous = performance.now();
}

function showEquation() {
  get("equation").textContent = get("compare").checked ?
    "SHM: θ(t) ≈ "+amplitude.toFixed(4)+" cos("+omega.toFixed(3)+" t) rad" :
    "Pendulum: θ″ = −"+pretty(gravity/lengthM)+" sin θ";
}

function setConditions(angle,L,g,m) {
  get("angle").value=angle;
  get("length").value=Math.round(L*100);
  get("gravity").value=Math.round(g*100);
  get("mass").value=Math.round(m*100);
  mass=m;
  reset();
}

function reset() {
  waveStart=null;
  calculate();
  resetStudio();
  get("step").disabled=get("record").disabled=!amplitude;
  for (const [id,value] of [["angle",get("angle").value+" degrees"], ["length",lengthM.toFixed(2)+" m"], ["gravity",gravity.toFixed(2)+" m/s²"], ["mass",mass.toFixed(2)+" kg"]]) {
    paintRange(id);
    get(id).setAttribute("aria-valuetext",value);
  }
  for (const button of document.querySelectorAll("[data-angle]")) button.setAttribute("aria-pressed",button.dataset.angle===get("angle").value);
  showEquation();
  elapsed = phaseOrigin();
  setRunning(false);
  get("play").disabled = get("once").disabled = !amplitude;
  get("degrees").value=get("angle").value;
  get("meters").value=lengthM.toFixed(2);
  get("gravityValue").value=gravity.toFixed(2);
  get("period").textContent = "T₀ = 2π√(L/g) = "+shmPeriod.toFixed(3)+" s · f₀ = "+(1/shmPeriod).toFixed(3)+" Hz";
  get("comparison").textContent = amplitude ?
    "T = "+period.toFixed(3)+" s · "+percent((period/shmPeriod-1)*100)+" longer than T₀" :
    "At rest. T₀ is the small-angle limit.";
  for (const [id,value] of planets) get(id).setAttribute("aria-pressed",value===+get("gravity").value);
  updateLesson();
  analysis();
  draw();
}

get("play").onclick = ()=>setRunning(!running);
get("once").onclick = ()=>{
  if (testing) resetStudio();
  setRunning(true,elapsed+period);
};
get("step").onclick=()=>seek(elapsed+.01);
get("defaults").onclick=()=>{
  get("origin").selectedIndex=0;
  get("slow").checked=false;
  slowBeforeTest=false;
  setConditions(30,1,9.81,.5);
};
get("reset").onclick = reset;
get("analysis").onchange = ()=>{ analysis(); draw(); };
get("compare").onchange = ()=>{
  get("shmLegend").hidden = !get("compare").checked;
  showEquation();
  analysis();
  draw();
};
for (const id of ["angle","length","gravity"]) get(id).oninput = reset;
// Both input methods share the slider's discrete SI settings. Clamp and snap
// once the student finishes typing, so entering a fraction never resets mid-edit.
for (const [id,numberId] of [["length","meters"],["gravity","gravityValue"],["mass","kg"],["angle","degrees"]]) {
  const slider=get(id), input=get(numberId);
  const factor=id==="angle"?1:100;
  input.onfocus=()=>input.select();
  input.onkeydown=event=>{
    if (event.key==="Escape") {
      input.value=slider.value/factor;
      input.blur();
    }
    if (event.key==="Enter") input.blur();
  };
  input.onblur=()=>{
    const old=slider.value;
    if (Number.isFinite(input.valueAsNumber)) slider.value=Math.round(input.valueAsNumber*factor);
    input.value=(slider.value/factor).toFixed(factor===1?0:2);
    if (slider.value!==old) slider.oninput();
  };
}
const planets=[["earth",981],["moon",162],["mars",371]];
for (const [id,value] of planets) {
  get(id).onclick = ()=>{ get("gravity").value = value; reset(); };
}

const apparatus = get("scene");
let dragStart;
function drag(event) {
  const rect = apparatus.getBoundingClientRect();
  const angle = Math.atan2(event.clientX-rect.left-rect.width/2, Math.max(0,event.clientY-rect.top-pivotY));
  if (view==="phase") get("origin").selectedIndex=0;
  get("angle").value = Math.round(angle/rad);
  reset();
}
apparatus.onpointerdown = event=>{
  if (!event.isPrimary || event.button!==0) return;
  apparatus.setPointerCapture(event.pointerId);
  setRunning(false);
  dragStart = {x:event.clientX,y:event.clientY};
};
apparatus.onpointermove = event=>{
  if (!event.isPrimary || !apparatus.hasPointerCapture(event.pointerId) || !dragStart) return;
  if (Math.hypot(event.clientX-dragStart.x,event.clientY-dragStart.y)>3) dragStart.dragged = true;
  if (dragStart.dragged) drag(event);
};
apparatus.onpointerup = event=>{
  if (!event.isPrimary || !dragStart) return;
  const click = !dragStart.dragged;
  dragStart = null;
  if (click && selectMark(event)) return;
  drag(event);
  setRunning(true);
};
apparatus.onpointercancel = ()=>{ dragStart = null; draw(); };

function frame(now) {
  if (running) {
    elapsed += Math.max(0,now-previous)/1000 * (get("slow").checked ? .25 : 1);
    if (stopAt!==null && elapsed>=stopAt) {
      elapsed = stopAt;
      setRunning(false);
    }
    draw();
  }
  previous = now;
  requestAnimationFrame(frame);
}
setupLessons();
setupStudio();
setupDisplay();
reset();
requestAnimationFrame(frame);
