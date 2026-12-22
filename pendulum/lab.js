"use strict";
const get = id => document.getElementById(id);
const teal = "#087674", ink = "#153142", rust = "#bb501f";
const rad = Math.PI / 180;
let amplitude, lengthM, gravity, omega, period, shmPeriod;
let elapsed = 0, running = false, previous = 0, dragging = false;
const steps = 4096;
const cycle = new Float64Array(steps/4 + 1);

// The arithmetic-geometric mean gives the finite-amplitude period.
// Integrate a quarter cycle with velocity Verlet and reuse it for both views.
function calculate() {
  amplitude = get("angle").value * rad;
  lengthM = get("length").value / 100;
  gravity = get("gravity").value / 100;
  omega = Math.sqrt(gravity / lengthM);
  shmPeriod = 2 * Math.PI / omega;
  let a = 1, b = Math.cos(amplitude / 2);
  for (let i = 0; i < 6; i++) [a, b] = [(a + b) / 2, Math.sqrt(a * b)];
  period = shmPeriod / a;
  const dt = period / steps;
  let velocity = 0;
  cycle[0] = amplitude;
  for (let i = 1; i <= steps/4; i++) {
    velocity -= omega ** 2 * Math.sin(cycle[i - 1]) * dt / 2;
    cycle[i] = cycle[i - 1] + velocity * dt;
    velocity -= omega ** 2 * Math.sin(cycle[i]) * dt / 2;
  }
  cycle[steps/4] = 0;
}

function angleAt(t) {
  // Mirror a quarter-cycle so the turning points and crossings are exact.
  const fraction = (t % period) / period;
  const half = Math.min(fraction,1-fraction);
  const sign = half > .25 ? -1 : 1;
  const phase = Math.min(half,.5-half)*steps;
  if (phase >= steps/4) return 0;
  const i = Math.floor(phase);
  return sign*(cycle[i] + (cycle[i+1]-cycle[i])*(phase-i));
}

function surface(id) {
  const canvas = get(id);
  const w = canvas.clientWidth, h = canvas.clientHeight;
  const ratio = window.devicePixelRatio || 1;
  if (canvas.width !== Math.round(w * ratio) || canvas.height !== Math.round(h * ratio)) {
    canvas.width = Math.round(w * ratio);
    canvas.height = Math.round(h * ratio);
  }
  const c = canvas.getContext("2d");
  c.setTransform(ratio, 0, 0, ratio, 0, 0);
  c.clearRect(0, 0, w, h);
  c.font = "12px system-ui";
  c.fillStyle = ink;
  c.textAlign = "center";
  return {c,w,h};
}

function stroke(c, points, color, width = 1, dashed = false) {
  c.beginPath();
  c.setLineDash(dashed ? [5,4] : []);
  for (const [x,y] of points) c.lineTo(x,y);
  c.strokeStyle = color;
  c.lineWidth = width;
  c.stroke();
  c.setLineDash([]);
}

function dot(c,x,y,r,color) {
  c.beginPath();
  c.arc(x,y,r,0,2*Math.PI);
  c.fillStyle = color;
  c.fill();
  c.fillStyle = ink;
}

let pivotY = 42;
function scene(theta) {
  const {c,w,h} = surface("scene");
  const vectorSize = Math.min(80,w*.2,h*.2);
  pivotY = view==="forces" ? vectorSize+15 : 42;
  const radius = view==="forces" ? Math.min(h-pivotY-vectorSize-40,w/2-vectorSize-12) : Math.min(h-98,w/2-24);
  const size = radius * Math.sqrt(lengthM / 2);
  c.translate(w/2,pivotY);
  const position = (angle,r) => [r*Math.sin(angle),r*Math.cos(angle)];
  stroke(c, [[-52,-7],[52,-7]], ink, 7);
  stroke(c, [[0,0],[0,h-pivotY-54]], "#73908e", 1,true);
  const extent = Math.PI/2;
  const arc = Array.from({length:121}, (_,i) => position(extent*(i/60-1),size));
  stroke(c,arc,"#8aa9a3",1,true);
  for (let degrees = -90; degrees <= 90; degrees += 15) {
    const angle = degrees * rad;
    stroke(c,[position(angle,size+3),position(angle,size+9)],"#72918b");
    if (view!=="motion" && view!=="forces" && size > 88 && degrees % 30 === 0 && Math.abs(degrees) < 90) {
      c.fillText(degrees+"°", ...position(angle,size+22));
    }
  }
  if (view==="motion" && amplitude) {
    const spread = Math.abs(amplitude);
    const spacing = Math.min(48,(w-36)/6);
    for (let i=0;i<7;i++) {
      const mark = position(spread*(1-i/3),size);
      const labelX = (3-i)*spacing;
      const labelY = h-pivotY-39;
      const selected = Math.abs(theta/spread-(1-i/3)) < .004;
      stroke(c,[mark,[labelX,labelY-13]],selected ? teal : "#95aaa7",selected ? 2 : 1,!selected);
      if (selected) dot(c,labelX,labelY-4,11,teal);
      c.fillStyle = selected ? "white" : ink;
      c.fillText(letters[i],labelX,labelY);
      dot(c,...mark,3,rust);
    }
  }
  const bob = position(theta,size);
  stroke(c,[[0,0],position(amplitude,size)],rust,1.5,true);
  stroke(c,[[0,0],bob],ink,2.5);
  dot(c,0,0,5,ink);
  const gradient = c.createRadialGradient(bob[0]-6,bob[1]-7,1,...bob,18);
  gradient.addColorStop(0,"#80e5cd");
  gradient.addColorStop(.5,teal);
  gradient.addColorStop(1,ink);
  if (view==="forces") {
    dot(c,...bob,16,"#accfc8");
    dot(c,...bob,14,"#ffffff");
  } else {
    dot(c,...bob,16,gradient);
  }
  if (view==="forces") forces(c,bob,vectorSize);
  c.font = "600 15px system-ui";
  c.fillText("θ = " + (theta/rad).toFixed(1) + "°  ·  " + theta.toFixed(3) + " rad",0,h-56);
}

// All three views use the same labelled axes and coordinate mapping.
function plot(id,xLabel,yLabel,xMin,xMax,yMin,yMax) {
  const {c,w,h} = surface(id);
  const x = value => 51 + (w-64)*(value-xMin)/(xMax-xMin);
  const y = value => h-32 - (h-55)*(value-yMin)/(yMax-yMin);
  c.textAlign = "left";
  c.fillText(yLabel,4,13);
  c.textAlign = "center";
  c.fillText(xLabel,w/2+19,h-1);
  for (let i=0;i<=4;i++) {
    const u = xMin + (xMax-xMin)*i/4;
    const v = yMin + (yMax-yMin)*i/4;
    stroke(c,[[x(u),23],[x(u),h-32]],"#d6dfdb");
    stroke(c,[[51,y(v)],[w-13,y(v)]], i===0 || v===0 ? "#839e99" : "#d6dfdb");
    c.textAlign = i===4 ? "right" : "center";
    c.fillText(String(+u.toFixed(xMax-xMin < .1 ? 4 : 2)),x(u),h-16);
    c.textAlign = "right";
    const tick = yMax < .01 && v !== 0 ? v.toExponential(1) : String(+v.toFixed(yMax<.1 ? 4 : 2));
    c.fillText(tick,44,y(v)+4,43);
  }
  function curve(fn,color,dashed=false) {
    const points = Array.from({length:401},(_,i)=>{
      const u = xMin+(xMax-xMin)*i/400;
      return [x(u),y(fn(u))];
    });
    stroke(c,points,color,dashed?2:2.6,dashed);
  }
  return {c,x,y,curve};
}

function draw() {
  const theta = angleAt(elapsed);
  scene(theta);
  get("time").textContent = elapsed.toFixed(2)+" s";
  lesson(theta);
  if (view!=="shm") return;
  const limit = Math.max(Math.abs(amplitude),.02);
  const start = Math.max(0,elapsed-1.75*period);
  const wave = plot("wave","t / s","θ / rad",start,start+2*period,-limit,limit);
  wave.curve(angleAt,teal);
  wave.curve(t=>amplitude*Math.cos(omega*t),rust,true);
  stroke(wave.c,[[wave.x(elapsed),23],[wave.x(elapsed),133]],ink,1,true);
  dot(wave.c,wave.x(elapsed),wave.y(theta),5,ink);
  if (get("analysis").selectedIndex===1) {
    const xmax = lengthM*limit, ymax = gravity*limit;
    const graph = plot("line","Arc displacement x / m","Tangential a / m s⁻²",-xmax,xmax,-ymax,ymax);
    graph.curve(x=>-gravity*x/lengthM,rust,true);
    graph.curve(x=>-gravity*Math.sin(x/lengthM),teal);
    dot(graph.c,graph.x(lengthM*theta),graph.y(-gravity*Math.sin(theta)),5,ink);
  }
}

function analysis() {
  if (view!=="shm") return;
  if (get("analysis").selectedIndex===1) {
    get("fit").textContent = 'SHM: a = −ω²x = −'+(gravity/lengthM).toFixed(3)+' x';
    get("guide").textContent = "x = Lθ. Compare the pendulum’s acceleration with the dashed SHM line. Where does sin θ ≈ θ work best?";
    return;
  }
  const slope = period ** 2 / lengthM;
  const graph = plot("line","Length L / m","T² / s²",0,2,0,2*slope);
  graph.curve(l=>slope*l,teal);
  for (const l of [.25,.5,.75,1,1.25,1.5,1.75,2]) {
    dot(graph.c,graph.x(l),graph.y(slope*l),3,teal);
  }
  dot(graph.c,graph.x(lengthM),graph.y(period**2),5,rust);
  get("fit").textContent = 'Gradient = '+slope.toFixed(3)+' s²/m · 4π²/gradient = '+(4*Math.PI**2/slope).toFixed(2)+' m/s²';
  get("guide").textContent = "Model predictions at fixed release angle and gravity. Orange marks your length. For small angles, T² ≈ (4π²/g)L. Increase the angle and compare the estimated g with the slider.";
}

function setRunning(value) {
  running = value;
  get("play").textContent = running ? "Pause" : elapsed ? "Resume" : "Release";
  previous = performance.now();
}

function reset() {
  elapsed = 0;
  setRunning(false);
  calculate();
  updateLesson();
  get("degrees").textContent = get("angle").value+"°";
  get("meters").textContent = lengthM.toFixed(2)+" m";
  get("gravityValue").textContent = gravity.toFixed(2)+" m/s²";
  get("equation").textContent = "SHM: θ(t) ≈ "+amplitude.toFixed(4)+" cos("+omega.toFixed(3)+" t) rad";
  get("period").textContent = "T₀ = 2π√(L/g) = "+shmPeriod.toFixed(3)+" s · f₀ = "+(1/shmPeriod).toFixed(3)+" Hz";
  get("comparison").textContent = amplitude ?
    "Pendulum period "+period.toFixed(3)+" s · "+percent((period/shmPeriod-1)*100)+" longer than T₀." :
    "At equilibrium there is no oscillation. The plots show the small-angle limit.";
  analysis();
  draw();
}

get("play").onclick = ()=>setRunning(!running);
get("reset").onclick = reset;
get("analysis").onchange = ()=>{ analysis(); draw(); };
for (const id of ["angle","length","gravity"]) get(id).oninput = reset;
for (const [id,value] of [["earth",981],["moon",162]]) {
  get(id).onclick = ()=>{ get("gravity").value = value; reset(); };
}
const apparatus = get("scene");
function drag(event) {
  if (!dragging) return;
  const rect = apparatus.getBoundingClientRect();
  const angle = Math.atan2(event.clientX-rect.left-rect.width/2, event.clientY-rect.top-pivotY);
  get("angle").value = Math.round(angle/rad);
  reset();
}
apparatus.onpointerdown = event=>{
  if (!event.isPrimary) return;
  apparatus.setPointerCapture(event.pointerId);
  dragging = true;
  drag(event);
};
apparatus.onpointermove = event=>{ if (event.isPrimary) drag(event); };
apparatus.onpointerup = event=>{
  if (!event.isPrimary || !dragging) return;
  dragging = false;
  setRunning(true);
};
apparatus.onpointercancel = ()=>{ dragging = false; };
function frame(now) {
  if (running) {
    elapsed += Math.max(0,now-previous)/1000 * (get("slow").checked ? .25 : 1);
    draw();
  }
  previous = now;
  requestAnimationFrame(frame);
}
window.onresize = ()=>{ analysis(); draw(); };
setupLessons();
reset();
requestAnimationFrame(frame);
