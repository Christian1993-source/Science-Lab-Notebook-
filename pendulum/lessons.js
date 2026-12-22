"use strict";
let view = "shm";
let mass = .5;
const letters = "ABCDEFG";
const blue = "#2258ac", red = "#b33627";
const number = value => Number(value.toPrecision(4)).toString();
const pretty = value => Math.abs(value) < 1e-10 ? "0" : number(value);
const percent = value => value > 0 && value < .01 ? value.toPrecision(2)+"%" : value.toFixed(2)+"%";

// Use energy conservation for speed, and the half-cycle for its sign.
function stateAt(t) {
  const theta = angleAt(t);
  const height = lengthM * (1 - Math.cos(theta));
  const top = lengthM * (1 - Math.cos(amplitude));
  const speed = Math.sqrt(2 * gravity * Math.max(0, top - height));
  const direction = t % period < period/2 ? -1 : 1;
  const v = direction * Math.sign(amplitude) * speed;
  return {theta, height, v, x:lengthM*theta, a:-gravity*Math.sin(theta),
    potential:mass*gravity*height, kinetic:mass*v*v/2, total:mass*gravity*top};
}

function arrow(c, origin, dx, dy, color, dashed=false) {
  const size = Math.hypot(dx,dy);
  if (size < .2) return;
  const tip = [origin[0]+dx,origin[1]+dy];
  const head = Math.min(9,size*.5);
  const angle = Math.atan2(dy,dx);
  const wing = offset => [tip[0]-head*Math.cos(angle+offset),tip[1]-head*Math.sin(angle+offset)];
  stroke(c,[origin,tip],color,dashed ? 2.5 : 3,dashed);
  stroke(c,[wing(-.48),tip,wing(.48)],color,2.5);
}

function forces(c,bob,scale) {
  const {theta,v,a} = stateAt(elapsed);
  const sin = Math.sin(theta), cos = Math.cos(theta);
  const tension = mass*(gravity*cos + v*v/lengthM);
  const weight = mass*gravity;
  // At the bottom v² = 2gL(1 − cos θ₀), so tension is maximal.
  const unit = scale / (weight*(3-2*Math.cos(amplitude)));
  if (get("weight").checked) arrow(c,bob,0,weight*unit,red);
  if (get("tension").checked) arrow(c,bob,-sin*tension*unit,-cos*tension*unit,blue);
  if (get("radial").checked) arrow(c,bob,sin*cos*weight*unit,cos*cos*weight*unit,"#7a409b",true);
  if (get("tangent").checked) arrow(c,bob,-sin*cos*weight*unit,sin*sin*weight*unit,"#a55b04",true);
  if (get("restore").checked) arrow(c,bob,-sin*cos*scale,sin*sin*scale,teal);
  get("ft").textContent = pretty(tension)+" N";
  get("mg").textContent = pretty(weight)+" N";
  get("tan").textContent = pretty(mass*a)+" N";
  get("rad").textContent = pretty(-weight*cos)+" N";
  get("acc").textContent = pretty(a)+" m/s²";
  angleRow(get("currentAngle"),theta);
}

function angleRow(row,theta) {
  const gap = theta ? Math.abs(1-Math.sin(theta)/theta)*100 : 0;
  const cells = [(theta/rad).toFixed(1)+"°",theta.toFixed(4),Math.sin(theta).toFixed(4),percent(gap)];
  cells.forEach((value,i) => (row.cells[i] || row.insertCell()).textContent = value);
}

function seek(t) {
  elapsed = t;
  setRunning(false);
  draw();
}

// Positions are equally spaced along the arc, not in time.
function positionTime(index,returning) {
  if (!amplitude) return 0;
  const fraction = amplitude > 0 ? index/6 : 1-index/6;
  if (index===3) return returning ? 3*period/4 : period/4;
  if (index===0 || index===6) return fraction*period/2;
  const target = 1-2*fraction;
  let low = 0, high = period/2;
  for (let step=0;step<36;step++) {
    const mid = (low+high)/2;
    if (angleAt(mid)/amplitude > target) low=mid;
    else high=mid;
  }
  return returning ? period-high : high;
}

function goToPosition(index) {
  const returning = (get("direction").selectedIndex===1) === (amplitude>0);
  seek(positionTime(index,returning));
}

function cyclePlot(id,label,min,max,t,series) {
  const graph = plot(id,"t / s",label,0,period,min,max);
  for (const [key,color,dashed] of series) {
    graph.curve(time=>stateAt(time)[key],color,dashed);
  }
  const cursor = graph.x(t);
  stroke(graph.c,[[cursor,graph.y(min)],[cursor,graph.y(max)]],ink,1,true);
  if (view==="motion" && amplitude) {
    const index = 3-3*angleAt(t)/Math.abs(amplitude);
    if (Math.abs(index-Math.round(index))<.01) {
      graph.c.textAlign="center";
      const pointY = graph.y(stateAt(t)[series[0][0]]);
      graph.c.fillText(letters[Math.round(index)],cursor,pointY < 40 ? pointY+19 : pointY-9);
    }
  }
  const state = stateAt(t);
  for (const [key,color] of series) dot(graph.c,cursor,graph.y(state[key]),4,color);
}

function lesson(theta) {
  const t = elapsed && elapsed%period===0 ? period : elapsed%period;
  const {x,v,a,height,kinetic,potential,total} = stateAt(t);
  const span = Math.max(Math.abs(amplitude),.001);
  const extent = lengthM*span;
  const velocity = Math.sqrt(2*gravity*lengthM*(1-Math.cos(span)));
  const acceleration = gravity*Math.sin(span);
  get("cycle").value = Math.round(t/period*1000);
  get("cycleValue").textContent = amplitude ? t.toFixed(3)+" / "+period.toFixed(3)+" s" : "At rest";
  if (view==="shm") {
    get("instant").textContent = "x = "+pretty(x)+" m · ω₀ = "+number(omega)+" rad/s · a = "+pretty(a)+" m/s² · SHM at this x: "+pretty(-omega*omega*x)+" m/s²";
  } else if (view==="motion") {
    const index = amplitude ? 3-3*theta/Math.abs(amplitude) : 3;
    [...get("points").children].forEach((button,i)=>{
      button.setAttribute("aria-pressed",Math.abs(index-i)<.01);
    });
    if (Math.abs(v)>1e-8) get("direction").selectedIndex = v>0 ? 1 : 0;
    get("motionValues").textContent = "x = "+pretty(x)+" m · v = "+pretty(v)+" m/s · a = "+pretty(a)+" m/s²";
    cyclePlot("positionPlot","Displacement x / m",-extent,extent,t,[["x",teal]]);
    cyclePlot("velocityPlot","Velocity v / m s⁻¹",-velocity,velocity,t,[["v",blue]]);
    cyclePlot("accelerationPlot","Tangential a / m s⁻²",-acceleration,acceleration,t,[["a",red]]);
  } else if (view==="phase") {
    get("phaseValues").textContent = amplitude ?
      "T = "+period.toFixed(3)+" s · f = "+number(1/period)+" Hz · Phase = "+(360*t/period).toFixed(1)+"° · T₀ = "+shmPeriod.toFixed(3)+" s" :
      "At rest. Select a non-zero release angle to measure a cycle.";
    cyclePlot("phasePlot","Displacement x / m",-extent,extent,t,[["x",teal]]);
    [...get("quarters").rows].forEach((row,i)=>{
      row.classList.toggle("active",Boolean(amplitude) && Math.abs(t/period-i/4)<.005);
    });
  } else if (view==="energy") {
    for (const [id,meter,value] of [["potential","ep",potential],["kinetic","ek",kinetic],["total","et",total]]) {
      get(id).textContent = pretty(value)+" J";
      get(meter).value = total ? value/total : 0;
    }
    cyclePlot("energyPlot","Energy E / J",0,total*1.1 || 1,t,[["potential",blue],["kinetic",red],["total",teal,true]]);
    get("energyValues").textContent = "h = L(1 − cos θ) = "+pretty(height)+" m · v = "+pretty(v)+" m/s · "+(amplitude ? "T = "+period.toFixed(3)+" s" : "At rest");
  }
}

function updateLesson() {
  get("kg").textContent = mass.toFixed(2)+" kg";
  get("cycle").disabled = !amplitude;
  get("quarters").replaceChildren();
  ["0","T/4","T/2","3T/4","T"].forEach((label,i)=>{
    const row = get("quarters").insertRow();
    const button = document.createElement("button");
    button.textContent = label;
    button.disabled = !amplitude;
    button.onclick = ()=>seek(period*i/4);
    row.insertCell().append(button);
    row.insertCell().textContent = ["0","π/2","π","3π/2","2π"][i]+" · "+90*i+"°";
    row.insertCell().textContent = amplitude ? (i*period/4).toFixed(3) : "—";
    row.insertCell().textContent = pretty(lengthM*angleAt(i*period/4));
  });
  for (const button of get("points").children) button.disabled = !amplitude;
}

function setupLessons() {
  for (const deg of [5,10,20,30,45,60]) angleRow(get("angles").insertRow(),deg*rad);
  [...letters].forEach((letter,index)=>{
    const button = document.createElement("button");
    button.textContent = letter;
    button.onclick = ()=>goToPosition(index);
    get("points").append(button);
  });
  get("direction").onchange = ()=>{
    const index = [...get("points").children].findIndex(button=>button.getAttribute("aria-pressed")==="true");
    if (index>=0) goToPosition(index);
    else seek(period-elapsed%period);
  };
  get("cycle").oninput = ()=>seek(period*get("cycle").value/1000);
  get("mass").oninput = ()=>{
    mass = get("mass").value/100;
    get("kg").textContent = mass.toFixed(2)+" kg";
    draw();
  };
  for (const toggle of document.querySelectorAll(".vectors input")) toggle.onchange=draw;
  const buttons = document.querySelectorAll("[data-view]");
  for (const button of buttons) button.onclick = ()=>{
    view = button.dataset.view;
    for (const item of buttons) {
      item.setAttribute("aria-pressed",item===button);
      get(item.dataset.view).hidden = item!==button;
    }
    get("seek").hidden = view==="shm";
    if (view==="shm") analysis();
    draw();
  };
}
