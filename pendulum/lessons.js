"use strict";
let view = "overview";
let mass = .5;
const letters = "ABCDEFG";
const blue = "#2164ca", red = "#c44437";
const number = value => Number(value.toPrecision(4)).toString();
const pretty = value => Math.abs(value) < 1e-9 ? "0" : number(value);
const signed = (value,places) => Number(value.toFixed(places)).toFixed(places);
const percent = value => value > 0 && value < .01 ? value.toPrecision(2)+"%" : value.toFixed(2)+"%";
const quarterNames = ["0","T/4","T/2","3T/4","T"];
const phaseNames = ["0","π/2","π","3π/2","2π"];
const hints = {
  studio:"Each turning point produces a beat. One oscillation takes two beat intervals, so tempo in beats per minute is 120/T when T is in seconds. Try a release of 5° on Earth first. Compare with the Moon. A target may be outside the length range at your chosen gravity. The dial shows progress between extremes, not the string angle. Tests run at normal speed and save automatically.",
  overview:"Drag the brass bob and release it. Type a value beside a slider for precise control. Use Record trial to save the current simulation values. Gold rings show saved trials at this gravity and angular amplitude. Drag along a time graph to pause at an instant. Expand any graph with ⛶. The dashed T² line is the small-angle prediction. The solid line uses your release angle. Choose a length on the lower graph to change L. For small angles, T² ≈ (4π²/g)L. For a fixed release angle the exact slope is 4π²C²/g, where C = T/T₀ depends only on the release angle. The corrected g uses the model predictions for an ideal pendulum.",
  forces:"Only tension and weight act on the bob. Wₜ and Wᵣ resolve the weight. At the bottom the tangential acceleration vanishes while the acceleration toward the pivot is v²/L. Force arrows are scaled to the weight. The optional aₜ arrow is offset from the force vectors and has its own scale.",
  shm:"The pendulum starts from rest. Compare the exact equation θ″ = −(g/L) sin θ with the SHM model θ″ = −ω₀²θ. Here ω₀ = √(g/L). A red arrow shows the restoring acceleration.",
  motion:"A is the right turning point, D is equilibrium and G is the left turning point. These marks are equally spaced along the arc. The bob travels faster near D, so the time gaps vary.",
  phase:"Time t at the top always counts from release. Choose a different cycle origin to measure phase from the rightward crossing of equilibrium. For small oscillations this changes the reference curve from a cosine to a sine.",
  energy:"The coloured band shows the energy split at each position along the arc. Blue represents gravitational potential energy, red represents kinetic energy and the dark marker follows the bob."
};

function stateAt(t) {
  const {theta,v} = motionAt(t);
  const height = 2*lengthM*Math.sin(theta/2)**2;
  const potential = mass*gravity*height;
  const kinetic = mass*v*v/2;
  const inward = v*v/lengthM;
  return {theta, height, v, x:lengthM*theta, a:-gravity*Math.sin(theta),
    inward, tension:mass*(gravity*Math.cos(theta)+inward), potential, kinetic, total:potential+kinetic};
}

function angleRow(row,theta,selectable=false) {
  const gap = theta ? Math.abs(1-Math.sin(theta)/theta)*100 : 0;
  const cells = [signed(theta/rad,1)+"°",signed(theta,4),signed(Math.sin(theta),4),percent(gap)];
  cells.forEach((value,i) => (row.cells[i] || row.insertCell()).textContent = value);
  if (selectable) {
    const button = document.createElement("button");
    button.textContent = Math.round(theta/rad)+"°";
    button.onclick = ()=>setAngle(Math.round(theta/rad));
    row.cells[0].replaceChildren(button);
  }
}

function seek(t, frozenStart=null) {
  if (testing) resetStudio();
  waveStart=frozenStart;
  elapsed = t;
  setRunning(false);
  draw();
}

function phaseOrigin() {
  if (view!=="phase" || !get("origin").selectedIndex || !amplitude) return 0;
  return amplitude>0 ? .75*period : .25*period;
}

function cycleTime() {
  const delta = elapsed-phaseOrigin();
  const t = delta%period;
  if (Math.abs(t)<1e-10 || Math.abs(Math.abs(t)-period)<1e-10) return delta>0 ? period : 0;
  return t<0 ? t+period : t;
}

// Equal spacing on the arc requires unequal time intervals.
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
  const direction = get("direction").selectedIndex;
  const towardRight = direction===2 ? angleAt(elapsed)<0 : direction===1;
  const returning = towardRight === (amplitude>0);
  seek(positionTime(index,returning));
}

let landmarks=[];
function drawLandmarks(graph,key,color,t) {
  const {c,x,y,w,top,bottom} = graph;
  const large = w>680;
  const font = large ? 14 : 11;
  for (const point of landmarks) {
    const px=x(point.t), py=y(point.state[key]);
    const selected = Math.abs(t-point.t)<.004*period;
    dot(c,px,py,selected ? 5 : 3,selected ? color : ink);
    if (w<340 && point.index%3 && !selected) continue;
    const sign = py<top+15 ? 1 : py>bottom-15 ? -1 : point.index<3 ? -1 : 1;
    label(c,letters[point.index],px,py+sign*(large?17:11),selected?color:ink,font);
  }
}

function cyclePlot(id,title,min,max,t,series) {
  const offset = phaseOrigin();
  const graph = plot(id,offset ? "τ / s" : "t / s",title,0,period,min,max);
  for (const [key,color,dashed] of series) {
    graph.curve(time=>stateAt(time+offset)[key],color,dashed);
  }
  const {c,x,y} = graph;
  if (amplitude && view==="motion") drawLandmarks(graph,series[0][0],series[0][1],t);
  if (amplitude && view==="phase") {
    for (let i=0;i<=4;i++) {
      const moment = i*period/4;
      const px=x(moment), py=y(stateAt(moment+offset).x);
      const color = [teal,red,ink,"#773da3",teal][i];
      dot(c,px,py,4.5,color);
      label(c,phaseNames[i],px,py+(py<graph.top+23?18:-16),color);
    }
  }
  const state = stateAt(t+offset);
  series.forEach(([key,color],index)=>graph.marker(t,state[key],color,index===0));
}

function motionGraphs(t) {
  const span = Math.max(Math.abs(amplitude),.001);
  const extent = lengthM*span;
  cyclePlot("positionPlot","Displacement x / m",-extent,extent,t,[["x",red]]);
  if (get("quantity").selectedIndex===0) {
    const speed = Math.sqrt(4*gravity*lengthM)*Math.sin(span/2);
    cyclePlot("motionPlot","Velocity v / m s⁻¹",-speed,speed,t,[["v",blue]]);
  } else {
    const acc = gravity*Math.sin(span);
    cyclePlot("motionPlot","Tangential a / m s⁻²",-acc,acc,t,[["a",teal]]);
  }
}

function paintRange(id) {
  const input=get(id);
  input.style.setProperty("--fill",100*(input.value-input.min)/(input.max-input.min)+"%");
}
function lesson(state) {
  const {theta,x,v,a,height,kinetic,potential,total,inward,tension} = state;
  const t = cycleTime();
  const phase = (360*t/period).toFixed(1)+"°";
  if (get("zoom").open) {
    const id = get("zoomContent").querySelector("canvas").id;
    let readout = "θ = "+signed(theta/rad,1)+"° · x = "+pretty(x)+" m · v = "+pretty(v)+" m/s · aₜ = "+pretty(a)+" m/s²";
    if (id==="energyPlot") readout="Blue Eₚ = "+pretty(potential)+" J · Red Eₖ = "+pretty(kinetic)+" J · Total = "+pretty(total)+" J";
    if (id==="ol" || (id==="line" && get("analysis").selectedIndex===0)) readout="L = "+lengthM.toFixed(2)+" m · "+(amplitude?"T² = ":"At rest · T₀² limit = ")+pretty(period**2)+" s² · Slope = "+pretty(period**2/lengthM)+" s²/m";
    if (id==="phasePlot") readout="Phase "+(amplitude ? phase : "—")+" · "+readout;
    get("zoomValue").textContent = readout;
  }
  const periodText = amplitude ? period.toFixed(3)+" s" : "—";
  const frequencyText = amplitude ? number(1/period)+" Hz" : "—";
  get("cycle").value = Math.round(t/period*1000);
  paintRange("cycle");
  get("cycleValue").textContent = amplitude ? t.toFixed(3)+" / "+periodText : "At rest";
  for (const [i,button] of [...get("stops").children].entries()) {
    button.classList.toggle("active",Boolean(amplitude) && Math.abs(t/period-i/4)<.005);
  }
  get("cycle").setAttribute("aria-valuetext",get("cycleValue").textContent);
  if (view==="studio") updateStudio(theta);
  if (view==="overview") {
    const cue=amplitude?(running?"Drag the wave to pause":elapsed?"Drag to change angle":"Drag the bob to start"):"Drag away from 0°";
    if (get("sceneNote").textContent!==cue) get("sceneNote").textContent=cue;
    get("ot").textContent = periodText;
    get("of").textContent = frequencyText;
    get("oforce").textContent = pretty(tension)+" N";
    get("oe").textContent = pretty(total)+" J";
    get("overviewPhase").textContent = amplitude ? "Phase "+phase : "At rest";
    get("overviewEquation").textContent = "x = Lθ = "+pretty(x)+" m   ·   aₜ = −g sin θ = "+pretty(a)+" m/s²";
    const extent = lengthM*Math.max(Math.abs(amplitude),.001);
    cyclePlot("ox","x / m",-extent,extent,t,[["x",blue]]);
  } else if (view==="forces") {
    get("ft").textContent = pretty(tension)+" N";
    get("mg").textContent = pretty(mass*gravity)+" N";
    get("tan").textContent = pretty(mass*a)+" N";
    get("rad").textContent = pretty(-mass*gravity*Math.cos(theta))+" N";
    get("acc").textContent = pretty(a)+" m/s²";
    get("inward").textContent = "Inward aᵣ = "+pretty(inward)+" m/s² · Net inward force = "+pretty(mass*inward)+" N";
    angleRow(get("currentAngle"),theta);
  } else if (view==="shm") {
    get("actualA").textContent = pretty(a)+" m/s²";
    get("modelA").textContent = pretty(-omega*omega*x)+" m/s²";
    get("frequency").textContent = number(omega)+" rad/s";
  } else if (view==="motion") {
    const index = amplitude ? 3-3*theta/Math.abs(amplitude) : 3;
    [...get("points").children].forEach((button,i)=>{
      button.setAttribute("aria-pressed",Math.abs(index-i)<.01);
    });
    const atRest = Math.abs(v)<1e-8;
    const direction = get("direction");
    direction.disabled = atRest;
    direction.selectedIndex = atRest ? 2 : Number(v>0);
    get("mx").textContent = pretty(x)+" m";
    get("mv").textContent = pretty(v)+" m/s";
    get("ma").textContent = pretty(a)+" m/s²";
    motionGraphs(t);
    let note = "At the same position on the return trip, velocity reverses and tangential acceleration stays the same.";
    if (atRest) note = "Turning point · v = 0. Restoring acceleration is greatest in magnitude. Next motion is toward "+(x>0?"G.":"A.");
    if (Math.abs(x)<1e-9) note = "D · Maximum speed. Tangential acceleration is zero. Inward acceleration is "+pretty(inward)+" m/s².";
    get("motionNote").textContent = amplitude ? note : "At rest. Choose a non-zero release angle.";
  } else if (view==="phase") {
    const extent = lengthM*Math.max(Math.abs(amplitude),.001);
    get("smallPeriod").textContent = shmPeriod.toFixed(3)+" s";
    get("actualPeriod").textContent = periodText;
    get("actualFrequency").textContent = frequencyText;
    get("phaseValues").textContent = amplitude ? "Cycle phase "+phase+" · θ = "+signed(theta/rad,1)+"°" : "At rest · No cycle";
    cyclePlot("phasePlot","Arc displacement x / m",-extent,extent,t,[["x",blue]]);
    [...get("quarters").rows].forEach((row,i)=>{
      row.classList.toggle("active",Boolean(amplitude) && Math.abs(t/period-i/4)<.005);
    });
  }
  if (view==="energy") {
    const limit = 2*mass*gravity*lengthM*Math.sin(amplitude/2)**2;
    cyclePlot("energyPlot","E / J",0,limit*1.1 || 1,t,[["potential",blue],["kinetic",red],["total",teal,true]]);
    for (const [id,meter,value] of [["potential","ep",potential],["kinetic","ek",kinetic],["total","et",total]]) {
      get(id).textContent = pretty(value)+" J";
      get(meter).value = limit ? value/limit : 0;
    }
    get("energyValues").textContent = "h = "+pretty(height)+" m · v = "+pretty(v)+" m/s · T = "+periodText;
    get("energyNote").textContent = total ? (100*potential/total).toFixed(1)+"% potential · "+(100*kinetic/total).toFixed(1)+"% kinetic" : "At rest at the lowest point.";
  }
}

function updatePhase() {
  const offset = phaseOrigin();
  get("cycleLabel").textContent = offset ? "From crossing τ" : "Cycle time";
  get("phaseAxis").textContent = offset ? "τ / s" : "t / s";
  const model = offset ? "x ≈ A sin(ω₀τ) from the rightward crossing" : "x ≈ x₀ cos(ω₀t) from release";
  get("phaseEquation").textContent = amplitude ? "Small angles only · "+model : "Choose a non-zero release angle.";
  [...get("quarters").rows].forEach((row,i)=>{
    const state = stateAt(offset+i*period/4);
    row.cells[0].firstChild.disabled = !amplitude;
    row.cells[1].textContent = amplitude ? phaseNames[i]+" · "+90*i+"°" : "—";
    row.cells[2].textContent = amplitude ? (i*period/4).toFixed(3) : "—";
    row.cells[3].textContent = pretty(state.x);
    row.cells[4].textContent = Math.abs(state.v)<1e-9 ? "Rest" : state.v>0 ? "Right →" : "← Left";
  });
}

function updateLesson() {
  paintRange("mass");
  get("kg").value=mass.toFixed(2);
  get("cycle").disabled = get("origin").disabled = get("direction").disabled = !amplitude;
  for (const button of document.querySelectorAll("#points button,#energyStops button,#stops button")) button.disabled = !amplitude;
  landmarks = [];
  if (amplitude) {
    for (let i=0;i<7;i++) {
      const time=positionTime(i,false);
      for (const t of time===period/2 ? [time] : [time,period-time]) {
        landmarks.push({index:i,t,state:stateAt(t)});
      }
    }
  }
  updatePhase();
}

function setAngle(value) {
  get("angle").value = value;
  reset();
}

function showView(next) {
  if (next===view) return;
  if (view==="studio") {
    if (testing) setRunning(false);
    resetStudio();
    get("slow").checked=slowBeforeTest;
    get("slow").disabled=false;
  }
  if (next==="studio") {
    setRunning(false);
    slowBeforeTest=get("slow").checked;
    get("slow").checked=false;
    get("slow").disabled=true;
    chooseTempo(goal);
  }
  view=next;
  waveStart=null;
  get("sceneNote").hidden = !get("guides").checked && view!=="forces";
  for (const item of document.querySelectorAll("[data-view]")) {
    item.setAttribute("aria-pressed",item.dataset.view===view);
    get(item.dataset.view).hidden = item.dataset.view!==view;
  }
  get("showForces").hidden = view!=="overview";
  document.querySelector(".drawing").classList.toggle("annotated",view==="forces" || view==="motion" || view==="energy");
  const notes = {
    studio:"Two beats per cycle",
    overview:"Drag the bob to start",
    forces:"Wₜ and Wᵣ resolve W",
    shm:"Red arrow · restoring aₜ",
    motion:"G left · D center · A right",
    phase:"θ measures tilt",
    energy:"Blue Eₚ · Red Eₖ"
  };
  get("sceneNote").textContent=notes[view];
  updatePhase();
  analysis();
  draw();
}

function setupLessons() {
  for (const deg of [5,10,20,30,45,60]) angleRow(get("angles").insertRow(),deg*rad,true);
  [...letters].forEach((letter,index)=>{
    const button = document.createElement("button");
    button.textContent = letter;
    button.onclick = ()=>goToPosition(index);
    get("points").append(button);
  });
  quarterNames.forEach((name,i)=>{
    const button = document.createElement("button");
    button.textContent = name;
    const row = get("quarters").insertRow();
    for (let j=0;j<5;j++) row.insertCell();
    const stop = button.cloneNode(true);
    stop.onclick = button.onclick = ()=>seek(phaseOrigin()+period*i/4);
    row.cells[0].append(button);
    get("stops").append(stop);
  });
  get("direction").onchange = ()=>seek(period-elapsed%period);
  get("quantity").onchange = ()=>{
    const canvas = get("motionPlot");
    const name = get("quantity").selectedIndex ? "Tangential acceleration versus time" : "Tangential velocity versus time";
    canvas.setAttribute("aria-label",name);
    const expand = canvas.nextElementSibling;
    expand.title = "Enlarge "+name;
    expand.setAttribute("aria-label",expand.title);
    draw();
  };
  get("origin").onchange = ()=>{ updatePhase(); seek(phaseOrigin()); };
  get("cycle").oninput = ()=>seek(phaseOrigin()+period*get("cycle").value/1000);
  get("mass").oninput = ()=>{
    mass = get("mass").value/100;
    if (view==="studio") {
      if (testing) setRunning(false);
      resetStudio();
    }
    get("mass").setAttribute("aria-valuetext",mass.toFixed(2)+" kg");
    paintRange("mass");
    get("kg").value=mass.toFixed(2);
    draw();
  };
  get("labMode").onclick = ()=>{
    const diagram = document.querySelector(".drawing").classList.toggle("diagram");
    get("labMode").lastElementChild.textContent = diagram ? "Lab" : "Diagram";
    get("labMode").setAttribute("aria-pressed",diagram);
    draw();
  };
  function refreshOverlays() {
    get("sceneNote").hidden = !get("guides").checked && view!=="forces";
    draw();
  }
  for (const toggle of document.querySelectorAll(".vectors input,#vectorsOn,#guides")) toggle.onchange=refreshOverlays;
  for (const button of document.querySelectorAll("[data-angle]")) button.onclick=()=>setAngle(button.dataset.angle);
  for (const button of document.querySelectorAll("[data-view]")) button.onclick=()=>showView(button.dataset.view);
  for (const button of document.querySelectorAll("[data-go]")) button.onclick=()=>showView(button.dataset.go);
  [...get("energyStops").children].forEach((button,i)=>button.onclick=()=>seek(positionTime(6-i*3,false)));
}
