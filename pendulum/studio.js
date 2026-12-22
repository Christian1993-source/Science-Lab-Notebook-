"use strict";

// Shared line icons. Keep visible text on the controls independent of the SVG.
const icons = {
  back:"M19 12H5m7-7-7 7 7 7",
  help:"M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0M9 9a3 3 0 1 1 5 2.25Q12 12.5 12 14m0 3v.1",
  book:"M6 3h14v18H6a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2m2 0v18m4-13h4m-4 4h4",
  expand:"M3 9V3h6m6 0h6v6m0 6v6h-6m-6 0H3v-6",
  exit:"M9 3v6H3m18 0h-6V3m0 18v-6h6m-18 0h6v6",
  orbit:"M6 3h12m-6 0 5.5 11M20 17a3 3 0 1 1-6 0 3 3 0 1 1 6 0M3 14q3 5 8 5M12 7v1m0 4v1",
  force:"M4 20V3m-3 4 3-4 3 4m-3 13h17m-4-3 4 3-4 3M4 20 19 5m-6 0h6v6",
  wave:"M2 12C6-3 8-3 12 12s6 15 10 0",
  motion:"M3 12h5M5 7h5m-5 10h5m12-5a5 5 0 1 1-10 0 5 5 0 1 1 10 0",
  time:"M20.5 13.5a8.5 8.5 0 1 1-17 0 8.5 8.5 0 1 1 17 0M10 2h4m-2 0v3m6 2 2-2m-8 8.5 3-4",
  bolt:"M14 2 4 14h7l-1 8 10-12h-7z",
  music:"M9 17V5l12-3v13M9 17a3.5 3 0 1 1-7 0 3.5 3 0 1 1 7 0m12-2a3.5 3 0 1 1-7 0 3.5 3 0 1 1 7 0M9 9l12-3",
  play:"M6 3 21 12 6 21Z", pause:"M6 4h3v16H6zM15 4h3v16h-3z",
  reset:"M3 10a9 9 0 1 1 1 7M3 4v6h6",
  cycle:"M3 10a9 9 0 0 1 17-3l1 3m0-6v6h-6m6 4a9 9 0 0 1-17 3l-1-3m0 6v-6h6",
  step:"M5 4v16l11-8zM20 4v16",
  diagram:"M3 3h18v18H3zM9 3v18m6-18v18M3 9h18M3 15h18",
  tune:"M3 6h4m4 0h10M3 18h10m4 0h4M11 6a2 2 0 1 1-4 0 2 2 0 1 1 4 0m6 12a2 2 0 1 1-4 0 2 2 0 1 1 4 0",
  earth:"M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0M2 12h20M12 2q-9 10 0 20 9-10 0-20",
  moon:"M21 14A10 10 0 0 1 10 2a10 10 0 1 0 11 12Z",
  mars:"M22 12a10 10 0 1 1-20 0 10 10 0 1 1 20 0M3 8q6-3 9 0t9 0M5 17q4-3 7-1t8 1m-4-5h1",
  line:"M3 3v18h18M6 16 20 4m-8 5-1 1m6-5 1 1",
  plus:"M3 12h18M12 3v18", check:"M3 12 9 18 21 5"
};
function icon(node,name) {
  if (node.dataset.icon===name && node.firstChild) return;
  node.dataset.icon=name;
  node.setAttribute("aria-hidden","true");
  node.innerHTML='<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="'+icons[name]+'"/></svg>';
}

const trials = [];
function matchingTrials() {
  return trials.filter(row=>row.g===gravity && Math.abs(row.angle)===Math.abs(+get("angle").value));
}

function captureTrial(target=null) {
  if (!amplitude) return;
  trials.push({L:lengthM, angle:+get("angle").value, g:gravity, m:mass, T:period, target});
  get("trialCount").textContent=trials.length;
  if (target===null) {
    const button=get("record");
    const title=button.lastChild;
    clearTimeout(captureTrial.timeout);
    title.textContent="Saved · "+trials.length;
    icon(button.firstChild,"check");
    captureTrial.timeout=setTimeout(()=>{
      title.textContent="Record trial";
      icon(button.firstChild,"plus");
    },1300);
  }
  analysis();
}

function fillLog() {
  get("rows").replaceChildren();
  trials.forEach(({L,angle,g,m,T,target},i)=>{
    const tr=get("rows").insertRow();
    tr.insertCell().textContent=i+1;
    const button=document.createElement("button");
    button.textContent=L.toFixed(2);
    button.title="Restore trial "+(i+1);
    button.onclick=()=>{
      get("trialLog").close();
      setConditions(angle,L,g,m);
      if (target) chooseTempo(target);
      showView(target?"studio":"overview");
    };
    tr.insertCell().append(button);
    for (const value of [angle,g.toFixed(2),m.toFixed(2),T.toFixed(4),(T*T).toFixed(4),target??"—",(120/T).toFixed(2)]) tr.insertCell().textContent=value;
  });
  const same=matchingTrials();
  get("scatterNote").textContent=trials.length ?
    "Gold rings on T² vs L show "+same.length+" saved "+(same.length===1?"trial":"trials")+" with the current |θ₀| and g. Keep these fixed and vary L." :
    "No trials yet. Use Record trial in Explore or finish a metronome test.";
  get("undoTrial").disabled=get("csv").disabled=!trials.length;
  get("trialCount").textContent=trials.length;
}

function exportTrials() {
  const data=trials.map(({L,angle,g,m,T,target},i)=>
    [i+1,L,angle,g,m,T.toFixed(8),(T*T).toFixed(8),target,(120/T).toFixed(5)].join(","));
  data.unshift("Trial,Length (m),Release angle (deg),Gravity (m/s^2),Mass (kg),Simulated period (s),Period squared (s^2),Target (bpm),Tempo (bpm)");
  const a=document.createElement("a");
  a.download="pendulum-trials.csv";
  a.href=URL.createObjectURL(new Blob([data.join("\r\n")+"\r\n"],{type:"text/csv"}));
  a.click();
  setTimeout(()=>URL.revokeObjectURL(a.href),30000);
}

// One beat interval per half cycle. The first interval starts at release.
let goal=60, testing=false, beats=0, audio, slowBeforeTest;
const sounds=new Set();
function prepareAudio() {
  try {
    audio ??= new AudioContext();
    if (audio.state==="suspended") audio.resume().catch(audioFailure);
    return true;
  } catch { audioFailure(); return false; }
}
function audioFailure() {
  get("audioOn").checked=false;
  get("listen").disabled=true;
  get("listen").textContent="Sound unavailable";
}
function silence() {
  for (const note of sounds) note.stop();
  sounds.clear();
}
function tick(delay=0,accent=false) {
  if (!audio) return;
  const t=audio.currentTime+delay;
  const osc=audio.createOscillator(), gain=audio.createGain();
  osc.frequency.value=accent?1050:730;
  gain.gain.setValueAtTime(.001,t);
  gain.gain.exponentialRampToValueAtTime(.11,t+.003);
  gain.gain.exponentialRampToValueAtTime(.001,t+.08);
  osc.connect(gain).connect(audio.destination);
  osc.onended=()=>{sounds.delete(osc);gain.disconnect();};
  sounds.add(osc);
  osc.start(t);
  osc.stop(t+.09);
}
function studioMessage(title,body,success=false) {
  get("testResult").textContent=title;
  get("advice").textContent=body;
  get("testResult").parentElement.classList.toggle("success",success);
}
function showBeats() {
  [...get("beats").children].forEach((node,i)=>{
    node.classList.toggle("lit",i<beats);
    node.classList.toggle("current",i===beats-1);
  });
}
function reachableTempo() {
  // T² is proportional to L for the current angular amplitude and gravity.
  const idealCm=100*lengthM*(120/(goal*period))**2;
  return [Math.floor(idealCm),Math.ceil(idealCm)].some(cm=>
    cm>=20 && cm<=200 && Math.abs(Math.sqrt(idealCm/cm)-1)<=.01);
}
function resetStudio() {
  silence();
  testing=false;
  beats=0;
  showBeats();
  get("testTempo").disabled=!amplitude;
  get("testTempo").lastChild.textContent="Test 4 beats";
  if (amplitude && !reachableTempo()) {
    studioMessage("Try another setup","No length setting gets within 1% at this angle and gravity. Try Earth at 30° or change the tempo.");
    return;
  }
  studioMessage(amplitude?"Can you match "+goal+" bpm?":"The bob is at rest.",
    amplitude?"Aim for T = "+(120/goal).toFixed(3)+" s. Predict how a longer string will change the tempo.":"Choose a non-zero release angle to begin.");
}
function chooseTempo(bpm) {
  goal=bpm;
  get("target").textContent=goal+" bpm";
  for (const button of document.querySelectorAll("[data-bpm]")) button.setAttribute("aria-pressed",Number(button.dataset.bpm)===goal);
  if (testing) setRunning(false);
  resetStudio();
}
function beginTest() {
  resetStudio();
  if (!amplitude) return;
  if (get("audioOn").checked) prepareAudio();
  elapsed=0;
  testing=true;
  get("testTempo").lastChild.textContent="Restart test";
  studioMessage("Testing two full cycles…","Each light marks half a period. Listen for the rhythm at the turning points.");
  setRunning(true,2*period);
  draw();
}
function updateStudio(theta) {
  get("needle").setAttribute("transform","rotate("+(amplitude ? 49*theta/Math.abs(amplitude):0)+" 180 100)");
  if (!testing) return;
  const n=Math.min(4,Math.floor(2*elapsed/period));
  if (beats===n) return;
  beats=n;
  showBeats();
  if (get("audioOn").checked) tick(0,n===1);
  if (n<4) return;
  testing=false;
  const bpm=120/period;
  const err=100*(bpm/goal-1);
  const ok=Math.abs(err)<=1;
  studioMessage((ok?"Matched! ":"")+bpm.toFixed(2)+" bpm · "+Math.abs(err).toFixed(2)+"% error",
    "T = "+period.toFixed(3)+" s. "+(ok?"Try another tempo, or change mass and test again.":!reachableTempo()?"Change gravity or angle to bring this tempo within reach.":err>0?"Too fast. Lengthen the string and try again.":"Too slow. Shorten the string and try again."),ok);
  get("testTempo").lastChild.textContent="Test again";
  captureTrial(goal);
}

function setupStudio() {
  for (const el of document.querySelectorAll("[data-icon]")) icon(el,el.dataset.icon);
  get("record").onclick=()=>captureTrial();
  get("trials").onclick=get("results").onclick=()=>{
    setRunning(false);
    silence();
    fillLog();
    get("trialLog").showModal();
    const box=document.querySelector(".tableBox");
    box.scrollTop=box.scrollHeight;
  };
  get("closeLog").onclick=()=>get("trialLog").close();
  get("undoTrial").onclick=()=>{trials.pop(); fillLog(); analysis();};
  get("csv").onclick=exportTrials;
  for (const button of document.querySelectorAll("[data-bpm]")) button.onclick=()=>chooseTempo(Number(button.dataset.bpm));
  get("testTempo").onclick=beginTest;
  get("audioOn").onchange=()=>get("audioOn").checked?prepareAudio():silence();
  get("listen").onclick=()=>{
    setRunning(false);
    silence();
    if (prepareAudio()) for (let i=0;i<4;i++) tick(i*60/goal,i===0);
  };
  document.addEventListener("visibilitychange",()=>{
    if (document.hidden) { silence(); if (running) setRunning(false); }
  });
}
