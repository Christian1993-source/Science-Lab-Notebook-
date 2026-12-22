"use strict";

const ball = new Image();
ball.src = "brass.png";
let pivotY = 0;
let marks = [];
const chartBounds = new Map();

function surface(id) {
  const canvas = get(id);
  const w = canvas.clientWidth, h = canvas.clientHeight;
  const ratio = window.devicePixelRatio || 1;
  if (canvas.width !== Math.round(w * ratio) || canvas.height !== Math.round(h * ratio)) {
    canvas.width = Math.round(w * ratio);
    canvas.height = Math.round(h * ratio);
  }
  const c = canvas.getContext("2d");
  c.setTransform(ratio,0,0,ratio,0,0);
  c.clearRect(0,0,w,h);
  c.font = "12px system-ui";
  c.fillStyle = ink;
  c.lineCap = "round";
  c.lineJoin = "round";
  c.textAlign = "center";
  return {c,w,h};
}

function stroke(c,points,color,width=1,dashed=false) {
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

function label(c,text,x,y,color=ink,size=13) {
  c.save();
  c.textAlign = "center";
  c.textBaseline = "middle";
  c.font = "bold "+size+"px system-ui";
  c.lineWidth = 3.5;
  c.strokeStyle = "#ffffffef";
  c.strokeText(text,x,y);
  c.fillStyle = color;
  c.fillText(text,x,y);
  c.restore();
}

function arrow(c,origin,dx,dy,color,dashed=false) {
  const size = Math.hypot(dx,dy);
  if (size < .5) return;
  const tip = [origin[0]+dx,origin[1]+dy];
  const head = Math.min(12,size*.55);
  const angle = Math.atan2(dy,dx);
  const wing = offset => [tip[0]-head*Math.cos(angle+offset),tip[1]-head*Math.sin(angle+offset)];
  stroke(c,[origin,tip],"#ffffffcc",5,dashed);
  stroke(c,[origin,tip],color,dashed ? 2.6 : 3.4,dashed);
  c.beginPath();
  c.moveTo(...wing(-.43));
  c.lineTo(...tip);
  c.lineTo(...wing(.43));
  c.fillStyle=color;
  c.fill();
  c.fillStyle=ink;
}

function position(angle,radius) {
  return [radius*Math.sin(angle),radius*Math.cos(angle)];
}

function arcPoints(radius,from,to) {
  return Array.from({length:97},(_,i)=>position(from+(to-from)*i/96,radius));
}

function mount(c,w,h) {
  // A fixed horizontal clamp and eye define the centre of rotation.
  const scale = Math.min(w/450,h/300,1.9);
  c.save();
  c.scale(scale,scale);
  const left = -w/(2*scale)+23;
  function metal(x,y,width,height,vertical=false) {
    const g = vertical ? c.createLinearGradient(x,y,x+width,y) : c.createLinearGradient(x,y,x,y+height);
    ["#202834","#788592","#f7fafc","#adb8c0","#56616b","#242a31"].forEach((color,i)=>g.addColorStop(i/5,color));
    c.fillStyle=g;
    c.fillRect(x,y,width,height);
    c.strokeStyle="#263242";
    c.lineWidth=.7;
    c.strokeRect(x,y,width,height);
  }
  const bottom = h*.94/scale-pivotY/scale;
  c.shadowColor="#162b4070";
  c.shadowBlur=5;
  c.shadowOffsetY=3;
  c.fillStyle="#253345";
  c.beginPath();
  c.roundRect(left-19,bottom-5,100,15,4);
  c.fill();
  metal(left-18,bottom-4,98,5);
  metal(left-12,bottom-11,24,9,true);
  metal(left-6,-pivotY/scale,12,bottom+pivotY/scale-6,true);
  metal(left-16,-28,-left+50,9);
  c.shadowColor="transparent";
  for (const x of [left,0]) {
    c.fillStyle="#243341";
    c.beginPath();
    c.roundRect(x-12,-33,24,22,4);
    c.fill();
    metal(x-10,-29,20,12);
    dot(c,x,-23,5,"#182535");
    dot(c,x,-23,3,"#c4ced1");
    stroke(c,[[x-2,-21],[x+2,-25]],"#475565",1.2);
  }
  metal(-4,-12,8,10,true);
  dot(c,0,0,5,"#19232b");
  dot(c,0,0,3,"#c4c7c9");
  c.restore();
}

function sphere(c,x,y,size,opacity=1) {
  c.save();
  c.globalAlpha=opacity;
  if (ball.naturalWidth) {
    c.drawImage(ball,x-size,y-size,2*size,2*size);
  } else {
    const g=c.createRadialGradient(x-size*.4,y-size*.5,0,x,y,size);
    ["#fffef4","#ffec92","#e0a842","#734313","#361e0a","#ca9441"].forEach((color,i)=>g.addColorStop(i/5,color));
    dot(c,x,y,size,g);
  }
  c.restore();
}

function energyRibbon(c,r,span,bobRadius,theta) {
  // At each position the blue width fraction is h/h_max. The remainder is kinetic.
  const start = r+bobRadius+7;
  const thickness = Math.min(44,r*.21);
  const boundary = arcPoints(start,-span,span).map((_,i)=>{
    const angle = span*(i/48-1);
    const share = (1-Math.cos(angle))/(1-Math.cos(span));
    return position(angle,start+thickness*(1-share));
  });
  const outer = arcPoints(start+thickness,span,-span);
  for (const [path,color] of [[arcPoints(start,-span,span).concat(outer),red],[boundary.concat(outer),blue]]) {
    c.beginPath();
    for (const point of path) c.lineTo(...point);
    c.fillStyle=color;
    c.fill();
  }
  stroke(c,boundary,"#fff",1.2);
  stroke(c,[position(theta,start-3),position(theta,start+thickness+4)],ink,4);
  stroke(c,[position(theta,start-3),position(theta,start+thickness+4)],"white",1.6);
}

function forceDiagram(c,state,bob,r,room) {
  const {theta,tension} = state;
  const sin = Math.sin(theta), cos = Math.cos(theta);
  const weight = mass*gravity;
  const scale = Math.min(room,r*.88/(3-2*Math.cos(amplitude)));
  const [x,y] = bob;
  const side = theta>=0 ? 1 : -1;
  const radial = [sin*cos*scale,cos*cos*scale];
  const tangential = [-sin*cos*scale,sin*sin*scale];
  const show = id => get(id).checked;
  if (show("radial") && show("tangent") && show("weight")) {
    stroke(c,[[x+radial[0],y+radial[1]],[x,y+scale],[x+tangential[0],y+tangential[1]]],"#4b617c",1.3,true);
  }
  if (show("weight")) {
    arrow(c,bob,0,scale,red);
    label(c,"W",x,y+scale+11,red);
  }
  if (show("tension") && tension>1e-9) {
    const size = scale*tension/weight;
    arrow(c,bob,-sin*size,-cos*size,blue);
    const tx = x-sin*size+side*cos*16;
    const ty = y-cos*size-side*sin*16;
    label(c,"F",tx,ty,blue);
    label(c,"T",tx+7,ty+4,blue,9);
  }
  if (show("radial") && cos>1e-9) {
    arrow(c,bob,...radial,"#7636a7",true);
    label(c,"Wᵣ",x+radial[0]+side*17,y+radial[1],"#7636a7");
  }
  if (show("tangent") && Math.abs(sin)>1e-9) {
    arrow(c,bob,...tangential,"#ad5400",true);
    label(c,"Wₜ",x+tangential[0]-side*19,y+tangential[1]+4,"#ad5400");
  }
  if (show("restore") && Math.abs(sin)>1e-9) {
    const tail = [x-sin*21,y-cos*21];
    arrow(c,tail,-sin*cos*room,sin*sin*room,teal);
    label(c,"aₜ",tail[0]-sin*cos*room-side*14,tail[1]+sin*sin*room-8,teal);
  }
}

function motionFan(c,r,span,theta,w,h) {
  const spacing = Math.min((w-40)/6,Math.max(35,r*Math.sin(span)/3));
  const radius = Math.min(13,r*span/8);
  for (let i=0;i<7;i++) {
    const angle = span*(1-i/3);
    const mark = position(angle,r);
    const x = (3-i)*spacing;
    const y = h-pivotY-17;
    const active = Math.abs(theta-angle)<span*.0035;
    stroke(c,[[0,0],mark],"#324a6b80",1);
    if (radius>3) sphere(c,...mark,radius,.7);
    else dot(c,...mark,2,ink);
    stroke(c,[mark,[x,y-11]],active?blue:"#657c95",1,true);
    dot(c,x,y,11,active?blue:"#ffffffdc");
    c.fillStyle=active?"white":ink;
    c.font="bold 13px system-ui";
    c.fillText(letters[i],x,y+4);
    marks.push({x:x+w/2,y:y+pivotY,index:i});
    if (radius>3) marks.push({x:mark[0]+w/2,y:mark[1]+pivotY,index:i});
  }
}

// Measure from the downward vertical, positive to the right.
function protractor(c,r,theta) {
  const radius=Math.min(r*.72,138);
  if (radius<43) return;
  c.save();
  c.beginPath();
  c.arc(0,0,radius,0,Math.PI);
  c.fillStyle="#fbfefede";
  c.fill();
  stroke(c,arcPoints(radius,-Math.PI/2,Math.PI/2),"#1a4e60",1.4);
  for (let degree=-90;degree<=90;degree+=5) {
    const major=degree%15===0;
    stroke(c,[position(degree*rad,radius),position(degree*rad,radius-(major?9:4))],ink,major?1.5:1);
    if (degree%30===0 && radius>65) label(c,Math.abs(degree)+"°",...position(degree*rad,radius-20),ink,11);
  }
  stroke(c,[[0,0],position(theta,radius)],blue,2.5);
  dot(c,...position(theta,radius),4,blue);
  c.restore();
}

function scene(state) {
  const {theta,x,a} = state;
  const {c,w,h} = surface("scene");
  const span = Math.abs(amplitude);
  const vectors = view==="forces" || (view==="overview" && get("vectorsOn").checked);
  const guides = get("guides").checked;
  const measuring = Boolean(dragStart?.dragged);
  const motion = view==="motion";
  const energy = view==="energy";
  const room = Math.min(h*.25,w*.19,145);
  const bobRadius = Math.max(10,Math.min(40,w*.052,h*.079));
  pivotY = Math.min(h*.18,Math.max(38,Math.min(h*.145,75)));
  const foot = motion ? bobRadius+42 : energy ? bobRadius+Math.min(57,h*.2) : vectors ? room+24 : bobRadius+15;
  // Fit the entire ±90° path. Dragging must never change the apparent string length.
  let horizontal = w/2-bobRadius-13;
  if (vectors) horizontal = w/2-room*.5-29;
  if (energy) horizontal = (horizontal-2)/1.21;
  const radius = Math.min(h-pivotY-foot,horizontal);
  // Zoom out smoothly at longer lengths, keeping the shortest strings visible.
  const r = Math.max(25,radius*lengthM/(.32+.84*lengthM));
  const bob = position(theta,r);
  const [bx,by] = bob;
  marks=[];
  c.translate(w/2,pivotY);
  c.save();
  c.fillStyle="#14223538";
  c.filter="blur(5px)";
  c.beginPath();
  c.ellipse(bx,h*.94-pivotY,bobRadius*1.45,bobRadius*.22,0,0,2*Math.PI);
  c.fill();
  c.restore();
  mount(c,w,h);
  if (guides) stroke(c,[[0,0],[0,r+bobRadius+5]],"#364e68",1.4,true);
  if (guides && span) {
    stroke(c,arcPoints(r,-span,span),"#244d75",1.7,true);
    if (motion) motionFan(c,r,span,theta,w,h);
    else if (!vectors) {
      for (const angle of [-span,span]) {
        const end=position(angle,r);
        stroke(c,[[0,0],end],"#31415490",1.4,true);
        if (Math.hypot(bx-end[0],by-end[1])>bobRadius*1.15) sphere(c,...end,bobRadius,.38);
      }
    }
    if (energy) energyRibbon(c,r,span,bobRadius,theta);
  }
  if (measuring) protractor(c,r,theta);
  if (!measuring && guides && Math.abs(theta)>.001) {
    const q = Math.min(r*.4,86);
    const sector=arcPoints(q,0,theta);
    c.beginPath();
    c.moveTo(0,0);
    for (const p of sector) c.lineTo(...p);
    c.fillStyle="#1374d832";
    c.fill();
    stroke(c,sector,blue,2);
    if (q>25) label(c,"θ",...position(theta/2,q+11),blue,14);
  }
  c.save();
  c.rotate(-theta);
  stroke(c,[[0,0],[0,r]],"#14202f",Math.max(2,r/100));
  stroke(c,[[-.5,2],[-.5,r]],"#ebddbc",Math.max(.7,r/260));
  const ferrule = c.createLinearGradient(-5,0,5,0);
  ferrule.addColorStop(0,"#322309");
  ferrule.addColorStop(.42,"#fff1bc");
  ferrule.addColorStop(1,"#6e4813");
  c.fillStyle=ferrule;
  c.fillRect(-bobRadius*.21,r-bobRadius-5,bobRadius*.42,10);
  c.restore();
  if (!measuring && guides && !motion && !vectors && r>94) {
    const side = theta<0?-1:1;
    const dimension = r>185 && w>500 ? "L = "+lengthM.toFixed(2)+" m" : "L";
    const offset = dimension==="L" ? 16 : 50;
    label(c,dimension,bx*.5+side*offset,by*.5-side*14*Math.sin(theta),ink,15);
  }
  if (measuring || (!running && !elapsed && guides && view==="overview" && !vectors)) {
    c.beginPath();
    c.arc(bx,by,bobRadius+4,0,2*Math.PI);
    c.strokeStyle="#fff9";
    c.lineWidth=5;
    c.stroke();
    c.strokeStyle="#edab27";
    c.lineWidth=2;
    c.stroke();
    if (measuring) label(c,get("angle").value+"°",bx,by>bobRadius+24?by-bobRadius-17:by+bobRadius+17,blue,16);
  }
  sphere(c,bx,by,bobRadius);
  if (vectors) forceDiagram(c,state,bob,r,room);
  if (guides && view==="shm" && Math.abs(a)>.001) {
    const scale = Math.min(r*.51,95);
    const dx = scale*a/gravity*Math.cos(theta), dy = -scale*a/gravity*Math.sin(theta);
    arrow(c,bob,dx,dy,red);
    label(c,"aₜ",bx+dx+Math.sign(a)*14,by+dy+5,red);
  }
  if (guides && energy && state.height>0 && r-by>18) {
    const hx = bx-Math.sign(x)*(bobRadius+12);
    stroke(c,[[hx,by],[hx,r]],ink,1.5,true);
    for (const y of [r,by]) stroke(c,[[hx-5,y],[hx+5,y]],ink,1.5);
    label(c,"h",hx-Math.sign(x)*11,(by+r)/2);
  }
}

function selectMark(event) {
  const rect = get("scene").getBoundingClientRect();
  const distance=p=>Math.hypot(p.x+rect.left-event.clientX,p.y+rect.top-event.clientY);
  const mark=marks.filter(p=>distance(p)<16).sort((a,b)=>distance(a)-distance(b))[0];
  if (mark) goToPosition(mark.index);
  return Boolean(mark);
}

function plot(id,xLabel,yLabel,xMin,xMax,yMin,yMax) {
  const {c,w,h} = surface(id);
  const small = w<300, big = h>320;
  const font = big ? 16 : small ? 10 : w<440 || h<115 ? 11 : 12;
  const left = small ? 33 : big ? 73 : 49;
  const right = w-(small?8:16);
  const top = big ? 44 : h<85 ? 22 : 29;
  const bottom = h-(big?36:h<85?16:20);
  const x = value => left + (right-left)*(value-xMin)/(xMax-xMin);
  const y = value => bottom - (bottom-top)*(value-yMin)/(yMax-yMin);
  chartBounds.set(id,{left,right,xMin,xMax});
  c.textAlign = "left";
  c.font = "600 "+font+"px system-ui";
  c.fillText(yLabel,3,font+2,Math.max(55,w-42));
  c.font = font+"px system-ui";
  const tick = value => Math.abs(value)<1e-10 ? "0" : String(+value.toPrecision(small?2:3));
  const grids = h<128 ? 2 : 4;
  for (let i=0;i<=grids;i++) {
    const v = yMin+(yMax-yMin)*i/grids;
    stroke(c,[[left,y(v)],[right,y(v)]],i===0 || v===0 ? "#8da4ba" : "#dce5ef");
    c.textAlign="right";
    c.fillText(tick(v),left-5,y(v)+font/3,left-6);
  }
  const ticks = small ? 2 : 4;
  for (let i=0;i<=ticks;i++) {
    const u = xMin+(xMax-xMin)*i/ticks;
    stroke(c,[[x(u),top],[x(u),bottom]],u===0 ? "#8da4ba" : "#dce5ef");
    c.textAlign = i===ticks ? "right" : "center";
    const text = id==="wave" ? String(+u.toFixed(2)) : tick(u);
    c.fillText(text,x(u),bottom+font+4,(right-left)/ticks*.88);
  }
  c.textAlign="left";
  c.fillText(xLabel,0,bottom+font+4,left-11);
  function curve(fn,color,dashed=false) {
    const count = Math.max(200,Math.ceil(w*.8));
    c.beginPath();
    c.setLineDash(dashed ? [6,5] : []);
    for (let i=0;i<=count;i++) {
      const u = xMin+(xMax-xMin)*i/count;
      c.lineTo(x(u),y(fn(u)));
    }
    c.strokeStyle = color;
    c.lineWidth = big ? 3.8 : dashed ? 2 : 2.8;
    c.stroke();
    if (id==="ox" || (id==="ol" && !dashed)) {
      const fill=c.createLinearGradient(0,top,0,bottom);
      fill.addColorStop(0,color+"30");
      fill.addColorStop(1,color+"06");
      c.lineTo(right,y(0));
      c.lineTo(left,y(0));
      c.fillStyle=fill;
      c.fill();
    }
    c.setLineDash([]);
  }
  function marker(u,v,color,line=true) {
    if (line) stroke(c,[[x(u),top],[x(u),bottom]],ink,1.3,true);
    if (line) dot(c,x(u),y(v),big?14:9,color+"30");
    dot(c,x(u),y(v),big?9:5.6,"white");
    dot(c,x(u),y(v),big?6.5:4,color);
  }
  return {c,x,y,curve,marker,top,bottom,w,h};
}

function plotTime(event,origin,bounds) {
  const canvas = event.currentTarget;
  const {left,right,xMin,xMax} = bounds;
  const u = (event.clientX-canvas.getBoundingClientRect().left-left)/(right-left);
  const t = xMin + Math.min(1,Math.max(0,u))*(xMax-xMin);
  seek(origin+t,canvas.id==="wave" ? xMin : null);
}

function setupDisplay() {
  const zoom = get("zoom");
  const main = document.querySelector("main");
  const transport = document.querySelector(".transport");
  const timeline = document.querySelector(".timeline");
  const settings = document.querySelector(".settings");
  const narrow = matchMedia("(max-width:759px), (max-height:630px)");
  settings.open = !narrow.matches;
  narrow.onchange = ()=>{ settings.open = !narrow.matches; };
  let home,expanded;
  function redraw() {
    analysis();
    draw();
  }
  function enlarge(canvas) {
    expanded = canvas.parentElement;
    home = document.createComment("chart position");
    expanded.before(home);
    get("zoomTitle").textContent = canvas.id==="scene" ? "Simple pendulum" : canvas.getAttribute("aria-label").split(".")[0];
    get("zoomContent").append(expanded);
    if (canvas.id==="scene") get("zoomControls").append(document.querySelector(".caption"));
    get("zoomControls").append(transport,timeline);
    zoom.showModal();
    redraw();
  }
  get("enlargeScene").onclick = ()=>enlarge(get("scene"));
  get("closeZoom").onclick = ()=>zoom.close();
  zoom.onclose = ()=>{
    home.replaceWith(expanded);
    document.querySelector(".stage").append(document.querySelector(".caption"),transport,timeline);
    redraw();
  };
  for (const canvas of document.querySelectorAll(".panel canvas")) {
    const chart = document.createElement("div");
    chart.className = "chart";
    const expand = document.createElement("button");
    expand.className="expand";
    const symbol=document.createElement("i");
    icon(symbol,"expand");
    expand.append(symbol);
    expand.title="Enlarge "+canvas.getAttribute("aria-label").split(".")[0];
    expand.setAttribute("aria-label",expand.title);
    expand.onclick = ()=>enlarge(canvas);
    canvas.before(chart);
    chart.append(canvas,expand);
    if (canvas.id==="line" || canvas.id==="ol") {
      canvas.onclick = event=>{
        if (canvas.id==="line" && get("analysis").selectedIndex!==0) return;
        const {left,right} = chartBounds.get(canvas.id);
        const u = event.clientX-canvas.getBoundingClientRect().left;
        if (u<left || u>right) return;
        get("length").value = Math.round(200*(u-left)/(right-left));
        reset();
      };
      continue;
    }
    let origin = 0, bounds;
    canvas.onpointerdown = event=>{
      if (!event.isPrimary || !amplitude) return;
      origin = canvas.id==="phasePlot" ? phaseOrigin() : 0;
      bounds = chartBounds.get(canvas.id);
      canvas.setPointerCapture(event.pointerId);
      plotTime(event,origin,bounds);
    };
    canvas.onpointermove = event=>{
      if (canvas.hasPointerCapture(event.pointerId)) plotTime(event,origin,bounds);
    };
  }
  get("fullscreen").onclick = async()=>{
    if (document.fullscreenElement) {
      await document.exitFullscreen();
    } else if (main.classList.contains("focus")) {
      main.classList.remove("focus");
    } else {
      try {
        await main.requestFullscreen();
      } catch {
        main.classList.add("focus");
      }
    }
    syncScreen();
  };
  function syncScreen() {
    const active = document.fullscreenElement || main.classList.contains("focus");
    const text=active?"Exit full screen":"Full screen";
    get("fullscreen").lastElementChild.textContent=text;
    get("fullscreen").setAttribute("aria-label",text);
    get("fullscreen").title=text;
    icon(get("fullscreen").firstChild,active?"exit":"expand");
    redraw();
  }
  document.onfullscreenchange = syncScreen;
  document.addEventListener("keydown",event=>{
    if (event.key==="Escape" && !document.querySelector("dialog[open]")) {
      main.classList.remove("focus");
      syncScreen();
    }
  });
  get("help").onclick = ()=>{
    setRunning(false);
    const notes = get("noteBody");
    notes.replaceChildren();
    for (const text of [hints[view],...get(view).querySelectorAll(".extra")]) {
      const p = document.createElement("p");
      p.textContent = typeof text==="string" ? text : text.textContent;
      notes.append(p);
    }
    get("notes").showModal();
  };
  get("closeNotes").onclick = ()=>get("notes").close();
  const observer = new ResizeObserver(redraw);
  for (const canvas of document.querySelectorAll("canvas")) observer.observe(canvas);
  window.onresize = redraw;
  ball.onload = redraw;
}
