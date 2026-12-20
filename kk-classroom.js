/* kk-classroom.js — ฉากห้องเรียนต้อนรับ + ตัวละครครูที่ปรับได้ (SVG/CSS ล้วน ไม่มี dependency)
 * ใช้: <div id="x"></div> แล้ว  document.getElementById('x').appendChild(kkClassroom.node());   // node('wide') = พาโนรามาเต็มแถบ
 *      kkClassroom.firstRun()  → เปิดหน้าตั้งค่าครั้งแรก (ถ้าเครื่องนี้ยังไม่เคยเลือก)
 *      kkClassroom.sync(callApi) → ซิงก์ตัวละครกับบัญชีครู (gas/Profile.gs) ; ถ้ายังไม่เคยเลือกเลยจะเปิดหน้าเลือกครั้งแรก
 * ค่าตัวละครเก็บใน localStorage ('khunkhab.teacher') เป็นแคชของเครื่อง และเก็บที่บัญชีครูผ่าน Profile.gs
 * ไม่มีข้อมูลนักเรียน/คะแนนเกี่ยวข้อง */
(function(){
if(window.kkClassroom)return;
const st=document.createElement('style');st.textContent=`
.kkc-scene{display:block;width:100%;height:auto}
.kkc-scene text{font-family:'Noto Sans Thai',sans-serif}
.kkc-run,.kkc-seated,.kkc-bubble{opacity:0}
.kkc-run{animation:kkc-run 14s infinite both}
.kkc-seated{animation:kkc-sit 14s infinite both}
.kkc-bubble{animation:kkc-pop 14s infinite both;transform-origin:96px 32px}
.kkc-bob{animation:kkc-bob .16s ease-in-out infinite alternate}
.kkc-legA,.kkc-armB{transform-origin:0 174px;animation:kkc-swing .3s ease-in-out infinite alternate}
.kkc-legB,.kkc-armA{transform-origin:0 174px;animation:kkc-swing .3s ease-in-out infinite alternate-reverse}
.kkc-armA,.kkc-armB{transform-origin:0 152px}
.kkc-wave{transform-origin:18px 124px;animation:kkc-wave 1.5s ease-in-out infinite}
.kkc-breathe{animation:kkc-breathe 3.2s ease-in-out infinite}
.kkc-ray{animation:kkc-ray 5s ease-in-out infinite}
.kkc-mote{animation:kkc-mote 6s ease-in-out infinite}
@keyframes kkc-run{0%{opacity:0;transform:translateX(22px);animation-timing-function:cubic-bezier(.25,.6,.4,1)}1.5%{opacity:1}17%{opacity:1;transform:translateX(var(--x))}17.6%,100%{opacity:0;transform:translateX(var(--x))}}
@keyframes kkc-sit{0%,17%{opacity:0;transform:translateY(5px)}19.5%{opacity:1;transform:translateY(-1px)}21%,80%{opacity:1;transform:translateY(0)}86%,100%{opacity:0;transform:translateY(0)}}
@keyframes kkc-pop{0%{opacity:0;transform:scale(.6)}2%{opacity:1;transform:scale(1)}9%{opacity:1;transform:scale(1)}11%,100%{opacity:0;transform:scale(.92)}}
@keyframes kkc-bob{from{transform:translateY(0)}to{transform:translateY(-3px)}}
@keyframes kkc-swing{from{transform:rotate(-38deg)}to{transform:rotate(38deg)}}
@keyframes kkc-wave{0%,100%{transform:rotate(-14deg)}50%{transform:rotate(16deg)}}
@keyframes kkc-breathe{0%,100%{transform:translateY(0)}50%{transform:translateY(-1.2px)}}
@keyframes kkc-ray{0%,100%{opacity:.75}50%{opacity:1}}
@keyframes kkc-mote{0%{opacity:0;transform:translateY(8px)}30%,70%{opacity:.9}100%{opacity:0;transform:translateY(-22px)}}
@media (prefers-reduced-motion:reduce){.kkc-scene *{animation:none!important}.kkc-seated{opacity:1!important}.kkc-run{opacity:0!important}.kkc-bubble.kkc-b1{opacity:1!important}}
.kkc-card{position:relative;overflow:hidden;background:#FFF4DC}
.kkc-edit{all:unset;box-sizing:border-box;cursor:pointer;position:absolute;top:8px;right:8px;z-index:2;display:inline-flex;align-items:center;gap:5px;height:30px;padding:0 11px;border-radius:999px;background:rgba(255,255,255,.92);color:#065F46;font:600 12px 'Noto Sans Thai',sans-serif;box-shadow:0 2px 8px rgba(0,40,30,.18);transition:background .15s,transform .15s}
.kkc-edit:hover{background:#fff}.kkc-edit:active{transform:scale(.97)}
.kkc-edit svg{width:14px;height:14px;stroke:currentColor;fill:none;stroke-width:2;stroke-linecap:round;stroke-linejoin:round}
.kkc-back{position:fixed;inset:0;z-index:1000;background:rgba(10,30,22,.55);display:grid;place-items:center;padding:16px;animation:kkc-fade .18s;font-family:'Noto Sans Thai',system-ui,sans-serif}
.kkc-back[hidden]{display:none}
.kkc-modal{width:100%;max-width:460px;max-height:94vh;overflow:auto;background:#fff;color:#111827;border-radius:16px;box-shadow:0 20px 50px rgba(0,30,20,.35);animation:kkc-rise .2s}
.kkc-modal header{padding:18px 20px 4px}.kkc-modal h3{font-size:19px;margin:0}.kkc-modal header p{font-size:13px;color:#6B7280;margin:2px 0 0}
.kkc-prev{margin:12px 20px;border-radius:14px;overflow:hidden;border:1px solid #E5E7EB}
.kkc-body{padding:0 20px 6px;display:grid;gap:14px}
.kkc-lbl{display:block;font-size:12px;font-weight:600;color:#6B7280;margin-bottom:6px}
.kkc-opts{display:flex;gap:8px;flex-wrap:wrap}
.kkc-opt{all:unset;box-sizing:border-box;cursor:pointer;padding:7px 12px;border:1px solid #E5E7EB;border-radius:10px;font-size:13px;transition:background .15s,border-color .15s}
.kkc-opt[aria-pressed=true]{border-color:#059669;background:#ECFDF5;color:#065F46;font-weight:600}
.kkc-sw{all:unset;box-sizing:border-box;cursor:pointer;width:30px;height:30px;border-radius:50%;border:2px solid #fff;box-shadow:0 0 0 1px #E5E7EB;transition:transform .15s}
.kkc-sw:hover{transform:scale(1.08)}.kkc-sw[aria-pressed=true]{box-shadow:0 0 0 2.5px #059669}
.kkc-foot{display:flex;gap:10px;justify-content:space-between;flex-wrap:wrap;padding:14px 20px 18px}
.kkc-foot span{display:flex;gap:8px}
.kkc-btn{all:unset;box-sizing:border-box;cursor:pointer;display:inline-flex;align-items:center;justify-content:center;height:42px;padding:0 18px;border-radius:10px;background:#059669;color:#fff;font-weight:600;font-size:14px;transition:background .15s}
.kkc-btn:hover{background:#047857}
.kkc-btn.kkc-ghost{background:#fff;color:#065F46;border:1px solid #E5E7EB}.kkc-btn.kkc-ghost:hover{background:#F0FDF4}
@keyframes kkc-fade{from{opacity:0}}@keyframes kkc-rise{from{opacity:0;transform:translateY(10px)}}
`;document.head.appendChild(st);
let cfg=null;
const KIDS=[{x:150,d:.4},{x:225,d:1.8},{x:300,d:3.2}];
const K_SHIRT=['#F59E0B','#FB7185','#60A5FA','#A78BFA','#34D399','#F97316','#38BDF8','#F472B6'];
const K_HAIR=['#3B2A20','#2B2B3A','#5A3825','#1F1F1F','#7A4B24'];
const SKINS=['#F8D5B5','#F1C27D','#E0AC69','#C68642','#8D5524'];
const pick=a=>a[Math.floor(Math.random()*a.length)];
function randomizeKids(root){
  (root||document).querySelectorAll('svg.kkc-scene').forEach(svg=>{
    KIDS.forEach((_,i)=>{svg.style.setProperty('--k'+i+'-shirt',pick(K_SHIRT));svg.style.setProperty('--k'+i+'-hair',pick(K_HAIR));svg.style.setProperty('--k'+i+'-skin',pick(SKINS));});
  });
}
const head=(cy,i)=>`<circle cx="0" cy="${cy}" r="9" style="fill:var(--k${i}-skin)"/>
  <path d="M-9 ${cy-1} A9 9 0 0 1 9 ${cy-1} Q3 ${cy-8} -3 ${cy-7} Q-8 ${cy-7} -9 ${cy-1}Z" style="fill:var(--k${i}-hair)"/>
  <circle cx="3.6" cy="${cy+1}" r="1.2" fill="#2B1B12"/>
  <path d="M1 ${cy+4.6} Q4 ${cy+7.2} 7 ${cy+4.6}" fill="none" stroke="#8A4B2E" stroke-width="1.1" stroke-linecap="round"/>`;
const runner=(k,i)=>`<g class="kkc-run" data-i="${i}" style="--x:${k.x}px;animation-delay:${k.d}s"><g class="kkc-bob">
  <rect x="-15" y="150" width="8" height="18" rx="3" fill="#7C5A3A"/>
  <g class="kkc-legB"><rect x="-3" y="174" width="6" height="19" rx="3" fill="#34466B"/><ellipse cx="2" cy="194" rx="6" ry="3" fill="#2B2B2B"/></g>
  <g class="kkc-legA"><rect x="-3" y="174" width="6" height="19" rx="3" fill="#34466B"/><ellipse cx="2" cy="194" rx="6" ry="3" fill="#2B2B2B"/></g>
  <rect x="-8" y="148" width="16" height="28" rx="7" style="fill:var(--k${i}-shirt)"/>
  <g class="kkc-armA"><rect x="-2" y="152" width="4.5" height="16" rx="2.2" style="fill:var(--k${i}-skin)"/></g>
  <g class="kkc-armB"><rect x="-2" y="152" width="4.5" height="16" rx="2.2" style="fill:var(--k${i}-skin)"/></g>
  ${head(138,i)}
</g></g>`;
const seated=(k,i)=>`<g transform="translate(${k.x},0)"><g class="kkc-seated" style="animation-delay:${k.d}s">
  <rect x="-14" y="140" width="3" height="34" rx="1.5" fill="#A06B3F"/>
  <rect x="-12" y="171" width="26" height="4" rx="2" fill="#A06B3F"/>
  <rect x="-10" y="175" width="3" height="21" fill="#A06B3F"/>
  <rect x="-8" y="147" width="16" height="26" rx="7" style="fill:var(--k${i}-shirt)"/>
  ${head(137,i)}
</g></g>
<g transform="translate(${k.x+10},0)">
  <rect x="0" y="164" width="40" height="5" rx="2" fill="#C98F55"/>
  <rect x="4" y="169" width="3" height="27" fill="#B27A44"/><rect x="33" y="169" width="3" height="27" fill="#B27A44"/>
  <rect x="6" y="160" width="14" height="4" rx="1" fill="#fff"/>
</g>`;
const bubble=(txt,d,cls)=>`<g transform="translate(364,66)"><g class="kkc-bubble kkc-${cls}" style="animation-delay:${d}s">
  <rect width="90" height="26" rx="13" fill="#fff"/><polygon points="78,24 98,34 86,24" fill="#fff"/>
  <text x="45" y="17.5" text-anchor="middle" font-size="12" font-weight="600" fill="#065F46">${txt}</text></g></g>`;

/* ---- ครู: ปรับได้ด้วยค่า cfg เดียว ---- */
const T_STYLES=[['f-bun','หญิง ผมมวย'],['f-long','หญิง ผมยาว'],['m-short','ชาย ผมสั้น'],['m-curly','ชาย ผมหยิก']];
const T_HAIR=['#2E2A33','#5A3825','#8A5A2B','#B8860B','#8B8B93'];
const T_SHIRT=['#059669','#0D9488','#2563EB','#9333EA','#E11D48','#D97706'];
const DEFAULT_CFG={style:'f-bun',skin:'#F4C9A3',hair:'#2E2A33',shirt:'#059669',glasses:false};
function teacher(c){
  const f=c.style[0]==='f',H=c.hair,S=c.skin,C=c.shirt;
  const back=c.style==='f-long'?`<path d="M-17 98 Q-20 138 -15 152 H15 Q20 138 17 98Z" fill="${H}"/>`:'';
  const bottom=f?`<path d="M-16 150 H16 L19 176 H-19Z" fill="#234E52"/>`:`<rect x="-15" y="150" width="30" height="24" rx="3" fill="#2F4858"/>`;
  const cap={
   'f-bun':`<circle cx="0" cy="84" r="7.5" fill="${H}"/><path d="M-15 99 A15 15 0 0 1 15 99 Q8 89 0 90 Q-8 89 -15 99Z" fill="${H}"/>`,
   'f-long':`<path d="M-16 102 A16 16 0 0 1 16 102 Q9 90 0 91 Q-9 90 -16 102Z" fill="${H}"/>`,
   'm-short':`<path d="M-15 99 A15 15 0 0 1 15 99 Q10 92 0 92.5 Q-10 92 -15 99Z" fill="${H}"/>`,
   'm-curly':`<g fill="${H}"><circle cx="-9" cy="90" r="7"/><circle cx="0" cy="86" r="8"/><circle cx="9" cy="90" r="7"/><circle cx="-13.5" cy="97" r="4.5"/><circle cx="13.5" cy="97" r="4.5"/></g>`
  }[c.style];
  const deco=f?`<path d="M-5 140 h10" stroke="#fff" stroke-width="2" stroke-linecap="round" opacity=".55"/>`:`<path d="M0 121 l3.2 7 -3.2 15 -3.2 -15z" fill="#B45309"/>`;
  const glasses=c.glasses?`<g fill="none" stroke="#3B2A20" stroke-width="1.4"><circle cx="-5.5" cy="101" r="4.4"/><circle cx="5.5" cy="101" r="4.4"/><path d="M-1.1 101h2.2"/></g>`:'';
  return `<g class="kkc-breathe">${back}
  <rect x="-9" y="166" width="7" height="28" rx="3" fill="#2F4858"/><rect x="2" y="166" width="7" height="28" rx="3" fill="#2F4858"/>
  <ellipse cx="-6" cy="195" rx="8" ry="3.4" fill="#2B2B2B"/><ellipse cx="6" cy="195" rx="8" ry="3.4" fill="#2B2B2B"/>
  ${bottom}
  <rect x="-15" y="118" width="30" height="42" rx="12" fill="${C}"/>
  <rect x="-21" y="124" width="8" height="30" rx="4" fill="${C}"/><circle cx="-17" cy="156" r="4.2" fill="${S}"/>
  <g class="kkc-wave"><rect x="14" y="98" width="8" height="30" rx="4" fill="${C}"/><circle cx="18" cy="96" r="4.4" fill="${S}"/></g>
  <rect x="-4" y="110" width="8" height="10" fill="${S}"/>
  <circle cx="0" cy="100" r="15" fill="${S}"/>${cap}
  <circle cx="-5.5" cy="101" r="1.7" fill="#3B2A20"/><circle cx="5.5" cy="101" r="1.7" fill="#3B2A20"/>${glasses}
  <ellipse cx="-9" cy="106" rx="3.2" ry="2" fill="#F29A8E" opacity=".55"/><ellipse cx="9" cy="106" rx="3.2" ry="2" fill="#F29A8E" opacity=".55"/>
  <path d="M-6 106 Q0 113 6 106" fill="none" stroke="#9A4A35" stroke-width="1.8" stroke-linecap="round"/>
  ${deco}</g>`;
}

/* ฉากพาโนรามา (กว้าง) — ใช้เป็นพื้นหลัง hero บนจอคอม: ใช้ชิ้นส่วนเดียวกับ scene() แต่เลื่อนห้อง 330 หน่วยไปทางขวาเพื่อเว้นที่ให้ข้อความทางซ้าย */
function scene(p){return `<svg class="kkc-scene" viewBox="0 0 600 240" role="img" aria-label="ครูยืนยิ้มรอ ขณะที่นักเรียนวิ่งเข้าห้องเรียน">
<defs>
 <linearGradient id="${p}w" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFF4DC"/><stop offset="1" stop-color="#FFE6BA"/></linearGradient>
 <linearGradient id="${p}d" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#FFFBE8"/><stop offset="1" stop-color="#FFE29A"/></linearGradient>
 <linearGradient id="${p}r" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFD37A" stop-opacity=".6"/><stop offset="1" stop-color="#FFD37A" stop-opacity="0"/></linearGradient>
</defs>
<rect width="600" height="240" fill="url(#${p}w)"/>
<rect y="196" width="600" height="44" fill="#E8C48E"/><rect y="196" width="600" height="3" fill="#D1A56A"/>
<rect x="0" y="44" width="50" height="152" fill="url(#${p}d)"/>
<path d="M0 44H52M50 44V196" stroke="#8A5A33" stroke-width="5"/>
<path d="M50 44 L74 53 L74 189 L50 196Z" fill="#B07A4A"/><circle cx="68" cy="124" r="2.4" fill="#F5D08A"/>
<polygon class="kkc-ray" points="190,112 290,112 372,196 236,196" fill="url(#${p}r)"/>
<rect x="190" y="40" width="100" height="72" rx="4" fill="#CBEAF5" stroke="#8A5A33" stroke-width="5"/>
<path d="M240 40V112M190 76H290" stroke="#8A5A33" stroke-width="3"/>
<circle cx="268" cy="58" r="11" fill="#FFE08A" opacity=".9"/>
<rect x="184" y="112" width="112" height="6" rx="3" fill="#A06B3F"/>
<g class="kkc-mote"><circle cx="215" cy="150" r="1.6" fill="#FFE7A8"/></g>
<g class="kkc-mote" style="animation-delay:-2s"><circle cx="262" cy="140" r="1.4" fill="#FFE7A8"/></g>
<g class="kkc-mote" style="animation-delay:-4s"><circle cx="318" cy="168" r="1.6" fill="#FFE7A8"/></g>
<circle cx="325" cy="68" r="13" fill="#fff" stroke="#8A5A33" stroke-width="3"/><path d="M325 68V60M325 68L331 71" stroke="#5E4630" stroke-width="2" stroke-linecap="round"/>
<rect x="364" y="34" width="208" height="92" rx="4" fill="#0F5F4A" stroke="#A9794A" stroke-width="5"/>
<rect x="364" y="124" width="208" height="5" fill="#8A5A33"/>
<text x="468" y="66" text-anchor="middle" font-size="17" font-weight="600" fill="#EAF7F1">ยินดีต้อนรับ</text>
<path d="M410 76 Q468 84 526 76" fill="none" stroke="#EAF7F1" stroke-width="2" stroke-linecap="round" opacity=".7"/>
<path d="M386 100H420M386 110H410M520 102H550" stroke="#EAF7F1" stroke-width="2" stroke-linecap="round" opacity=".45"/>
${KIDS.map(seated).join('')}
${KIDS.map(runner).join('')}
<g transform="translate(470,0)" class="kkc-tslot">${teacher(cfg)}</g>
${bubble('สวัสดีจ้ะ',2.9,'b1')}${bubble('เข้ามาเลย',4.3,'b2')}${bubble('พร้อมแล้วนะ',5.7,'b3')}
</svg>`}


function sceneWide(p){return `<svg class="kkc-scene" viewBox="0 44 1200 196" preserveAspectRatio="xMaxYMax slice" role="img" aria-label="ครูยืนยิ้มรอ ขณะที่นักเรียนวิ่งเข้าห้องเรียน">
<defs>
 <linearGradient id="${p}w" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFF4DC"/><stop offset="1" stop-color="#FFE6BA"/></linearGradient>
 <linearGradient id="${p}d" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#FFFBE8"/><stop offset="1" stop-color="#FFE29A"/></linearGradient>
 <linearGradient id="${p}r" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#FFD37A" stop-opacity=".6"/><stop offset="1" stop-color="#FFD37A" stop-opacity="0"/></linearGradient>
</defs>
<rect width="1200" height="240" fill="url(#${p}w)"/>
<rect y="196" width="1200" height="44" fill="#E8C48E"/><rect y="196" width="1200" height="3" fill="#D1A56A"/><g transform="translate(330,0)">
<rect x="0" y="44" width="50" height="152" fill="url(#${p}d)"/>
<path d="M0 44H52M50 44V196" stroke="#8A5A33" stroke-width="5"/>
<path d="M50 44 L74 53 L74 189 L50 196Z" fill="#B07A4A"/><circle cx="68" cy="124" r="2.4" fill="#F5D08A"/>
<polygon class="kkc-ray" points="190,112 290,112 372,196 236,196" fill="url(#${p}r)"/>
<rect x="190" y="40" width="100" height="72" rx="4" fill="#CBEAF5" stroke="#8A5A33" stroke-width="5"/>
<path d="M240 40V112M190 76H290" stroke="#8A5A33" stroke-width="3"/>
<circle cx="268" cy="58" r="11" fill="#FFE08A" opacity=".9"/>
<rect x="184" y="112" width="112" height="6" rx="3" fill="#A06B3F"/>
<g class="kkc-mote"><circle cx="215" cy="150" r="1.6" fill="#FFE7A8"/></g>
<g class="kkc-mote" style="animation-delay:-2s"><circle cx="262" cy="140" r="1.4" fill="#FFE7A8"/></g>
<g class="kkc-mote" style="animation-delay:-4s"><circle cx="318" cy="168" r="1.6" fill="#FFE7A8"/></g>
<circle cx="325" cy="68" r="13" fill="#fff" stroke="#8A5A33" stroke-width="3"/><path d="M325 68V60M325 68L331 71" stroke="#5E4630" stroke-width="2" stroke-linecap="round"/>
<rect x="364" y="34" width="208" height="92" rx="4" fill="#0F5F4A" stroke="#A9794A" stroke-width="5"/>
<rect x="364" y="124" width="208" height="5" fill="#8A5A33"/>
<text x="468" y="66" text-anchor="middle" font-size="17" font-weight="600" fill="#EAF7F1">ยินดีต้อนรับ</text>
<path d="M410 76 Q468 84 526 76" fill="none" stroke="#EAF7F1" stroke-width="2" stroke-linecap="round" opacity=".7"/>
<path d="M386 100H420M386 110H410M520 102H550" stroke="#EAF7F1" stroke-width="2" stroke-linecap="round" opacity=".45"/>
${KIDS.map(seated).join('')}
${KIDS.map(runner).join('')}
<g transform="translate(470,0)" class="kkc-tslot">${teacher(cfg)}</g>
${bubble('สวัสดีจ้ะ',2.9,'b1')}${bubble('เข้ามาเลย',4.3,'b2')}${bubble('พร้อมแล้วนะ',5.7,'b3')}
</g>
<rect x="1010" y="40" width="100" height="72" rx="4" fill="#CBEAF5" stroke="#8A5A33" stroke-width="5"/><path d="M1060 40V112M1010 76H1110" stroke="#8A5A33" stroke-width="3"/><rect x="1004" y="112" width="112" height="6" rx="3" fill="#A06B3F"/>
</svg>`}


const KEY='khunkhab.teacher';let memo=null;
const loadCfg=()=>{try{const v=localStorage.getItem(KEY);return v?JSON.parse(v):memo}catch(e){return memo}};
const storeCfg=c=>{memo=c;try{localStorage.setItem(KEY,JSON.stringify(c))}catch(e){}};
cfg=Object.assign({},DEFAULT_CFG,loadCfg()||{});
let onSave=null;
const PENCIL='<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg>';
const _nodes={};let _uid=0;
function node(variant){
  const key=variant==='wide'?'wide':'std';
  if(_nodes[key])return _nodes[key];
  const n=document.createElement('div');n.className='kkc-card';
  n.innerHTML=key==='wide'?sceneWide('kk'+(++_uid)):scene('kk'+(++_uid));
  const b=document.createElement('button');b.type='button';b.className='kkc-edit';b.innerHTML=PENCIL+'ปรับครู';b.setAttribute('aria-label','เปลี่ยนตัวละครครู');b.onclick=()=>openModal(false);
  n.appendChild(b);randomizeKids(n);_nodes[key]=n;return n;
}
const setTeacher=c=>document.querySelectorAll('.kkc-tslot').forEach(g=>g.innerHTML=teacher(c));
document.addEventListener('animationiteration',e=>{if(e.animationName==='kkc-run'&&e.target.dataset&&e.target.dataset.i==='0')randomizeKids()});

let back=null,draft=null,first=false;
const q=s=>back.querySelector(s);
function buildModal(){
  back=document.createElement('div');back.className='kkc-back';back.hidden=true;
  back.innerHTML=`<div class="kkc-modal" role="dialog" aria-modal="true" aria-labelledby="kkcT">
    <header><h3 id="kkcT"></h3><p id="kkcS"></p></header>
    <div class="kkc-prev" id="kkcP"></div>
    <div class="kkc-body">
      <div><span class="kkc-lbl">แบบตัวละคร</span><div class="kkc-opts" id="kkcStyle"></div></div>
      <div><span class="kkc-lbl">สีผิว</span><div class="kkc-opts" id="kkcSkin"></div></div>
      <div><span class="kkc-lbl">สีผม</span><div class="kkc-opts" id="kkcHair"></div></div>
      <div><span class="kkc-lbl">สีเสื้อ</span><div class="kkc-opts" id="kkcShirt"></div></div>
      <div><span class="kkc-lbl">เครื่องประดับ</span><div class="kkc-opts"><button type="button" class="kkc-opt" id="kkcGl" aria-pressed="false">แว่นตา</button></div></div>
    </div>
    <div class="kkc-foot"><button type="button" class="kkc-btn kkc-ghost" id="kkcRnd">สุ่มตัวละคร</button>
      <span><button type="button" class="kkc-btn kkc-ghost" id="kkcCancel">ยกเลิก</button><button type="button" class="kkc-btn" id="kkcSave"></button></span></div>
  </div>`;
  document.body.appendChild(back);
  q('#kkcGl').onclick=()=>{draft.glasses=!draft.glasses;refresh()};
  q('#kkcRnd').onclick=()=>{draft={style:pick(T_STYLES)[0],skin:pick(SKINS),hair:pick(T_HAIR),shirt:pick(T_SHIRT),glasses:Math.random()<.35};refresh()};
  q('#kkcSave').onclick=()=>{cfg=Object.assign({},draft,{t:Date.now()});storeCfg(cfg);setTeacher(cfg);close();if(onSave){try{onSave(cfg)}catch(e){}}};
  q('#kkcCancel').onclick=cancel;
  back.addEventListener('click',e=>{if(e.target===back&&!first)cancel()});
  document.addEventListener('keydown',e=>{if(e.key==='Escape'&&back&&!back.hidden&&!first)cancel()});
}
function swatch(id,key,list){
  const h=q(id);h.innerHTML=list.map(c=>`<button type="button" class="kkc-sw" data-v="${c}" style="background:${c}" aria-label="${c}" aria-pressed="${draft[key]===c}"></button>`).join('');
  h.querySelectorAll('.kkc-sw').forEach(b=>b.onclick=()=>{draft[key]=b.dataset.v;refresh()});
}
function refresh(){
  q('#kkcStyle').innerHTML=T_STYLES.map(([v,l])=>`<button type="button" class="kkc-opt" data-v="${v}" aria-pressed="${draft.style===v}">${l}</button>`).join('');
  q('#kkcStyle').querySelectorAll('.kkc-opt').forEach(b=>b.onclick=()=>{draft.style=b.dataset.v;refresh()});
  swatch('#kkcSkin','skin',SKINS);swatch('#kkcHair','hair',T_HAIR);swatch('#kkcShirt','shirt',T_SHIRT);
  q('#kkcGl').setAttribute('aria-pressed',draft.glasses);
  setTeacher(draft);
}
function close(){back.hidden=true}
function cancel(){setTeacher(cfg);close()}
function openModal(isFirst){
  if(!back)buildModal();
  first=!!isFirst;draft=Object.assign({},cfg);
  q('#kkcT').textContent=first?'เลือกครูของคุณ':'ปรับตัวละครครู';
  q('#kkcS').textContent=first?'ตัวละครนี้จะรอต้อนรับนักเรียนในหน้าแรก เปลี่ยนได้ทุกเมื่อ':'เปลี่ยนแล้วจะเห็นในฉากทันที';
  q('#kkcSave').textContent=first?'เริ่มใช้งาน':'บันทึก';
  q('#kkcCancel').style.display=first?'none':'';
  q('#kkcP').innerHTML=scene('kkp'+(++_uid));randomizeKids();
  back.hidden=false;refresh();
}
const valid=c=>c&&T_STYLES.some(x=>x[0]===c.style);
/* ซิงก์กับบัญชี: callApi(action, body) → Promise<{ok,...}|null>
 *  - บัญชีมีค่าอยู่แล้วและใหม่กว่า/เท่ากับในเครื่อง → ใช้ของบัญชี (ครูเปิดเครื่องใหม่ไม่ต้องเลือกซ้ำ)
 *  - ในเครื่องใหม่กว่า (หรือบัญชียังไม่มี) → ส่งขึ้นบัญชี
 *  - ไม่มีทั้งสองที่ → เปิดหน้าเลือกตัวละครครั้งแรก
 *  - หลังบ้านยังไม่ได้ติดตั้ง Profile.gs / ติดต่อไม่ได้ → ใช้ค่าในเครื่องตามเดิม */
async function sync(callApi){
  onSave=c=>callApi('saveTeacherAvatar',{avatar:c});
  let r=null;try{r=await callApi('getTeacherAvatar',{})}catch(e){}
  const local=loadCfg(),srv=r&&r.ok&&valid(r.avatar)?r.avatar:null;
  if(srv&&(!local||(srv.t||0)>=(local.t||0))){cfg=Object.assign({},DEFAULT_CFG,srv);storeCfg(cfg);setTeacher(cfg);return}
  if(valid(local)){cfg=Object.assign({},DEFAULT_CFG,local);setTeacher(cfg);if(r&&r.ok){try{callApi('saveTeacherAvatar',{avatar:Object.assign({},cfg,{t:cfg.t||Date.now()})})}catch(e){}}return}
  openModal(true);
}
window.kkClassroom={node,sync,firstRun(){if(!loadCfg())openModal(true)},open(){openModal(false)}};
})();
