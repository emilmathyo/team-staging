/* A picture can be a practice: a list of small screens. The person presses the marked button (tap) and sees the next one. Nothing is sent or saved. */
/* The short guides: a welcome after the first login and one for each app, the first time it is opened.
   Simple English for everybody. Each person sees a guide once on each phone. Settings > Guides shows them again.
   Used by index.html and stock/index.html. No names and no data here. */
(() => {
const CSS = `
#gd{position:fixed;inset:0;z-index:28;background:rgba(0,0,0,.62);display:grid;place-items:end center;font:16px/1.45 Inter,system-ui,sans-serif;animation:gdf .2s}
#gd *{box-sizing:border-box}#gd .gb{width:100%;max-width:440px;max-height:100%;overflow:auto;background:light-dark(#fff,#161616);color:light-dark(#000,#fff);border-radius:24px 24px 0 0;display:grid;animation:gdu .28s ease-out;padding-bottom:env(safe-area-inset-bottom)}
@media (min-width:520px){#gd{place-items:center;padding:20px}#gd .gb{border-radius:24px}}
#gd .gh{position:absolute;left:0;right:0;bottom:9px;text-align:center;font:600 13px Inter,sans-serif;color:#ffb020}#gd .gh.ok{color:#5fd0a8}#gd .pr .s{margin-top:8px}#gd .pr .s.ap{margin-top:22px}
#gd button.c,#gd button.b{font-family:inherit;text-align:left;color:#fff;width:100%;font-size:14px;cursor:pointer}#gd button.b{color:#000;text-align:center;border:0;font-size:17px}#gd .sm2{min-height:42px;font-size:15px!important}
#gd .tp{position:relative;animation:gdq 1.5s infinite!important}#gd .tp::after{content:'';position:absolute;right:4%;bottom:-13px;width:26px;height:30px;z-index:2;pointer-events:none;animation:gdh 1.5s infinite;background:no-repeat center/contain url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 26 30'%3E%3Cpath d='M9 28c-3-4-6-8-7-11-1-2 2-3 3-1l3 3V4c0-3 4-3 4 0v8c0-2 4-2 4 0v1c0-2 4-2 4 1v1c0-2 3-2 3 1 0 5-1 8-3 12z' fill='%23fff' stroke='%23000' stroke-width='1.6' stroke-linejoin='round'/%3E%3C/svg%3E")}
@keyframes gdq{0%{box-shadow:0 0 0 0 #ffb020}70%,100%{box-shadow:0 0 0 12px #ffb02000}}@keyframes gdh{0%,100%{translate:0 0}50%{translate:0 -6px}}
#gd .ga{position:relative;height:236px;background:radial-gradient(110% 90% at 50% 0,#333,#101010 65%,#000);color:#fff;display:grid;place-items:center;overflow:hidden;color-scheme:dark}
#gd .gx{position:absolute;top:10px;right:10px;background:rgba(255,255,255,.12);color:#fff;border:0;border-radius:99px;min-height:40px;padding:0 16px;font:600 14px Inter,sans-serif;z-index:2}
#gd .gk{position:absolute;top:20px;left:20px;font:600 13px Inter,sans-serif;color:#ffb020}
#gd .gt{padding:22px 22px 6px;min-height:172px}#gd h2{font:700 22px/1.2 "Space Grotesk",Inter,sans-serif;margin:0 0 8px;outline:0}#gd p{margin:0 0 6px;color:light-dark(#444,#c8c8c8)}#gd p b{color:light-dark(#000,#fff)}
#gd .gn{display:flex;align-items:center;gap:10px;padding:10px 22px 20px}#gd .gp{flex:1;display:flex;gap:6px}#gd .gp i{width:7px;height:7px;border-radius:9px;background:light-dark(#d0d0d0,#444);transition:width .2s}#gd .gp i.on{width:22px;background:#ffb020}
#gd .gn button{min-height:48px;border-radius:12px;padding:0 20px;font:700 16px Inter,sans-serif;border:1px solid light-dark(#d0d0d0,#444);background:none;color:inherit}#gd .gn .go{background:light-dark(#000,#fff);color:light-dark(#fff,#000);border-color:transparent}
#gd button:focus-visible{outline:3px solid #ffb020;outline-offset:2px}
#gd .s{width:264px;margin-top:22px;display:grid;gap:8px;font-size:14px}#gd .c{background:#242424;border:1px solid #3d3d3d;border-radius:12px;padding:10px 12px;display:flex;align-items:center;gap:10px}#gd .c span{flex:1}#gd .c small{display:block;color:#a8a8a8;font-size:12px}
#gd .b{background:#fff;color:#000;border-radius:12px;min-height:52px;display:grid;place-items:center;font-weight:700;font-size:17px;animation:gdp 2s infinite}#gd .pl{border-radius:7px;padding:2px 9px;font-weight:700;font-size:12px;color:#fff;background:#0b6248}#gd .pl.r{background:#c62828}#gd .pl.w{background:#ffb020;color:#000}
#gd .ap{width:300px;grid-template-columns:1fr 1fr;margin-top:44px}#gd .ap .c{display:grid;justify-items:center;text-align:center;gap:0;padding:5px 4px;line-height:1.25}#gd .st{padding:7px 12px}#gd .st i{font:700 13px Inter,sans-serif;color:#ffb020;width:10px}#gd .c.st>svg{width:24px;height:24px}#gd .sy{flex:none;width:24px;text-align:center;font-size:17px;line-height:24px}#gd .c>svg{width:28px;height:28px;flex:none}#gd .big{width:118px;height:118px;margin-top:14px}#gd .roll{animation:gdr 7s linear infinite}
#gd .in{animation:gdi .4s backwards}#gd .in:nth-child(2){animation-delay:.18s}#gd .in:nth-child(3){animation-delay:.36s}#gd .in:nth-child(4){animation-delay:.54s}
#gd .ty{display:inline-block;overflow:hidden;white-space:nowrap;vertical-align:bottom;border-right:2px solid #ffb020;animation:gdt 2.4s steps(21) both}#gd .ds{display:flex;gap:16px;justify-content:center;margin-top:6px}#gd .ds i{width:18px;height:18px;border-radius:50%;border:2px solid #fff;animation:gdd .1s forwards}#gd .ds i:nth-child(1){animation-delay:.4s}#gd .ds i:nth-child(2){animation-delay:.7s}#gd .ds i:nth-child(3){animation-delay:1s}#gd .ds i:nth-child(4){animation-delay:1.3s}
#gd .ring{animation:gdg 2.2s ease-out infinite;transform-origin:60px 60px}
@keyframes gdf{from{opacity:0}}@keyframes gdu{from{translate:0 40px;opacity:0}}@keyframes gdi{from{opacity:0;translate:0 10px}}@keyframes gdr{to{rotate:360deg}}@keyframes gdt{from{width:0}to{width:var(--w,158px)}}@keyframes gdd{to{background:#fff}}@keyframes gdg{from{scale:.4;opacity:1}to{scale:1;opacity:0}}@keyframes gdp{0%,60%,100%{scale:1}75%{scale:.95}}
@keyframes gdm{0%{box-shadow:0 0 0 0 #ffb020}70%,100%{box-shadow:0 0 0 18px #ffb02000}}.gd-pt{outline:3px solid #ffb020!important;outline-offset:3px;border-radius:14px;animation:gdm 1.4s 6}
@media (prefers-reduced-motion:reduce){#gd .tp{outline:3px solid #ffb020}#gd,#gd *,.gd-pt{animation-duration:.01s!important;animation-delay:0s!important;animation-iteration-count:1!important}}`;
const svg = (x, c = 'big') => `<svg class="${c}" viewBox="0 0 120 120" fill="none" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${x}</svg>`;
const TYRE = svg('<circle cx="60" cy="60" r="52" fill="#1b1b1b" stroke="#fff" stroke-width="5"/><circle cx="60" cy="60" r="43" stroke="#555" stroke-width="4" stroke-dasharray="7 9"/><circle cx="60" cy="60" r="28" fill="#ffb020"/><circle cx="60" cy="60" r="7" fill="#1b1b1b"/><path d="M60 36v13M60 71v13M36 60h13M71 60h13" stroke="#1b1b1b" stroke-width="6"/>', 'big roll');
const PHONE = x => svg(`<rect x="32" y="8" width="56" height="104" rx="11" fill="#1b1b1b" stroke="#fff" stroke-width="4"/><path d="M54 102h12" stroke="#fff" stroke-width="3"/>${x}`);
const ICON = {
  Attendance: '<circle cx="21" cy="21" r="16" fill="#0b7a57"/><circle cx="21" cy="21" r="11.500" fill="#fff"/><path d="M21 14v7l5 3" stroke="#0b7a57" stroke-width="3"/>',
  'Stock count': '<path d="M5 15 21 6l16 9v21H5z" fill="#f4b740"/><path d="M12 21h18v15H12z" fill="#fff"/><path d="M12 26h18M12 31h18M21 26v10" stroke="#8a5a00" stroke-width="2"/>',
  Odoo: '<circle cx="21" cy="21" r="16" fill="#7a5cc0"/><circle cx="21" cy="21" r="7" fill="#fff"/>',
  Settings: '<circle cx="21" cy="21" r="10" stroke="#9aa4ad" stroke-width="7"/><path d="M21 4v6M21 32v6M4 21h6M32 21h6" stroke="#9aa4ad" stroke-width="6"/>' };
const card = (l, r = '') => `<div class="c in"><span>${l}</span>${r}</div>`, scene = (...x) => `<div class="s">${x.join('')}</div>`, pl = (t, c = '') => `<em class="pl ${c}" style="font-style:normal">${t}</em>`;
const tap = (l, c = '') => `<button class="b tp ${c}" data-g="t">${l}</button>`, tc = (l, r = '') => `<button class="c tp" data-g="t"><span>${l}</span>${r}</button>`, wh = t => `<em class="pl" style="font-style:normal;background:#fff;color:#000">${t}</em>`, box2 = (l, t) => `<div class="c"><span><small>${l}</small>${t}</span></div>`;
const phone = /iPhone|Android.*Mobile/.test(navigator.userAgent), icon = matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;

/* The icon on the phone: only the steps of the phone and browser in the hand. One button where the browser allows it (Android). */
const UA = navigator.userAgent, IOS = /iPhone/.test(UA); let ask = null;
addEventListener('beforeinstallprompt', e => { e.preventDefault(); ask = e; if (box && box.redo) box.redo(); });
addEventListener('appinstalled', () => { ask = null; });
const SH = '<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 15V3M8 7l4-4 4 4M7 11H5v10h14V11h-2"/></svg>', PLUS = '<svg viewBox="0 0 24 24" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" aria-hidden="true"><rect x="3" y="3" width="18" height="18" rx="5"/><path d="M12 8v8M8 12h8"/></svg>', sy = x => `<b class="sy">${x}</b>`;
function how() { // [browser, [icon, words] ...]
  if (/FBAN|FBAV|Instagram|; wv\)/.test(UA) || IOS && !/Safari\//.test(UA)) return ['', [sy(IOS ? '•••' : '⋮'), 'Open the menu'], [sy('↗'), IOS ? 'Open in Safari' : 'Open in Chrome']];
  if (IOS && /CriOS/.test(UA)) return ['Chrome', [SH, 'Share, next to the address'], [PLUS, 'Add to Home Screen'], [sy('✓'), 'Add']];
  if (IOS && /FxiOS|EdgiOS|OPT\//.test(UA)) return ['your browser', [SH, 'Share'], [PLUS, 'Add to Home Screen'], [sy('✓'), 'Add']];
  if (IOS) return ['Safari', ...(Number((UA.match(/Version\/(\d+)/) || [])[1]) >= 26 ? [[sy('•••'), 'Next to the address']] : []), [SH, 'Share'], [PLUS, 'Add to Home Screen']];
  if (/SamsungBrowser/.test(UA)) return ['Samsung Internet', [sy('☰'), 'Menu, at the bottom'], [sy('+'), 'Add page to'], [PLUS, 'Home screen']];
  return [/Firefox/.test(UA) ? 'Firefox' : /EdgA|OPR/.test(UA) ? 'your browser' : 'Chrome', [sy('⋮'), 'Menu, next to the address'], [PLUS, 'Add to Home screen'], [sy('✓'), 'Install or Add']];
}
const addIcon = () => { let was = false; try { was = !!localStorage.getItem('tm_linked'); } catch (e) {} const [w, ...L] = how();
  const after = !w ? 'Then you can add it to your phone from there.' : IOS ? was ? 'You already used check in here. After this, ask for a <b>phone reset</b>.' : 'Do it <b>before</b> your first check in. Then always open the page from the new icon.' + (window.SEC_ ? ' The icon must be approved one more time.' : '') : 'Then open the page from the new icon, like an app.';
  return ask ? [scene('<button class="b" data-g="i" style="border:0;width:100%;color:#000">Add to Home screen</button>'), 'Put this page on your phone', 'Press the white button, then <b>Install</b>. ' + after]
    : [scene(...L.map(([i, t], k) => `<div class="c in st"><i>${k + 1}</i>${i}<span>${t}</span></div>`)), w ? 'Put this page on your phone' : 'Open it in your browser', (w ? `In ${w}, press these ${L.length === 2 ? 'two' : 'three'} buttons. ` : 'You opened this page inside another app. ') + after]; };

/* each step: [picture, title, text]. A step that is false is left out. */
const G = {
  home: c => ['Welcome', [
    [TYRE, 'Welcome, ' + c.name, 'This is the mathyo tyres team page. Learn how to use it in <b>1 minute</b>.'],
    [(() => { const A = [['Attendance', 'Check in and out'], ['Stock count', 'Count the tyres'], ['Odoo', 'Tyres, cars, issues'], ['Settings', 'Change your PIN']].filter(a => c.apps.includes(a[0])), g = on => `<div class="s ap">${A.map((a, k) => `<${on && !k ? 'button data-g="t" class="c tp"' : 'div class="c"'}><svg viewBox="0 0 42 42" fill="none" stroke-linecap="round" aria-hidden="true">${ICON[a[0]]}</svg><b>${a[0]}</b><small>${a[1]}</small></${on && !k ? 'button' : 'div'}>`).join('')}</div>`; return [g(1), scene(tc('<b>' + A[0][0] + '</b><small>You are inside the app</small>', wh('Home'))), g(0)]; })(), 'These are your apps', 'Press an app to open it. Press <b>Home</b> at the top to come back.'],
    [`<div style="display:grid;justify-items:center;gap:14px">${svg('<rect x="24" y="52" width="72" height="54" rx="12" fill="#ffb020"/><path d="M40 52V38a20 20 0 0 1 40 0v14" stroke="#fff" stroke-width="8"/><path d="M60 72v14" stroke="#1b1b1b" stroke-width="8"/>')}<div class="ds"><i></i><i></i><i></i><i></i></div></div>`, 'Keep your PIN secret', 'Do not give your PIN to anyone. Everything you do is saved with your name. On a shop iPad, press <b>Log out</b> when you finish.'],
    phone && !icon && addIcon,
    [svg('<circle cx="60" cy="60" r="46" fill="#0b6248"/><path d="m40 61 14 14 27-30" stroke="#fff" stroke-width="9"/>'), 'You are ready', 'Each app has its own short guide. You see it when you open the app. To see a guide again, open <b>Settings</b>.']]],
  att: c => ['Attendance', [
    [[scene(tap('Check in')), scene(card('<b>You are checked in</b><small>08:02 – now</small>', pl('In')), tap('Check out')), scene(card('<b>You are checked out</b><small>08:02 – 18:05 · 10 h 03 min</small>', '✓'))], 'Check in when you arrive', 'Press <b>Check in</b> when you start work. Press <b>Check out</b> when you go home. Do it every day.'],
    [[scene('<div class="c"><span><b>Use your location?</b><small>Your phone asks this the first time</small></span></div>', tap('Allow')), svg('<circle class="ring" cx="60" cy="60" r="56" fill="#ffb02055" stroke="#ffb020" stroke-width="2"/><path d="M60 92S34 66 34 48a26 26 0 0 1 52 0c0 18-26 44-26 44z" fill="#ffb020"/><circle cx="60" cy="48" r="10" fill="#1b1b1b"/>')], 'You must be at the shop', 'It works only at Al Quoz or DIP. When your phone asks for your location, press <b>Allow</b>. Your location is read only when you press the button.'],
    [PHONE('<circle cx="60" cy="46" r="10" fill="#ffb020"/><path d="M43 78c0-12 7-18 17-18s17 6 17 18z" fill="#ffb020"/>'), 'Use your own phone', 'Your first check in links your phone to you. Do not use the shop iPad or the phone of a friend. New phone? Ask for a <b>phone reset</b>.'],
    [[scene(tap('I forgot, or it does not work', 'sm2')), scene(tc('I forgot'), card('My location does not work'), card('I am at a customer')), scene(card('I forgot', '✓'), box2('Time', '<b>08:00</b>'), tap('Send', 'sm2')), scene(card('Check in 08:00<small>I forgot</small>', pl('Waiting', 'w')))], 'Did you forget?', 'Choose what happened and the time, then press <b>Send</b>. The time counts after it is approved.'],
    c.team && [[scene(card('<b>Al Quoz</b><small>07:58 – now</small>', pl('In')), card('<b>DIP</b><small>08:52 – now</small>', pl('Late', 'w')), tc('Request: check in 08:00', wh('Yes'))), scene(card('Request: check in 08:00', pl('Added')))], 'See the team', 'Press <b>Team</b> to see who is in, who is late and who did not check out. Answer the requests with <b>Yes</b> or <b>No</b>.']]],
  odoo: c => ['Odoo', [
    c.boss && [[scene(card('Issue #12', pl('Open', 'r')), tap('Fixed', 'sm2')), scene(card('Issue #12', pl('Fixed')))], 'Your dashboard', 'Here you decide what is added to Odoo. You also set each reported issue to Open, In process or Fixed.'],
    c.checker && [[scene(card('<b>3 tyres to check</b><small>Sent by the team</small>', pl('Pending', 'r')), tap('Check and add all 3', 'sm2')), scene(card('2 tyres', pl('Added')), card('1 tyre', pl('To decide', 'w')))], 'Check new tyres', 'The team sends tyres and vehicles that are not in Odoo. Press <b>Check and add</b>. The right ones are added to Odoo. The rest waits under <b>To decide</b>.'],
    [[scene(tc('<b>Add a tyre</b>', '›'), card('<b>Add a vehicle</b>', '›')), scene(box2('Size, load and speed, brand, model', '…'), card('Or take a photo', '📷'))], 'Not in Odoo? Add it', 'You cannot find a tyre or a car in Odoo? Open <b>Add on Odoo</b> and choose a tyre or a vehicle.'],
    [[scene('<div class="c"><span><small>Size, load and speed, brand, model</small><span class="ty" style="--w:232px;font-size:12.5px">235/35R19 91Y RoadX RXMotion DU71</span></span></div>', tap('Check', 'sm2')), scene(card('235/35R19 91Y RoadX RXMotion DU71', pl('Pending', 'r')))], 'Type what you see on the tyre', 'Write it in this order: size, load and speed, brand, model. Or take a photo. Then press <b>Check</b>.'],
    [[scene(card('<b>Which one is it?</b>'), tc('235/35R19 91Y', '›'), card('235/35R19 87W', '›')), scene(card('235/35R19 91Y', pl('Completed')))], 'The page checks it for you', 'In Odoo already? You see the exact name. If not, it is checked and then added. Sometimes the page asks <b>Which one is it?</b> Press the right one.'],
    [[scene(box2('What is wrong in Odoo?', 'I cannot print the invoice'), tap('Send', 'sm2')), scene(card('Issue #12', pl('Open', 'r')), card('Issue #12', pl('In process', 'w')), card('Issue #12', pl('Fixed')))], 'Something wrong in Odoo?', 'Open <b>Report an issue</b>. Write it in any language and add a photo. You can follow your issue until it is fixed.'],
    c.fix && [[scene(card('<b>1.</b> Read what is wrong'), card('<b>2.</b> Fix it in Odoo'), tap('Done, check it', 'sm2')), scene(card('Checked in Odoo', pl('Fixed')))], c.fix === 'To fix' ? 'Things to fix' : 'The Auditor', `Open <b>${c.fix}</b>. It shows mistakes in Odoo and how to fix them. When you finish, press <b>Done, check it</b>. ${c.fix === 'To fix' ? 'You cannot fix it? Press <b>Need help</b>.' : 'When someone needs help, you see it on the home page.'}`]]],
  icon: () => ['On your phone', [addIcon]],
  users: c => ['Users', [
    [scene(card('<b>Super admin</b>', 'Everything'), card('<b>Administrator</b>', 'Odoo dashboard'), card('<b>Team</b>', 'Own work')), 'Everyone in one list', 'People are in groups by level. New people are at the end, under <b>No rights yet</b>. They cannot log in.'],
    [[scene(tc('<b>New person</b><small>No rights yet</small>', wh('Change'))), scene(tc('Can log in', '☐')), scene(card('Can log in', '☑'), tap('Save', 'sm2')), scene('<div class="c"><span>New PIN</span><b style="letter-spacing:3px">● ● ● ●</b></div>')], 'Let someone log in', 'Press <b>Change</b>, tick <b>Can log in</b> and save. You see the new PIN <b>one time</b>. Give it only to that person.'],
    [scene(card('Stock count', '✓'), card('Odoo', '✓'), card('Auditor', '')), 'Choose their apps', 'Tick only the apps and shops they need. Everyone who can log in also gets Attendance and Settings.'],
    [[scene(card('Forgot the PIN', pl('Make a new PIN')), tc('New phone', wh('Reset phone')), card('Left the company', pl('Can log in: off', 'r'))), scene(card('Phone reset<small>The next check in links the new phone</small>', '✓'))], 'When something changes', 'Press <b>Change</b> next to the name. Make a new PIN, reset the phone, or untick <b>Can log in</b>. Their old work stays saved.']]],
  stock: c => ['Stock count', c.manager ? [
    [[scene(tap('Start count wave')), scene(card('Count wave', pl('Open')), card('Zone A', ''), card('Zone B', ''))], 'Start the count', 'Choose the shop. Press <b>Start count wave</b> when the team is ready. Every count starts from zero.'],
    [scene(card('Zone A', pl('Done')), card('Zone B', pl('Counting', 'w')), card('Zone C', '')), 'Follow the zones', 'See which zones are done. Press <b>Live report</b> or <b>Dashboard</b> to see the numbers at any time.'],
    [[scene(card('All zones are done', '✓'), tap('Close count wave', 'sm2')), scene(card('Report', pl('Sent by email')))], 'Close the count', 'When all zones are done, press <b>Close count wave and get the report</b>. The report is sent by email.']] : [
    [[scene(tc('<b>Zone A</b><small>Not counted yet</small>', wh('Start')), card('<b>Zone B</b><small>Not counted yet</small>')), scene(card('<b>Zone A</b><small>Counting now</small>', pl('Counting', 'w')))], 'Count one zone at a time', 'Press <b>Start</b> on your zone. If you see <b>No count is open</b>, please wait. The count has not started yet.'],
    [svg('<rect x="12" y="26" width="96" height="60" rx="8" fill="#ffb020"/><path d="M60 26V10M36 104V86M84 104V86" stroke="#fff" stroke-width="5"/><circle cx="60" cy="56" r="19" stroke="#1b1b1b" stroke-width="7"/><path d="m47 69 26-26" stroke="#1b1b1b" stroke-width="7"/>'), 'Put the sign on the zone', 'Use the sign <b>Counting – do not take</b>. Nobody takes tyres from this zone until you finish. Sold a tyre from it? Bill it in Odoo first, then count.'],
    [[scene('<div class="c"><span><small>Size or brand</small><span class="ty">205 55 16 michelin</span></span></div>', tc('205/55R16 91V Michelin', '›')), scene(card('<b>205/55R16 91V Michelin</b><small>Now choose the year</small>', '✓'))], 'Find the tyre', 'Type the size or the brand and press the tyre. Not there? Press <b>Tyre not in the list? Add it</b>.'],
    [[scene(tc('Year', '2024&nbsp; <b style="color:#ffb020">2025</b>&nbsp; 2026')), scene(card('Year', '<b>2025</b>'), tc('How many?', '−&nbsp; <b>1</b>&nbsp; <b style="color:#ffb020">+</b>')), scene(card('Year', '<b>2025</b>'), card('How many?', '<b>2</b>'), tap('Save', 'sm2')), scene(card('<b>2</b> × 205/55R16', pl('Saved')))], 'Year and how many', 'Look at the year on the tyre and choose it. Set how many you see. Press <b>Save</b>.'],
    [[scene(tap('Zone finished')), scene(card('Zone A', pl('Done')))], 'Finish the zone', 'Everything counted? Press <b>Zone finished</b>. Made a mistake? Press <b>Reopen to fix</b>. If you see <b>⚠ to check</b>, press it and look again.']]]
};

const KEY = 'tm_guide2', read = () => { try { return JSON.parse(localStorage.getItem(KEY) || '{}') || {}; } catch (e) { return {}; } };
const esc = s => String(s).replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
let box = null, keys = null, back = null;
/* after the guide: the real button lights up for a moment */
const REAL = { home: '[data-app=att],.apps button', att: '#am', odoo: '[data-app=T],[data-t=add]', stock: '[data-a=startZone],[data-a=startWave]' };
const mark = id => setTimeout(() => { const e = document.querySelector((REAL[id] || '').split(',')[0] || 'x') || document.querySelector((REAL[id] || '').split(',')[1] || 'x'); if (!e) return; e.classList.add('gd-pt'); const off = () => e.classList.remove('gd-pt'); e.addEventListener('click', off, { once: true }); setTimeout(off, 9000); }, 350);
function close() { if (!box) return; removeEventListener('keydown', keys, true); box.remove(); box = null; if (back && back.isConnected) back.focus(); }
function show(id, c, end) {
  close(); if (!document.getElementById('gdc')) { const s = document.createElement('style'); s.id = 'gdc'; s.textContent = CSS; document.head.append(s); }
  const [t, all] = G[id]({ ...c, name: esc(c.name) }), L = all.filter(Boolean); let i = 0, f = 0, x0 = null; back = document.activeElement;
  const done = () => { close(); if (end) end(); };
  const step = n => { if (n >= L.length) return done(); if (n < 0) return; if (n !== i) f = 0; i = n; const [p0, h, b] = typeof L[i] === 'function' ? L[i]() : L[i], F = Array.isArray(p0) ? p0 : null, end_ = F && f === F.length - 1, p = F ? F[f] + `<span class="gh${end_ ? ' ok' : ''}" role="status">${end_ ? '✓ Well done. This was only practice' : 'Practice: press the marked button'}</span>` : p0, last = i === L.length - 1;
    box.innerHTML = `<div class="gb" role="dialog" aria-modal="true" aria-labelledby="gdh"><div class="ga${F ? ' pr' : ''}"><span class="gk">${t}</span>${last ? '' : '<button class="gx" data-g="x">Skip</button>'}${p}</div><div class="gt"><h2 id="gdh" tabindex="-1">${h}</h2><p>${b}</p></div><div class="gn"><span class="gp" role="img" aria-label="Step ${i + 1} of ${L.length}">${L.map((_, k) => `<i class="${k === i ? 'on' : ''}"></i>`).join('')}</span>${i ? '<button data-g="b">Back</button>' : ''}<button class="go" data-g="n">${last ? id === 'icon' ? 'Done' : 'Start' : 'Next'}</button></div></div>`;
    (f && box.querySelector('.tp') || box.querySelector(f ? '.go' : 'h2')).focus({ preventScroll: true }); };
  box = document.createElement('div'); box.id = 'gd'; document.body.append(box);
  box.onclick = e => { const g = e.target.closest('button')?.dataset.g; if (g === 'i' && ask) { const a = ask; ask = null; a.prompt(); a.userChoice.then(r => { if (box) step(r.outcome === 'accepted' ? i + 1 : i); }); } if (g === 'x') done(); if (g === 't') { f++; step(i); } if (g === 'n') { if (i === L.length - 1) mark(id); step(i + 1); } if (g === 'b') step(i - 1); };
  box.ontouchstart = e => { x0 = e.touches[0].clientX; }; box.ontouchend = e => { if (x0 === null) return; const d = e.changedTouches[0].clientX - x0; x0 = null; if (d < -60 && i < L.length - 1) step(i + 1); if (d > 60) step(i - 1); };
  keys = e => { if (e.key === 'Escape') done(); else if (e.key === 'ArrowRight') step(i + 1); else if (e.key === 'ArrowLeft') step(i - 1); else if (e.key === 'Tab') { const B = [...box.querySelectorAll('button')], k = B.indexOf(document.activeElement); B[(k + (e.shiftKey ? -1 : 1) + B.length) % B.length].focus(); } else { if (/^\d$/.test(e.key)) e.stopPropagation(); return; } e.preventDefault(); e.stopPropagation(); };
  box.redo = () => { if (L[i] === addIcon) step(i); }; addEventListener('keydown', keys, true); step(0);
}
/* Once per person: remembered with the login (c.seen, c.tell) and on this phone. It counts from the moment it is shown, so a refresh or a log out halfway does not bring it back. */
const told = {};
function first(id, c) {
  if (box) return; const a = read(), here = (a[c.name] || {})[id], there = (c.seen || []).includes(id);
  if (!here) { (a[c.name] = a[c.name] || {})[id] = 1; try { localStorage.setItem(KEY, JSON.stringify(a)); } catch (e) {} }
  const k = c.name + '|' + id, now = told[k]; told[k] = 1; if (!there && !now && c.tell) c.tell(id);
  if (!here && !there && !now) show(id, c);
}
window.Guide = { canAdd: phone && !icon, show, close, first };
})();
