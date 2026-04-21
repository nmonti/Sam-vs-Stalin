(function () {
  'use strict';

  const canvas = document.getElementById('gameCanvas');
  const ctx = canvas.getContext('2d');

  const W = 800, H = 600;
  const HP_H = 44;       // height of the HP bar strip at the top
  const MID = W / 2;     // Sam stays left of this, Stalin stays right of it

  // ── Constants ──────────────────────────────────────────────────────────────
  const CHAR_W = 55, CHAR_H = 88;
  const PROJ_W = 40, PROJ_H = 25;
  const SAM_SPEED = 3, STALIN_SPEED = 5, PROJ_SPEED = 7;
  const HIT_DMG = 25;
  const AI_MOVE_MS = 250, AI_SHOOT_MS = 500;

  // ── State ──────────────────────────────────────────────────────────────────
  const S = { MENU: 0, PLAYING: 1, VICTORY: 2, DEFEAT: 3 };
  let state = S.MENU;
  let mode = 1;           // 1 = single-player, 2 = two-player
  let winner = null;      // 'sam' | 'stalin'

  // ── Asset loading ──────────────────────────────────────────────────────────
  const img = {};
  const assetList = [
    ['sam',        '../sam.gif'],
    ['stalin',     '../Stalin.gif'],
    ['usaFlag',    '../USA.gif'],
    ['ussrFlag',   '../USSR.gif'],
    ['background', '../Alaska.jpg'],
    ['menuBg',     '../commies.jpg'],
  ];
  let loadedCount = 0;
  assetList.forEach(([key, src]) => {
    const el = new Image();
    el.onload = el.onerror = () => { loadedCount++; };
    el.src = src;
    img[key] = el;
  });
  function imgReady(key) {
    const el = img[key];
    return el && el.complete && el.naturalWidth > 0;
  }

  // ── Entity factory helpers ─────────────────────────────────────────────────
  function makeSam() {
    return { x: 50, y: HP_H + 120, w: CHAR_W, h: CHAR_H, hp: 100 };
  }
  function makeStalin() {
    return { x: W - 50 - CHAR_W, y: HP_H + 120, w: CHAR_W, h: CHAR_H, hp: 100 };
  }
  function makeProj() {
    return { x: 0, y: 0, w: PROJ_W, h: PROJ_H, active: false };
  }

  let sam, stalin, usaProj, ussrProj;
  let aiMoveMs = 0, aiShootMs = 0, aiDir = 0;

  function resetGame() {
    sam      = makeSam();
    stalin   = makeStalin();
    usaProj  = makeProj();
    ussrProj = makeProj();
    aiMoveMs = 0; aiShootMs = 0; aiDir = 0;
    winner   = null;
    // clear any stale key state so held keys don't carry over
    for (const k in pressed) pressed[k] = false;
    state = S.PLAYING;
  }

  // ── Input ──────────────────────────────────────────────────────────────────
  const pressed = {};

  document.addEventListener('keydown', e => {
    // Prevent page scrolling for game keys
    if (['Space','ArrowUp','ArrowDown','ArrowLeft','ArrowRight','Numpad0'].includes(e.code)) {
      e.preventDefault();
    }
    pressed[e.code] = true;

    if (state === S.MENU) {
      if (e.code === 'Digit1') { mode = 1; resetGame(); }
      if (e.code === 'Digit2') { mode = 2; resetGame(); }
      return;
    }

    if (state === S.PLAYING) {
      if (mode === 1 && e.code === 'Space')    fireUSA();
      if (mode === 2 && e.code === 'CapsLock') fireUSA();
      if (mode === 2 && e.code === 'Numpad0')  fireUSSR();
    }

    if (state === S.VICTORY || state === S.DEFEAT) {
      if (e.code === 'Enter' || e.code === 'KeyR') resetGame();
      if (e.code === 'Escape' || e.code === 'KeyM') state = S.MENU;
    }
  });

  document.addEventListener('keyup', e => { pressed[e.code] = false; });

  // ── Shooting ───────────────────────────────────────────────────────────────
  function fireUSA() {
    if (!usaProj.active) {
      usaProj.x = sam.x + sam.w;
      usaProj.y = sam.y + sam.h / 2 - PROJ_H / 2;
      usaProj.active = true;
    }
  }
  function fireUSSR() {
    if (!ussrProj.active) {
      ussrProj.x = stalin.x - PROJ_W;
      ussrProj.y = stalin.y + stalin.h / 2 - PROJ_H / 2;
      ussrProj.active = true;
    }
  }

  // ── Helpers ────────────────────────────────────────────────────────────────
  function overlaps(a, b) {
    return a.x < b.x + b.w && a.x + a.w > b.x &&
           a.y < b.y + b.h && a.y + a.h > b.y;
  }
  function clamp(v, lo, hi) { return v < lo ? lo : v > hi ? hi : v; }

  // ── Update ─────────────────────────────────────────────────────────────────
  function update(dt) {
    if (state !== S.PLAYING) return;

    // Sam movement — arrow keys (1P) or WASD (2P)
    const su = mode === 1 ? 'ArrowUp'    : 'KeyW';
    const sd = mode === 1 ? 'ArrowDown'  : 'KeyS';
    const sl = mode === 1 ? 'ArrowLeft'  : 'KeyA';
    const sr = mode === 1 ? 'ArrowRight' : 'KeyD';
    if (pressed[su]) sam.y -= SAM_SPEED;
    if (pressed[sd]) sam.y += SAM_SPEED;
    if (pressed[sl]) sam.x -= SAM_SPEED;
    if (pressed[sr]) sam.x += SAM_SPEED;
    sam.x = clamp(sam.x, 0, MID - sam.w);
    sam.y = clamp(sam.y, HP_H, H - sam.h);

    // Stalin movement — AI (1P) or arrow keys (2P)
    if (mode === 2) {
      if (pressed['ArrowUp'])    stalin.y -= STALIN_SPEED;
      if (pressed['ArrowDown'])  stalin.y += STALIN_SPEED;
      if (pressed['ArrowLeft'])  stalin.x -= STALIN_SPEED;
      if (pressed['ArrowRight']) stalin.x += STALIN_SPEED;
      stalin.x = clamp(stalin.x, MID, W - stalin.w);
      stalin.y = clamp(stalin.y, HP_H, H - stalin.h);
    } else {
      // Random direction every 250 ms, continuous movement
      aiMoveMs += dt;
      if (aiMoveMs >= AI_MOVE_MS) { aiDir = Math.random() * 4 | 0; aiMoveMs = 0; }
      if (aiDir === 0) stalin.y -= STALIN_SPEED;
      else if (aiDir === 1) stalin.y += STALIN_SPEED;
      else if (aiDir === 2) stalin.x -= STALIN_SPEED;
      else               stalin.x += STALIN_SPEED;
      stalin.x = clamp(stalin.x, MID, W - stalin.w);
      stalin.y = clamp(stalin.y, HP_H, H - stalin.h);

      // Auto-shoot every 500 ms
      aiShootMs += dt;
      if (aiShootMs >= AI_SHOOT_MS) { aiShootMs = 0; fireUSSR(); }
    }

    // Move projectiles and check hits
    if (usaProj.active) {
      usaProj.x += PROJ_SPEED;
      if (usaProj.x > W) {
        usaProj.active = false;
      } else if (overlaps(usaProj, stalin)) {
        usaProj.active = false;
        stalin.hp = Math.max(0, stalin.hp - HIT_DMG);
      }
    }
    if (ussrProj.active) {
      ussrProj.x -= PROJ_SPEED;
      if (ussrProj.x + PROJ_W < 0) {
        ussrProj.active = false;
      } else if (overlaps(ussrProj, sam)) {
        ussrProj.active = false;
        sam.hp = Math.max(0, sam.hp - HIT_DMG);
      }
    }

    // Win conditions
    if (stalin.hp <= 0)    { winner = 'sam';    state = S.VICTORY; }
    else if (sam.hp <= 0)  { winner = 'stalin'; state = S.DEFEAT;  }
  }

  // ── Render helpers ─────────────────────────────────────────────────────────
  function drawSprite(key, x, y, w, h, fallback) {
    if (imgReady(key)) {
      ctx.drawImage(img[key], x, y, w, h);
    } else {
      ctx.fillStyle = fallback;
      ctx.fillRect(x, y, w, h);
    }
  }

  function drawBtn(label, x, y, w, h) {
    ctx.fillStyle = '#7a0000';
    ctx.fillRect(x, y, w, h);
    ctx.strokeStyle = '#daa520';
    ctx.lineWidth = 2;
    ctx.strokeRect(x, y, w, h);
    ctx.fillStyle = '#fff';
    ctx.font = 'bold 15px Arial';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(label, x + w / 2, y + h / 2);
  }

  function drawHpBar(label, hp, x, y, w) {
    ctx.fillStyle = '#111';
    ctx.fillRect(x, y, w, 24);
    const barW = Math.max(0, (hp / 100) * (w - 4));
    ctx.fillStyle = hp > 50 ? '#22cc22' : hp > 25 ? '#ddcc00' : '#cc2222';
    ctx.fillRect(x + 2, y + 2, barW, 20);
    ctx.strokeStyle = '#555';
    ctx.lineWidth = 1;
    ctx.strokeRect(x, y, w, 24);
    ctx.fillStyle = '#fff';
    ctx.font = 'bold 12px monospace';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(`${label}: ${hp} HP`, x + w / 2, y + 12);
  }

  // ── Screens ────────────────────────────────────────────────────────────────
  function renderMenu() {
    drawSprite('menuBg', 0, 0, W, H, '#1a0000');
    ctx.fillStyle = 'rgba(0,0,0,0.55)';
    ctx.fillRect(0, 0, W, H);

    ctx.fillStyle = '#cc1111';
    ctx.font = 'bold 60px Impact, Georgia, serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'top';
    ctx.fillText('SAM VS. STALIN', W / 2, 48);

    ctx.fillStyle = '#ffd700';
    ctx.font = 'bold 20px Arial';
    ctx.fillText('Defend Freedom From Communism!', W / 2, 122);

    drawSprite('sam',    70,        H / 2 - 80, 90, 145, '#3344bb');
    drawSprite('stalin', W - 160,   H / 2 - 80, 90, 145, '#bb3333');

    ctx.fillStyle = '#ddd';
    ctx.font = '15px Arial';
    ctx.textBaseline = 'top';
    const instructions = [
      '1 Player  —  Arrow Keys: move  |  Space: shoot',
      '2P Sam  —  WASD: move  |  CapsLock: shoot',
      '2P Stalin  —  Arrow Keys: move  |  Numpad 0: shoot',
    ];
    instructions.forEach((line, i) => ctx.fillText(line, W / 2, H / 2 - 20 + i * 26));

    drawBtn('1 Player',  W / 2 - 130, H / 2 + 68, 115, 42);
    drawBtn('2 Players', W / 2 + 15,  H / 2 + 68, 115, 42);

    ctx.fillStyle = '#888';
    ctx.font = '13px Arial';
    ctx.textBaseline = 'top';
    ctx.fillText('or press 1 / 2 on keyboard', W / 2, H / 2 + 120);
  }

  function renderGame() {
    drawSprite('background', 0, HP_H, W, H - HP_H, '#5588aa');

    // HP strip
    ctx.fillStyle = '#1a1a1a';
    ctx.fillRect(0, 0, W, HP_H);
    drawHpBar('Sam',    sam.hp,    10,        10, MID - 20);
    drawHpBar('Stalin', stalin.hp, MID + 10,  10, MID - 20);

    // Centre divider
    ctx.save();
    ctx.strokeStyle = 'rgba(255,255,255,0.2)';
    ctx.setLineDash([8, 6]);
    ctx.lineWidth = 2;
    ctx.beginPath(); ctx.moveTo(MID, HP_H); ctx.lineTo(MID, H); ctx.stroke();
    ctx.restore();

    drawSprite('sam',    sam.x,    sam.y,    sam.w,    sam.h,    '#4455cc');
    drawSprite('stalin', stalin.x, stalin.y, stalin.w, stalin.h, '#cc4444');

    if (usaProj.active)  drawSprite('usaFlag',  usaProj.x,  usaProj.y,  PROJ_W, PROJ_H, '#0044ff');
    if (ussrProj.active) drawSprite('ussrFlag', ussrProj.x, ussrProj.y, PROJ_W, PROJ_H, '#dd0000');
  }

  function renderEnd() {
    const samWon = winner === 'sam';

    ctx.fillStyle = samWon ? '#001500' : '#150000';
    ctx.fillRect(0, 0, W, H);

    drawSprite(samWon ? 'sam' : 'stalin', W / 2 - 45, H / 2 - 150, 90, 145,
               samWon ? '#4455cc' : '#cc4444');

    ctx.textAlign = 'center';
    ctx.textBaseline = 'top';
    ctx.fillStyle = samWon ? '#44ff44' : '#ff4444';
    ctx.font = 'bold 68px Impact, serif';
    ctx.fillText(samWon ? 'VICTORY!' : 'DEFEAT!', W / 2, H / 2 + 10);

    ctx.fillStyle = '#ffffff';
    ctx.font = '20px Arial';
    const msg = samWon
      ? 'Freedom prevails!  USA!  USA!'
      : (mode === 2 ? 'Stalin wins!' : 'The communists have won...');
    ctx.fillText(msg, W / 2, H / 2 + 84);

    ctx.fillStyle = '#888';
    ctx.font = '13px Arial';
    ctx.fillText('R / Enter — play again    M / Esc — menu', W / 2, H / 2 + 118);

    drawBtn('Play Again', W / 2 - 130, H / 2 + 148, 115, 42);
    drawBtn('Main Menu',  W / 2 + 15,  H / 2 + 148, 115, 42);
  }

  // ── Click handling ─────────────────────────────────────────────────────────
  canvas.addEventListener('click', e => {
    const r  = canvas.getBoundingClientRect();
    const mx = (e.clientX - r.left) * (W / r.width);
    const my = (e.clientY - r.top)  * (H / r.height);

    function hit(x, y, w, h) {
      return mx >= x && mx <= x + w && my >= y && my <= y + h;
    }

    if (state === S.MENU) {
      if (hit(W / 2 - 130, H / 2 + 68, 115, 42)) { mode = 1; resetGame(); }
      if (hit(W / 2 + 15,  H / 2 + 68, 115, 42)) { mode = 2; resetGame(); }
    } else if (state === S.VICTORY || state === S.DEFEAT) {
      if (hit(W / 2 - 130, H / 2 + 148, 115, 42)) resetGame();
      if (hit(W / 2 + 15,  H / 2 + 148, 115, 42)) state = S.MENU;
    }
  });

  // ── Game loop ──────────────────────────────────────────────────────────────
  let lastTs = 0;
  function loop(ts) {
    const dt = lastTs ? Math.min(ts - lastTs, 50) : 16;
    lastTs = ts;

    update(dt);

    ctx.clearRect(0, 0, W, H);
    if      (state === S.MENU)    renderMenu();
    else if (state === S.PLAYING) renderGame();
    else                          renderEnd();

    requestAnimationFrame(loop);
  }

  requestAnimationFrame(loop);
})();
