'use strict';
// Шаблон записи демо-видео игры. Скопировать в подпапку задачи рядом с demo-helpers.cjs.
//   Разведка:   node demo.cjs --discover
//   Репетиция:  node demo.cjs --rehearse
//   Запись:     node demo.cjs
const { chromium } = require('playwright');
const path = require('path');
const fs = require('fs');
const h = require('./demo-helpers.cjs');

const URL = process.env.DEMO_URL || 'https://script.google.com/macros/s/ВСТАВИТЬ_ID/exec'; // или file:///C:/.../index.html
const OUT_DIR = path.join(__dirname, 'видео');
const OUT_NAME = 'демо-ИГРА.webm';
const SIZE = { width: 1280, height: 720 };
const MODE = process.argv.includes('--discover') ? 'discover' : process.argv.includes('--rehearse') ? 'rehearse' : 'record';

// Шаги сценария: label — для журнала, sel — селектор внутри игры.
const STEPS = [
  { label: 'Кнопка «Начать»', sel: 'button:has-text("Начать")' },
  // { label: 'Поле цены', sel: '#price' },
  // { label: 'Кнопка «Сделать ход»', sel: 'button:has-text("Ход")' },
];

(async () => {
  const browser = await chromium.launch({ headless: true });
  const context = await browser.newContext(MODE === 'record'
    ? { viewport: SIZE, recordVideo: { dir: OUT_DIR, size: SIZE } }
    : { viewport: SIZE });
  const page = await context.newPage();
  try {
    await page.goto(URL, { waitUntil: 'load' });
    const app = await h.getAppFrame(page);

    if (MODE === 'discover') {
      console.log(JSON.stringify(await h.discoverFields(app), null, 2));
      return;
    }
    if (MODE === 'rehearse') {
      let ok = true;
      for (const s of STEPS) ok = (await h.ensureVisible(app, s.sel, s.label)) && ok;
      console.log(ok ? 'РЕПЕТИЦИЯ ПРОЙДЕНА' : 'РЕПЕТИЦИЯ НЕ ПРОЙДЕНА — исправьте селекторы');
      if (!ok) process.exitCode = 1;
      return;
    }

    await h.injectOverlays(page);
    await page.waitForTimeout(2500);

    await h.showSubtitle(page, 'Шаг 1 — Знакомимся с экраном игры');
    await h.panElements(page, app, 'h1, h2, .card, .panel', 5);

    await h.showSubtitle(page, 'Шаг 2 — Начинаем игру');
    await h.moveAndClick(page, app, STEPS[0].sel, STEPS[0].label, { postClickDelay: 2000 });

    // await h.showSubtitle(page, 'Шаг 3 — Вводим цену');
    // await h.typeSlowly(page, app, '#price', '150', 'Поле цены');

    await h.showSubtitle(page, 'Шаг 4 — Смотрим результат');
    await page.waitForTimeout(3000);
    await h.showSubtitle(page, '');
  } catch (err) {
    console.error('ОШИБКА ДЕМО:', err.message);
    process.exitCode = 1;
  } finally {
    await context.close();
    const video = page.video();
    if (MODE === 'record' && video) {
      const dest = path.join(OUT_DIR, OUT_NAME);
      fs.copyFileSync(await video.path(), dest);
      console.log('Видео сохранено:', dest);
    }
    await browser.close();
  }
})();
