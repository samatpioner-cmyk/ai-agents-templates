'use strict';
// Помощники для записи демо-видео (на основе ui-demo из affaan-m/ECC, MIT).
// Отличие от оригинала: курсор двигается нашим кодом, а не по событию mousemove,
// поэтому он виден и над iframe — это нужно для веб-приложений Google Apps Script,
// где игра живёт внутри вложенного iframe (userCodeAppPanel).
//
// root — где искать элементы: page (обычная страница) или frame (Apps Script, см. getAppFrame).
// page — всегда верхняя страница: на ней курсор, субтитры и мышь.

let cursorX = 0;
let cursorY = 0;

/** Найти кадр с игрой Apps Script (или вернуть саму страницу, если iframe нет). */
async function getAppFrame(page, timeoutMs = 20000) {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    const f = page.frames().find(fr => fr.url().includes('userCodeAppPanel'));
    if (f) {
      await f.waitForLoadState('domcontentloaded').catch(() => {});
      return f;
    }
    if (!page.url().includes('script.google.com')) return page; // локальный HTML
    await page.waitForTimeout(500);
  }
  throw new Error('Не найден iframe userCodeAppPanel — веб-приложение не загрузилось или требует входа');
}

/** Фаза 1: перечислить видимые интерактивные элементы. */
async function discoverFields(root) {
  return root.evaluate(() => {
    const els = [];
    document.querySelectorAll('input, select, textarea, button, a, [role=button], [contenteditable], [onclick]').forEach(el => {
      if (el.offsetParent !== null) {
        els.push({
          tag: el.tagName, type: el.type || '', id: el.id || '', name: el.name || '',
          cls: (el.className && el.className.toString().slice(0, 40)) || '',
          placeholder: el.placeholder || '',
          text: (el.textContent || '').trim().substring(0, 40),
          options: el.tagName === 'SELECT' ? Array.from(el.options).map(o => ({ value: o.value, text: o.text })) : undefined,
        });
      }
    });
    return els;
  });
}

/** Фаза 2: проверка, что элемент виден; громко сообщает, если нет. */
async function ensureVisible(root, locator, label) {
  const el = typeof locator === 'string' ? root.locator(locator).first() : locator;
  const visible = await el.isVisible().catch(() => false);
  if (!visible) {
    console.error(`РЕПЕТИЦИЯ: НЕ НАЙДЕНО "${label}" — селектор: ${typeof locator === 'string' ? locator : '(locator)'}`);
    const found = await root.evaluate(() => Array.from(document.querySelectorAll('button, input, select, textarea, a'))
      .filter(e => e.offsetParent !== null)
      .map(e => `${e.tagName}[${e.type || ''}] "${(e.textContent || '').trim().substring(0, 30)}"`)
      .join('\n  '));
    console.error('  Видимые элементы:\n  ' + found);
    return false;
  }
  console.log(`РЕПЕТИЦИЯ OK: "${label}"`);
  return true;
}

/** Нарисовать курсор-стрелку и полосу субтитров на верхней странице. Вызывать после каждой навигации. */
async function injectOverlays(page) {
  await page.evaluate(({ x, y }) => {
    if (!document.getElementById('demo-cursor')) {
      const c = document.createElement('div');
      c.id = 'demo-cursor';
      c.innerHTML = '<svg width="26" height="26" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg"><path d="M5 3L19 12L12 13L9 20L5 3Z" fill="white" stroke="black" stroke-width="1.5" stroke-linejoin="round"/></svg>';
      c.style.cssText = 'position:fixed;z-index:2147483647;pointer-events:none;width:26px;height:26px;filter:drop-shadow(1px 1px 2px rgba(0,0,0,.35));';
      document.body.appendChild(c);
    }
    const c = document.getElementById('demo-cursor');
    c.style.left = x + 'px';
    c.style.top = y + 'px';
    if (!document.getElementById('demo-subtitle')) {
      const b = document.createElement('div');
      b.id = 'demo-subtitle';
      b.style.cssText = 'position:fixed;bottom:0;left:0;right:0;z-index:2147483646;text-align:center;padding:12px 24px;background:rgba(0,0,0,.75);color:#fff;font:500 18px "Segoe UI",Arial,sans-serif;transition:opacity .3s;pointer-events:none;opacity:0;';
      document.body.appendChild(b);
    }
  }, { x: cursorX, y: cursorY });
}

/** Плавно провести мышь и нарисованный курсор к точке. */
async function moveCursor(page, x, y, steps = 18) {
  const sx = cursorX, sy = cursorY;
  for (let i = 1; i <= steps; i++) {
    const t = i / steps;
    const e = t < 0.5 ? 2 * t * t : 1 - Math.pow(-2 * t + 2, 2) / 2; // плавное ускорение/торможение
    cursorX = sx + (x - sx) * e;
    cursorY = sy + (y - sy) * e;
    await page.mouse.move(cursorX, cursorY);
    await page.evaluate(({ x, y }) => {
      const c = document.getElementById('demo-cursor');
      if (c) { c.style.left = x + 'px'; c.style.top = y + 'px'; }
    }, { x: cursorX, y: cursorY });
    await page.waitForTimeout(16);
  }
}

/** Подвести курсор к элементу и нажать. */
async function moveAndClick(page, root, locator, label, { postClickDelay = 900 } = {}) {
  const el = typeof locator === 'string' ? root.locator(locator).first() : locator;
  if (!(await el.isVisible().catch(() => false))) {
    console.error(`ВНИМАНИЕ: пропущен клик — "${label}" не виден`);
    return false;
  }
  try {
    await el.scrollIntoViewIfNeeded();
    await page.waitForTimeout(300);
    const box = await el.boundingBox(); // координаты относительно верхней страницы, в т.ч. внутри iframe
    if (box) {
      await moveCursor(page, box.x + box.width / 2, box.y + box.height / 2);
      await page.waitForTimeout(350);
      await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
    } else {
      await el.click();
    }
  } catch (e) {
    console.error(`ВНИМАНИЕ: клик не удался "${label}": ${e.message}`);
    return false;
  }
  await page.waitForTimeout(postClickDelay);
  return true;
}

/** Видимый ввод текста по символам. */
async function typeSlowly(page, root, locator, text, label, charDelay = 45) {
  const el = typeof locator === 'string' ? root.locator(locator).first() : locator;
  if (!(await moveAndClick(page, root, el, label, { postClickDelay: 300 }))) return false;
  await el.fill('');
  await el.pressSequentially(String(text), { delay: charDelay });
  await page.waitForTimeout(500);
  return true;
}

/** Выбрать значение в <select>: показать движение, затем выбрать. */
async function selectOption(page, root, locator, value, label) {
  const el = typeof locator === 'string' ? root.locator(locator).first() : locator;
  if (!(await moveAndClick(page, root, el, label, { postClickDelay: 400 }))) return false;
  await el.selectOption(value);
  await page.waitForTimeout(700);
  return true;
}

/** Провести курсором по ключевым элементам (обзор экрана, таблица результатов). */
async function panElements(page, root, selector, maxCount = 6) {
  const els = await root.locator(selector).all();
  for (let i = 0; i < Math.min(els.length, maxCount); i++) {
    const box = await els[i].boundingBox().catch(() => null);
    if (box) {
      await moveCursor(page, box.x + box.width / 2, box.y + box.height / 2, 12);
      await page.waitForTimeout(600);
    }
  }
}

/** Субтитр внизу экрана; пустая строка — скрыть. */
async function showSubtitle(page, text) {
  await page.evaluate(t => {
    const b = document.getElementById('demo-subtitle');
    if (!b) return;
    if (t) { b.textContent = t; b.style.opacity = '1'; } else { b.style.opacity = '0'; }
  }, text);
  if (text) await page.waitForTimeout(900);
}

/** Плавная прокрутка внутри root. */
async function smoothScroll(page, root, top) {
  await root.evaluate(y => window.scrollTo({ top: y, behavior: 'smooth' }), top);
  await page.waitForTimeout(1500);
}

module.exports = {
  getAppFrame, discoverFields, ensureVisible, injectOverlays, moveCursor, moveAndClick,
  typeSlowly, selectOption, panElements, showSubtitle, smoothScroll,
};
