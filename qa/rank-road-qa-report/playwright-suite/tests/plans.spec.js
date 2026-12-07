// Rank Road — plan matrix: every course page × every attempt. A fresh dummy student builds a plan with default choices
// and we check the plan really gets created, Today shows cards, and nothing throws.
const { test, expect } = require('@playwright/test');
const { Backend } = require('./lib/backend');
const { QA } = require('./lib/qa');
const F = require('./lib/flows');
const COURSES = F.courseList();
const ONLY = process.env.ONLY ? process.env.ONLY.split(',') : null;

for (const c of COURSES.filter(c => !ONLY || ONLY.includes(c.dir))) {
  test(`${c.family} › ${c.dir}: every attempt builds a plan`, async ({ page }, testInfo) => {
    test.setTimeout(300000);
    const qa = new QA(page, { project: testInfo.project.name, course: c.dir, area: 'plans' });
    const b = new Backend(); await F.install(page, b);
    await page.addInitScript(() => { try { if (sessionStorage.getItem('__wipe')) { localStorage.clear(); sessionStorage.removeItem('__wipe'); } } catch (e) {} });
    for (let i = 0; i < c.attempts.length; i++) {
      const id = `attempt-${i + 1}`;
      // F11: past attempts are hidden from the wizard — skip them in the test loop
      const isPast = await (async () => { try { const pg = await (async () => { await page.goto(`/${c.dir}/`); return page; })(); return await pg.evaluate((idx) => ENGINE.papersOf(CFG, CFG.attempts[idx])[0].date < TODAY, i); } catch(e) { return false; } })();
      if (isPast) continue;
      await qa.step(id, `Plan for attempt ${i + 1}: ${c.attempts[i].label || c.attempts[i].id || c.attempts[i]}`, async () => {
        await page.goto(`/${c.dir}/`);
        if (i > 0) { await page.evaluate(() => sessionStorage.setItem('__wipe', '1')); await page.reload(); await page.waitForLoadState('networkidle').catch(() => {}); await page.waitForTimeout(1200); }   // new student on a clean phone
        await expect(page.locator('.acctmodal')).toBeVisible({ timeout: 8000 });
        await F.signUp(page, { ...F.STUDENT, email: `pavyaasris+a${i + 1}@gmail.com` });
        await F.closeModals(page);
        const attempts = page.locator('button.choice[data-a]');
        expect(await attempts.count()).toBeGreaterThanOrEqual(1);
        await attempts.nth(i).click();
        const label = (await attempts.nth(i).locator('b').textContent()) || '';
        const dates = (await page.locator('button.choice[data-a].on').innerText()).replace(/\s+/g, ' ');
        for (let k = 0; k < 6; k++) { const p = page.locator('.choice[data-p]').first(); if (await p.count() && !(await page.locator('.choice[data-p].on').count())) await p.click().catch(() => {}); await page.locator('#wnext').click(); await page.waitForTimeout(250); }
        await page.waitForTimeout(900);
        const stored = await page.evaluate(() => { const v = JSON.parse(localStorage.getItem(KEY) || '{}'); return v.plan ? { days: Object.keys(DAYS || {}).length, attempt: v.plan.settings && v.plan.settings.attempt } : null; });
        expect(stored, 'plan should be saved').toBeTruthy();
        await F.closeModals(page); await page.locator('.tour-sheet').count() && await F.walkTour(page).catch(() => {});
        await page.locator('nav.tabs [data-tab=today]').click(); await page.waitForTimeout(500);
        const cards = await page.locator('.task').count();
        const warn = await page.evaluate(() => [...document.body.innerText.matchAll(/[^.\n]*(only partly scheduled|no time for|not enough time|cannot fit|already (?:passed|started))[^.\n]*/gi)].map(m => m[0].trim()).slice(0, 3));
        const past = await page.evaluate(i => ENGINE.papersOf(CFG, CFG.attempts[i])[0].date < TODAY, i);
        if (cards === 0) throw new Error('Plan saved but Today shows no study cards');
        const note = `${label.trim()} (${dates.slice(0, 80)}): ${stored.days} study days, ${cards} cards today`;
        if (past) return { warn: `${note} — but its first paper date is already in the past` };
        if (warn.length) return { warn: `${note} — app warns: ${warn.join(' | ').slice(0, 200)}` };
        return { note };
      });
    }
    const fails = qa.finish(); expect(fails.map(f => `${f.id}: ${f.error}`)).toEqual([]);
  });
}
