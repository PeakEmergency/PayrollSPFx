/*
 * Fixes names in the Employees list:
 *  - RENAMES: someone listed by nickname gets their legal first name, nickname kept in brackets
 *    ('SMITH, JAY' -> 'SMITH, JUSTIN (JAY)'). rateKey() drops the bracket, so the name matches Pay Rates ('Justin Smith').
 *  - ADDS: new people, as 'LAST, FIRST'.
 * InstructorKey is never changed, so saved expense reports still point at the same person.
 *
 * The repo is public, so the names are not stored here: fill in RENAMES and ADDS before running, and don't commit them.
 *
 * Run from the developer console on https://peakemergency.sharepoint.com as a site owner.
 * First run is a dry run that only prints the plan. Set APPLY = true and run again to write. Safe to rerun.
 */
(async () => {
  const APPLY = false;
  // [last name, nickname to replace, legal first name], upper case
  const RENAMES = [
    // ['SMITH', 'JAY', 'JUSTIN'],
  ];
  // 'LAST, FIRST', upper case
  const ADDS = [
    // 'DOE, JANE',
  ];
  if (!RENAMES.length && !ADDS.length) throw new Error('Fill in RENAMES or ADDS first.');
  const items = "/_api/web/lists/getbytitle('Employees')/items";
  const json = { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const digest = (await (await fetch('/_api/contextinfo', { method: 'POST', headers: json })).json()).FormDigestValue;
  const call = async (url, opts) => {
    const r = await fetch(url, { ...opts, headers: { ...json, 'X-RequestDigest': digest, ...opts.headers } });
    if (!r.ok) throw new Error(`${r.status} ${await r.text()}`);
  };

  const rows = (await (await fetch(`${items}?$select=Id,Title,InstructorKey,Active&$top=5000`, { headers: json })).json()).value;
  const split = (t) => { const [last, first = ''] = t.toUpperCase().split(','); return { last: last.trim(), first: first.trim() }; };
  console.table(rows.map((r) => ({ Id: r.Id, Title: r.Title, InstructorKey: r.InstructorKey, Active: r.Active })));

  for (const [last, nick, legal] of RENAMES) {
    const hits = rows.filter((r) => { const n = split(r.Title); return n.last === last && n.first.replace(/[()]/g, ' ').split(/\s+/).includes(nick); });
    for (const r of hits) {
      const title = `${last}, ${legal} (${nick})`;
      if (r.Title === title) { console.log(`ok       ${r.Title}`); continue; }
      console.log(`rename   ${r.Title}  ->  ${title}`);
      if (APPLY) await call(`${items}(${r.Id})`, { method: 'POST', headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }, body: JSON.stringify({ Title: title }) });
    }
    if (!hits.length) console.log(`no row   ${last}, ${nick} (check by hand)`);
  }

  // Same key style as the existing rows: next number if keys are numbers, otherwise the title.
  const nums = rows.map((r) => r.InstructorKey).filter((k) => /^\d+$/.test(k || ''));
  let next = nums.length === rows.length && nums.length ? Math.max(...nums.map(Number)) + 1 : null;
  for (const title of ADDS) {
    const want = split(title);
    const found = rows.find((r) => { const n = split(r.Title); return n.last === want.last && n.first.startsWith(want.first); });
    if (found) {
      console.log(`ok       ${found.Title} exists${found.Active === false ? ', set Active' : ''}`);
      if (APPLY && found.Active === false) await call(`${items}(${found.Id})`, { method: 'POST', headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }, body: JSON.stringify({ Active: true }) });
      continue;
    }
    const key = next === null ? title : String(next++);
    console.log(`add      ${title}  (InstructorKey ${key})`);
    if (APPLY) await call(items, { method: 'POST', body: JSON.stringify({ Title: title, InstructorKey: key, Active: true }) });
  }
  console.log(APPLY ? 'Done.' : 'Dry run. Check the plan, set APPLY = true and run again.');
})().catch((e) => console.error('Employees update failed:', e.message));
