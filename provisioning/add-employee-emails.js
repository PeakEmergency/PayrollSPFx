/*
 * Adds an "Email" text column to the Employees list and fills it from a staff list.
 * Names are matched on last name plus first name or bracketed nickname ('Jay Smith' -> 'SMITH, JUSTIN (JAY)').
 *
 * The repo is public, so the staff list is not stored here: paste it into EMAILS before running,
 * as ['First Last', 'email'] pairs, and don't commit it.
 *
 * Run from the developer console on https://peakemergency.sharepoint.com as a site owner.
 * First run is a dry run that only prints the plan (the column is not created yet).
 * Set APPLY = true and run again to write. Safe to rerun.
 */
await (async () => {
  const APPLY = false;
  const EMAILS = [
    // ['Jane Doe', 'jane@example.com'],
  ];
  if (!EMAILS.length) throw new Error('Paste the staff list into EMAILS first.');

  const list = "/_api/web/lists/getbytitle('Employees')";
  const json = { Accept: 'application/json;odata=nometadata', 'Content-Type': 'application/json;odata=nometadata' };
  const digest = (await (await fetch('/_api/contextinfo', { method: 'POST', headers: json })).json()).FormDigestValue;
  const call = async (url, opts = {}) => {
    const r = await fetch(url, { ...opts, headers: { ...json, 'X-RequestDigest': digest, ...opts.headers } });
    if (!r.ok) throw new Error(`${r.status} ${await r.text()}`);
    return r.status === 204 ? null : r.json();
  };

  const hasField = (await call(`${list}/fields?$select=InternalName&$filter=InternalName eq 'Email'`)).value.length > 0;
  console.log(hasField ? 'ok       Email column exists' : 'add      Email column');
  if (APPLY && !hasField) {
    await call(`${list}/fields/CreateFieldAsXml`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json;odata=verbose' },
      // 12 = AddToAllContentTypes + AddFieldInternalNameHint: keep "Email" as the internal name.
      body: JSON.stringify({ parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, SchemaXml: '<Field Type="Text" Name="Email" StaticName="Email" DisplayName="Email" />', Options: 12 } }),
    });
  }

  const rows = (await call(`${list}/items?$select=Id,Title${hasField ? ',Email' : ''}&$top=5000`)).value;
  // Letters only, upper case, so O’Gorman / O'Gorman and Holden-Hindley match either way.
  const words = (s) => s.toUpperCase().replace(/[()]/g, ' ').split(/\s+/).map((w) => w.replace(/[^A-Z]/g, '')).filter(Boolean);
  const employee = (t) => { const [last, first = ''] = t.split(','); return { last: words(last).join(''), first: words(first) }; };
  const person = (n) => { const w = words(n.replace(/-/g, '')); return { last: w.pop(), first: w }; };

  const used = new Set();
  for (const [name, email] of EMAILS) {
    const p = person(name);
    const hits = rows.filter((r) => { const e = employee(r.Title); return e.last === p.last && e.first.some((f) => p.first.includes(f)); });
    if (hits.length !== 1) { console.warn(`${hits.length ? 'several' : 'no row '}  ${name} <${email}> (check by hand)`); continue; }
    const r = hits[0];
    used.add(r.Id);
    if (r.Email === email) { console.log(`ok       ${r.Title}  ${email}`); continue; }
    console.log(`set      ${r.Title}  ->  ${email}`);
    if (APPLY) await call(`${list}/items(${r.Id})`, { method: 'POST', headers: { 'X-HTTP-Method': 'MERGE', 'IF-MATCH': '*' }, body: JSON.stringify({ Email: email }) });
  }
  rows.filter((r) => !used.has(r.Id)).forEach((r) => console.log(`no email ${r.Title}`));
  console.log(APPLY ? 'Done.' : 'Dry run. Check the plan, set APPLY = true and run again.');
})().catch((e) => console.error('Employee emails failed:', e.message));
