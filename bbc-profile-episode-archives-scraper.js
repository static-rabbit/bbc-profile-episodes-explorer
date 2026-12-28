/*

28-DEC-2026
BBC Radio 4 "Profile" scraper.
Paste into the DevTools console while on a www.bbc.co.uk page.
When it says DONE, type:  copy(tsvData)

From: https://www.bbc.co.uk/programmes/b006qjz5/episodes/player?page=1
To: https://www.bbc.co.uk/programmes/b006qjz5/episodes/player?page=90

On each page, loop through the entries, (10 entries per page) and extract data for each episode, and append the data to a variable called tsvData.

When complete, allow user to type copy(tsvData) to copy the data into an Excel spreadsheet, with each attribute in a separate column.

Example (from page https://www.bbc.co.uk/programmes/b006qjz5/episodes/player?page=1)

Person (from `h2.programme__titles`)
Intro (from `p.programme__synopsis`)
URL (example: https://www.bbc.co.uk/programmes/m0035tsn)
Image (example: https://ichef.bbci.co.uk/images/ic/320x180/p0ptq8vx.jpg)

If possible - access the URL for each episode, e.g. https://www.bbc.co.uk/programmes/m0035tsn

And also extract additional attributes to append to the the above 4 attributes, such as:

FullText1 (from `div.synopsis-toggle__short`)
FullText2 (from `div.synopsis-toggle__long`)
Presenter (calculated from analysis of content on page): Mark Coles
Date1 (get from `content` attribute from `div.broadcast-event__time`): 2026-12-27T12:15:00+00:00
Date1 (get from `title` attribute from `div.broadcast-event__time`): 27 Dec 2026

*/

var tsvData = '';
console.log('BBC Profile scraper v5');

(async () => {
  const BASE = 'https://www.bbc.co.uk/programmes/';
  const FIRST_PAGE = 1;
  const LAST_PAGE = 90;
  const PAUSE_MS = 300; // be polite to the server

  const sleep = ms => new Promise(r => setTimeout(r, ms));

  // Keep each value in one Excel cell, and stop it being read as a formula
  const clean = s => {
    const t = (s || '').replace(/\s+/g, ' ').trim().replace(/"/g, '”');
    return /^[=+\-@]/.test(t) ? "'" + t : t;
  };
  const text = (root, sel) => clean(root.querySelector(sel)?.textContent);

  async function getDoc(url) {
    for (let attempt = 1; attempt <= 3; attempt++) {
      try {
        const res = await fetch(url);
        if (res.status === 404) return null;
        if (res.ok) {
          return new DOMParser().parseFromString(await res.text(), 'text/html');
        }
      } catch (e) { /* network error: retry */ }
      await sleep(2000 * attempt);
    }
    console.warn('Failed to load', url);
    return null;
  }

  function imageUrl(el) {
    const img = el?.querySelector('img');
    const meta = el?.querySelector('meta[property="og:image"]')?.content;
    const candidates = [
      img?.getAttribute('data-src'),
      (img?.getAttribute('data-srcset') || img?.getAttribute('srcset') || '').split(/[\s,]+/)[0],
      img?.getAttribute('src'),
      meta
    ];
    const url = candidates.find(u => u && u.includes('/ic/')) || '';
    return url.replace(/\/ic\/[^/]+\//, '/ic/320x180/').replace(/^\/\//, 'https://');
  }

  // Both dates come from the same div: the first one on the episode page that has them
  function findDates(doc) {
    const el = doc.querySelector('div.broadcast-event__time[content]') ||
               doc.querySelector('div.broadcast-event__time[title]');
    return {
      iso: clean(el?.getAttribute('content')),  // 2026-12-27T12:15:00+00:00
      day: clean(el?.getAttribute('title'))     // 27 Dec 2026
    };
  }

  // ---- Profession: a keyword-based best guess ----
  const PROFESSIONS = {
    'academia & education': 'academic|professor|historian|economist|philosopher|teacher|headteacher|headmistress|headmaster|scholar|vice-chancellor|educationalist',
    'actor': 'actor|actress',
    'art & design': 'artist|painter|sculptor|designer|architect|photographer|illustrator|curator',
    'broadcasting & journalism': 'broadcaster|journalist|presenter|newsreader|correspondent|columnist|editor|podcaster|youtuber',
    'business & management': 'businessman|businesswoman|business leader|entrepreneur|chief executive|CEO|boss|billionaire|tycoon|banker|investor|chairman|chairwoman|founder',
    'campaigning & charity': 'campaigner|activist|charity|philanthropist|trade unionist|union leader|general secretary',
    'comedy & entertainment': 'comedian|comic|stand-up|comedy|entertainer|magician|drag queen',
    'dance': 'dancer|ballet|ballerina|choreographer',
    'exploration & military': 'explorer|astronaut|adventurer|mountaineer|soldier|admiral|army|navy|air force|military|Chief of the Defence Staff',
    'film, TV & theatre production': 'film director|theatre director|artistic director|filmmaker|film-maker|film producer|TV producer|screenwriter|impresario',
    'food, farming & gardening': 'chef|cook|restaurateur|baker|farmer|farming|gardener|horticulturist',
    'health & medicine': 'doctor|surgeon|nurse|midwife|medical|physician|psychiatrist|psychologist|NHS|public health',
    'law': 'lawyer|barrister|solicitor|judge|attorney|prosecutor|QC|KC|coroner',
    'musician': 'musician|singer|songwriter|composer|conductor|rapper|pianist|violinist|cellist|guitarist|drummer|DJ|rock star|pop star',
    'politics & public service': 'politician|MP|prime minister|minister|president|chancellor|secretary of state|foreign secretary|home secretary|mayor|senator|governor|party leader|diplomat|ambassador|civil servant|commissioner|police|Labour|Conservative|Tory|Republican|Democrat',
    'religion': 'archbishop|bishop|pope|priest|vicar|rabbi|imam|cleric|theologian|ayatollah',
    'science & engineering': 'scientist|physicist|chemist|biologist|engineer|mathematician|astronomer|naturalist|zoologist|computer|artificial intelligence',
    'sport': 'footballer|football|cricketer|cricket|rugby|tennis|golfer|boxer|athlete|cyclist|swimmer|Olympic|Paralympic|jockey|sprinter|head coach',
    'writer': 'writer|author|novelist|poet|playwright|biographer'
  };

  const matchers = Object.entries(PROFESSIONS).map(([name, words]) =>
    [name, new RegExp(`\\b(?:${words})s?\\b`, 'gi')]);
  // Two-letter words must match case exactly
  const count = (s, re) => (s.match(re) || []).filter(w => !/^(mp|qc|kc|dj)s?$/.test(w)).length;

  function profession(intro, body) {
    // The Intro usually names the job: take the earliest match, longest if tied
    const hits = [];
    for (const [name, re] of matchers) {
      for (const m of intro.matchAll(re)) {
        if (count(m[0], re)) hits.push({ name, at: m.index, end: m.index + m[0].length });
      }
    }
    hits.sort((a, b) => a.at - b.at || b.end - a.end);
    if (hits.length) return { value: hits[0].name, sure: true };
    // Otherwise, the most frequently matched category in the longer text
    const best = matchers.map(([name, re]) => [name, count(body, re)])
      .sort((a, b) => b[1] - a[1])[0];
    return { value: best[1] ? best[0] : 'other', sure: false };
  }

  // ---- Gender: whichever set of pronouns appears more ----
  function gender(s) {
    const f = (s.match(/\b(she|her|hers|herself)\b/gi) || []).length;
    const m = (s.match(/\b(he|him|his|himself)\b/gi) || []).length;
    return f > m ? 'Female' : m > f ? 'Male' : '';
  }

  // ---- Presenter: from the synopsis, else the page credits ----
  function presenter(doc, synopsis) {
    const NAME = "([A-Z][\\p{L}'’-]+(?: [A-Z][\\p{L}'’-]+){1,2})";
    // An explicit credit beats a "... profiles" sentence
    const inText =
      synopsis.match(new RegExp(`(?:Presenter:?|Presented by):? ${NAME}`, 'u')) ||
      synopsis.match(new RegExp(`${NAME} (?:profiles|presents|looks|explores|tells|examines|reports)\\b`, 'u'));
    if (inText) {
      return inText[1]
        .replace(/^(?:(?:This|Tonight|Today|Here|But|And|So|Now|As|Journalist|Reporter|Broadcaster) )+/, '')
        .replace(/(?: (?:Producers?|Production|Editor|Series|Researchers?|Sound))+$/, '');
    }
    for (const row of doc?.querySelectorAll('tr') || []) {
      const cells = [...row.children].map(c => clean(c.textContent));
      const i = cells.indexOf('Presenter');
      if (i > -1 && cells.length > 1) return cells[i === 0 ? 1 : 0];
    }
    return '';
  }

  // All paragraphs of the first element that matches, as one line
  function block(doc, ...selectors) {
    for (const sel of selectors) {
      const el = doc.querySelector(sel);
      if (!el) continue;
      const ps = [...el.querySelectorAll('p')].map(p => p.textContent).join(' ');
      return clean(ps || el.textContent);
    }
    return '';
  }

  // Like block(), but each line break (new paragraph or <br>) becomes ". "
  function lines(doc, ...selectors) {
    for (const sel of selectors) {
      const el = doc.querySelector(sel)?.cloneNode(true);
      if (!el) continue;
      el.querySelectorAll('br').forEach(br => br.replaceWith('\u0001'));
      const ps = [...el.querySelectorAll('p, li')];
      const parts = (ps.length ? ps : [el])
        .flatMap(p => p.textContent.split('\u0001'))
        .map(t => t.replace(/\s+/g, ' ').trim())
        .filter(Boolean);
      // No extra full stop where a line already ends in punctuation
      return clean(parts.map((t, i) =>
        i === parts.length - 1 || /[.!?…:;,]["'’”)]*$/.test(t) ? t : t + '.').join(' '));
    }
    return '';
  }

  const header = ['Person', 'Intro', 'URL', 'Image', 'FullText1', 'FullText2',
                  'Presenter', 'Gender', 'DateTime', 'Date', 'Profession', 'Check'];
  const rows = [header.join('\t')];
  const seen = new Set();
  tsvData = rows[0];

  for (let page = FIRST_PAGE; page <= LAST_PAGE; page++) {
    const list = await getDoc(`${BASE}b006qjz5/episodes/player?page=${page}`);
    if (!list) { console.warn(`Skipping page ${page}`); continue; }

    let entries = [...list.querySelectorAll('.programme--episode[data-pid]')];
    if (!entries.length) entries = [...list.querySelectorAll('.programme[data-pid]')];
    if (!entries.length) { console.warn(`No entries on page ${page}`); continue; }

    for (const entry of entries) {
      const pid = entry.getAttribute('data-pid');
      if (seen.has(pid) || pid === 'b006qjz5') continue;
      seen.add(pid);

      const url = BASE + pid;
      await sleep(PAUSE_MS);
      const ep = await getDoc(url);

      const person = text(entry, 'h2.programme__titles') || text(entry, '.programme__title');
      const intro = text(entry, '.programme__synopsis');
      const image = imageUrl(entry) || imageUrl(ep?.head);

      let full1 = '', full2 = '', date = { iso: '', day: '' };
      if (ep) {
        full1 = block(ep, '.synopsis-toggle__short') ||
                clean(ep.querySelector('meta[property="og:description"]')?.content);
        full2 = lines(ep, '.synopsis-toggle__long', '.longest-synopsis');
        date = findDates(ep);
      }

      const all = [intro, full1, full2].join(' ');
      const job = profession(intro, all);
      const sex = gender(all);
      const host = presenter(ep, `${full1} ${full2}`);
      const check = [!ep && 'page failed', !job.sure && 'profession', !sex && 'gender']
        .filter(Boolean).join(', ');

      rows.push([person, intro, url, image, full1, full2,
                 host, sex, date.iso, date.day, job.value, check].join('\t'));
      tsvData = rows.join('\n'); // updated as we go
    }
    console.log(`Page ${page}/${LAST_PAGE} done (${rows.length - 1} episodes so far)`);
    await sleep(PAUSE_MS);
  }

  // Report gaps so problems are easy to spot
  const data = rows.slice(1).map(r => r.split('\t'));
  header.forEach((name, i) => {
    if (name === 'Check') return; // blank is good here
    const blank = data.filter(r => !r[i]).length;
    if (blank) console.warn(`${name}: blank in ${blank} rows`);
  });
  console.log(`DONE: ${data.length} episodes. Now type: copy(tsvData)`);
})();
