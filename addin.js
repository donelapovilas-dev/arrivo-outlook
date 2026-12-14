/*
 * Outlook add-in page: hands the chosen attachments of the open message to the Arrivo program on the same computer.
 * Nothing is sent anywhere else, and the message itself is never changed.
 */
(root => {
  'use strict';
  const ARRIVO = 'http://127.0.0.1:47831', READABLE = ['pdf', 'xlsx', 'csv'], MAX_FILES = 20, MAX_BYTES = 50 * 1024 * 1024;
  const UNREACHABLE = 'Arrivo nepasiekiama. Patikrinkite, ar ji paleista ir ar Nustatymuose įjungta „Priimti failus iš naujojo Outlook“.';

  class AddinError extends Error { constructor(message, unpaired = false) { super(message); this.unpaired = unpaired; } }
  const extension = name => (/\.([a-z0-9]+)\s*$/i.exec(name) || [])[1]?.toLowerCase() ?? '';

  /** Documents Arrivo can read, PDF first, and a note about what is left out. Pictures of the message text are not worth a note. */
  function readableFiles(attachments) {
    const documents = attachments.filter(item => READABLE.includes(extension(item.name)));
    const files = documents.filter(item => item.attachmentType === 'file');
    const rank = item => extension(item.name) === 'pdf' ? 0 : 1;
    const notes = [];
    if (documents.length > files.length) notes.push('Debesyje laikomų failų priedas pasiimti negali: atsisiųskite juos ir pasirinkite Arrivo.');
    if (attachments.some(item => item.attachmentType === 'item')) notes.push('Laiške yra persiųstas laiškas. Jo viduje esančius failus atsisiųskite ir pasirinkite Arrivo.');
    return { files: files.map((item, order) => ({ item, order })).sort((a, b) => rank(a.item) - rank(b.item) || a.order - b.order).map(row => row.item), notes };
  }

  async function post(path, body, token, request = root.fetch.bind(root)) {
    let reply, answer;
    try {
      reply = await request(ARRIVO + path, { method: 'POST', headers: { 'Content-Type': 'application/json', ...(token ? { Authorization: 'Bearer ' + token } : {}) }, body: JSON.stringify(body) });
    } catch { throw new AddinError(UNREACHABLE); }
    try { answer = await reply.json(); } catch { throw new AddinError(UNREACHABLE); }
    if (reply.ok && answer.ok) return answer;
    throw new AddinError(answer.message || 'Arrivo nepriėmė failų.', reply.status === 401);
  }

  const readContent = (item, file) => new Promise((resolve, reject) => item.getAttachmentContentAsync(file.id, result => {
    if (result.status === 'succeeded' && result.value.format === 'base64' && result.value.content) resolve(result.value.content);
    else reject(new AddinError(`Outlook neleido paimti failo „${file.name}“. Atsisiųskite jį ir pasirinkite Arrivo.`));
  }));

  /** Arrivo is asked first, so no file is read unless it is there and knows this add-in. */
  async function send(item, files, token, request) {
    if (files.length > MAX_FILES) throw new AddinError(`Vienu kartu galima siųsti iki ${MAX_FILES} failų.`);
    if (files.reduce((sum, file) => sum + file.size, 0) > MAX_BYTES) throw new AddinError('Failai per dideli: vienu kartu galima siųsti iki 50 MB.');
    await post('/status', {}, token, request);
    const attachments = [];
    for (const file of files) attachments.push({ filename: file.name, content: await readContent(item, file) });
    await post('/mail', {
      senderName: item.from?.displayName ?? null, senderEmail: item.from?.emailAddress ?? null, subject: item.subject ?? null,
      receivedAt: item.dateTimeCreated ? item.dateTimeCreated.toISOString() : null, internetMessageId: item.internetMessageId ?? null, attachments
    }, token, request);
  }

  root.ArrivoAddin = { readableFiles, post, send };
  if (!root.document) return;

  const byId = id => document.getElementById(id);
  const status = (text, tone = '') => { byId('status').textContent = text; byId('status').className = tone; };
  const size = bytes => bytes >= 1024 * 1024 ? (bytes / 1024 / 1024).toFixed(1).replace('.', ',') + ' MB' : Math.max(1, Math.round(bytes / 1024)) + ' KB';
  // The key belongs to this computer and this mail program, so it is never kept in the mailbox.
  let token = null;
  const tokenName = () => (root.Office?.context?.partitionKey ?? '') + 'arrivo-key';
  const loadToken = () => { try { token = root.localStorage.getItem(tokenName()); } catch { /* storage switched off: paired until the pane closes */ } };
  const keepToken = value => { token = value; try { if (value) root.localStorage.setItem(tokenName(), value); else root.localStorage.removeItem(tokenName()); } catch { /* as above */ } };

  function showPairing(message = '', tone = '') {
    byId('files').hidden = true; byId('pair').hidden = false; status(message, tone); byId('code').focus();
  }
  function showFiles(message = '', tone = '') {
    byId('pair').hidden = true; status(message, tone);
    const item = root.Office.context.mailbox.item, { files, notes } = readableFiles(item?.attachments ?? []);
    byId('files').hidden = false; byId('send').hidden = !files.length; byId('files').querySelector('fieldset').hidden = !files.length;
    byId('others').textContent = [...(files.length ? [] : ['Laiške nėra PDF, XLSX ar CSV failų.']), ...notes].join(' '); byId('others').hidden = !byId('others').textContent;
    const list = byId('list'); list.textContent = '';
    for (const file of files) {
      const row = document.createElement('li'), label = document.createElement('label'), box = document.createElement('input'), name = document.createElement('span'), detail = document.createElement('small');
      // A single document is the usual case; several are the person's choice.
      box.type = 'checkbox'; box.checked = files.length === 1; box.onchange = update; box.file = file;
      name.textContent = file.name; detail.textContent = extension(file.name).toUpperCase() + ' · ' + size(file.size);
      name.append(detail); label.append(box, name); row.append(label); list.append(row);
    }
    update();
  }
  const chosen = () => [...byId('list').querySelectorAll('input')].filter(box => box.checked).map(box => box.file);
  function update() { const count = chosen().length; byId('send').disabled = !count; byId('send').textContent = count > 1 ? `Siųsti į Arrivo (${count})` : 'Siųsti į Arrivo'; }
  async function during(form, work) {
    const controls = [...form.querySelectorAll('input,button')].filter(control => !control.disabled);
    for (const control of controls) control.disabled = true;
    try { return await work(); } finally { for (const control of controls) control.disabled = false; }
  }

  byId('pair').onsubmit = async event => {
    event.preventDefault(); status('Susiejama…');
    try { const answer = await during(byId('pair'), () => post('/pair', { code: byId('code').value })); keepToken(answer.token); byId('code').value = ''; showFiles('Susieta su Arrivo.', 'done'); }
    catch (error) { status(error.message, 'error'); byId('code').focus(); }
  };
  byId('files').onsubmit = async event => {
    event.preventDefault(); const files = chosen(); if (!files.length) return; status('Siunčiama…');
    try { await during(byId('files'), () => send(root.Office.context.mailbox.item, files, token));
      // Cleared, so the same files are not sent twice by a second click.
      for (const box of byId('list').querySelectorAll('input')) box.checked = false;
      update(); status('Išsiųsta. Importą patvirtinkite Arrivo lange.', 'done');
    }
    catch (error) {
      if (error.unpaired) { keepToken(null); showPairing('Ryšys su Arrivo nebegalioja. Susiekite iš naujo.', 'error'); }
      else status(error instanceof AddinError ? error.message : 'Išsiųsti nepavyko. Bandykite dar kartą.', 'error');
    }
  };
  const started = info => {
    if (!info?.host) { status('Šis puslapis veikia tik Outlook programoje, atidarius laišką.'); return; }
    loadToken(); if (token) showFiles(); else showPairing();
  };
  if (root.Office) root.Office.onReady(started); else status('Nepavyko prisijungti prie Outlook. Uždarykite skydelį ir atidarykite iš naujo.', 'error');
})(globalThis);
