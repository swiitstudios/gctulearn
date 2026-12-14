(function () {
  'use strict';

  const MAX_FILE_BYTES = 25 * 1024 * 1024;
  const MAX_TEXT_CHARS = 24000;
  const MAX_PDF_PAGES = 80;
  const MAX_PPTX_SLIDES = 80;
  const AI_URL = FILES_URL + '/learn/ai';
  const HELP = {
    summary: 'Get the main ideas, key terms, and takeaways in a concise summary.',
    teach: 'Learn the topic like a patient tutor: start with the basics, build up, and check your understanding.',
    tutorial: 'Follow a structured lesson with objectives, explanations, examples, and a short practice quiz.'
  };
  const $ = id => document.getElementById(id);
  const db = window.supabase.createClient(SUPABASE_URL, SUPABASE_KEY);
  let resources = [];
  let sourceText = '';
  let sourceTitle = '';
  let chatHistory = [];
  let busy = false;

  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  }

  function setStatus(message, state) {
    const el = $('source-status');
    el.textContent = message;
    el.className = 'source-status' + (state ? ' ' + state : '');
  }

  function setBusy(value) {
    busy = value;
    document.querySelectorAll('.mode-button, #use-slide, #file-input, #chat-send, #clear-session').forEach(el => {
      el.disabled = value;
    });
  }

  function escapeHtml(value) {
    return String(value).replace(/[&<>"']/g, ch => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
    })[ch]);
  }

  function renderMarkdown(text) {
    const lines = escapeHtml(text).replace(/\r/g, '').split('\n');
    const out = [];
    let listType = '';
    function closeList() {
      if (listType) out.push('</' + listType + '>');
      listType = '';
    }
    for (const raw of lines) {
      const line = raw.trim();
      const heading = /^(#{1,3})\s+(.+)$/.exec(line);
      const bullet = /^[-*]\s+(.+)$/.exec(line);
      const numbered = /^\d+[.)]\s+(.+)$/.exec(line);
      if (!line) { closeList(); continue; }
      if (heading) {
        closeList();
        const level = Math.min(heading[1].length + 2, 4);
        out.push('<h' + level + '>' + formatInline(heading[2]) + '</h' + level + '>');
      } else if (bullet || numbered) {
        const type = bullet ? 'ul' : 'ol';
        if (listType !== type) { closeList(); listType = type; out.push('<' + type + '>'); }
        out.push('<li>' + formatInline((bullet || numbered)[1]) + '</li>');
      } else {
        closeList();
        out.push('<p>' + formatInline(line) + '</p>');
      }
    }
    closeList();
    return '<div class="answer">' + out.join('') + '</div>';
  }

  function formatInline(text) {
    return text.replace(/\*\*(.+?)\*\*/g, '<strong>$1</strong>').replace(/`([^`]+)`/g, '<code>$1</code>');
  }

  async function loadLibrary() {
    const select = $('library-select');
    try {
      const result = await db.from('resources')
        .select('id, course_code, course_title, level, file_path, file_size, departments(name)')
        .eq('approved', true)
        .eq('kind', 'slides')
        .order('created_at', { ascending: false });
      if (result.error) throw result.error;
      resources = (result.data || []).filter(r => /\.(pdf|pptx)$/i.test(r.file_path || ''));
      renderLibrary();
    } catch (error) {
      console.error('Could not load approved slides:', error);
      select.innerHTML = '<option value="">Could not load slides. Upload a file instead.</option>';
    }
  }

  function renderLibrary() {
    const q = $('library-search').value.trim().toLowerCase();
    const select = $('library-select');
    const filtered = resources.filter(r =>
      (r.course_code + ' ' + r.course_title + ' ' + (r.departments?.name || '')).toLowerCase().includes(q));
    if (!filtered.length) {
      select.innerHTML = '<option value="">No matching PDF or PPTX slides found.</option>';
      return;
    }
    select.innerHTML = filtered.map(r => {
      const label = [r.course_code, r.course_title, r.departments?.name, 'Level ' + r.level]
        .filter(Boolean).join(' — ');
      return '<option value="' + escapeHtml(r.id) + '">' + escapeHtml(label) + '</option>';
    }).join('');
  }

  async function extractPdf(buffer) {
    if (!window.pdfjsLib) throw new Error('The PDF reader could not load. Refresh the page and try again.');
    const pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise;
    const pages = [];
    const count = Math.min(pdf.numPages, MAX_PDF_PAGES);
    for (let pageNo = 1; pageNo <= count; pageNo++) {
      const page = await pdf.getPage(pageNo);
      const content = await page.getTextContent();
      pages.push(content.items.map(item => item.str || '').join(' '));
      if (pages.join('\n').length >= MAX_TEXT_CHARS) break;
    }
    return pages.join('\n').slice(0, MAX_TEXT_CHARS);
  }

  async function extractPptx(buffer) {
    if (!window.JSZip) throw new Error('The PowerPoint reader could not load. Refresh the page and try again.');
    const zip = await window.JSZip.loadAsync(buffer);
    const slides = Object.keys(zip.files)
      .map(name => ({ name, match: /^ppt\/slides\/slide(\d+)\.xml$/.exec(name) }))
      .filter(item => item.match && !zip.files[item.name].dir)
      .sort((a, b) => Number(a.match[1]) - Number(b.match[1]))
      .slice(0, MAX_PPTX_SLIDES);
    const text = [];
    for (const slide of slides) {
      const xml = await zip.files[slide.name].async('text');
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      text.push(Array.from(doc.getElementsByTagName('a:t'), node => node.textContent || '').join(' '));
      if (text.join('\n').length >= MAX_TEXT_CHARS) break;
    }
    return text.join('\n').slice(0, MAX_TEXT_CHARS);
  }

  async function readDocument(file, title) {
    if (!file || file.size > MAX_FILE_BYTES) throw new Error('Please choose a file smaller than 25 MB.');
    const ext = /\.([a-z0-9]+)$/i.exec(file.name || title || '');
    const type = ext ? ext[1].toLowerCase() : '';
    if (!['pdf', 'pptx'].includes(type)) throw new Error('Use a PDF or PPTX file. Older .ppt files are not supported yet.');
    setStatus('Reading ' + title + ' in your browser...', '');
    const buffer = await file.arrayBuffer();
    const text = type === 'pdf' ? await extractPdf(buffer) : await extractPptx(buffer);
    if (text.replace(/\s/g, '').length < 80) {
      throw new Error('This file has too little extractable text. Scanned/image-only slides are not supported yet.');
    }
    sourceText = text;
    sourceTitle = title;
    chatHistory = [];
    $('chat-messages').innerHTML = '';
    $('chat-area').classList.add('hidden');
    $('lesson-content').innerHTML = '<div class="welcome-state"><div class="spark" aria-hidden="true">✓</div><h3>Material ready</h3><p>Choose Summarize, Teach me, or Make a tutorial to begin.</p></div>';
    setStatus('Ready: ' + title, 'ready');
    return true;
  }

  async function useSelectedSlide() {
    const id = $('library-select').value;
    const resource = resources.find(item => String(item.id) === id);
    if (!resource) { setStatus('Choose a slide from the list first.', 'error'); return; }
    setBusy(true);
    try {
      const response = await fetch(fileUrl(resource.file_path));
      if (!response.ok) throw new Error('Could not fetch this slide. Try uploading the file instead.');
      const blob = await response.blob();
      const ext = /\.([a-z0-9]+)$/i.exec(resource.file_path)[1].toLowerCase();
      const file = new File([blob], 'slide.' + ext, { type: blob.type });
      await readDocument(file, resource.course_code + ' — ' + resource.course_title);
    } catch (error) {
      console.error(error);
      setStatus(error.message || 'Could not read the selected slide.', 'error');
    } finally {
      setBusy(false);
    }
  }

  async function callAI(mode, question) {
    if (!sourceText) throw new Error('Choose or upload your study material first.');
    const visitor = getVisitorId();
    const payload = {
      mode,
      title: sourceTitle,
      text: sourceText,
      visitor,
      question: question || '',
      history: chatHistory.slice(-8)
    };
    const response = await fetch(AI_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.error || 'The AI service could not answer right now. Please try again later.');
    if (!data.answer || typeof data.answer !== 'string') throw new Error('The AI service returned an empty answer. Please try again.');
    return data.answer;
  }

  function getVisitorId() {
    const key = 'gctu_learn_visitor';
    try {
      let id = localStorage.getItem(key);
      if (!id) {
        id = crypto.randomUUID ? crypto.randomUUID() : String(Math.random()).slice(2) + Date.now();
        localStorage.setItem(key, id);
      }
      return id;
    } catch (_) {
      return 'tab-' + String(Math.random()).slice(2) + Date.now();
    }
  }

  async function generate(mode) {
    if (busy) return;
    if (!sourceText) { setStatus('Choose or upload a slide before starting a lesson.', 'error'); return; }
    setBusy(true);
    chatHistory = [];
    $('chat-messages').innerHTML = '';
    document.querySelectorAll('.mode-button').forEach(button => button.classList.toggle('active', button.dataset.mode === mode));
    $('mode-help').textContent = HELP[mode];
    $('lesson-content').innerHTML = '<div class="loading"><span class="spinner" aria-hidden="true"></span>Preparing your lesson...</div>';
    $('chat-area').classList.add('hidden');
    try {
      const answer = await callAI(mode, '');
      $('lesson-content').innerHTML = renderMarkdown(answer);
      $('chat-area').classList.remove('hidden');
      chatHistory = [{ role: 'assistant', content: answer }];
    } catch (error) {
      $('lesson-content').textContent = error.message;
      setStatus(error.message, 'error');
    } finally {
      setBusy(false);
    }
  }

  function addMessage(role, text) {
    const item = document.createElement('div');
    item.className = 'message ' + role;
    item.innerHTML = renderMarkdown(text);
    $('chat-messages').appendChild(item);
    item.scrollIntoView({ block: 'nearest' });
  }

  async function askFollowUp(event) {
    event.preventDefault();
    if (busy) return;
    const input = $('chat-input');
    const question = input.value.trim();
    if (!question) return;
    input.value = '';
    addMessage('user', question);
    setBusy(true);
    $('chat-send').textContent = 'Thinking...';
    try {
      const answer = await callAI('chat', question);
      chatHistory.push({ role: 'user', content: question });
      chatHistory.push({ role: 'assistant', content: answer });
      addMessage('assistant', answer);
    } catch (error) {
      addMessage('assistant', error.message);
    } finally {
      $('chat-send').textContent = 'Ask';
      setBusy(false);
    }
  }

  function reset() {
    sourceText = '';
    sourceTitle = '';
    chatHistory = [];
    $('file-input').value = '';
    $('lesson-content').innerHTML = '<div class="welcome-state"><div class="spark" aria-hidden="true">✦</div><h3>Ready when you are</h3><p>Choose a slide, then pick a learning mode. You can ask follow-up questions after your lesson is ready.</p></div>';
    $('chat-messages').innerHTML = '';
    $('chat-area').classList.add('hidden');
    document.querySelectorAll('.mode-button').forEach(button => button.classList.remove('active'));
    $('mode-help').textContent = HELP.summary;
    setStatus('No material selected yet.');
  }

  $('library-search').addEventListener('input', renderLibrary);
  $('use-slide').addEventListener('click', useSelectedSlide);
  $('file-input').addEventListener('change', async event => {
    const file = event.target.files && event.target.files[0];
    if (!file) return;
    setBusy(true);
    try { await readDocument(file, file.name); }
    catch (error) { console.error(error); setStatus(error.message || 'Could not read the file.', 'error'); }
    finally { setBusy(false); }
  });
  document.querySelectorAll('.mode-button').forEach(button => {
    button.addEventListener('click', () => generate(button.dataset.mode));
  });
  $('chat-form').addEventListener('submit', askFollowUp);
  $('clear-session').addEventListener('click', reset);
  $('mode-help').textContent = HELP.summary;
  loadLibrary();
})();
