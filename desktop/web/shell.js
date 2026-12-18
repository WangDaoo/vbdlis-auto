'use strict';

const token = document.querySelector('meta[name=session]').content;
const headers = { 'X-Token': token };
const tabs = [...document.querySelectorAll('[role=tab]')];
const panels = new Map();
const notice = document.getElementById('notice');
const advanced = document.getElementById('advanced');
let selected;
let desired;
let switching = false;
let noticeTimer = 0;
let theme = matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';

function applyTheme() {
  document.documentElement.dataset.theme = theme;
  for (const frame of panels.values()) {
    frame.contentDocument.documentElement.dataset.theme = theme;
  }
}

function informFrames() {
  for (const [key, frame] of panels) {
    frame.contentWindow.postMessage({ type: 'area', active: key === selected, theme,
      advanced: advanced.getAttribute('aria-pressed') === 'true' }, location.origin);
  }
}

// Một hẹn giờ chung: thông báo mới không bị hẹn giờ của thông báo cũ tắt sớm.
function say(text, ms) {
  clearTimeout(noticeTimer);
  notice.textContent = text;
  notice.hidden = !text;
  if (text) noticeTimer = setTimeout(() => { notice.hidden = true; }, ms);
}

function show(tab, owner) {
  selected = tab.id;
  for (const option of tabs) {
    option.setAttribute('aria-selected', String(option === tab));
    option.tabIndex = option === tab ? 0 : -1;
  }
  if (!panels.has(selected)) {
    const frame = document.createElement('iframe');
    frame.title = tab.textContent;
    frame.id = 'workspace-' + selected;
    frame.setAttribute('role', 'tabpanel');
    frame.setAttribute('aria-labelledby', selected);
    tab.setAttribute('aria-controls', frame.id);
    frame.src = '/workspace.html?area=' + selected;
    frame.addEventListener('load', informFrames);
    document.getElementById('tabs').append(frame);
    panels.set(selected, frame);
  }
  for (const [key, frame] of panels) frame.hidden = key !== selected;
  document.title = 'VBDLIS · ' + tab.textContent;
  // Giữ địa bàn trên địa chỉ để tải lại trang vẫn mở đúng tab.
  if (location.hash !== '#' + tab.id) history.replaceState(null, '', '#' + tab.id);
  informFrames();
  say(owner ? owner + ' đang dùng Chrome. Bạn vẫn có thể kiểm tra dữ liệu ở tab này.' : '', 4500);
}

async function activate(tab) {
  desired = tab;
  if (switching) return;
  switching = true;
  try {
    while (desired && desired.id !== selected) {
      const next = desired;
      const response = await fetch('/' + next.id + '/api/activate', {
        method: 'POST', headers, body: JSON.stringify({ initial: !selected })
      });
      const result = await response.json();
      if (!result.ok) throw new Error(result.error);
      show(next, result.owner);
    }
  } catch (error) {
    say('Không mở được địa bàn. ' + error.message, 8000);
  } finally {
    switching = false;
  }
}

for (const [i, tab] of tabs.entries()) {
  tab.addEventListener('click', () => activate(tab));
  tab.addEventListener('keydown', event => {
    if (!['ArrowRight', 'ArrowLeft'].includes(event.key)) return;
    const next = tabs[(i + (event.key === 'ArrowRight' ? 1 : -1) + tabs.length) % tabs.length];
    next.focus();
    activate(next);
  });
}
function setAdvanced(value) {
  advanced.setAttribute('aria-pressed', String(value));
  advanced.textContent = value ? 'Đơn giản' : 'Nâng cao';
  informFrames();
}
advanced.onclick = () => setAdvanced(advanced.getAttribute('aria-pressed') !== 'true');
window.addEventListener('message', event => {
  if (event.origin !== location.origin) return;
  const tab = tabs.find(t => panels.get(t.id)?.contentWindow === event.source);
  if (!tab) return;
  if (tab.id === selected && event.data?.type === 'advanced') return setAdvanced(true);
  if (event.data?.type !== 'status') return;
  if (event.data.waiting) tab.dataset.status = 'wait';
  else if (event.data.running) tab.dataset.status = 'running';
  else delete tab.dataset.status;
});
document.getElementById('appearance').addEventListener('click', () => {
  theme = theme === 'light' ? 'dark' : 'light';
  applyTheme();
});
window.addEventListener('beforeunload', event => {
  if (tabs.some(tab => tab.dataset.status)) {
    event.preventDefault();
    event.returnValue = '';
  }
});
applyTheme();
activate(tabs.find(tab => '#' + tab.id === location.hash) || tabs[0]);
