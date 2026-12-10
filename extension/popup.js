const $ = (id) => document.getElementById(id);
async function refresh() {
  const s = await chrome.runtime.sendMessage('state');
  $('st').className = 'st' + (s && s.connected ? ' on' : '');
  $('msg').textContent = s && s.connected ? `Conectado ao servidor MCP · ${s.requests} comandos` : `Desconectado${s && s.error ? ': ' + s.error : ''}`;
}
(async () => {
  const c = await chrome.storage.local.get({ port: 47321, token: '' });
  $('port').value = c.port; $('token').value = c.token;
  refresh(); setInterval(refresh, 1000);
})();
$('save').onclick = async () => {
  await chrome.storage.local.set({ port: Number($('port').value) || 47321, token: $('token').value.trim() });
  $('msg').textContent = 'Conectando…';
  await chrome.runtime.sendMessage('reconnect');
  setTimeout(refresh, 800);
};
