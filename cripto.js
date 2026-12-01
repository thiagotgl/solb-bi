// Abre o arquivo dados.enc com o login e a senha (tudo no navegador; nada sai daqui).
// Formato: gerado pelo exportador/exportar_bi.py (AES-256-CBC + HMAC-SHA256, chave via PBKDF2-SHA256).
const SolbCripto = (() => {
  const b64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
  const toB64 = (u8) => { let s = ''; u8.forEach((b) => (s += String.fromCharCode(b))); return btoa(s); };
  const cat = (a, b) => { const r = new Uint8Array(a.length + b.length); r.set(a); r.set(b, a.length); return r; };
  const hex = (buf) => [...new Uint8Array(buf)].map((b) => b.toString(16).padStart(2, '0')).join('');

  async function abrir(chave64, pacote) {
    const iv = b64(pacote.iv), ct = b64(pacote.ct), mac = b64(pacote.mac);
    const kMac = await crypto.subtle.importKey('raw', chave64.slice(32), { name: 'HMAC', hash: 'SHA-256' }, false, ['verify']);
    const ok = await crypto.subtle.verify('HMAC', kMac, mac, cat(iv, ct));
    if (!ok) return null;
    const kAes = await crypto.subtle.importKey('raw', chave64.slice(0, 32), 'AES-CBC', false, ['decrypt']);
    return new Uint8Array(await crypto.subtle.decrypt({ name: 'AES-CBC', iv }, kAes, ct));
  }

  async function buscarPacote() {
    const r = await fetch('dados.enc?t=' + Date.now(), { cache: 'no-store' });
    if (!r.ok) throw new Error('Não consegui baixar os dados (' + r.status + ').');
    return r.json();
  }

  // Valida login/senha. Devolve a chave dos dados (base64) ou null se inválido.
  async function entrar(login, senha) {
    const pacote = await buscarPacote();
    const id = hex(await crypto.subtle.digest('SHA-256', new TextEncoder().encode('solb-bi:' + login.trim().toLowerCase())));
    const acesso = pacote.acessos[id];
    if (!acesso) return null;
    const base = await crypto.subtle.importKey('raw', new TextEncoder().encode(senha), 'PBKDF2', false, ['deriveBits']);
    const bits = await crypto.subtle.deriveBits({ name: 'PBKDF2', salt: b64(acesso.sal), iterations: pacote.iter, hash: 'SHA-256' }, base, 512);
    const chaveDados = await abrir(new Uint8Array(bits), acesso);
    return chaveDados ? toB64(chaveDados) : null;
  }

  // Com a chave guardada na sessão, baixa e abre os dados do BI.
  async function carregarDados(chaveB64) {
    const pacote = await buscarPacote();
    const gz = await abrir(b64(chaveB64), pacote.dados);
    if (!gz) return null;
    const stream = new Blob([gz]).stream().pipeThrough(new DecompressionStream('gzip'));
    return JSON.parse(await new Response(stream).text());
  }

  return { entrar, carregarDados };
})();
