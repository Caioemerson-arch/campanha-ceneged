(() => {
  'use strict';
  if (window.top !== window.self) { document.body.innerHTML = ''; return; }    // não abre dentro de outro site
  const CFG = window.CAMPANHA_CFG || {};
  const $ = s => document.querySelector(s);
  const msg = (t, ok) => { const m = $('#msg'); m.textContent = t; m.className = 'msg ' + (ok ? 'ok' : 'err'); };
  const logo = $('#logo img'); if (logo) logo.addEventListener('error', () => { $('#logo').innerHTML = '<b>CENEGED</b>'; });
  if (!CFG.supabaseUrl || CFG.supabaseUrl.includes('SEU-PROJETO')) { msg('Painel ainda não configurado (app/config.js).'); return; }

  const hashInicial = location.hash;                                            // convite ou recuperação de senha
  const modoSenha = /type=(invite|recovery)/.test(hashInicial);
  const sb = supabase.createClient(CFG.supabaseUrl, CFG.supabaseAnonKey, {auth: {persistSession: true, autoRefreshToken: true, detectSessionInUrl: true, flowType: 'implicit'}});
  const irPainel = () => { localStorage.setItem('campanha_ultima_atividade', String(Date.now())); location.replace('painel.html'); };

  function mostrarSenha(titulo) { $('#fEntrar').classList.add('oculto'); $('#fSenha').classList.remove('oculto'); $('#tSenha').textContent = titulo; }
  if (modoSenha) mostrarSenha(/type=invite/.test(hashInicial) ? 'Bem-vindo! Defina a sua senha' : 'Defina uma nova senha');
  sb.auth.onAuthStateChange(ev => { if (ev === 'PASSWORD_RECOVERY') mostrarSenha('Defina uma nova senha'); });

  // já está logado? vai direto para o painel
  sb.auth.getSession().then(({data}) => { if (data.session && !modoSenha) irPainel(); });

  $('#fEntrar').addEventListener('submit', async e => {
    e.preventDefault(); $('#bEntrar').disabled = true; msg('', true); $('#msg').className = 'msg';
    const {error} = await sb.auth.signInWithPassword({email: $('#email').value.trim(), password: $('#senha').value});
    $('#bEntrar').disabled = false;
    if (error) { msg('E-mail ou senha inválidos.'); return; }
    irPainel();
  });
  $('#bEsqueci').addEventListener('click', async () => {
    const email = $('#email').value.trim();
    if (!email) { msg('Digite o seu e-mail e clique de novo em "Esqueci minha senha".'); return; }
    await sb.auth.resetPasswordForEmail(email, {redirectTo: location.origin + location.pathname});
    msg('Se o e-mail estiver cadastrado, você receberá um link para criar nova senha.', true);   // resposta igual sempre (não revela quem tem conta)
  });
  $('#fSenha').addEventListener('submit', async e => {
    e.preventDefault();
    const s1 = $('#s1').value, s2 = $('#s2').value;
    if (s1.length < 8) { msg('A senha precisa ter pelo menos 8 caracteres.'); return; }
    if (s1 !== s2) { msg('As senhas não são iguais.'); return; }
    $('#bSenha').disabled = true;
    const {error} = await sb.auth.updateUser({password: s1});
    $('#bSenha').disabled = false;
    if (error) { msg('Não foi possível salvar a senha. O link pode ter expirado: peça um novo.'); return; }
    history.replaceState(null, '', location.pathname); irPainel();
  });
})();
