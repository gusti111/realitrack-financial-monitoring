import { useState } from 'react';
import type { FormEvent } from 'react';
import { ArrowRight, LockKeyhole, Mail, ShieldCheck } from 'lucide-react';
import { supabase } from '../lib/supabase';

export function AuthScreen() {
  const [mode, setMode] = useState<'signin' | 'signup'>('signin');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [busy, setBusy] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');
  const [successMessage, setSuccessMessage] = useState('');

  const submit = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (!supabase || busy) return;
    setBusy(true);
    setErrorMessage('');
    setSuccessMessage('');

    try {
      const normalizedEmail = email.trim().toLowerCase();
      if (mode === 'signup') {
        if (password !== confirmPassword) throw new Error('Konfirmasi kata sandi tidak sama.');
        const { data, error } = await supabase.auth.signUp({
          email: normalizedEmail,
          password,
        });
        if (error) throw error;
        if (!data.session) {
          setSuccessMessage('Pendaftaran diterima. Periksa email untuk verifikasi, lalu masuk kembali ke RealiTrack.');
        } else {
          setSuccessMessage('Akun berhasil dibuat. Workspace cloud sedang disiapkan.');
        }
      } else {
        const { error } = await supabase.auth.signInWithPassword({
          email: normalizedEmail,
          password,
        });
        if (error) throw error;
      }
    } catch (error) {
      setErrorMessage(error instanceof Error ? error.message : 'Autentikasi tidak berhasil. Periksa kembali data akun.');
    } finally {
      setBusy(false);
    }
  };

  if (!supabase) {
    return <main className="auth-screen"><section className="auth-card"><h1>Konfigurasi cloud belum lengkap</h1><p>Lengkapi VITE_SUPABASE_URL dan VITE_SUPABASE_PUBLISHABLE_KEY pada file .env.local.</p></section></main>;
  }

  return (
    <main className="auth-screen">
      <section className="auth-card">
        <div className="auth-brand-row">
          <div className="auth-brand-mark">R</div>
          <div><strong>RealiTrack</strong><span>FINANCIAL WORKSPACE</span></div>
        </div>
        <p className="auth-eyebrow">ACCOUNT ACCESS</p>
        <h1>{mode === 'signin' ? 'Masuk ke workspace' : 'Buat akun RealiTrack'}</h1>
        <p className="auth-description">
          {mode === 'signin'
            ? 'Masuk untuk membuka data workspace yang tersimpan pada database cloud akun Anda.'
            : 'Buat akun menggunakan email aktif. Setiap akun memiliki workspace pribadi.'}
        </p>
        <form className="auth-form" onSubmit={submit}>
          <label className="auth-field">
            <span>Email</span>
            <div><Mail size={17} /><input type="email" autoComplete="email" required maxLength={254} value={email} onChange={(event) => setEmail(event.target.value)} placeholder="nama@email.com" /></div>
          </label>
          <label className="auth-field">
            <span>Kata sandi</span>
            <div><LockKeyhole size={17} /><input type="password" autoComplete={mode === 'signin' ? 'current-password' : 'new-password'} required minLength={8} maxLength={128} value={password} onChange={(event) => setPassword(event.target.value)} placeholder="Minimal 8 karakter" /></div>
          </label>
          {mode === 'signup' && <label className="auth-field">
            <span>Konfirmasi kata sandi</span>
            <div><LockKeyhole size={17} /><input type="password" autoComplete="new-password" required minLength={8} maxLength={128} value={confirmPassword} onChange={(event) => setConfirmPassword(event.target.value)} placeholder="Ulangi kata sandi" /></div>
          </label>}
          {errorMessage && <p className="auth-feedback auth-error" role="alert">{errorMessage}</p>}
          {successMessage && <p className="auth-feedback auth-success" role="status">{successMessage}</p>}
          <button type="submit" className="auth-submit" disabled={busy}>
            {busy ? 'Memproses...' : mode === 'signin' ? 'Masuk' : 'Buat akun'}
            {!busy && <ArrowRight size={17} />}
          </button>
        </form>
        <button className="auth-mode-switch" onClick={() => { setMode((value) => value === 'signin' ? 'signup' : 'signin'); setErrorMessage(''); setSuccessMessage(''); }}>
          {mode === 'signin' ? 'Belum punya akun? Buat akun baru' : 'Sudah punya akun? Masuk'}
        </button>
        <div className="auth-security-note"><ShieldCheck size={16} /><span>Setiap akun hanya dapat membaca dan mengubah workspace miliknya sendiri.</span></div>
        <p className="auth-footnote">Untuk data demonstrasi dan pengembangan. Jangan gunakan informasi keuangan rahasia.</p>
      </section>
    </main>
  );
}
