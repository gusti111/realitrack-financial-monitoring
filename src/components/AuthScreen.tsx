import { useState } from 'react';
import type { FormEvent } from 'react';
import { ArrowRight, LockKeyhole, Mail, ShieldCheck } from 'lucide-react';
import { supabase } from '../lib/supabase';
import { buildAuthRedirectUrl } from '../lib/authRedirect';

type AuthMode = 'signin' | 'signup' | 'reset';

export function AuthScreen() {
  const [mode, setMode] = useState<AuthMode>('signin');
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [confirmPassword, setConfirmPassword] = useState('');
  const [busy, setBusy] = useState(false);
  const [verificationPending, setVerificationPending] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');
  const [successMessage, setSuccessMessage] = useState('');

  const normalizedEmail = email.trim().toLowerCase();
  const authRedirectUrl = buildAuthRedirectUrl(window.location.origin, import.meta.env.BASE_URL);

  const submit = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (!supabase || busy) return;
    setBusy(true);
    setErrorMessage('');
    setSuccessMessage('');

    try {
      if (mode === 'reset') {
        const { error } = await supabase.auth.resetPasswordForEmail(normalizedEmail, {
          redirectTo: authRedirectUrl,
        });
        if (error) throw error;
        setSuccessMessage('Permintaan pemulihan dikirim. Periksa kotak masuk dan folder spam email Anda.');
        return;
      }

      if (mode === 'signup') {
        if (password !== confirmPassword) throw new Error('Konfirmasi kata sandi tidak sama.');
        const { data, error } = await supabase.auth.signUp({
          email: normalizedEmail,
          password,
          options: { emailRedirectTo: authRedirectUrl },
        });
        if (error) throw error;
        if (!data.session) {
          setVerificationPending(true);
          setSuccessMessage('Pendaftaran diterima. Verifikasi alamat email sebelum masuk ke workspace.');
        } else {
          setSuccessMessage('Akun berhasil dibuat. Workspace cloud sedang disiapkan.');
        }
        return;
      }

      const { error } = await supabase.auth.signInWithPassword({
        email: normalizedEmail,
        password,
      });
      if (error) throw error;
    } catch (error) {
      setErrorMessage(error instanceof Error ? error.message : 'Autentikasi tidak berhasil. Periksa kembali data akun.');
    } finally {
      setBusy(false);
    }
  };

  const resendConfirmation = async () => {
    if (!supabase || busy) return;
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalizedEmail)) {
      setErrorMessage('Masukkan alamat email yang valid terlebih dahulu.');
      return;
    }
    setBusy(true);
    setErrorMessage('');
    setSuccessMessage('');
    try {
      const { error } = await supabase.auth.resend({
        type: 'signup',
        email: normalizedEmail,
        options: { emailRedirectTo: authRedirectUrl },
      });
      if (error) throw error;
      setSuccessMessage('Jika alamat email tersebut memerlukan verifikasi, tautan akan dikirim ulang. Periksa kotak masuk dan folder spam.');
    } catch (error) {
      setErrorMessage(error instanceof Error ? error.message : 'Email verifikasi belum dapat dikirim ulang.');
    } finally {
      setBusy(false);
    }
  };

  const changeMode = (nextMode: AuthMode) => {
    setMode(nextMode);
    setVerificationPending(false);
    setErrorMessage('');
    setSuccessMessage('');
  };

  if (!supabase) {
    return <main className="auth-screen"><section className="auth-card"><h1>Konfigurasi cloud belum lengkap</h1><p>Lengkapi VITE_SUPABASE_URL dan VITE_SUPABASE_PUBLISHABLE_KEY pada file .env.local.</p></section></main>;
  }

  const title = mode === 'signin' ? 'Masuk ke workspace' : mode === 'signup' ? 'Buat akun RealiTrack' : 'Pulihkan kata sandi';
  const description = mode === 'signin'
    ? 'Masuk untuk membuka data workspace yang tersimpan pada database cloud akun Anda.'
    : mode === 'signup'
      ? 'Buat akun menggunakan email aktif. Setiap akun memiliki workspace pribadi.'
      : 'Masukkan email akun Anda. Tautan pemulihan akan dikirim melalui email.';

  return (
    <main className="auth-screen">
      <section className="auth-card">
        <div className="auth-brand-row">
          <img className="auth-brand-mark" src={`${import.meta.env.BASE_URL}realitrack-mark.svg`} alt="" width="48" height="48" />
          <div><strong>Reali<em>Track</em></strong><span>FINANCIAL WORKSPACE</span></div>
        </div>
        <p className="auth-eyebrow">ACCOUNT ACCESS</p>
        <h1>{title}</h1>
        <p className="auth-description">{description}</p>
        <form className="auth-form" onSubmit={submit}>
          <label className="auth-field">
            <span>Email</span>
            <div><Mail size={17} /><input type="email" autoComplete="email" required maxLength={254} value={email} onChange={(event) => setEmail(event.target.value)} placeholder="nama@email.com" /></div>
          </label>
          {mode !== 'reset' && <label className="auth-field">
            <span>Kata sandi</span>
            <div><LockKeyhole size={17} /><input type="password" autoComplete={mode === 'signin' ? 'current-password' : 'new-password'} required minLength={8} maxLength={128} value={password} onChange={(event) => setPassword(event.target.value)} placeholder="Minimal 8 karakter" /></div>
          </label>}
          {mode === 'signup' && <label className="auth-field">
            <span>Konfirmasi kata sandi</span>
            <div><LockKeyhole size={17} /><input type="password" autoComplete="new-password" required minLength={8} maxLength={128} value={confirmPassword} onChange={(event) => setConfirmPassword(event.target.value)} placeholder="Ulangi kata sandi" /></div>
          </label>}
          {errorMessage && <p className="auth-feedback auth-error" role="alert">{errorMessage}</p>}
          {successMessage && <p className="auth-feedback auth-success" role="status">{successMessage}</p>}
          <button type="submit" className="auth-submit" disabled={busy}>
            {busy ? 'Memproses...' : mode === 'signin' ? 'Masuk' : mode === 'signup' ? 'Buat akun' : 'Kirim tautan pemulihan'}
            {!busy && <ArrowRight size={17} />}
          </button>
        </form>
        {mode === 'signin' && <button className="auth-link-button" type="button" onClick={() => changeMode('reset')}>Lupa kata sandi?</button>}
        {(mode === 'signin' || (verificationPending && mode === 'signup')) && (
          <button className="auth-link-button" type="button" onClick={() => void resendConfirmation()} disabled={busy}>
            {busy ? 'Mengirim...' : 'Kirim ulang email verifikasi'}
          </button>
        )}
        <button className="auth-mode-switch" type="button" onClick={() => changeMode(mode === 'signup' ? 'signin' : 'signup')}>
          {mode === 'signup' ? 'Sudah punya akun? Masuk' : mode === 'reset' ? 'Kembali ke masuk' : 'Belum punya akun? Buat akun baru'}
        </button>
        <div className="auth-security-note"><ShieldCheck size={16} /><span>Setiap akun hanya dapat membaca dan mengubah workspace miliknya sendiri.</span></div>
        <p className="auth-footnote">Untuk data demonstrasi dan pengembangan. Jangan gunakan informasi keuangan rahasia.</p>
      </section>
    </main>
  );
}
