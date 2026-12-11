import { useState } from 'react';
import type { FormEvent } from 'react';
import { LockKeyhole, ShieldCheck } from 'lucide-react';
import { supabase } from '../lib/supabase';

export function PasswordRecoveryScreen({ onComplete }: { onComplete: () => void }) {
  const [password, setPassword] = useState('');
  const [confirmation, setConfirmation] = useState('');
  const [busy, setBusy] = useState(false);
  const [errorMessage, setErrorMessage] = useState('');
  const [successMessage, setSuccessMessage] = useState('');

  const submit = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    if (!supabase || busy) return;
    if (password !== confirmation) {
      setErrorMessage('Konfirmasi kata sandi tidak sama.');
      return;
    }

    setBusy(true);
    setErrorMessage('');
    setSuccessMessage('');
    try {
      const { error } = await supabase.auth.updateUser({ password });
      if (error) throw error;
      setSuccessMessage('Kata sandi berhasil diperbarui. Workspace dapat dibuka kembali.');
    } catch (error) {
      setErrorMessage(error instanceof Error ? error.message : 'Kata sandi belum dapat diperbarui.');
    } finally {
      setBusy(false);
    }
  };

  return (
    <main className="auth-screen">
      <section className="auth-card">
        <div className="auth-brand-row">
          <img className="auth-brand-mark" src={`${import.meta.env.BASE_URL}realitrack-mark.svg`} alt="" width="48" height="48" />
          <div><strong>Reali<em>Track</em></strong><span>FINANCIAL WORKSPACE</span></div>
        </div>
        <p className="auth-eyebrow">ACCOUNT SECURITY</p>
        <h1>Buat kata sandi baru</h1>
        <p className="auth-description">Gunakan kata sandi baru untuk melindungi akses ke workspace Anda.</p>
        {successMessage ? (
          <>
            <p className="auth-feedback auth-success" role="status">{successMessage}</p>
            <button className="auth-submit recovery-continue" type="button" onClick={onComplete}>Kembali ke workspace</button>
          </>
        ) : (
          <form className="auth-form" onSubmit={submit}>
            <label className="auth-field">
              <span>Kata sandi baru</span>
              <div><LockKeyhole size={17} /><input type="password" autoComplete="new-password" required minLength={8} maxLength={128} value={password} onChange={(event) => setPassword(event.target.value)} placeholder="Minimal 8 karakter" /></div>
            </label>
            <label className="auth-field">
              <span>Konfirmasi kata sandi</span>
              <div><LockKeyhole size={17} /><input type="password" autoComplete="new-password" required minLength={8} maxLength={128} value={confirmation} onChange={(event) => setConfirmation(event.target.value)} placeholder="Ulangi kata sandi baru" /></div>
            </label>
            {errorMessage && <p className="auth-feedback auth-error" role="alert">{errorMessage}</p>}
            <button type="submit" className="auth-submit" disabled={busy}>{busy ? 'Menyimpan...' : 'Simpan kata sandi baru'}</button>
          </form>
        )}
        <div className="auth-security-note"><ShieldCheck size={16} /><span>Tautan pemulihan hanya digunakan untuk memperbarui kata sandi akun ini.</span></div>
      </section>
    </main>
  );
}
