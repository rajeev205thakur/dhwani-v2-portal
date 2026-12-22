import React, { useState, useEffect } from 'react';
import { API_BASE } from '../config';

export default function Login({ onLogin, initialError = null }) {
  const [name, setName] = useState('');
  const [email, setEmail] = useState('');
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(initialError);

  useEffect(() => {
    if (initialError) setError(initialError);
  }, [initialError]);

  const handleSubmit = async (e) => {
    e.preventDefault();
    if (!name || !email) return;

    setLoading(true);
    setError(null);
    try {
      const res = await fetch(`${API_BASE}/api/login`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, email })
      });
      const data = await res.json();
      if (res.ok && data.success) {
        onLogin(data);
      } else {
        setError(data.error || 'Login failed');
      }
    } catch (err) {
      console.error(err);
      setError('Could not connect to server.');
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="flex flex-col items-center justify-center min-h-[80vh] px-4">
      <div className="text-center mb-8 animate-fade-in-up">
        <div className="inline-block p-3 rounded-full bg-white/5 border border-white/10 mb-4 shadow-[0_0_15px_rgba(236,72,153,0.3)]">
          <span className="text-4xl">🎙️</span>
        </div>
        <h1 className="text-4xl md:text-5xl font-extrabold mb-3 tracking-tight text-white">
          Project <span className="text-transparent bg-clip-text bg-gradient-to-r from-pink-500 to-purple-500">Dhwani V2</span>
        </h1>
        <p className="text-gray-300 text-lg font-medium">YantraQ AI · Contributor Production Portal</p>
      </div>

      <div className="glass-card p-8 md:p-10 w-full max-w-md relative overflow-hidden shadow-[0_8px_32px_rgba(0,0,0,0.5)] border-t border-l border-white/20">
        <div className="absolute top-[-50px] right-[-50px] w-32 h-32 bg-pink-500/20 rounded-full blur-[40px]"></div>
        <div className="absolute bottom-[-50px] left-[-50px] w-32 h-32 bg-purple-500/20 rounded-full blur-[40px]"></div>

        <h2 className="text-2xl font-bold mb-8 text-center text-white relative z-10">Sign In to Continue</h2>

        {error && (
          <div className="relative z-10 mb-6 p-4 bg-red-500/20 border border-red-500/50 rounded-lg text-red-200 text-sm text-center animate-fade-in-up">
            {error}
          </div>
        )}

        <form onSubmit={handleSubmit} className="relative z-10">
          <div className="mb-5">
            <label className="block text-sm font-medium mb-2 text-gray-300">Full Name</label>
            <input
              type="text"
              className="w-full p-3.5 rounded-lg bg-black/40 border border-gray-600 text-white focus:outline-none focus:border-pink-500 focus:ring-1 focus:ring-pink-500 transition-all placeholder-gray-500"
              value={name}
              placeholder="e.g. Ramesh Kumar"
              onChange={(e) => setName(e.target.value)}
              required
            />
          </div>
          <div className="mb-8">
            <label className="block text-sm font-medium mb-2 text-gray-300">Registered Email Address</label>
            <input
              type="email"
              className="w-full p-3.5 rounded-lg bg-black/40 border border-gray-600 text-white focus:outline-none focus:border-purple-500 focus:ring-1 focus:ring-purple-500 transition-all placeholder-gray-500"
              value={email}
              placeholder="your@email.com"
              onChange={(e) => setEmail(e.target.value)}
              required
            />
          </div>
          <button
            type="submit"
            disabled={loading}
            className={`w-full py-3.5 rounded-lg text-white font-bold text-lg shadow-lg transition-all ${loading ? 'opacity-70 cursor-wait' : 'hover:scale-[1.02] hover:shadow-pink-500/25 active:scale-[0.98]'}`}
            style={{ background: 'linear-gradient(135deg, #ec4899, #a855f7)' }}
          >
            {loading ? (
              <span className="flex items-center justify-center gap-2">
                <svg className="animate-spin h-5 w-5 text-white" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
                  <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
                  <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
                </svg>
                Authenticating...
              </span>
            ) : 'Login'}
          </button>
        </form>
      </div>
    </div>
  );
}
