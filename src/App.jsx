import React, { useState, useEffect } from 'react';
import './index.css';
import { API_BASE } from './config';
import Login from './components/Login';
import Dashboard from './components/Dashboard';

function App() {
  const [user, setUser] = useState(null);
  const [profiles, setProfiles] = useState([]);
  const [closedNotice, setClosedNotice] = useState(null);

  const handleLogin = (data) => {
    setClosedNotice(null);
    setUser(data.user);
    setProfiles(data.profiles || []);
  };

  const handleLogout = () => {
    setUser(null);
    setProfiles([]);
  };

  const handleStatusUpdate = (language, chunkIndex, newStatus) => {
    setProfiles((prev) =>
      prev.map((p) => {
        if (p.language !== language) return p;

        const chunks = [...p.chunks];
        const existingIndex = chunks.findIndex((c) => c.index === chunkIndex);

        if (existingIndex >= 0) {
          chunks[existingIndex] = { ...chunks[existingIndex], status: newStatus, timestamp: Date.now() };
        } else {
          chunks.push({ index: chunkIndex, status: newStatus, feedback: null, link: null, timestamp: Date.now() });
        }

        chunks.sort((a, b) => a.index - b.index);
        return { ...p, chunks };
      })
    );
  };

  // Auto-refresh profiles & check portal access every 15 seconds
  useEffect(() => {
    if (!user) return;

    const interval = setInterval(async () => {
      try {
        const res = await fetch(`${API_BASE}/api/login`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ name: user.name, email: user.email })
        });
        const data = await res.json();

        if (res.status === 403 && data.portalClosed) {
          setClosedNotice(data.error || 'Your production portal access has been closed by the administrator.');
          setUser(null);
          setProfiles([]);
          return;
        }

        if (res.ok && data.success && data.profiles) {
          setProfiles((prevProfiles) =>
            data.profiles.map((newProfile) => {
              const prevProfile = prevProfiles.find((p) => p.language === newProfile.language);
              if (!prevProfile) return newProfile;

              const mergedChunks = [...newProfile.chunks];

              // Preserve optimistic 'Processing' state for up to 3 minutes while background ffmpeg/GAS completes
              prevProfile.chunks.forEach((prevChunk) => {
                const serverIdx = mergedChunks.findIndex((c) => c.index === prevChunk.index);
                const isRecentProcessing =
                  prevChunk.status === 'Processing' &&
                  Date.now() - (prevChunk.timestamp || Date.now()) < 180000;

                if (serverIdx === -1) {
                  if (isRecentProcessing || prevChunk.status === 'In Review' || prevChunk.status === 'Pending') {
                    mergedChunks.push(prevChunk);
                  }
                } else if (isRecentProcessing && mergedChunks[serverIdx].status?.toLowerCase().includes('rework')) {
                  // Keep 'Processing' visible until background rework replacement overwrites sheet status to 'In Review'
                  mergedChunks[serverIdx] = prevChunk;
                }
              });

              mergedChunks.sort((a, b) => a.index - b.index);
              return { ...newProfile, chunks: mergedChunks };
            })
          );
        }
      } catch (err) {
        console.error('Polling error', err);
      }
    }, 15000);

    return () => clearInterval(interval);
  }, [user]);

  return (
    <>
      <div className="bg-glow">
        <div className="glow-orb glow-orb-1"></div>
        <div className="glow-orb glow-orb-2"></div>
      </div>

      {!user ? (
        <Login onLogin={handleLogin} initialError={closedNotice} />
      ) : (
        <Dashboard
          user={user}
          profiles={profiles}
          onStatusUpdate={handleStatusUpdate}
          onLogout={handleLogout}
        />
      )}
    </>
  );
}

export default App;
