import React, { useState } from 'react';
import AudioChunk from './AudioChunk';
import { V2_GUIDE_URL, V2_LINKS_URL } from '../config';

const needsRework = (status) => {
  const s = String(status || '').toLowerCase();
  return s.includes('rework') || s.includes('fail') || s.includes('reject');
};

export default function Dashboard({ user, profiles, onStatusUpdate, onLogout }) {
  const [reuploadChunkIndex, setReuploadChunkIndex] = useState(null);

  if (!profiles || profiles.length === 0) return null;
  const activeProfile = profiles[0]; // V2 strictly assigns 1 language per contributor

  const previousChunks = activeProfile.chunks || [];
  const existingIndexes = previousChunks.map((c) => c.index);

  // Continuous sequential chunk indexing: 1..24..25+ with gap filling
  let nextChunkIndex = 1;
  while (existingIndexes.includes(nextChunkIndex)) {
    nextChunkIndex++;
  }

  const isProcessing = previousChunks.some((c) => c.status === 'Processing');
  const batch1Count = previousChunks.filter((c) => c.index >= 1 && c.index <= 12).length;
  const batch2Count = previousChunks.filter((c) => c.index >= 13 && c.index <= 24).length;
  const extraCount = previousChunks.filter((c) => c.index > 24).length;

  return (
    <div className="container mx-auto px-4 py-8 max-w-4xl">
      {/* Header Card */}
      <div className="flex flex-col md:flex-row justify-between items-start md:items-center mb-6 gap-4 glass-card p-6">
        <div>
          <h2 className="text-3xl font-bold text-white mb-2">Welcome, {user.name}</h2>
          <p className="text-gray-300 text-sm">Logged in as: {user.email}</p>
        </div>
        <div className="flex items-center gap-4">
          <div className="px-4 py-2 bg-gradient-to-r from-green-500/20 to-emerald-500/20 border border-green-500/40 rounded-lg shadow-[0_0_15px_rgba(34,197,94,0.15)] flex flex-col items-center">
            <span className="text-gray-300 text-xs block mb-1 font-semibold">Your Assigned Language</span>
            <span className="text-2xl font-bold text-transparent bg-clip-text bg-gradient-to-r from-green-400 to-emerald-300 uppercase tracking-wider">
              {activeProfile.language}
            </span>
          </div>

          <button
            onClick={onLogout}
            className="bg-red-500/20 text-red-400 px-4 py-3 rounded-lg font-bold hover:bg-red-500/40 border border-red-500/30 transition"
          >
            Logout
          </button>
        </div>
      </div>

      {/* Progress Summary Pills */}
      <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 mb-6">
        <div className="glass-card p-4 border border-white/10">
          <p className="text-xs text-gray-400 uppercase font-semibold">Batch 1 (Chunks 1–12)</p>
          <p className="text-2xl font-bold text-white mt-1">{batch1Count} / 12</p>
        </div>
        <div className="glass-card p-4 border border-white/10">
          <p className="text-xs text-gray-400 uppercase font-semibold">Batch 2 (Chunks 13–24)</p>
          <p className="text-2xl font-bold text-white mt-1">{batch2Count} / 12</p>
        </div>
        <div className="glass-card p-4 border border-white/10">
          <p className="text-xs text-gray-400 uppercase font-semibold">Additional / Rework (25+)</p>
          <p className="text-2xl font-bold text-pink-300 mt-1">{extraCount}</p>
        </div>
      </div>

      {/* Project Dhwani V2 Guidelines Card */}
      <div className="glass-card p-6 mb-8 border-l-4 border-l-green-500">
        <h3 className="text-xl font-bold text-green-400 mb-3 flex items-center gap-2">
          <span>🎧</span> Project Dhwani V2 — Key Rules Before Upload
        </h3>
        <ul className="text-gray-300 space-y-2 mb-4 list-disc list-inside text-sm leading-relaxed">
          <li>
            <strong>Batch Sequence (12 + 12):</strong> Record <strong>Chunks 1–12</strong> first (within 24–48 hrs of onboarding) and wait for team approval before recording <strong>Chunks 13–24</strong>. Use Chunks 25+ if instructed for additional/rework clips.
          </li>
          <li>
            <strong>Mandatory Noise Removal:</strong> Clean background noise (using our Video Guide or a clean online noise-removal tool) <strong>BEFORE uploading</strong> any chunk here.
          </li>
          <li>
            <strong>Duration &amp; Format:</strong> Solo mono speech, <strong>5–6 minutes</strong> (minimum 5:00 strictly required). Converted automatically to 44.1 kHz Mono WAV.
          </li>
        </ul>
        <div className="p-3 bg-white/5 border border-white/10 rounded flex flex-wrap gap-4">
          <a
            href={V2_GUIDE_URL}
            target="_blank"
            rel="noreferrer"
            className="text-pink-400 hover:text-pink-300 font-bold underline"
          >
            👉 Read Full V2 Production Guidelines
          </a>
          <a
            href={V2_LINKS_URL}
            target="_blank"
            rel="noreferrer"
            className="text-blue-400 hover:text-blue-300 font-bold underline"
          >
            🔗 Video Guide, WhatsApp Group &amp; Open War Room Links
          </a>
        </div>
      </div>

      {/* Previous Uploads */}
      {previousChunks.length > 0 && (
        <div className="mb-8">
          <h3 className="text-2xl font-bold text-white mb-4">Previous Uploads</h3>
          <div className="space-y-3">
            {previousChunks.map((chunk) => {
              const showReuploadBtn = needsRework(chunk.status) && !isProcessing;
              const isReuploadingThis = reuploadChunkIndex === chunk.index;

              return (
                <div key={chunk.index} className="glass-card p-4">
                  <div className="flex flex-col md:flex-row justify-between items-center gap-4">
                    <div className="flex items-center gap-4">
                      <div className="w-10 h-10 bg-green-500/20 text-green-400 rounded-full flex items-center justify-center font-bold text-lg border border-green-500/30">
                        {chunk.index}
                      </div>
                      <div>
                        <h4 className="font-bold text-white">Audio {chunk.index}</h4>
                      </div>
                    </div>

                    <div className="flex-1 px-4 w-full">
                      {chunk.feedback && (
                        <div className="text-sm bg-white/5 border border-white/10 p-2 rounded text-gray-300">
                          <strong>Feedback:</strong> {chunk.feedback}
                        </div>
                      )}
                    </div>

                    <div className="flex items-center gap-2 flex-shrink-0">
                      <span
                        className={`px-4 py-2 rounded-full text-sm font-bold shadow-sm flex items-center gap-2 ${
                          chunk.status?.toLowerCase() === 'pass' || chunk.status?.toLowerCase() === 'approved'
                            ? 'bg-green-500/20 text-green-400 border border-green-500/30'
                            : needsRework(chunk.status)
                              ? 'bg-red-500/20 text-red-400 border border-red-500/30'
                              : chunk.status?.toLowerCase() === 'processing'
                                ? 'bg-orange-500/20 text-orange-400 border border-orange-500/30'
                                : 'bg-blue-500/20 text-blue-400 border border-blue-500/30'
                        }`}
                      >
                        {chunk.status?.toLowerCase() === 'processing' && (
                          <svg className="animate-spin h-4 w-4 text-orange-400" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
                            <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
                            <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
                          </svg>
                        )}
                        {!chunk.status
                          ? 'Pending Upload'
                          : chunk.status.toLowerCase() === 'processing'
                            ? 'Processing...'
                            : chunk.status.toLowerCase() === 'pending' || chunk.status.toLowerCase() === 'in review'
                              ? '✅ Submitted (In Review)'
                              : chunk.status}
                      </span>

                      {showReuploadBtn && (
                        <button
                          onClick={() => setReuploadChunkIndex(isReuploadingThis ? null : chunk.index)}
                          className="px-3 py-2 rounded-lg text-xs font-bold bg-pink-500/20 text-pink-300 border border-pink-500/40 hover:bg-pink-500/30 transition"
                        >
                          {isReuploadingThis ? 'Cancel' : '🔄 Re-Upload'}
                        </button>
                      )}
                    </div>
                  </div>

                  {isReuploadingThis && !isProcessing && (
                    <div className="mt-4 pt-4 border-t border-white/10">
                      <AudioChunk
                        key={`rework-${activeProfile.language}-${chunk.index}`}
                        index={chunk.index}
                        status={chunk.status}
                        feedback={chunk.feedback}
                        name={user.name}
                        email={user.email}
                        language={activeProfile.language}
                        onStatusUpdate={(idx, status) => {
                          setReuploadChunkIndex(null);
                          onStatusUpdate(activeProfile.language, idx, status);
                        }}
                      />
                    </div>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Continuous Upload Next Audio (1..24..25+) */}
      <div>
        <h3 className="text-2xl font-bold text-white mb-2">
          Upload Next Audio (Chunk {nextChunkIndex})
        </h3>
        <p className="text-sm text-gray-400 mb-4">
          {nextChunkIndex <= 12
            ? `Batch 1 (Chunk ${nextChunkIndex} of 12) — Complete 12 chunks and wait for team approval.`
            : nextChunkIndex <= 24
              ? `Batch 2 (Chunk ${nextChunkIndex} of 24) — Proceed only after Batch 1 approval from Team YantraQ.`
              : `Additional / Rework Upload (Chunk ${nextChunkIndex}) — Continuous upload mode enabled.`}
        </p>
        {isProcessing ? (
          <div className="glass-card p-8 text-center border border-orange-500/30 bg-orange-500/10 rounded-xl">
            <svg className="animate-spin h-10 w-10 text-orange-400 mx-auto mb-4" xmlns="http://www.w3.org/2000/svg" fill="none" viewBox="0 0 24 24">
              <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4"></circle>
              <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path>
            </svg>
            <h4 className="text-xl font-bold text-orange-400 mb-2">Processing Previous Audio...</h4>
            <p className="text-orange-200">Please wait while we save your previous audio to the server. The next upload option will appear automatically.</p>
          </div>
        ) : (
          <AudioChunk
            key={`${activeProfile.language}-${nextChunkIndex}`}
            index={nextChunkIndex}
            name={user.name}
            email={user.email}
            language={activeProfile.language}
            onStatusUpdate={(idx, status) => onStatusUpdate(activeProfile.language, idx, status)}
          />
        )}
      </div>
    </div>
  );
}
