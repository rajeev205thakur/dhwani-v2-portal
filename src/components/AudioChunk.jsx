import React, { useState, useRef, useEffect } from 'react';
import { API_BASE } from '../config';

export default function AudioChunk({ index, status, feedback, name, email, language, onStatusUpdate }) {
  const [isRecording, setIsRecording] = useState(false);
  const [isPaused, setIsPaused] = useState(false);
  const [recordingTime, setRecordingTime] = useState(0);
  const [file, setFile] = useState(null);
  const [isUploading, setIsUploading] = useState(false);
  const [uploadProgress, setUploadProgress] = useState(0);

  const mediaRecorderRef = useRef(null);
  const audioChunksRef = useRef([]);
  const timerRef = useRef(null);
  const fileInputRef = useRef(null);

  const MIN_TIME = 300; // Minimum 5 minutes
  const MAX_TIME = 360; // Maximum 6 minutes

  useEffect(() => {
    if (isRecording && !isPaused && recordingTime >= MAX_TIME) {
      stopRecording();
    }
  }, [recordingTime, isRecording, isPaused]);

  const formatTime = (seconds) => {
    const m = Math.floor(seconds / 60);
    const s = seconds % 60;
    return `${m}:${s.toString().padStart(2, '0')}`;
  };

  const startRecording = async () => {
    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        audio: { channelCount: 1, sampleRate: 44100 }
      });
      mediaRecorderRef.current = new MediaRecorder(stream);
      audioChunksRef.current = [];
      setRecordingTime(0);
      setIsPaused(false);

      timerRef.current = setInterval(() => {
        setRecordingTime((prev) => prev + 1);
      }, 1000);

      mediaRecorderRef.current.ondataavailable = (e) => {
        if (e.data.size > 0) audioChunksRef.current.push(e.data);
      };

      mediaRecorderRef.current.onstop = () => {
        stream.getTracks().forEach((track) => track.stop());
        if (timerRef.current) clearInterval(timerRef.current);
        if (mediaRecorderRef.current.cancelRequested) return;

        const audioBlob = new Blob(audioChunksRef.current, { type: 'audio/webm' });
        const recordedFile = new File([audioBlob], `recording_chunk_${index}.webm`, { type: 'audio/webm' });
        setFile(recordedFile);
      };

      mediaRecorderRef.current.start();
      setIsRecording(true);
      setFile(null);
    } catch (err) {
      console.error(err);
      alert('Microphone access denied or error occurred.');
    }
  };

  const pauseResumeRecording = () => {
    if (!mediaRecorderRef.current) return;
    if (isPaused) {
      mediaRecorderRef.current.resume();
      setIsPaused(false);
      timerRef.current = setInterval(() => {
        setRecordingTime((prev) => prev + 1);
      }, 1000);
    } else {
      mediaRecorderRef.current.pause();
      setIsPaused(true);
      if (timerRef.current) clearInterval(timerRef.current);
    }
  };

  const cancelRecording = () => {
    if (mediaRecorderRef.current && isRecording) {
      mediaRecorderRef.current.cancelRequested = true;
      mediaRecorderRef.current.stop();
      setIsRecording(false);
      setIsPaused(false);
      if (timerRef.current) clearInterval(timerRef.current);
      setFile(null);
    }
  };

  const stopRecording = () => {
    if (mediaRecorderRef.current && isRecording) {
      mediaRecorderRef.current.cancelRequested = false;
      mediaRecorderRef.current.stop();
      setIsRecording(false);
      setIsPaused(false);
      if (timerRef.current) clearInterval(timerRef.current);
    }
  };

  const handleFileUpload = (e) => {
    const uploaded = e.target.files[0];
    if (uploaded) {
      setFile(uploaded);
    }
  };

  const handleSaveAndSend = () => {
    if (!file) return;

    setIsUploading(true);
    setUploadProgress(0);
    const formData = new FormData();
    formData.append('audio', file);
    formData.append('name', name || '');
    formData.append('email', email);
    formData.append('language', language);
    formData.append('chunkIndex', index);

    const xhr = new XMLHttpRequest();

    xhr.upload.addEventListener('progress', (event) => {
      if (event.lengthComputable) {
        const percent = Math.round((event.loaded / event.total) * 100);
        setUploadProgress(percent);
      }
    });

    xhr.addEventListener('load', () => {
      setIsUploading(false);
      if (xhr.status >= 200 && xhr.status < 300) {
        try {
          const data = JSON.parse(xhr.responseText);
          if (data.success) {
            onStatusUpdate(index, data.status);
            setFile(null);
          } else {
            alert('Upload failed: ' + (data.error || 'Unknown error'));
          }
        } catch (_err) {
          alert('Upload failed: Invalid server response');
        }
      } else {
        try {
          const errData = JSON.parse(xhr.responseText);
          alert(errData.error || `Upload failed with status: ${xhr.status}`);
        } catch (_err) {
          alert('Upload failed with status: ' + xhr.status);
        }
      }
    });

    xhr.addEventListener('error', () => {
      setIsUploading(false);
      alert('Network error during upload');
    });

    xhr.open('POST', `${API_BASE}/api/upload-audio`);
    xhr.send(formData);
  };

  const getStatusColor = () => {
    if (!status) return 'text-gray-400 bg-white/5 border-white/10';
    const s = status.toLowerCase();
    if (s === 'pending' || s === 'in review') return 'text-blue-400 bg-blue-500/10 border-blue-500/30';
    if (s.includes('pass') || s.includes('approved')) return 'text-green-400 bg-green-500/10 border-green-500/30';
    if (s.includes('fail') || s.includes('rework') || s.includes('reject')) return 'text-red-400 bg-red-500/10 border-red-500/30';
    if (s.includes('upload')) return 'text-blue-400 bg-blue-500/10 border-blue-500/30';
    return 'text-gray-400 bg-white/5 border-white/10';
  };

  return (
    <div className="bg-white/5 border border-white/10 rounded-xl p-5 mb-4 shadow-sm hover:shadow-md transition-all relative overflow-hidden">
      {isRecording && <div className={`absolute inset-0 bg-red-500/5 ${isPaused ? '' : 'animate-pulse'}`}></div>}

      <div className="relative z-10 flex justify-between items-center mb-4 border-b border-white/5 pb-3">
        <h4 className="font-bold text-xl text-white flex items-center gap-2">
          <span>🎧</span> Chunk {index}
        </h4>
        <span className={`px-3 py-1 rounded-full text-xs border font-bold uppercase tracking-wider ${getStatusColor()}`}>
          {!status
            ? 'Pending Upload'
            : status.toLowerCase() === 'pending' || status.toLowerCase() === 'in review'
              ? '✅ Submitted (In Review)'
              : status}
        </span>
      </div>

      {feedback && (
        <div className="relative z-10 mb-4 p-4 bg-red-500/10 border-l-4 border-red-500 rounded text-sm text-red-200">
          <strong className="text-red-400 block mb-1">⚠️ Feedback / Rework Reason:</strong> {feedback}
        </div>
      )}

      <div className="relative z-10">
        {isRecording ? (
          <div className="flex flex-col items-center py-6 bg-black/40 rounded-xl border border-red-500/30">
            <div className={`text-4xl font-mono mb-2 ${isPaused ? 'text-gray-400' : 'text-red-400'}`}>
              {formatTime(recordingTime)}
            </div>

            <div className="flex items-center gap-2 mb-4">
              <span className={`w-3 h-3 rounded-full ${isPaused ? 'bg-orange-500' : 'bg-red-500 animate-ping'}`}></span>
              <span className={`text-sm font-bold uppercase tracking-widest ${isPaused ? 'text-orange-400' : 'text-red-400'}`}>
                {isPaused ? 'Paused' : 'Recording Live'}
              </span>
            </div>

            {recordingTime < MIN_TIME ? (
              <p className="text-sm text-gray-400 mb-6 text-center">
                Speak for at least <strong className="text-orange-400">{formatTime(MIN_TIME - recordingTime)}</strong> more...
              </p>
            ) : (
              <p className="text-sm text-green-400 mb-6 text-center font-bold">
                ✓ Minimum duration reached.
              </p>
            )}

            <div className="flex flex-wrap justify-center gap-3 w-full px-4">
              <button
                onClick={pauseResumeRecording}
                className="flex-1 min-w-[100px] max-w-[150px] bg-gray-700 hover:bg-gray-600 text-white px-4 py-2.5 rounded-lg font-bold transition flex items-center justify-center gap-2"
              >
                {isPaused ? '▶️ Resume' : '⏸️ Pause'}
              </button>

              <button
                onClick={cancelRecording}
                className="flex-1 min-w-[100px] max-w-[150px] bg-red-500/20 hover:bg-red-500/40 text-red-400 border border-red-500/30 px-4 py-2.5 rounded-lg font-bold transition flex items-center justify-center gap-2"
              >
                ❌ Cancel
              </button>

              <button
                onClick={stopRecording}
                disabled={recordingTime < MIN_TIME}
                className={`flex-1 min-w-[120px] max-w-[180px] ${recordingTime < MIN_TIME ? 'opacity-50 cursor-not-allowed bg-gray-600' : 'bg-gradient-to-r from-green-500 to-emerald-600 shadow-lg shadow-green-500/20'} text-white px-4 py-2.5 rounded-lg font-bold transition flex items-center justify-center gap-2`}
              >
                💾 Save
              </button>
            </div>
          </div>
        ) : (
          <div className="flex flex-col sm:flex-row gap-3">
            <button
              onClick={startRecording}
              className="flex-1 bg-gradient-to-r from-pink-500/20 to-purple-500/20 hover:from-pink-500/30 hover:to-purple-500/30 border border-pink-500/40 text-pink-300 py-3 rounded-lg font-bold transition flex items-center justify-center gap-2 shadow-[0_0_10px_rgba(236,72,153,0.1)]"
            >
              🎤 {status?.toLowerCase().includes('fail') || status?.toLowerCase().includes('rework') || file ? 'Re-Record' : 'Record'}
            </button>

            <div className="hidden sm:flex items-center justify-center px-2 text-gray-400 text-sm">or</div>

            <button
              onClick={() => fileInputRef.current?.click()}
              className="flex-1 bg-white/5 hover:bg-white/10 border border-white/10 text-white py-3 rounded-lg font-bold transition flex items-center justify-center gap-2"
            >
              📁 {status?.toLowerCase().includes('fail') || status?.toLowerCase().includes('rework') || file ? 'Re-Upload Clean Audio' : 'Upload Cleaned File'}
            </button>
            <input type="file" accept="audio/*" ref={fileInputRef} onChange={handleFileUpload} className="hidden" />
          </div>
        )}

        {file && !isRecording && (
          <div className="mt-5 p-4 bg-gradient-to-r from-green-500/10 to-emerald-500/10 border border-green-500/30 rounded-lg">
            <div className="flex flex-col sm:flex-row items-center justify-between gap-4">
              <div className="w-full sm:flex-1">
                <p className="text-sm text-green-400 font-bold mb-2 flex items-center gap-2">
                  <span>✅</span> Audio ready to submit (make sure background noise is removed)
                </p>
                <audio src={URL.createObjectURL(file)} controls className="w-full h-10 outline-none" />
              </div>
              <button
                onClick={handleSaveAndSend}
                disabled={isUploading}
                className="w-full sm:w-auto bg-gradient-to-r from-green-500 to-emerald-600 hover:from-green-400 hover:to-emerald-500 text-white px-6 py-3 rounded-lg font-bold whitespace-nowrap shadow-lg shadow-green-500/20 transition disabled:opacity-50 relative overflow-hidden"
              >
                {isUploading && (
                  <div
                    className="absolute top-0 left-0 h-full bg-green-700/50 transition-all duration-300"
                    style={{ width: `${uploadProgress}%` }}
                  ></div>
                )}
                <span className="relative z-10">
                  {isUploading ? `🚀 Uploading... ${uploadProgress}%` : '🚀 Submit Audio'}
                </span>
              </button>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
