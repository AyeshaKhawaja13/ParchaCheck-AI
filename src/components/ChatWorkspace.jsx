import CheckedExtras from './CheckedExtras';
import React, { useEffect, useRef, useState } from 'react';
import {
  Plus,
  ArrowUp,
  ArrowRight,
  X,
  FileText,
  BookOpenText,
  Loader2,
  LogOut,
  Library,
  ExternalLink,
  Download,
  UploadCloud,
  Check,
  Eye,
  Trash2,
} from 'lucide-react';
import ParchaLogo from './ParchaLogo';
import katex from 'katex';
import 'katex/dist/katex.min.css';
import { downloadStudyNotesPdf, downloadTailoredPdf } from '../utils/pdfExport';
import { downloadStudyNotesDocx, downloadTailoredDocx } from '../utils/wordExport';

const MAX_FILE_SIZE_BYTES = 10 * 1024 * 1024;
const DOCX_MIME =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const ALLOWED_MIME_TYPES = ['image/jpeg', 'image/png', 'application/pdf', DOCX_MIME];
const ALLOWED_EXTENSIONS = ['.jpg', '.jpeg', '.png', '.pdf', '.docx'];
const SESSIONS_STORAGE_KEY = 'parcha_check_sessions';
const MAX_IMAGES = 10;

function loadSessions(key) {
  try {
    let saved = localStorage.getItem(key);
    if (!saved) {
      // Older versions kept one shared list. Hand it to the first account that opens it.
      saved = localStorage.getItem(SESSIONS_STORAGE_KEY);
      if (saved) {
        localStorage.setItem(key, saved);
        localStorage.removeItem(SESSIONS_STORAGE_KEY);
      }
    }
    return saved ? JSON.parse(saved) : [];
  } catch {
    return [];
  }
}

// Phone photos are several MB each. Shrinking them keeps 10 pages uploadable and storable.
function shrinkImage(file, maxSide, quality) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      const k = Math.min(1, maxSide / Math.max(img.width, img.height));
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(img.width * k);
      canvas.height = Math.round(img.height * k);
      const g = canvas.getContext('2d');
      g.fillStyle = '#fff';
      g.fillRect(0, 0, canvas.width, canvas.height);
      g.drawImage(img, 0, 0, canvas.width, canvas.height);
      URL.revokeObjectURL(url);
      canvas.toBlob(
        (blob) =>
          blob
            ? resolve(new File([blob], file.name, { type: 'image/jpeg' }))
            : reject(new Error(`Could not read "${file.name}".`)),
        'image/jpeg',
        quality
      );
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error(`"${file.name}" is not a readable image.`));
    };
    img.src = url;
  });
}

// Browsers block opening a data: URL directly, so turn it into a blob URL first.
function openDataUrl(dataUrl) {
  if (!dataUrl) return;
  const [head, body] = dataUrl.split(',');
  const bytes = Uint8Array.from(atob(body), (c) => c.charCodeAt(0));
  const type = head.slice(5, head.indexOf(';'));
  window.open(URL.createObjectURL(new Blob([bytes], { type })), '_blank');
}

function getExt(name) {
  const idx = name.lastIndexOf('.');
  return idx !== -1 ? name.slice(idx).toLowerCase() : '';
}

function readAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error('Could not read file preview.'));
    reader.readAsDataURL(file);
  });
}

function renderInlineMathAndBold(text) {
  const tokens = String(text || '').split(/(\\\([\s\S]*?\\\)|\$[^$]+\$|\*\*[^*]+\*\*)/g);
  return tokens.map((tok, i) => {
    if ((tok.startsWith('\\(') && tok.endsWith('\\)')) || (tok.startsWith('$') && tok.endsWith('$'))) {
      const expr = tok.startsWith('\\(') ? tok.slice(2, -2) : tok.slice(1, -1);
      const html = katex.renderToString(expr, { displayMode: false, throwOnError: false });
      return <span key={i} dangerouslySetInnerHTML={{ __html: html }} />;
    }
    if (tok.startsWith('**') && tok.endsWith('**')) {
      return (
        <strong key={i} style={{ color: '#0f172a', fontWeight: 700 }}>
          {tok.slice(2, -2)}
        </strong>
      );
    }
    return <React.Fragment key={i}>{tok}</React.Fragment>;
  });
}

function renderBoldText(text) {
  return renderInlineMathAndBold(text);
}

function renderFormattedMessage(text) {
  const blocks = String(text || '').split(/(\\\[[\s\S]*?\\\]|\$\$[\s\S]*?\$\$)/g);
  return blocks.map((block, bIdx) => {
    if ((block.startsWith('\\[') && block.endsWith('\\]')) || (block.startsWith('$$') && block.endsWith('$$'))) {
      const expr = block.slice(2, -2).trim();
      const html = katex.renderToString(expr, { displayMode: true, throwOnError: false });
      return (
        <div
          key={bIdx}
          style={{ margin: '10px 0', overflowX: 'auto', maxWidth: '100%' }}
          dangerouslySetInnerHTML={{ __html: html }}
        />
      );
    }

    const lines = block.split('\n');
    return (
      <React.Fragment key={bIdx}>
        {lines.map((line, lIdx) => {
          const trimmed = line.trim();
          if (!trimmed) return <div key={lIdx} style={{ height: 6 }} />;
          if (trimmed.startsWith('### ')) {
            return (
              <h4
                key={lIdx}
                style={{
                  fontSize: 15.5,
                  fontWeight: 800,
                  color: '#0f172a',
                  margin: '8px 0 6px',
                  lineHeight: 1.4,
                }}
              >
                {renderInlineMathAndBold(trimmed.slice(4))}
              </h4>
            );
          }
          return (
            <div key={lIdx} style={{ marginBottom: 4, lineHeight: 1.65 }}>
              {renderInlineMathAndBold(line)}
            </div>
          );
        })}
      </React.Fragment>
    );
  });
}

export default function ChatWorkspace({ user, onLogout }) {
  const fileInputRef = useRef(null);
  const [chooser, setChooser] = useState(false);

  // Top-level navigation: 'check' | 'library'
  const [activeTab, setActiveTab] = useState('check');

  // Persisted history of checked papers, kept separately for each account
  const storageKey = `${SESSIONS_STORAGE_KEY}:${user.email}`;
  const [sessions, setSessions] = useState(() => loadSessions(storageKey));
  // Always open fresh on New Check after login
  const [activeSessionId, setActiveSessionId] = useState(null);

  // Upload & Right-Panel Options (iLovePDF inspired) — up to 10 images
  const [selectedFiles, setSelectedFiles] = useState([]); // [{ id, file, previewUrl, isPdf, isDocx }]
  const [markingMode, setMarkingMode] = useState('standard'); // 'standard' | 'answerKey'
  const [answerKeyText, setAnswerKeyText] = useState('');
  const [lessonLang, setLessonLang] = useState('en'); // 'en' | 'ur'
  const [isDragging, setIsDragging] = useState(false);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [errorMsg, setErrorMsg] = useState('');

  // Follow-up chat & lesson state
  const [promptText, setPromptText] = useState('');
  const [isSending, setIsSending] = useState(false);
  const [chatError, setChatError] = useState('');
  const [loadingConcept, setLoadingConcept] = useState(null);
  const [lessonError, setLessonError] = useState('');
  const [practiceAnswers, setPracticeAnswers] = useState({});
  const [checkedQuizzes, setCheckedQuizzes] = useState({});
  const [exportingMode, setExportingMode] = useState(null);

  // Library state
  const [libraryFilter, setLibraryFilter] = useState('all');
  const [lightboxItem, setLightboxItem] = useState(null);

  const activeSession = sessions.find((s) => s.id === activeSessionId) || null;
  const selectedFilesRef = useRef(selectedFiles);
  selectedFilesRef.current = selectedFiles;

  useEffect(() => {
    return () => {
      selectedFilesRef.current.forEach((item) => {
        if (item.previewUrl) URL.revokeObjectURL(item.previewUrl);
      });
    };
  }, []);

  useEffect(() => {
    // If storage is full, drop page previews from the oldest papers first.
    const list = [...sessions];
    for (let i = list.length - 1; ; i -= 1) {
      try {
        localStorage.setItem(storageKey, JSON.stringify(list));
        return;
      } catch {
        if (i < 0) return;
        const { fileDataUrl, imagePreview, imagePreviews, ...rest } = list[i];
        list[i] = rest;
      }
    }
  }, [sessions, storageKey]);

  const handleFilesSelect = (fileList) => {
    const incoming = Array.from(fileList || []);
    if (incoming.length === 0) return;

    if (isAnalyzing) return;

    if (selectedFiles.length + incoming.length > MAX_IMAGES) {
      setErrorMsg(`You can upload a maximum of ${MAX_IMAGES} images at a time.`);
      return;
    }

    const existingHasDoc = selectedFiles.some((f) => f.isPdf || f.isDocx);
    const incomingHasDoc = incoming.some((f) => {
      const ext = getExt(f.name);
      return f.type === 'application/pdf' || ext === '.pdf' || f.type === DOCX_MIME || ext === '.docx';
    });

    if ((existingHasDoc || incomingHasDoc) && selectedFiles.length + incoming.length > 1) {
      setErrorMsg(`Please upload either 1 PDF/Word document or up to ${MAX_IMAGES} images (JPG/PNG).`);
      return;
    }

    const validated = [];
    for (const file of incoming) {
      const ext = getExt(file.name);
      const validType =
        ALLOWED_MIME_TYPES.includes(file.type) || ALLOWED_EXTENSIONS.includes(ext);

      if (!validType) {
        setErrorMsg(`Unsupported file "${file.name}". Please upload JPG, PNG, PDF, or Word (.docx).`);
        return;
      }
      if (file.size > MAX_FILE_SIZE_BYTES) {
        setErrorMsg(`"${file.name}" is too large. Maximum size is 10 MB per file.`);
        return;
      }

      const isPdf = file.type === 'application/pdf' || ext === '.pdf';
      const isDocx = file.type === DOCX_MIME || ext === '.docx';
      validated.push({
        id: `sel-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        file,
        previewUrl: isPdf || isDocx ? null : URL.createObjectURL(file),
        isPdf,
        isDocx,
      });
    }

    setErrorMsg('');
    setSelectedFiles((prev) => [...prev, ...validated]);
    setActiveSessionId(null);
    setActiveTab('check');
  };

  const removeSelectedFile = (id) => {
    setSelectedFiles((prev) => {
      const target = prev.find((f) => f.id === id);
      if (target?.previewUrl) URL.revokeObjectURL(target.previewUrl);
      return prev.filter((f) => f.id !== id);
    });
  };

  const clearSelectedFiles = () => {
    selectedFiles.forEach((item) => {
      if (item.previewUrl) URL.revokeObjectURL(item.previewUrl);
    });
    setSelectedFiles([]);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const startNewCheck = () => {
    setActiveTab('check');
    setActiveSessionId(null);
    setErrorMsg('');
    setLessonError('');
    setPromptText('');
    setChatError('');
    clearSelectedFiles();
  };

  const handleCheckPaper = async () => {
    if (selectedFiles.length === 0) {
      setErrorMsg('Please select the handwritten paper images (or a PDF/Word file) first.');
      return;
    }
    if (markingMode === 'answerKey' && !answerKeyText.trim()) {
      setErrorMsg('Please paste your Answer Key or switch to Step-by-Step Marking.');
      return;
    }

    setErrorMsg('');
    setIsAnalyzing(true);

    try {
      const formData = new FormData();
      const uploads = await Promise.all(
        selectedFiles.map((item) =>
          item.isPdf || item.isDocx ? item.file : shrinkImage(item.file, 1800, 0.85)
        )
      );
      uploads.forEach((file) => formData.append('papers', file));
      formData.append('studentName', user.name || 'Student');
      formData.append('studentClass', 'Class');
      formData.append('subject', 'Exam Paper');
      formData.append('totalMarks', '100');
      formData.append(
        'answerKey',
        markingMode === 'answerKey' ? answerKeyText.trim() : ''
      );

      const res = await fetch('/api/analyze-paper', {
        method: 'POST',
        body: formData,
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !data.analysis) {
        throw new Error(data.error || 'Failed to analyze paper. Please check that the server is running.');
      }

      const primary = selectedFiles[0];
      const totalSizeMb = selectedFiles.reduce((sum, item) => sum + item.file.size, 0) / (1024 * 1024);
      const isImageUpload = !primary.isPdf && !primary.isDocx;
      // Smaller copies for the library, so that saved history fits in browser storage.
      const imagePreviews = isImageUpload
        ? await Promise.all(uploads.map(async (f) => readAsDataUrl(await shrinkImage(f, 1100, 0.7))))
        : [];
      const imagePreview = imagePreviews[0] || null;
      const fileDataUrl = primary.isPdf ? await readAsDataUrl(primary.file) : null;

      const newSession = {
        id: `check-${Date.now()}`,
        title: data.metadata.fileName,
        fileName: data.metadata.fileName,
        fileSize: `${totalSizeMb.toFixed(2)} MB`,
        uploadedAt: new Date().toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }),
        isPdf: primary.isPdf,
        isDocx: primary.isDocx,
        imagePreview,
        imagePreviews,
        fileDataUrl,
        metadata: data.metadata,
        analysis: data.analysis,
        lessons: {},
        followUps: [],
      };

      setSessions((prev) => [newSession, ...prev]);
      setActiveSessionId(newSession.id);
      setTeacherFile(null);
      clearSelectedFiles();
    } catch (err) {
      setErrorMsg(err.message || 'Something went wrong while analyzing the paper.');
    } finally {
      setIsAnalyzing(false);
    }
  };

  const handleFollowUpSend = async (e) => {
    if (e) e.preventDefault();
    if (!activeSession || !promptText.trim() || isSending) return;

    const userMsg = promptText.trim();
    setPromptText('');
    setChatError('');
    setIsSending(true);

    const currentFollowUps = activeSession.followUps || [];
    const optimisticFollowUps = [
      ...currentFollowUps,
      { id: `u-${Date.now()}`, role: 'user', text: userMsg },
    ];

    setSessions((prev) =>
      prev.map((s) =>
        s.id === activeSession.id ? { ...s, followUps: optimisticFollowUps } : s
      )
    );

    try {
      const res = await fetch('/api/chat-followup', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          message: userMsg,
          paperContext: {
            fileName: activeSession.fileName,
            summary: activeSession.analysis?.performanceReport?.summary,
            questions: activeSession.analysis?.questions,
            strugglingConcepts: activeSession.analysis?.strugglingConcepts,
          },
          chatHistory: currentFollowUps,
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(data.error || 'Failed to get AI response.');
      }

      setSessions((prev) =>
        prev.map((s) =>
          s.id === activeSession.id
            ? {
                ...s,
                followUps: [
                  ...optimisticFollowUps,
                  {
                    id: `a-${Date.now()}`,
                    role: 'assistant',
                    text: data.reply,
                    pdfDocument: data.pdfDocument || null,
                  },
                ],
              }
            : s
        )
      );
    } catch (err) {
      setChatError(err.message || 'Could not send follow-up message.');
      setPromptText(userMsg);
      setSessions((prev) =>
        prev.map((s) => (s.id === activeSession.id ? { ...s, followUps: currentFollowUps } : s))
      );
    } finally {
      setIsSending(false);
    }
  };

  const handleGenerateLesson = async (concept) => {
    if (!activeSession || activeSession.lessons?.[concept]) return;

    setLessonError('');
    setLoadingConcept(concept);

    try {
      const mistakeContext = (activeSession.analysis.questions || [])
        .filter((q) => q.concept === concept && q.status !== 'Correct')
        .map((q) => `${q.questionNumber}: ${q.explanation}`);

      const res = await fetch('/api/generate-lesson', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          studentName: activeSession.metadata.studentName,
          studentClass: activeSession.metadata.studentClass,
          subject: activeSession.metadata.subject,
          concept,
          mistakeContext,
        }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok || !(data.lesson?.english || data.lesson?.urdu)) {
        throw new Error(data.error || 'Failed to generate lesson. Please try again.');
      }

      setSessions((prev) =>
        prev.map((s) =>
          s.id === activeSession.id
            ? { ...s, lessons: { ...s.lessons, [concept]: data.lesson } }
            : s
        )
      );
    } catch (err) {
      setLessonError(err.message || 'Could not generate lesson.');
    } finally {
      setLoadingConcept(null);
    }
  };

  const handleDeleteSession = (id) => {
    if (!window.confirm('Delete this paper from your library? This cannot be undone.')) return;
    setSessions((prev) => prev.filter((s) => s.id !== id));
    if (activeSessionId === id) {
      setActiveSessionId(null);
    }
  };

  const handleDownloadPdf = async (mode) => {
    if (!activeSession) return;
    setExportingMode(mode);
    try {
      await downloadStudyNotesPdf({ session: activeSession, mode, lessonLang });
    } catch (err) {
      setLessonError(err.message || 'Could not generate PDF notes.');
    } finally {
      setExportingMode(null);
    }
  };

  const handleDownloadDocx = async (mode) => {
    if (!activeSession) return;
    setExportingMode(`docx-${mode}`);
    try {
      await downloadStudyNotesDocx({ session: activeSession, mode, lessonLang });
    } catch (err) {
      setLessonError(err.message || 'Could not generate Word document.');
    } finally {
      setExportingMode(null);
    }
  };

  const handleTailoredDownload = async (download, doc) => {
    setChatError('');
    try {
      await download(doc);
    } catch {
      setChatError('Could not create the file. Please try again.');
    }
  };

  return (
    <div className="ilove-shell">
      {/* Hidden File Input (up to 10 images) */}
      <input
        ref={fileInputRef}
        type="file"
        multiple
        accept=".jpg,.jpeg,.png,.pdf,.docx,image/jpeg,image/png,application/pdf,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        style={{ display: 'none' }}
        onChange={(e) => { handleFilesSelect(e.target.files); e.target.value = ''; }}
      />

      {chooser && (
        <div className="chooser-back" onClick={() => setChooser(false)}>
          <div className="chooser" role="dialog" aria-label="Add paper" onClick={(e) => e.stopPropagation()}>
            <button type="button" className="btn btn-primary" onClick={() => { setChooser(false); fileInputRef.current?.click(); }}>Upload file</button>
            <label className="btn btn-secondary">
              Take a picture
              <input type="file" accept="image/*" capture="environment" hidden
                onChange={(e) => { handleFilesSelect(e.target.files); e.target.value = ''; setChooser(false); }} />
            </label>
            <button type="button" className="btn" onClick={() => setChooser(false)}>Cancel</button>
          </div>
        </div>
      )}

      {/* Top Horizontal Navbar (iLovePDF inspired) */}
      <header className="ilove-navbar">
        <div className="ilove-nav-left">
          <button
            type="button"
            className="ilove-brand-btn"
            onClick={startNewCheck}
          >
            <ParchaLogo size={36} showWordmark />
          </button>

          <nav className="ilove-nav-links" aria-label="Main Navigation">
            <button
              type="button"
              className={`ilove-nav-link ${activeTab === 'check' && !activeSession ? 'active' : ''}`}
              onClick={startNewCheck}
            >
              CHECK PAPER
            </button>
            <button
              type="button"
              className={`ilove-nav-link ${activeTab === 'library' ? 'active' : ''}`}
              onClick={() => setActiveTab('library')}
            >
              LIBRARY ({sessions.length})
            </button>
            {sessions.length > 0 && (
              <button
                type="button"
                className={`ilove-nav-link ${activeTab === 'check' && activeSession ? 'active' : ''}`}
                onClick={() => {
                  setActiveTab('check');
                  setActiveSessionId(sessions[0].id);
                }}
              >
                LATEST RESULT
              </button>
            )}
          </nav>
        </div>

        <div className="ilove-nav-right">
          <span className="ilove-user-pill">{user.name}</span>
          <button
            type="button"
            className="btn btn-secondary"
            style={{ padding: '7px 12px', fontSize: 12.5 }}
            onClick={onLogout}
          >
            <LogOut size={14} />
            Sign Out
          </button>
        </div>
      </header>

      {/* Main Content */}
      {activeTab === 'library' ? (
        <main className="ilove-library-page">
          <div className="library-container">
            <div className="library-header">
              <div>
                <h2 style={{ fontSize: 22, fontWeight: 800 }}>Media & Paper Library</h2>
                <p style={{ fontSize: 13.5, color: 'var(--text-secondary)', marginTop: 4 }}>
                  All pictures, PDFs, and Word documents you have uploaded
                </p>
              </div>

              <div className="lang-toggle">
                <button
                  type="button"
                  className={`lang-btn ${libraryFilter === 'all' ? 'active' : ''}`}
                  onClick={() => setLibraryFilter('all')}
                >
                  All ({sessions.length})
                </button>
                <button
                  type="button"
                  className={`lang-btn ${libraryFilter === 'image' ? 'active' : ''}`}
                  onClick={() => setLibraryFilter('image')}
                >
                  Images ({sessions.filter((s) => !s.isPdf && !s.isDocx).length})
                </button>
                <button
                  type="button"
                  className={`lang-btn ${libraryFilter === 'pdf' ? 'active' : ''}`}
                  onClick={() => setLibraryFilter('pdf')}
                >
                  PDF / Word ({sessions.filter((s) => s.isPdf || s.isDocx).length})
                </button>
              </div>
            </div>

            {(() => {
              const filtered = sessions.filter((s) => {
                if (libraryFilter === 'image') return !s.isPdf && !s.isDocx;
                if (libraryFilter === 'pdf') return s.isPdf || s.isDocx;
                return true;
              });

              if (filtered.length === 0) {
                return (
                  <div className="card" style={{ textAlign: 'center', padding: '48px 20px' }}>
                    <Library size={34} color="var(--text-muted)" style={{ margin: '0 auto 10px' }} />
                    <div style={{ fontWeight: 700, fontSize: 15 }}>No files in Library</div>
                    <p style={{ fontSize: 13, color: 'var(--text-muted)', marginTop: 4, marginBottom: 16 }}>
                      Uploaded pictures, PDFs, and Word documents will appear here.
                    </p>
                    <button type="button" className="btn btn-primary" onClick={startNewCheck}>
                      <Plus size={15} /> Upload a Paper
                    </button>
                  </div>
                );
              }

              return (
                <div className="library-grid">
                  {filtered.map((item) => (
                    <div key={item.id} className="library-card">
                      <div
                        className="library-thumb-wrap"
                        onClick={() => item.imagePreview && setLightboxItem(item)}
                        style={{ cursor: item.isPdf || item.isDocx ? 'default' : 'pointer' }}
                      >
                        {item.isPdf || item.isDocx ? (
                          <div className="library-pdf-thumb">
                            <FileText size={36} color="#f97316" />
                            <span className="badge badge-navy">{item.isDocx ? 'WORD' : 'PDF'}</span>
                          </div>
                        ) : (
                          item.imagePreview ? (
                            <img src={item.imagePreview} alt={item.fileName} className="library-img-thumb" />
                          ) : (
                            <div className="library-pdf-thumb">
                              <FileText size={36} color="#f97316" />
                              <span>No preview saved</span>
                            </div>
                          )
                        )}
                      </div>

                      <div className="library-card-body">
                        <div className="library-file-name" title={item.fileName}>
                          {item.fileName}
                        </div>
                        <div className="library-file-meta">
                          {item.fileSize} • {item.uploadedAt}
                        </div>

                        <div className="library-actions">
                          <button
                            type="button"
                            className="btn btn-primary"
                            style={{ flex: 1, padding: '7px 10px', fontSize: 12 }}
                            onClick={() => {
                              setActiveSessionId(item.id);
                              setActiveTab('check');
                            }}
                          >
                            View Result
                          </button>
                          {item.isPdf && item.fileDataUrl ? (
                            <button
                              type="button"
                              className="btn btn-secondary"
                              style={{ padding: '7px 10px', fontSize: 12 }}
                              onClick={() => openDataUrl(item.fileDataUrl)}
                              title="Open PDF"
                              aria-label="Open PDF"
                            >
                              <ExternalLink size={13} />
                            </button>
                          ) : item.imagePreview ? (
                            <button
                              type="button"
                              className="btn btn-secondary"
                              style={{ padding: '7px 10px', fontSize: 12 }}
                              onClick={() => setLightboxItem(item)}
                              title="Preview Image"
                              aria-label="Preview Image"
                            >
                              <Eye size={13} />
                            </button>
                          ) : null}
                          <button
                            type="button"
                            className="btn btn-secondary"
                            style={{ padding: '7px 10px', fontSize: 12, color: '#be123c' }}
                            onClick={() => handleDeleteSession(item.id)}
                            title="Delete from Library"
                            aria-label={`Delete ${item.fileName}`}
                          >
                            <Trash2 size={13} />
                          </button>
                        </div>
                      </div>
                    </div>
                  ))}
                </div>
              );
            })()}

            {lightboxItem && (
              <div
                className="lightbox-backdrop"
                onClick={() => setLightboxItem(null)}
                role="dialog"
                aria-modal="true"
              >
                <div className="lightbox-card" onClick={(e) => e.stopPropagation()}>
                  <div className="lightbox-top">
                    <strong>{lightboxItem.fileName}</strong>
                    <button
                      type="button"
                      className="icon-btn"
                      onClick={() => setLightboxItem(null)}
                      aria-label="Close preview"
                    >
                      <X size={18} />
                    </button>
                  </div>
                  <div className="lightbox-pages">
                    {(lightboxItem.imagePreviews?.length ? lightboxItem.imagePreviews : [lightboxItem.imagePreview]).map((src, i) => (
                      <img key={i} src={src} alt={`${lightboxItem.fileName} page ${i + 1}`} className="lightbox-img" />
                    ))}
                  </div>
                </div>
              </div>
            )}
          </div>
        </main>
      ) : (
        /* 2-Column iLovePDF-Inspired Split Workspace */
        <div className="ilove-workspace">
          {/* Left/Center Light Gray Canvas */}
          <div
            className={`ilove-canvas ${isDragging ? 'dragging' : ''}`}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              handleFilesSelect(e.dataTransfer.files);
            }}
          >
            {errorMsg && (
              <div className="alert-error" style={{ maxWidth: 760, margin: '0 auto 16px' }}>
                <span>{errorMsg}</span>
                <button
                  type="button"
                  onClick={() => setErrorMsg('')}
                  style={{ background: 'none', border: 'none', color: 'inherit' }}
                >
                  <X size={14} />
                </button>
              </div>
            )}

            {!activeSession ? (
              <div className="ilove-stage">
                {selectedFiles.length > 0 ? (
                  /* Selected files */
                  <div className="ilove-doc-stage">
                    {!selectedFiles.some((f) => f.isPdf || f.isDocx) && (
                      <div className="upload-count">
                        {selectedFiles.length} of {MAX_IMAGES} images selected
                      </div>
                    )}
                    <div className="ilove-doc-grid">
                      {selectedFiles.map((item) => (
                        <div key={item.id} className="ilove-doc-card">
                          <button
                            type="button"
                            className="ilove-doc-remove"
                            disabled={isAnalyzing}
                            onClick={() => removeSelectedFile(item.id)}
                            aria-label={`Remove ${item.file.name}`}
                            title="Remove file"
                          >
                            <X size={14} />
                          </button>

                          <div className="ilove-doc-preview">
                            {!item.isPdf && !item.isDocx ? (
                              <img src={item.previewUrl} alt={item.file.name} />
                            ) : (
                              <div className="ilove-doc-icon-box">
                                <FileText size={44} color="#f97316" />
                                <span>{item.isPdf ? 'PDF' : 'WORD'}</span>
                              </div>
                            )}
                          </div>

                          <div className="ilove-doc-name" title={item.file.name}>
                            {item.file.name}
                          </div>
                        </div>
                      ))}
                    </div>

                    {selectedFiles.length < MAX_IMAGES && !selectedFiles.some((f) => f.isPdf || f.isDocx) && (
                      <button
                        type="button"
                        className="btn btn-secondary ilove-add-more"
                        disabled={isAnalyzing}
                        onClick={() => setChooser(true)}
                      >
                        <Plus size={16} />
                        Add more images
                      </button>
                    )}
                  </div>
                ) : (
                  /* Empty Dropzone */
                  <div
                    className="ilove-empty-drop"
                    onClick={() => setChooser(true)}
                    role="button"
                    tabIndex={0}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter' || e.key === ' ') setChooser(true);
                    }}
                  >
                    <div className="ilove-empty-icon">
                      <UploadCloud size={30} />
                    </div>
                    <h2 style={{ fontSize: 24, fontWeight: 800, color: '#0f172a' }}>
                      Upload Student Exam Paper
                    </h2>
                    <div className="upload-hint">
                      <p>Up to {MAX_IMAGES} images (JPG or PNG), or one PDF / Word (.docx) file</p>
                      <p className="upload-hint-small">Maximum 10 MB per file</p>
                    </div>
                    <button
                      type="button"
                      className="btn btn-primary"
                      style={{ padding: '13px 26px', fontSize: 15, borderRadius: 12 }}
                      onClick={(e) => {
                        e.stopPropagation();
                        setChooser(true);
                      }}
                    >
                      Select Paper Files
                    </button>
                  </div>
                )}
              </div>
            ) : (
              /* Checked Paper Results & Follow-up Chat */
              <div className="ilove-results-wrap">
                <div className="chat-thread">
                  {/* MARKING SUMMARY (Clean Black Text + Bold) */}
                  <CheckedExtras
                    key={activeSession.id}
                    session={activeSession}
                    busy={Boolean(exportingMode)}
                    noteDownloads={[
                      ['Handwritten notes (PDF)', () => handleDownloadPdf('handwritten')],
                      ['Wrong questions (PDF)', () => handleDownloadPdf('wrong')],
                      ['Computerized paper (PDF)', () => handleDownloadPdf('complete')],
                      ['Complete paper (Word)', () => handleDownloadDocx('complete')],
                    ]}
                  />
                  <div className="result-summary-box" style={{ color: '#111827' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 8 }}>
                      <h3 style={{ fontSize: 16, fontWeight: 800, color: '#e11d48' }}>MARKING SUMMARY</h3>
                      <span
                        style={{
                          fontSize: 13.5,
                          fontWeight: 800,
                          color: '#e11d48',
                          border: '2px solid #e11d48',
                          borderRadius: 999,
                          padding: '3px 12px',
                        }}
                      >
                        {activeSession.analysis.hasAnswerKey &&
                        activeSession.analysis.performanceReport?.totalMarksAwarded != null
                          ? `Marks obtained: ${activeSession.analysis.performanceReport.totalMarksAwarded} / ${activeSession.analysis.performanceReport.totalMarksPossible}`
                          : 'Marks: Not Assigned (No Answer Key)'}
                      </span>
                    </div>
                    <p style={{ fontSize: 14, color: '#111827', marginTop: 8, lineHeight: 1.65 }}>
                      {activeSession.analysis.performanceReport?.summary}
                    </p>

                    {activeSession.analysis.hasAnswerKey &&
                      activeSession.analysis.sectionBreakdown?.length > 0 && (
                        <div style={{ marginTop: 14, overflowX: 'auto' }}>
                          <div style={{ fontSize: 13.5, fontWeight: 700, color: '#0f172a', marginBottom: 6 }}>
                            Section-wise
                          </div>
                          <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
                            <thead>
                              <tr style={{ background: '#f8fafc', borderBottom: '1px solid #cbd5e1' }}>
                                <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Section</th>
                                <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Marks obtained</th>
                                <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Out of</th>
                              </tr>
                            </thead>
                            <tbody>
                              {activeSession.analysis.sectionBreakdown.map((sec, i) => (
                                <tr key={i} style={{ borderBottom: '1px solid #e2e8f0' }}>
                                  <td style={{ padding: '7px 10px', fontWeight: 600 }}>{sec.section}</td>
                                  <td style={{ padding: '7px 10px' }}>{sec.marksAwarded ?? '—'}</td>
                                  <td style={{ padding: '7px 10px' }}>{sec.maxMarks ?? '—'}</td>
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      )}

                    {activeSession.analysis.wrongMcqs?.length > 0 && (
                      <div style={{ marginTop: 14, overflowX: 'auto' }}>
                        <div style={{ fontSize: 13.5, fontWeight: 700, color: '#0f172a', marginBottom: 6 }}>
                          MCQs — Wrong Answers
                        </div>
                        <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13 }}>
                          <thead>
                            <tr style={{ background: '#f8fafc', borderBottom: '1px solid #cbd5e1' }}>
                              <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Q.</th>
                              <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Student</th>
                              <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Correct</th>
                              <th style={{ textAlign: 'left', padding: '7px 10px', fontWeight: 700 }}>Topic</th>
                            </tr>
                          </thead>
                          <tbody>
                            {activeSession.analysis.wrongMcqs.map((m, i) => (
                              <tr key={i} style={{ borderBottom: '1px solid #e2e8f0' }}>
                                <td style={{ padding: '7px 10px', fontWeight: 700 }}>{m.questionNumber}</td>
                                <td style={{ padding: '7px 10px' }}>{m.studentAnswer}</td>
                                <td style={{ padding: '7px 10px', fontWeight: 700 }}>{m.correctAnswer}</td>
                                <td style={{ padding: '7px 10px' }}>{m.topic}</td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    )}

                    {activeSession.analysis.teacherComments?.length > 0 && (
                      <div style={{ marginTop: 14 }}>
                        <div style={{ fontSize: 13.5, fontWeight: 700, color: '#0f172a', marginBottom: 6 }}>
                          Teacher’s Comments — Weak Points to Revise
                        </div>
                        <div style={{ display: 'flex', flexDirection: 'column', gap: 5, fontSize: 13.5, lineHeight: 1.55 }}>
                          {activeSession.analysis.teacherComments.map((comment, i) => (
                            <div key={i}>{renderBoldText(comment)}</div>
                          ))}
                        </div>
                      </div>
                    )}
                  </div>

                  {/* Extracted Questions & Answers */}
                  <div className="result-summary-box" style={{ color: '#111827' }}>
                    {(activeSession.analysis.questions || []).map((q, idx) => (
                      <div
                        key={idx}
                        style={{
                          paddingBottom: idx < activeSession.analysis.questions.length - 1 ? 14 : 0,
                          marginBottom: idx < activeSession.analysis.questions.length - 1 ? 14 : 0,
                          borderBottom:
                            idx < activeSession.analysis.questions.length - 1
                              ? '1px solid var(--border)'
                              : 'none',
                        }}
                      >
                        <div style={{ fontSize: 14, lineHeight: 1.55, color: '#0f172a' }}>
                          <strong>
                            {q.questionNumber}: {q.extractedQuestion}
                          </strong>{' '}
                          — <strong>{q.status}</strong>
                          {activeSession.analysis.hasAnswerKey && q.marksAwarded != null ? (
                            <strong> ({q.marksAwarded}/{q.maxMarks})</strong>
                          ) : null}
                        </div>
                        <div style={{ fontSize: 13.5, color: '#111827', marginTop: 5, lineHeight: 1.55 }}>
                          <strong>Student Answer:</strong> {q.studentAnswer}
                          {q.correctAnswer && <div><strong>Correct Answer:</strong> {q.correctAnswer}</div>}
                        </div>
                        <div style={{ fontSize: 13.5, color: '#111827', marginTop: 4, lineHeight: 1.55 }}>
                          <strong>Explanation:</strong> {q.explanation}
                          {q.explanationRoman && <div><strong>Roman Urdu:</strong> {q.explanationRoman}</div>}
                        </div>
                      </div>
                    ))}
                  </div>

                  {/* Weak Concepts & Urdu/English Lessons */}
                  {activeSession.analysis.strugglingConcepts?.length > 0 && (
                    <div className="result-lessons-box">
                      <div style={{ fontWeight: 700, fontSize: 14, color: '#0f172a' }}>
                        Personalized Study Lessons ({lessonLang === 'ur' ? 'Roman Urdu' : 'English'})
                      </div>
                      <div style={{ display: 'flex', flexWrap: 'wrap', gap: 8, marginTop: 10 }}>
                        {activeSession.analysis.strugglingConcepts.map((concept) => (
                          <button
                            key={concept}
                            type="button"
                            className="btn btn-secondary"
                            disabled={loadingConcept === concept}
                            onClick={() => handleGenerateLesson(concept)}
                          >
                            {loadingConcept === concept ? (
                              <Loader2 size={14} className="spin" />
                            ) : (
                              <BookOpenText size={14} />
                            )}
                            {concept}
                          </button>
                        ))}
                      </div>
                      {lessonError && (
                        <div className="alert-error" style={{ marginTop: 10 }}>
                          {lessonError}
                        </div>
                      )}
                    </div>
                  )}

                  {Object.entries(activeSession.lessons || {}).map(([conceptName, lessonData]) => {
                    const content =
                      (lessonLang === 'ur' ? lessonData.urdu : lessonData.english) ||
                      lessonData.english ||
                      lessonData.urdu;
                    const isUrdu = false;
                    const quizKey = `${activeSession.id}::${conceptName}`;
                    const isChecked = Boolean(checkedQuizzes[quizKey]);

                    return (
                      <div key={conceptName} className="lesson-card" style={{ color: '#111827' }}>
                        <div className={isUrdu ? 'urdu-text' : ''}>
                          <div style={{ fontSize: 12, fontWeight: 700 }}>{conceptName}</div>
                          <h4 style={{ fontSize: 16, fontWeight: 700, margin: '4px 0 8px' }}>
                            {content.title}
                          </h4>
                          <p style={{ fontSize: 13.5, lineHeight: 1.65 }}>
                            {content.simpleExplanation}
                          </p>
                          <ol style={{ paddingLeft: isUrdu ? 0 : 18, paddingRight: isUrdu ? 20 : 0, margin: '8px 0', fontSize: 13.5, lineHeight: 1.65 }}>
                            {(content.steps || []).map((st, i) => (
                              <li key={i}>{st}</li>
                            ))}
                          </ol>
                          {content.examples?.map((ex, i) => (
                            <div key={i} style={{ marginTop: 6, padding: 10, background: '#f8fafc', border: '1px solid #e2e8f0', borderRadius: 8, fontSize: 13 }}>
                              <strong>{ex.problem}</strong> → {ex.solution}
                            </div>
                          ))}
                          {content.practiceQuestions?.length > 0 && (
                            <div style={{ marginTop: 14 }}>
                              <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 8 }}>
                                {isUrdu ? 'مشقی سوالات:' : 'Practice Questions:'}
                              </div>
                              <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
                                {content.practiceQuestions.map((pq, qIdx) => {
                                  const ansKey = `${quizKey}::${qIdx}`;
                                  const chosen = practiceAnswers[ansKey];
                                  return (
                                    <div key={qIdx} className="practice-q">
                                      <div style={{ fontWeight: 600, fontSize: 13.5, marginBottom: 6 }}>
                                        {qIdx + 1}. {pq.question}
                                      </div>
                                      <div style={{ display: 'flex', flexDirection: 'column', gap: 5 }}>
                                        {(pq.options || []).map((opt, oIdx) => {
                                          const selected = chosen === oIdx;
                                          const correct = oIdx === pq.correctIndex;
                                          let cls = 'practice-opt';
                                          if (isChecked && selected && correct) cls += ' correct';
                                          else if (isChecked && selected && !correct) cls += ' wrong';
                                          else if (selected) cls += ' selected';
                                          return (
                                            <button
                                              key={oIdx}
                                              type="button"
                                              className={cls}
                                              onClick={() =>
                                                setPracticeAnswers((prev) => ({
                                                  ...prev,
                                                  [ansKey]: oIdx,
                                                }))
                                              }
                                            >
                                              {opt}
                                            </button>
                                          );
                                        })}
                                      </div>
                                      {isChecked && (
                                        <div style={{ fontSize: 12.5, marginTop: 6 }}>
                                          <strong>Answer Note:</strong> {pq.explanation}
                                        </div>
                                      )}
                                    </div>
                                  );
                                })}
                              </div>
                              <button
                                type="button"
                                className="btn btn-primary"
                                style={{ marginTop: 10 }}
                                onClick={() =>
                                  setCheckedQuizzes((prev) => ({ ...prev, [quizKey]: true }))
                                }
                              >
                                {isUrdu ? 'جوابات چیک کریں' : 'Check Answers'}
                              </button>
                            </div>
                          )}
                        </div>
                      </div>
                    );
                  })}

                  {/* Follow-up Q&A Messages */}
                  {(activeSession.followUps || []).map((msg) =>
                    msg.role === 'user' ? (
                      <div key={msg.id} className="msg-user">
                        <div className="msg-user-text-bubble">{msg.text}</div>
                      </div>
                    ) : (
                      <div key={msg.id} className="msg-ai">
                        <ParchaLogo size={32} />
                        <div className="msg-ai-body">
                          <div
                            className="result-summary-box"
                            style={{ fontSize: 14, lineHeight: 1.65, color: '#111827' }}
                          >
                            <div>{renderFormattedMessage(msg.text)}</div>
                            {msg.pdfDocument && (
                              <div style={{ marginTop: 14 }}>
                                <div style={{ fontSize: 12.5, fontWeight: 700, color: '#0f172a', marginBottom: 6 }}>
                                  Completed
                                </div>
                                <div style={{ display: 'flex', flexWrap: 'wrap', gap: 10 }}>
                                  <button
                                    type="button"
                                    onClick={() => handleTailoredDownload(downloadTailoredPdf, msg.pdfDocument)}
                                    className="btn btn-secondary"
                                    style={{ color: '#0f172a', fontWeight: 700 }}
                                  >
                                    <Download size={15} />
                                    Download {msg.pdfDocument.title || 'Notes'} (PDF)
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => handleTailoredDownload(downloadTailoredDocx, msg.pdfDocument)}
                                    className="btn btn-secondary"
                                    style={{ color: '#0f172a', fontWeight: 700 }}
                                  >
                                    <Download size={15} />
                                    Download Word (.docx)
                                  </button>
                                </div>
                              </div>
                            )}
                          </div>
                        </div>
                      </div>
                    )
                  )}
                </div>

                {chatError && <div className="alert-error" role="alert">{chatError}</div>}

                {/* Follow-up Chat Input Bar */}
                <form onSubmit={handleFollowUpSend} className="ilove-chat-dock">
                  <input
                    type="text"
                    className="composer-text-input"
                    placeholder="Ask about this paper..."
                    aria-label="Ask about this paper, or request a PDF / Word file"
                    value={promptText}
                    disabled={isSending}
                    onChange={(e) => setPromptText(e.target.value)}
                  />
                  <button
                    type="submit"
                    className="composer-arrow-btn"
                    disabled={isSending || !promptText.trim()}
                    aria-label="Send message"
                  >
                    {isSending ? <Loader2 size={18} className="spin" /> : <ArrowUp size={18} />}
                  </button>
                </form>
              </div>
            )}
          </div>

          {/* Right Fixed Options Sidebar (iLovePDF inspired) */}
          <aside className="ilove-right-panel">
            <div>
              <h2 className="ilove-panel-title">Paper Check Options</h2>

              {/* Mode Selector Cards */}
              <div className="ilove-option-list">
                <button
                  type="button"
                  className={`ilove-option-card ${markingMode === 'standard' ? 'selected' : ''}`}
                  onClick={() => setMarkingMode('standard')}
                >
                  <div className="ilove-radio">
                    {markingMode === 'standard' && <Check size={12} />}
                  </div>
                  <div>
                    <div className="ilove-option-title">Step-by-Step Marking</div>
                    <div className="ilove-option-desc">
                      Extract questions, check steps & highlight weak concepts without inventing marks.
                    </div>
                  </div>
                </button>

                <button
                  type="button"
                  className={`ilove-option-card ${markingMode === 'answerKey' ? 'selected' : ''}`}
                  onClick={() => setMarkingMode('answerKey')}
                >
                  <div className="ilove-radio">
                    {markingMode === 'answerKey' && <Check size={12} />}
                  </div>
                  <div>
                    <div className="ilove-option-title">Evaluate with Answer Key</div>
                    <div className="ilove-option-desc">
                      Grade answers against your key with partial credit & section summary.
                    </div>
                  </div>
                </button>
              </div>

              {markingMode === 'answerKey' && !activeSession && (
                <textarea
                  className="composer-textarea"
                  rows={3}
                  style={{ marginTop: 12 }}
                  placeholder="Paste answer key or marking scheme here..."
                  value={answerKeyText}
                  onChange={(e) => setAnswerKeyText(e.target.value)}
                />
              )}


              {/* Lesson Language Quality/Mode Pills (like Normal / High in iLovePDF) */}
              <div style={{ marginTop: 20 }}>
                <div style={{ fontSize: 13, fontWeight: 700, color: '#0f172a', marginBottom: 8 }}>
                  Lesson Language
                </div>
                <div className="ilove-pill-row">
                  <button
                    type="button"
                    className={`ilove-pill-btn ${lessonLang === 'en' ? 'active' : ''}`}
                    onClick={() => setLessonLang('en')}
                  >
                    English
                  </button>
                  <button
                    type="button"
                    className={`ilove-pill-btn ${lessonLang === 'ur' ? 'active' : ''}`}
                    onClick={() => setLessonLang('ur')}
                  >
                    Roman Urdu
                  </button>
                </div>
              </div>

            </div>

            {/* Bottom Primary CTA Button (like Convert to JPG ->) */}
            <div style={{ marginTop: 20 }}>
              {activeSession ? (
                <button
                  type="button"
                  className="ilove-cta-btn"
                  onClick={startNewCheck}
                >
                  Check Another Paper
                  <ArrowRight size={18} />
                </button>
              ) : (
                <button
                  type="button"
                  className="ilove-cta-btn"
                  disabled={selectedFiles.length === 0 || isAnalyzing}
                  onClick={handleCheckPaper}
                >
                  {isAnalyzing ? (
                    <>
                      <Loader2 size={18} className="spin" />
                      Checking Paper...
                    </>
                  ) : (
                    <>
                      Check Paper
                      <ArrowRight size={18} />
                    </>
                  )}
                </button>
              )}
            </div>
          </aside>
        </div>
      )}
    </div>
  );
}
