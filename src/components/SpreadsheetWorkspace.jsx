import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowLeft,
  Save,
  Download,
  History,
  Highlighter,
  GitCompare,
  RotateCcw,
  Plus,
  Search,
  Undo2,
  Redo2,
  Clock,
  FileSpreadsheet,
  ChevronRight,
  ChevronLeft,
  LogOut,
  AlertTriangle,
  Check,
  X,
  Rows3,
  Columns3,
  Shield,
  Lock,
} from 'lucide-react';
import { api } from '../api.js';
import {
  computeWorkbookDiff,
  formatCellRef,
  normalizeRawInput,
  parseCellRef,
} from '../../shared/excelUtils.js';
import { formatRelativeTime, formatTimestamp, formatShortTime, getInitials } from '../utils/formatters.js';
import SpreadsheetGrid from './SpreadsheetGrid.jsx';
import SheetAccessModal from './SheetAccessModal.jsx';

function shiftCellsRow(cells, thresholdRowIdx, delta) {
  const next = {};
  for (const [ref, cell] of Object.entries(cells || {})) {
    const parsed = parseCellRef(ref);
    if (!parsed) continue;
    if (delta < 0 && parsed.rowIdx === thresholdRowIdx) continue;
    const newRowIdx = parsed.rowIdx >= thresholdRowIdx ? parsed.rowIdx + delta : parsed.rowIdx;
    if (newRowIdx < 0) continue;
    next[formatCellRef(parsed.colIdx, newRowIdx)] = cell;
  }
  return next;
}

function shiftCellsCol(cells, thresholdColIdx, delta) {
  const next = {};
  for (const [ref, cell] of Object.entries(cells || {})) {
    const parsed = parseCellRef(ref);
    if (!parsed) continue;
    if (delta < 0 && parsed.colIdx === thresholdColIdx) continue;
    const newColIdx = parsed.colIdx >= thresholdColIdx ? parsed.colIdx + delta : parsed.colIdx;
    if (newColIdx < 0) continue;
    next[formatCellRef(newColIdx, parsed.rowIdx)] = cell;
  }
  return next;
}

export default function SpreadsheetWorkspace({ user, workbookId, onBack, onLogout }) {
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState('');
  const [toast, setToast] = useState('');

  const [workbook, setWorkbook] = useState(null);
  const [versions, setVersions] = useState([]);
  const [activeVersion, setActiveVersion] = useState(null);
  const [compareVersionNum, setCompareVersionNum] = useState(null);

  const [baseSnapshot, setBaseSnapshot] = useState(null);
  const [workingSnapshot, setWorkingSnapshot] = useState(null);
  const [serverDiff, setServerDiff] = useState({
    bySheet: {},
    changes: [],
    stats: { added: 0, modified: 0, deleted: 0, totalChanged: 0 },
  });

  const [activeSheetIdx, setActiveSheetIdx] = useState(0);
  const [selectedRef, setSelectedRef] = useState('A1');
  const [formulaText, setFormulaText] = useState('');
  const [pulseRef, setPulseRef] = useState(null);

  const [highlightEnabled, setHighlightEnabled] = useState(true);
  const [inspectorOpen, setInspectorOpen] = useState(true);
  const [inspectorTab, setInspectorTab] = useState('versions');

  const [cellTimestamps, setCellTimestamps] = useState({});
  const [undoStack, setUndoStack] = useState([]);
  const [redoStack, setRedoStack] = useState([]);

  const [commitMessage, setCommitMessage] = useState('');
  const [saving, setSaving] = useState(false);
  const [autoSave, setAutoSave] = useState(false);
  const [conflictInfo, setConflictInfo] = useState(null);

  const [searchQuery, setSearchQuery] = useState('');
  const [changeFilterType, setChangeFilterType] = useState('all');
  const [changeFilterUser, setChangeFilterUser] = useState('');
  const [cellHistory, setCellHistory] = useState([]);
  const [loadingCellHistory, setLoadingCellHistory] = useState(false);

  const [extraRows, setExtraRows] = useState(0);
  const [extraCols, setExtraCols] = useState(0);
  const [showExportMenu, setShowExportMenu] = useState(false);
  const [showAccessModal, setShowAccessModal] = useState(false);
  const [renamingSheetIdx, setRenamingSheetIdx] = useState(null);
  const [sheetNameDraft, setSheetNameDraft] = useState('');

  const autoSaveTimerRef = useRef(null);

  const showToastMsg = useCallback((msg) => {
    setToast(msg);
    setTimeout(() => {
      setToast((prev) => (prev === msg ? '' : prev));
    }, 3000);
  }, []);

  const loadWorkbookData = useCallback(
    async (targetVersion = null, targetCompare = null) => {
      setLoading(true);
      setError('');
      setConflictInfo(null);
      try {
        const res = await api.getWorkbook(workbookId, targetVersion, targetCompare);
        setWorkbook(res.workbook);
        setVersions(res.versions || []);
        setActiveVersion(res.version);
        setCompareVersionNum(res.compareVersionNum);
        setBaseSnapshot(res.snapshot);
        setWorkingSnapshot(structuredClone(res.snapshot));
        setServerDiff(res.diff);
        setCellTimestamps({});
        setUndoStack([]);
        setRedoStack([]);
        setActiveSheetIdx((idx) =>
          idx < (res.snapshot?.sheets?.length || 1) ? idx : 0
        );
      } catch (err) {
        setError(err.message);
      } finally {
        setLoading(false);
      }
    },
    [workbookId]
  );

  useEffect(() => {
    loadWorkbookData(null, null);
  }, [loadWorkbookData]);

  const isHistorical =
    workbook && activeVersion && activeVersion.versionNum !== workbook.currentVersionNum;
  const isSheetReadOnly = workbook?.myAccess === 'read' || user.role === 'viewer';
  const readOnly = Boolean(isHistorical) || isSheetReadOnly;

  const activeSheet = workingSnapshot?.sheets?.[activeSheetIdx] || workingSnapshot?.sheets?.[0];

  useEffect(() => {
    if (!activeSheet) return;
    const raw = activeSheet.cells?.[selectedRef]?.v;
    setFormulaText(raw !== undefined && raw !== null ? String(raw) : '');
  }, [activeSheet, selectedRef]);

  const draftDiff = useMemo(() => {
    if (!baseSnapshot || !workingSnapshot || isHistorical) {
      return { bySheet: {}, changes: [], stats: { added: 0, modified: 0, deleted: 0, totalChanged: 0 } };
    }
    return computeWorkbookDiff(baseSnapshot, workingSnapshot, {
      editedBy: user.userId,
      editedByName: user.displayName,
      editedAt: new Date().toISOString(),
    });
  }, [baseSnapshot, workingSnapshot, isHistorical, user]);

  const hasStructureChange = useMemo(() => {
    if (!baseSnapshot || !workingSnapshot || isHistorical) return false;
    const bs = baseSnapshot.sheets || [];
    const ws = workingSnapshot.sheets || [];
    if (bs.length !== ws.length) return true;
    return bs.some((s, i) => s.name !== ws[i]?.name || s.id !== ws[i]?.id);
  }, [baseSnapshot, workingSnapshot, isHistorical]);

  const hasUnsavedChanges = draftDiff.changes.length > 0 || hasStructureChange;

  const { gridRows, gridCols } = useMemo(() => {
    let maxR = 25;
    let maxC = 11;
    if (activeSheet) {
      const refs = [
        ...Object.keys(activeSheet.cells || {}),
        ...Object.keys(serverDiff?.bySheet?.[activeSheet.name] || {}),
      ];
      for (const ref of refs) {
        const parsed = parseCellRef(ref);
        if (parsed) {
          if (parsed.rowIdx > maxR) maxR = parsed.rowIdx;
          if (parsed.colIdx > maxC) maxC = parsed.colIdx;
        }
      }
    }
    return {
      gridRows: maxR + 10 + extraRows,
      gridCols: maxC + 5 + extraCols,
    };
  }, [activeSheet, serverDiff, extraRows, extraCols]);

  useEffect(() => {
    if (inspectorTab !== 'cell' || !activeSheet || !selectedRef) return;
    let cancelled = false;
    setLoadingCellHistory(true);
    api
      .getEdits(workbookId, { sheetName: activeSheet.name, cellRef: selectedRef })
      .then((res) => {
        if (!cancelled) setCellHistory(res.edits || []);
      })
      .catch(() => {
        if (!cancelled) setCellHistory([]);
      })
      .finally(() => {
        if (!cancelled) setLoadingCellHistory(false);
      });
    return () => {
      cancelled = true;
    };
  }, [inspectorTab, workbookId, activeSheet?.name, selectedRef, workbook?.currentVersionNum]);

  const applyWorkingMutation = useCallback((mutatorFn, tsUpdates = null) => {
    setWorkingSnapshot((prev) => {
      if (!prev) return prev;
      setUndoStack((u) => [...u.slice(-29), prev]);
      setRedoStack([]);
      const cloned = structuredClone(prev);
      mutatorFn(cloned);
      return cloned;
    });
    if (tsUpdates) {
      setCellTimestamps((prev) => {
        const next = { ...prev };
        for (const [sName, refsObj] of Object.entries(tsUpdates)) {
          next[sName] = { ...(next[sName] || {}), ...refsObj };
        }
        return next;
      });
    }
  }, []);

  const handleCommitCell = useCallback(
    (ref, rawInput) => {
      if (readOnly || !activeSheet) return;
      const normalized = normalizeRawInput(rawInput);
      const currentVal = activeSheet.cells?.[ref]?.v ?? '';
      if (String(currentVal) === String(normalized)) return;

      const now = new Date().toISOString();
      const sName = activeSheet.name;

      applyWorkingMutation(
        (draft) => {
          const sheet = draft.sheets[activeSheetIdx];
          if (!sheet) return;
          if (normalized === '') {
            delete sheet.cells[ref];
          } else {
            sheet.cells[ref] = {
              v: normalized,
              editedBy: user.userId,
              editedByName: user.displayName,
              editedAt: now,
              versionNum: (workbook?.currentVersionNum || 1) + 1,
            };
          }
        },
        { [sName]: { [ref]: now } }
      );
    },
    [readOnly, activeSheet, activeSheetIdx, applyWorkingMutation, user, workbook]
  );

  const handleBatchPaste = useCallback(
    (updates) => {
      if (readOnly || !activeSheet || !updates.length) return;
      const now = new Date().toISOString();
      const sName = activeSheet.name;
      const tsMap = {};

      applyWorkingMutation((draft) => {
        const sheet = draft.sheets[activeSheetIdx];
        if (!sheet) return;
        for (const { ref, value } of updates) {
          const normalized = normalizeRawInput(value);
          tsMap[ref] = now;
          if (normalized === '') {
            delete sheet.cells[ref];
          } else {
            sheet.cells[ref] = {
              v: normalized,
              editedBy: user.userId,
              editedByName: user.displayName,
              editedAt: now,
              versionNum: (workbook?.currentVersionNum || 1) + 1,
            };
          }
        }
      }, { [sName]: tsMap });
      showToastMsg(`Pasted ${updates.length} cells`);
    },
    [readOnly, activeSheet, activeSheetIdx, applyWorkingMutation, user, workbook, showToastMsg]
  );

  const handleSaveVersion = useCallback(async () => {
    if (readOnly || !hasUnsavedChanges || saving) return;
    setSaving(true);
    setError('');
    setConflictInfo(null);
    try {
      const res = await api.saveVersion(workbookId, {
        baseVersionNum: workbook.currentVersionNum,
        snapshot: workingSnapshot,
        commitMessage: commitMessage.trim(),
        cellTimestamps,
      });

      setCommitMessage('');
      setCellTimestamps({});
      setUndoStack([]);
      setRedoStack([]);
      await loadWorkbookData(res.version.versionNum, null);
      showToastMsg(`Saved v${res.version.versionNum}`);
    } catch (err) {
      if (err.status === 409) {
        setConflictInfo(err.data || { error: err.message });
      } else {
        setError(err.message);
      }
    } finally {
      setSaving(false);
    }
  }, [
    readOnly,
    hasUnsavedChanges,
    saving,
    workbookId,
    workbook,
    workingSnapshot,
    commitMessage,
    cellTimestamps,
    loadWorkbookData,
    showToastMsg,
  ]);

  useEffect(() => {
    if (!autoSave || !hasUnsavedChanges || readOnly || saving || conflictInfo) return;
    clearTimeout(autoSaveTimerRef.current);
    autoSaveTimerRef.current = setTimeout(() => {
      handleSaveVersion();
    }, 1800);
    return () => clearTimeout(autoSaveTimerRef.current);
  }, [autoSave, hasUnsavedChanges, readOnly, saving, conflictInfo, handleSaveVersion]);

  useEffect(() => {
    function onKeyDown(e) {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
        e.preventDefault();
        handleSaveVersion();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
        if (document.activeElement?.tagName === 'INPUT') return;
        if (undoStack.length > 0 && !readOnly) {
          e.preventDefault();
          const prev = undoStack[undoStack.length - 1];
          setUndoStack((s) => s.slice(0, -1));
          setRedoStack((r) => [...r, workingSnapshot]);
          setWorkingSnapshot(prev);
        }
      } else if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'y' || (e.shiftKey && e.key.toLowerCase() === 'z'))) {
        if (document.activeElement?.tagName === 'INPUT') return;
        if (redoStack.length > 0 && !readOnly) {
          e.preventDefault();
          const next = redoStack[redoStack.length - 1];
          setRedoStack((r) => r.slice(0, -1));
          setUndoStack((u) => [...u, workingSnapshot]);
          setWorkingSnapshot(next);
        }
      }
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleSaveVersion, undoStack, redoStack, workingSnapshot, readOnly]);

  function handleUndo() {
    if (!undoStack.length || readOnly) return;
    const prev = undoStack[undoStack.length - 1];
    setUndoStack((s) => s.slice(0, -1));
    setRedoStack((r) => [...r, workingSnapshot]);
    setWorkingSnapshot(prev);
  }

  function handleRedo() {
    if (!redoStack.length || readOnly) return;
    const next = redoStack[redoStack.length - 1];
    setRedoStack((r) => r.slice(0, -1));
    setUndoStack((u) => [...u, workingSnapshot]);
    setWorkingSnapshot(next);
  }

  function handleSwitchVersion(versionNum, explicitCompare = null) {
    if (hasUnsavedChanges) {
      if (!window.confirm('Discard unsaved edits?')) return;
    }
    loadWorkbookData(versionNum, explicitCompare);
  }

  async function handleRestoreVersion(versionNum) {
    if (user.role === 'viewer') return;
    if (!window.confirm(`Restore v${versionNum} as a new version?`)) return;
    setSaving(true);
    setError('');
    try {
      const res = await api.restoreVersion(workbookId, versionNum);
      await loadWorkbookData(res.version.versionNum, null);
      showToastMsg(`Restored v${versionNum} → v${res.version.versionNum}`);
    } catch (err) {
      setError(err.message);
    } finally {
      setSaving(false);
    }
  }

  const handleResizeCol = useCallback(
    (colIdx, widthPx) => {
      setWorkingSnapshot((prev) => {
        if (!prev?.sheets?.[activeSheetIdx]) return prev;
        const next = structuredClone(prev);
        next.sheets[activeSheetIdx].colWidths = {
          ...(next.sheets[activeSheetIdx].colWidths || {}),
          [colIdx]: widthPx,
        };
        return next;
      });
    },
    [activeSheetIdx]
  );

  function jumpToChange(change) {
    if (!workingSnapshot) return;
    const cleanSheetName = change.sheetName.replace(/ \(Removed\)$/, '');
    const sIdx = workingSnapshot.sheets.findIndex((s) => s.name === cleanSheetName);
    if (sIdx >= 0) setActiveSheetIdx(sIdx);
    setSelectedRef(change.cellRef);
    setPulseRef(null);
    requestAnimationFrame(() => setPulseRef(change.cellRef));
    setTimeout(() => setPulseRef((c) => (c === change.cellRef ? null : c)), 1600);
  }

  const combinedChanges = useMemo(() => {
    const draftEntries = draftDiff.changes.map((c) => ({ ...c, isDraft: true }));
    const savedEntries = (serverDiff?.changes || []).map((c) => ({ ...c, isDraft: false }));
    return [...draftEntries, ...savedEntries].filter((c) => {
      if (changeFilterType !== 'all' && c.changeType !== changeFilterType) return false;
      if (
        changeFilterUser &&
        !c.editedBy.toLowerCase().includes(changeFilterUser.toLowerCase()) &&
        !c.editedByName.toLowerCase().includes(changeFilterUser.toLowerCase())
      ) {
        return false;
      }
      return true;
    });
  }, [draftDiff, serverDiff, changeFilterType, changeFilterUser]);

  const draftSheetMap = activeSheet ? draftDiff.bySheet?.[activeSheet.name] || {} : {};
  const savedSheetMap = activeSheet ? serverDiff?.bySheet?.[activeSheet.name] || {} : {};

  const selectedCellObj = activeSheet?.cells?.[selectedRef];
  const selectedSavedDiff = savedSheetMap?.[selectedRef];
  const selectedDraftDiff = draftSheetMap?.[selectedRef];

  if (loading && !workbook) {
    return (
      <div className="loading-screen">
        <FileSpreadsheet size={28} />
      </div>
    );
  }

  if (!workbook || !workingSnapshot) {
    return (
      <div className="loading-screen">
        <div className="alert alert-error">{error || 'Unable to load sheet.'}</div>
        <button className="btn btn-secondary" onClick={onBack}>Back</button>
      </div>
    );
  }

  return (
    <div className="workspace-page">
      <header className="workspace-header">
        <div className="ws-header-left">
          <button
            className="btn btn-ghost btn-sm"
            onClick={() => {
              if (hasUnsavedChanges && !window.confirm('Discard unsaved edits?')) return;
              onBack();
            }}
          >
            <ArrowLeft size={15} />
            <span>Sheets</span>
          </button>

          <div className="ws-title-group">
            <FileSpreadsheet size={18} className="emerald-icon" />
            <strong className="ws-title-name">{workbook.name}</strong>
            <span className={`version-pill ${isHistorical ? 'historical' : ''}`}>
              v{activeVersion.versionNum}
              {isHistorical ? ` / v${workbook.currentVersionNum}` : ''}
            </span>
            {isSheetReadOnly && (
              <span className="tag-badge amber">
                <Lock size={10} style={{ marginRight: 3, verticalAlign: '-1px' }} />
                Read-Only
              </span>
            )}
          </div>
        </div>

        <div className="ws-header-right">
          {!readOnly && (
            <div className="save-cluster">
              <label className="autosave-toggle">
                <input
                  type="checkbox"
                  checked={autoSave}
                  onChange={(e) => setAutoSave(e.target.checked)}
                />
                <span>Auto</span>
              </label>

              <input
                type="text"
                className="commit-input"
                value={commitMessage}
                onChange={(e) => setCommitMessage(e.target.value)}
                placeholder="Note..."
                disabled={!hasUnsavedChanges}
              />

              {hasUnsavedChanges && (
                <button
                  className="btn btn-ghost btn-xs"
                  onClick={() => {
                    setWorkingSnapshot(structuredClone(baseSnapshot));
                    setCellTimestamps({});
                    setUndoStack([]);
                    setRedoStack([]);
                  }}
                >
                  Discard
                </button>
              )}

              <button
                className={`btn btn-sm ${hasUnsavedChanges ? 'btn-primary' : 'btn-secondary'}`}
                disabled={!hasUnsavedChanges || saving}
                onClick={handleSaveVersion}
              >
                <Save size={14} />
                <span>
                  {saving
                    ? 'Saving…'
                    : hasUnsavedChanges
                    ? `Save (${draftDiff.changes.length || 1})`
                    : 'Saved'}
                </span>
              </button>
            </div>
          )}

          <div className="export-dropdown-wrap">
            <button
              className="btn btn-secondary btn-sm"
              onClick={() => setShowExportMenu((v) => !v)}
            >
              <Download size={14} />
              <span>Export</span>
            </button>
            {showExportMenu && (
              <div className="dropdown-menu" onMouseLeave={() => setShowExportMenu(false)}>
                <a
                  href={api.getExportUrl(workbookId, activeVersion.versionNum, { highlights: false })}
                  download
                  onClick={() => setShowExportMenu(false)}
                >
                  <strong>Clean .xlsx (v{activeVersion.versionNum})</strong>
                </a>
                <a
                  href={api.getExportUrl(workbookId, activeVersion.versionNum, {
                    highlights: true,
                    compareTo: compareVersionNum,
                  })}
                  download
                  onClick={() => setShowExportMenu(false)}
                >
                  <strong>Highlighted .xlsx (v{activeVersion.versionNum})</strong>
                </a>
              </div>
            )}
          </div>

          <button
            className={`btn btn-sm ${inspectorOpen ? 'btn-primary-soft' : 'btn-ghost'}`}
            onClick={() => setInspectorOpen((v) => !v)}
          >
            <History size={14} />
            <span>Versions</span>
            {inspectorOpen ? <ChevronRight size={13} /> : <ChevronLeft size={13} />}
          </button>

          {workbook.myAccess === 'owner' && (
            <button className="btn btn-secondary btn-sm" onClick={() => setShowAccessModal(true)}>
              <Shield size={14} />
              <span>Access</span>
            </button>
          )}

          <div className="user-pill-mini" title={`${user.displayName} (${user.userId})`}>
            <span className="avatar-circle small" style={{ background: user.color }}>
              {getInitials(user.displayName)}
            </span>
            <code>{user.userId}</code>
            <button className="icon-btn" onClick={onLogout} title="Logout">
              <LogOut size={13} />
            </button>
          </div>
        </div>
      </header>

      {isHistorical && (
        <div className="historical-banner">
          <div className="hb-left">
            <History size={15} />
            <span>
              <strong>v{activeVersion.versionNum}</strong> · {formatTimestamp(activeVersion.createdAt)} · {activeVersion.createdByName}
            </span>
          </div>
          <div className="hb-actions">
            {!isSheetReadOnly && (
              <button
                className="btn btn-primary btn-xs"
                onClick={() => handleRestoreVersion(activeVersion.versionNum)}
                disabled={saving}
              >
                <RotateCcw size={12} />
                <span>Restore v{activeVersion.versionNum}</span>
              </button>
            )}
            <button
              className="btn btn-secondary btn-xs"
              onClick={() => handleSwitchVersion(workbook.currentVersionNum)}
            >
              Latest (v{workbook.currentVersionNum})
            </button>
          </div>
        </div>
      )}

      {conflictInfo && (
        <div className="conflict-banner">
          <AlertTriangle size={15} />
          <span>{conflictInfo.error}</span>
          <button className="btn btn-primary btn-xs" onClick={() => loadWorkbookData(null, null)}>
            Reload v{conflictInfo.latestVersionNum}
          </button>
        </div>
      )}

      {error && (
        <div className="alert alert-error workspace-alert">
          <span>{error}</span>
          <button className="icon-btn" onClick={() => setError('')}><X size={14} /></button>
        </div>
      )}

      {toast && (
        <div className="toast-banner">
          <Check size={14} />
          <span>{toast}</span>
        </div>
      )}

      <div className="editor-toolbar">
        <div className="toolbar-group">
          <button
            className={`btn btn-xs ${highlightEnabled ? 'btn-highlight-on' : 'btn-ghost'}`}
            onClick={() => setHighlightEnabled((v) => !v)}
          >
            <Highlighter size={13} />
            <span>Highlights</span>
          </button>

          <div className="compare-selector">
            <GitCompare size={13} />
            <select
              value={compareVersionNum ?? ''}
              onChange={(e) => loadWorkbookData(activeVersion.versionNum, e.target.value === '' ? null : Number(e.target.value))}
            >
              <option value="">No Compare</option>
              {versions
                .filter((v) => v.versionNum !== activeVersion.versionNum)
                .map((v) => (
                  <option key={v.versionNum} value={v.versionNum}>
                    vs v{v.versionNum} ({v.createdBy})
                  </option>
                ))}
            </select>
          </div>

          <div className="legend-pills">
            <span className="legend-chip modified">Mod: {serverDiff.stats.modified}</span>
            <span className="legend-chip added">Add: {serverDiff.stats.added}</span>
            <span className="legend-chip deleted">Del: {serverDiff.stats.deleted}</span>
            {draftDiff.changes.length > 0 && (
              <span className="legend-chip draft">Draft: {draftDiff.changes.length}</span>
            )}
          </div>
        </div>

        <div className="toolbar-group">
          {!readOnly && (
            <>
              <button className="btn btn-ghost btn-xs" onClick={handleUndo} disabled={!undoStack.length} title="Undo">
                <Undo2 size={13} />
              </button>
              <button className="btn btn-ghost btn-xs" onClick={handleRedo} disabled={!redoStack.length} title="Redo">
                <Redo2 size={13} />
              </button>
              <span className="toolbar-sep" />
              <button
                className="btn btn-ghost btn-xs"
                onClick={() => {
                  const rowIdx = parseCellRef(selectedRef)?.rowIdx ?? 0;
                  applyWorkingMutation((d) => {
                    d.sheets[activeSheetIdx].cells = shiftCellsRow(d.sheets[activeSheetIdx].cells, rowIdx, 1);
                  });
                }}
              >
                <Rows3 size={13} />
                <span>+Row</span>
              </button>
              <button
                className="btn btn-ghost btn-xs"
                onClick={() => {
                  const rowIdx = parseCellRef(selectedRef)?.rowIdx ?? 0;
                  applyWorkingMutation((d) => {
                    d.sheets[activeSheetIdx].cells = shiftCellsRow(d.sheets[activeSheetIdx].cells, rowIdx, -1);
                  });
                }}
              >
                <span>-Row</span>
              </button>
              <button
                className="btn btn-ghost btn-xs"
                onClick={() => {
                  const colIdx = parseCellRef(selectedRef)?.colIdx ?? 0;
                  applyWorkingMutation((d) => {
                    d.sheets[activeSheetIdx].cells = shiftCellsCol(d.sheets[activeSheetIdx].cells, colIdx, 1);
                  });
                }}
              >
                <Columns3 size={13} />
                <span>+Col</span>
              </button>
              <button
                className="btn btn-ghost btn-xs"
                onClick={() => {
                  const colIdx = parseCellRef(selectedRef)?.colIdx ?? 0;
                  applyWorkingMutation((d) => {
                    d.sheets[activeSheetIdx].cells = shiftCellsCol(d.sheets[activeSheetIdx].cells, colIdx, -1);
                  });
                }}
              >
                <span>-Col</span>
              </button>
              <span className="toolbar-sep" />
            </>
          )}

          <div className="toolbar-search">
            <Search size={13} />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Find…"
            />
            {searchQuery && (
              <button className="icon-btn" onClick={() => setSearchQuery('')}><X size={12} /></button>
            )}
          </div>
        </div>
      </div>

      <div className="formula-bar">
        <div className="cell-ref-box">{selectedRef}</div>
        <div className="fx-badge">fx</div>
        <input
          type="text"
          className="formula-input"
          value={formulaText}
          readOnly={readOnly}
          placeholder="Value or formula"
          onChange={(e) => setFormulaText(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === 'Enter') {
              e.preventDefault();
              handleCommitCell(selectedRef, formulaText);
            } else if (e.key === 'Escape') {
              const raw = activeSheet?.cells?.[selectedRef]?.v;
              setFormulaText(raw !== undefined && raw !== null ? String(raw) : '');
            }
          }}
          onBlur={() => {
            if (!readOnly) handleCommitCell(selectedRef, formulaText);
          }}
        />

        {(selectedDraftDiff || selectedSavedDiff || selectedCellObj) && (
          <div className="cell-stamp-bar">
            {selectedDraftDiff ? (
              <span className="stamp-pill draft">
                Draft · {formatShortTime(selectedDraftDiff.editedAt)}
              </span>
            ) : selectedSavedDiff ? (
              <span className={`stamp-pill ${selectedSavedDiff.changeType}`}>
                <Clock size={11} />
                {selectedSavedDiff.editedBy} · {formatTimestamp(selectedSavedDiff.editedAt)}
              </span>
            ) : (
              <span className="stamp-pill neutral">
                <Clock size={11} />
                {selectedCellObj.editedBy} · {formatTimestamp(selectedCellObj.editedAt)}
              </span>
            )}
          </div>
        )}
      </div>

      <div className="workspace-body">
        <div className="grid-area">
          <SpreadsheetGrid
            sheet={activeSheet}
            readOnly={readOnly}
            selectedRef={selectedRef}
            onSelectCell={setSelectedRef}
            onCommitCell={handleCommitCell}
            onBatchPaste={handleBatchPaste}
            highlightEnabled={highlightEnabled}
            diffSheetMap={savedSheetMap}
            draftEditsMap={draftSheetMap}
            pulseRef={pulseRef}
            searchQuery={searchQuery}
            rowCount={gridRows}
            colCount={gridCols}
            onResizeCol={handleResizeCol}
          />

          <div className="sheet-tabs-bar">
            <div className="sheet-tabs-list">
              {workingSnapshot.sheets.map((s, idx) => {
                const isActive = idx === activeSheetIdx;
                const sheetDiffCount =
                  Object.keys(serverDiff?.bySheet?.[s.name] || {}).length +
                  Object.keys(draftDiff?.bySheet?.[s.name] || {}).length;

                return (
                  <div
                    key={s.id || idx}
                    className={`sheet-tab ${isActive ? 'active' : ''}`}
                    onClick={() => {
                      setActiveSheetIdx(idx);
                      setSelectedRef('A1');
                    }}
                    onDoubleClick={() => {
                      if (readOnly) return;
                      setRenamingSheetIdx(idx);
                      setSheetNameDraft(s.name);
                    }}
                  >
                    {renamingSheetIdx === idx ? (
                      <input
                        className="sheet-rename-input"
                        value={sheetNameDraft}
                        onChange={(e) => setSheetNameDraft(e.target.value)}
                        onBlur={() => {
                          const clean = sheetNameDraft.trim();
                          setRenamingSheetIdx(null);
                          if (clean && clean !== s.name) {
                            applyWorkingMutation((d) => {
                              d.sheets[idx].name = clean;
                            });
                          }
                        }}
                        onKeyDown={(e) => {
                          if (e.key === 'Enter') e.currentTarget.blur();
                          if (e.key === 'Escape') setRenamingSheetIdx(null);
                        }}
                        autoFocus
                      />
                    ) : (
                      <>
                        <span>{s.name}</span>
                        {sheetDiffCount > 0 && highlightEnabled && (
                          <span className="sheet-diff-dot">{sheetDiffCount}</span>
                        )}
                        {!readOnly && workingSnapshot.sheets.length > 1 && isActive && (
                          <button
                            type="button"
                            className="sheet-tab-close"
                            onClick={(e) => {
                              e.stopPropagation();
                              applyWorkingMutation((d) => {
                                d.sheets.splice(idx, 1);
                              });
                              setActiveSheetIdx(Math.max(0, idx - 1));
                            }}
                          >
                            <X size={11} />
                          </button>
                        )}
                      </>
                    )}
                  </div>
                );
              })}

              {!readOnly && (
                <button
                  className="add-sheet-btn"
                  onClick={() => {
                    const n = workingSnapshot.sheets.length + 1;
                    applyWorkingMutation((d) => {
                      d.sheets.push({ id: `sheet-${Date.now()}`, name: `Sheet${n}`, colWidths: {}, cells: {} });
                    });
                    setActiveSheetIdx(workingSnapshot.sheets.length);
                    setSelectedRef('A1');
                  }}
                >
                  <Plus size={13} />
                </button>
              )}
            </div>

            <div className="grid-expand-controls">
              <button className="btn btn-ghost btn-xs" onClick={() => setExtraRows((r) => r + 20)}>+20 Rows</button>
              <button className="btn btn-ghost btn-xs" onClick={() => setExtraCols((c) => c + 5)}>+5 Cols</button>
            </div>
          </div>
        </div>

        {inspectorOpen && (
          <aside className="inspector-drawer">
            <div className="inspector-tabs">
              <button
                className={inspectorTab === 'versions' ? 'active' : ''}
                onClick={() => setInspectorTab('versions')}
              >
                Versions ({versions.length})
              </button>
              <button
                className={inspectorTab === 'changes' ? 'active' : ''}
                onClick={() => setInspectorTab('changes')}
              >
                Edits ({combinedChanges.length})
              </button>
              <button
                className={inspectorTab === 'cell' ? 'active' : ''}
                onClick={() => setInspectorTab('cell')}
              >
                {selectedRef}
              </button>
            </div>

            <div className="inspector-content">
              {inspectorTab === 'versions' && (
                <div className="versions-list">
                  {versions.map((v) => {
                    const isViewing = v.versionNum === activeVersion.versionNum;
                    const isLatest = v.versionNum === workbook.currentVersionNum;
                    return (
                      <div key={v.id} className={`version-card ${isViewing ? 'viewing' : ''}`}>
                        <div className="vc-top">
                          <div className="vc-badges">
                            <span className="version-pill">v{v.versionNum}</span>
                            {isLatest && <span className="tag-badge green">Latest</span>}
                            {isViewing && <span className="tag-badge blue">Open</span>}
                          </div>
                          <span className="vc-rel">{formatRelativeTime(v.createdAt)}</span>
                        </div>

                        <div className="vc-author">
                          <strong>{v.createdByName}</strong> (<code>{v.createdBy}</code>)
                        </div>
                        <div className="vc-time">
                          <Clock size={11} />
                          <span>{formatTimestamp(v.createdAt)}</span>
                        </div>
                        {v.commitMessage && <div className="vc-msg">{v.commitMessage}</div>}

                        {!v.stats?.initialUpload && (
                          <div className="vc-stats">
                            {v.stats.modified > 0 && <span className="stat-mod">~{v.stats.modified}</span>}
                            {v.stats.added > 0 && <span className="stat-add">+{v.stats.added}</span>}
                            {v.stats.deleted > 0 && <span className="stat-del">-{v.stats.deleted}</span>}
                          </div>
                        )}

                        <div className="vc-actions">
                          {!isViewing && (
                            <button
                              className="btn btn-primary btn-xs"
                              onClick={() => handleSwitchVersion(v.versionNum)}
                            >
                              Open
                            </button>
                          )}
                          {v.versionNum !== activeVersion.versionNum && (
                            <button
                              className="btn btn-ghost btn-xs"
                              onClick={() => loadWorkbookData(activeVersion.versionNum, v.versionNum)}
                            >
                              Compare
                            </button>
                          )}
                          <a
                            className="btn btn-ghost btn-xs"
                            href={api.getExportUrl(workbookId, v.versionNum, { highlights: false })}
                            download
                          >
                            <Download size={12} />
                            <span>.xlsx</span>
                          </a>
                          {!isLatest && !isSheetReadOnly && (
                            <button
                              className="btn btn-ghost btn-xs"
                              onClick={() => handleRestoreVersion(v.versionNum)}
                            >
                              <RotateCcw size={12} />
                              <span>Restore</span>
                            </button>
                          )}
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}

              {inspectorTab === 'changes' && (
                <div className="changes-panel">
                  <div className="changes-filters">
                    <select value={changeFilterType} onChange={(e) => setChangeFilterType(e.target.value)}>
                      <option value="all">All</option>
                      <option value="modified">Modified</option>
                      <option value="added">Added</option>
                      <option value="deleted">Deleted</option>
                    </select>
                    <input
                      type="text"
                      value={changeFilterUser}
                      onChange={(e) => setChangeFilterUser(e.target.value)}
                      placeholder="User ID…"
                    />
                  </div>

                  {combinedChanges.length === 0 ? (
                    <div className="empty-inline">No edits</div>
                  ) : (
                    <div className="changes-list">
                      {combinedChanges.map((c, idx) => (
                        <button
                          type="button"
                          key={`${c.sheetName}-${c.cellRef}-${c.isDraft ? 'd' : 's'}-${idx}`}
                          className={`change-item ${c.isDraft ? 'is-draft' : ''}`}
                          onClick={() => jumpToChange(c)}
                        >
                          <div className="ci-head">
                            <span className="ci-loc">
                              <strong>{c.cellRef}</strong> · {c.sheetName}
                            </span>
                            <span className={`change-badge badge-${c.isDraft ? 'draft' : c.changeType}`}>
                              {c.isDraft ? 'Draft' : c.changeType}
                            </span>
                          </div>
                          <div className="ci-diff">
                            <span className="old-val">{c.oldValue ?? '—'}</span>
                            <span className="arrow">→</span>
                            <span className="new-val">{c.newValue ?? '—'}</span>
                          </div>
                          <div className="ci-meta">
                            <span><code>{c.editedBy}</code></span>
                            <span>{formatTimestamp(c.editedAt)}</span>
                          </div>
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              )}

              {inspectorTab === 'cell' && (
                <div className="cell-history-panel">
                  <div className="ch-header">
                    <strong>{activeSheet?.name} · {selectedRef}</strong>
                  </div>
                  {loadingCellHistory ? (
                    <div className="empty-inline">Loading…</div>
                  ) : cellHistory.length === 0 ? (
                    <div className="empty-inline">No edits</div>
                  ) : (
                    <div className="cell-timeline">
                      {cellHistory.map((h) => (
                        <div key={h.id} className="timeline-entry">
                          <div className="te-top">
                            <span className="version-pill">v{h.versionNum}</span>
                            <span className={`change-badge badge-${h.changeType}`}>{h.changeType}</span>
                            <button
                              className="btn btn-ghost btn-xs"
                              onClick={() => handleSwitchVersion(h.versionNum)}
                            >
                              Open
                            </button>
                          </div>
                          <div className="ci-diff">
                            <span className="old-val">{h.oldValue ?? '—'}</span>
                            <span className="arrow">→</span>
                            <span className="new-val">{h.newValue ?? '—'}</span>
                          </div>
                          <div className="te-meta">
                            <code>{h.editedBy}</code> · {formatTimestamp(h.editedAt)}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>
          </aside>
        )}
      </div>

      {showAccessModal && (
        <SheetAccessModal
          workbookId={workbookId}
          workbookName={workbook.name}
          onClose={() => setShowAccessModal(false)}
        />
      )}
    </div>
  );
}
