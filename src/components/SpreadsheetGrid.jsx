import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  colIndexToLetter,
  evaluateCellDisplay,
  formatCellRef,
  parseCellRef,
} from '../../shared/excelUtils.js';
import { formatTimestamp } from '../utils/formatters.js';

export default function SpreadsheetGrid({
  sheet,
  readOnly,
  selectedRef,
  onSelectCell,
  onCommitCell,
  onBatchPaste,
  highlightEnabled,
  diffSheetMap,
  draftEditsMap,
  pulseRef,
  searchQuery,
  rowCount,
  colCount,
  onResizeCol,
}) {
  const [editingRef, setEditingRef] = useState(null);
  const [editValue, setEditValue] = useState('');
  const [hoveredInfo, setHoveredInfo] = useState(null);

  const containerRef = useRef(null);
  const editInputRef = useRef(null);
  const resizeStateRef = useRef(null);
  const skipNextBlurRef = useRef(false);

  // Stop inline edit if sheet or readOnly changes
  useEffect(() => {
    setEditingRef(null);
  }, [sheet?.id, sheet?.name, readOnly]);

  useEffect(() => {
    if (editingRef && editInputRef.current) {
      skipNextBlurRef.current = false;
      editInputRef.current.focus();
    }
  }, [editingRef]);

  // Scroll selected cell into view cleanly when jumping from Audit Log
  useEffect(() => {
    if (!pulseRef || !containerRef.current) return;
    const el = containerRef.current.querySelector(`[data-cell-ref="${pulseRef}"]`);
    if (el) {
      el.scrollIntoView({ block: 'center', inline: 'center', behavior: 'smooth' });
    }
  }, [pulseRef]);

  // Global mouse handlers for column resizing
  useEffect(() => {
    function handleMouseMove(e) {
      const state = resizeStateRef.current;
      if (!state) return;
      const delta = e.clientX - state.startX;
      const nextWidth = Math.max(70, Math.min(460, state.startWidth + delta));
      onResizeCol(state.colIdx, nextWidth);
    }
    function handleMouseUp() {
      resizeStateRef.current = null;
    }
    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, [onResizeCol]);

  const evaluatedCache = useMemo(() => {
    const cache = {};
    if (!sheet?.cells) return cache;
    for (const ref of Object.keys(sheet.cells)) {
      cache[ref] = evaluateCellDisplay(sheet, ref);
    }
    return cache;
  }, [sheet]);

  const searchLower = searchQuery.trim().toLowerCase();

  function startEditing(ref, initialOverride = null) {
    if (readOnly) return;
    const existingRaw = sheet?.cells?.[ref]?.v;
    setEditingRef(ref);
    setEditValue(initialOverride !== null ? initialOverride : existingRaw !== undefined && existingRaw !== null ? String(existingRaw) : '');
  }

  function commitInlineEdit(moveDir = null) {
    if (!editingRef) return;
    skipNextBlurRef.current = true;
    const targetRef = editingRef;
    const nextVal = editValue;
    setEditingRef(null);
    onCommitCell(targetRef, nextVal);
    if (moveDir) {
      moveSelection(targetRef, moveDir.dRow, moveDir.dCol);
    }
    containerRef.current?.focus();
  }

  function cancelInlineEdit() {
    skipNextBlurRef.current = true;
    setEditingRef(null);
    containerRef.current?.focus();
  }

  function moveSelection(fromRef, dRow, dCol) {
    const parsed = parseCellRef(fromRef) || { rowIdx: 0, colIdx: 0 };
    const nextR = Math.max(0, Math.min(rowCount - 1, parsed.rowIdx + dRow));
    const nextC = Math.max(0, Math.min(colCount - 1, parsed.colIdx + dCol));
    const nextRef = formatCellRef(nextC, nextR);
    onSelectCell(nextRef);

    const el = containerRef.current?.querySelector(`[data-cell-ref="${nextRef}"]`);
    if (el) {
      el.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    }
  }

  function handleContainerKeyDown(e) {
    if (editingRef) return;
    if (!selectedRef) return;

    if (e.key === 'ArrowUp') {
      e.preventDefault();
      moveSelection(selectedRef, -1, 0);
    } else if (e.key === 'ArrowDown') {
      e.preventDefault();
      moveSelection(selectedRef, 1, 0);
    } else if (e.key === 'ArrowLeft') {
      e.preventDefault();
      moveSelection(selectedRef, 0, -1);
    } else if (e.key === 'ArrowRight') {
      e.preventDefault();
      moveSelection(selectedRef, 0, 1);
    } else if (e.key === 'Tab') {
      e.preventDefault();
      moveSelection(selectedRef, 0, e.shiftKey ? -1 : 1);
    } else if (e.key === 'Enter') {
      e.preventDefault();
      if (!readOnly) {
        startEditing(selectedRef);
      } else {
        moveSelection(selectedRef, 1, 0);
      }
    } else if (e.key === 'F2') {
      e.preventDefault();
      startEditing(selectedRef);
    } else if ((e.key === 'Delete' || e.key === 'Backspace') && !readOnly) {
      e.preventDefault();
      onCommitCell(selectedRef, '');
    } else if (
      !readOnly &&
      !e.ctrlKey &&
      !e.metaKey &&
      !e.altKey &&
      e.key.length === 1
    ) {
      e.preventDefault();
      startEditing(selectedRef, e.key);
    }
  }

  function handlePaste(e) {
    if (readOnly || editingRef || !selectedRef) return;
    const text = e.clipboardData?.getData('text/plain');
    if (!text) return;
    e.preventDefault();
    const start = parseCellRef(selectedRef);
    if (!start) return;

    const lines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
    // Drop trailing empty newline from Excel copy
    if (lines.length > 1 && lines[lines.length - 1] === '') {
      lines.pop();
    }

    const updates = [];
    lines.forEach((line, rOffset) => {
      const cols = line.split('\t');
      cols.forEach((val, cOffset) => {
        const ref = formatCellRef(start.colIdx + cOffset, start.rowIdx + rOffset);
        updates.push({ ref, value: val });
      });
    });

    if (updates.length > 0) {
      onBatchPaste(updates);
    }
  }

  const colIndices = useMemo(() => Array.from({ length: colCount }, (_, i) => i), [colCount]);
  const rowIndices = useMemo(() => Array.from({ length: rowCount }, (_, i) => i), [rowCount]);

  return (
    <div
      className="sheet-grid-wrapper"
      ref={containerRef}
      tabIndex={0}
      onKeyDown={handleContainerKeyDown}
      onPaste={handlePaste}
    >
      <table className="sheet-table">
        <thead>
          <tr>
            <th className="corner-header" />
            {colIndices.map((cIdx) => {
              const width = sheet?.colWidths?.[cIdx] || 135;
              const isSelectedCol = parseCellRef(selectedRef)?.colIdx === cIdx;
              return (
                <th
                  key={cIdx}
                  className={`col-header ${isSelectedCol ? 'header-active' : ''}`}
                  style={{ width, minWidth: width, maxWidth: width }}
                >
                  <span>{colIndexToLetter(cIdx)}</span>
                  <div
                    className="col-resize-handle"
                    onMouseDown={(e) => {
                      e.preventDefault();
                      e.stopPropagation();
                      resizeStateRef.current = {
                        colIdx: cIdx,
                        startX: e.clientX,
                        startWidth: width,
                      };
                    }}
                  />
                </th>
              );
            })}
          </tr>
        </thead>
        <tbody>
          {rowIndices.map((rIdx) => {
            const isSelectedRow = parseCellRef(selectedRef)?.rowIdx === rIdx;
            return (
              <tr key={rIdx}>
                <td className={`row-header ${isSelectedRow ? 'header-active' : ''}`}>
                  {rIdx + 1}
                </td>
                {colIndices.map((cIdx) => {
                  const ref = formatCellRef(cIdx, rIdx);
                  const cell = sheet?.cells?.[ref];
                  const isSelected = selectedRef === ref;
                  const isEditing = editingRef === ref;
                  const width = sheet?.colWidths?.[cIdx] || 135;

                  const savedDiff = highlightEnabled ? diffSheetMap?.[ref] : null;
                  const draftDiff = highlightEnabled ? draftEditsMap?.[ref] : null;

                  let diffClass = '';
                  if (draftDiff) {
                    diffClass = 'cell-diff-draft';
                  } else if (savedDiff) {
                    diffClass = `cell-diff-${savedDiff.changeType}`;
                  }

                  const displayVal =
                    evaluatedCache[ref] !== undefined && evaluatedCache[ref] !== null
                      ? String(evaluatedCache[ref])
                      : '';
                  const isNumeric =
                    displayVal !== '' &&
                    !Number.isNaN(Number(displayVal)) &&
                    typeof cell?.v !== 'boolean';

                  const isSearchMatch =
                    searchLower &&
                    (displayVal.toLowerCase().includes(searchLower) ||
                      String(cell?.v ?? '').toLowerCase().includes(searchLower));

                  const isDeletedGhost =
                    savedDiff?.changeType === 'deleted' && displayVal === '' && !draftDiff;

                  const cellInfo = draftDiff || savedDiff || null;

                  return (
                    <td
                      key={ref}
                      data-cell-ref={ref}
                      style={{ width, minWidth: width, maxWidth: width }}
                      className={[
                        'grid-cell',
                        isSelected ? 'cell-selected' : '',
                        diffClass,
                        isSearchMatch ? 'cell-search-match' : '',
                        pulseRef === ref ? 'cell-pulse' : '',
                        isNumeric ? 'cell-numeric' : '',
                        rIdx === 0 && cell?.v ? 'cell-header-hint' : '',
                      ]
                        .filter(Boolean)
                        .join(' ')}
                      onClick={(e) => {
                        e.stopPropagation();
                        if (editingRef && editingRef !== ref) {
                          commitInlineEdit();
                        }
                        onSelectCell(ref);
                        containerRef.current?.focus();
                      }}
                      onDoubleClick={() => startEditing(ref)}
                      onMouseEnter={(e) => {
                        if (cellInfo) {
                          const rect = e.currentTarget.getBoundingClientRect();
                          setHoveredInfo({
                            ref,
                            info: cellInfo,
                            isDraft: Boolean(draftDiff),
                            top: rect.bottom + 6,
                            left: Math.min(rect.left, window.innerWidth - 320),
                          });
                        }
                      }}
                      onMouseLeave={() => {
                        if (hoveredInfo?.ref === ref) setHoveredInfo(null);
                      }}
                    >
                      {isEditing ? (
                        <input
                          ref={editInputRef}
                          className="cell-inline-input"
                          value={editValue}
                          onChange={(e) => setEditValue(e.target.value)}
                          onBlur={() => {
                            if (skipNextBlurRef.current) {
                              skipNextBlurRef.current = false;
                              return;
                            }
                            commitInlineEdit();
                          }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              commitInlineEdit({ dRow: 1, dCol: 0 });
                            } else if (e.key === 'Tab') {
                              e.preventDefault();
                              commitInlineEdit({ dRow: 0, dCol: e.shiftKey ? -1 : 1 });
                            } else if (e.key === 'Escape') {
                              e.preventDefault();
                              cancelInlineEdit();
                            }
                          }}
                        />
                      ) : (
                        <div className="cell-content">
                          {isDeletedGhost ? (
                            <span className="deleted-ghost">
                              Cleared (was: {String(savedDiff.oldValue)})
                            </span>
                          ) : (
                            <span>{displayVal}</span>
                          )}
                          {(draftDiff || savedDiff) && (
                            <span className="diff-corner-dot" />
                          )}
                        </div>
                      )}
                    </td>
                  );
                })}
              </tr>
            );
          })}
        </tbody>
      </table>

      {hoveredInfo && (
        <div
          className="cell-hover-popover"
          style={{
            top: Math.min(hoveredInfo.top, window.innerHeight - 160),
            left: Math.max(12, hoveredInfo.left),
          }}
        >
          <div className="popover-head">
            <span className="popover-ref">{hoveredInfo.ref}</span>
            <span className={`change-badge badge-${hoveredInfo.isDraft ? 'draft' : hoveredInfo.info.changeType}`}>
              {hoveredInfo.isDraft ? 'Unsaved Edit' : hoveredInfo.info.changeType}
            </span>
          </div>
          <div className="popover-diff-row">
            <span className="old-val">{hoveredInfo.info.oldValue ?? '(empty)'}</span>
            <span className="arrow">→</span>
            <span className="new-val">{hoveredInfo.info.newValue ?? '(empty)'}</span>
          </div>
          <div className="popover-meta">
            <div>
              Edited by <strong>{hoveredInfo.info.editedByName}</strong> (<code>{hoveredInfo.info.editedBy}</code>)
            </div>
            <div>Time: {formatTimestamp(hoveredInfo.info.editedAt)}</div>
          </div>
        </div>
      )}
    </div>
  );
}
