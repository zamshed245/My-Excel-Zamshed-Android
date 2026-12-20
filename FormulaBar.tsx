import React, { useMemo, useRef, useState } from 'react';
import { Check, X, FunctionSquare } from 'lucide-react';
import { FORMULA_CATALOG } from '../spreadsheet/formulaEngine';
import type { NamedRange } from '../spreadsheet/types';

interface FormulaBarProps {
  nameBoxValue: string;
  formulaValue: string;
  isEditing: boolean;
  namedRanges: NamedRange[];
  readOnly: boolean;
  onNameBoxSubmit: (val: string) => void;
  onFormulaChange: (val: string) => void;
  onFormulaCommit: () => void;
  onFormulaCancel: () => void;
  onFocusFormula: () => void;
  onOpenFunctionPicker: () => void;
}

export const FormulaBar: React.FC<FormulaBarProps> = ({
  nameBoxValue,
  formulaValue,
  isEditing,
  namedRanges,
  readOnly,
  onNameBoxSubmit,
  onFormulaChange,
  onFormulaCommit,
  onFormulaCancel,
  onFocusFormula,
  onOpenFunctionPicker,
}) => {
  const [nameInput, setNameInput] = useState(nameBoxValue);
  const [nameFocused, setNameFocused] = useState(false);
  const [showSuggestions, setShowSuggestions] = useState(false);
  const [activeSuggIdx, setActiveSuggIdx] = useState(0);
  const inputRef = useRef<HTMLInputElement>(null);

  const displayedName = nameFocused ? nameInput : nameBoxValue;

  // Detect active function token right after = or operator/paren/comma
  const activeToken = useMemo(() => {
    if (!formulaValue.startsWith('=')) return '';
    const m = formulaValue.match(/(?:^|[=+\-*/^&,;(])([A-Za-z][A-Za-z0-9.]*)$/);
    return m ? m[1].toUpperCase() : '';
  }, [formulaValue]);

  const suggestions = useMemo(() => {
    if (!activeToken || !showSuggestions) return [];
    return FORMULA_CATALOG.filter((f) => f.name.startsWith(activeToken)).slice(0, 8);
  }, [activeToken, showSuggestions]);

  const applySuggestion = (fnName: string) => {
    const idx = formulaValue.toUpperCase().lastIndexOf(activeToken);
    if (idx >= 0) {
      const nextVal = formulaValue.slice(0, idx) + fnName + '(';
      onFormulaChange(nextVal);
    }
    setShowSuggestions(false);
    inputRef.current?.focus();
  };

  return (
    <div className="relative h-9 bg-white dark:bg-slate-900 border-b border-slate-200 dark:border-slate-800 flex items-center text-xs shrink-0 no-print">
      {/* Name Box */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          onNameBoxSubmit(nameInput);
          setNameFocused(false);
        }}
        className="w-24 sm:w-28 h-full border-r border-slate-200 dark:border-slate-800 shrink-0"
      >
        <input
          list="named-ranges-list"
          value={displayedName}
          onFocus={() => {
            setNameInput(nameBoxValue);
            setNameFocused(true);
          }}
          onBlur={() => setNameFocused(false)}
          onChange={(e) => setNameInput(e.target.value)}
          aria-label="Cell reference or named range"
          className="w-full h-full px-2.5 text-center font-mono text-xs font-medium bg-transparent text-slate-800 dark:text-slate-100 focus:outline-none focus:bg-emerald-50/60 dark:focus:bg-slate-800"
        />
        <datalist id="named-ranges-list">
          {namedRanges.map((nr) => (
            <option key={nr.id} value={nr.name} />
          ))}
        </datalist>
      </form>

      {/* Cancel / Confirm / fx */}
      <div className="flex items-center px-1 border-r border-slate-200 dark:border-slate-800 h-full shrink-0">
        <button
          type="button"
          onClick={onFormulaCancel}
          disabled={!isEditing}
          title="Cancel edit (Esc)"
          className="p-1 rounded text-slate-500 hover:text-red-600 disabled:opacity-30 hover:bg-slate-100 dark:hover:bg-slate-800"
        >
          <X className="w-3.5 h-3.5" />
        </button>
        <button
          type="button"
          onClick={onFormulaCommit}
          disabled={!isEditing}
          title="Commit edit (Enter)"
          className="p-1 rounded text-slate-500 hover:text-excel-700 disabled:opacity-30 hover:bg-slate-100 dark:hover:bg-slate-800"
        >
          <Check className="w-3.5 h-3.5" />
        </button>
        <button
          type="button"
          onClick={onOpenFunctionPicker}
          title="Insert Function (115+ formulas)"
          className="p-1 rounded text-slate-600 dark:text-slate-300 hover:text-excel-700 dark:hover:text-emerald-400 hover:bg-slate-100 dark:hover:bg-slate-800"
        >
          <FunctionSquare className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Formula Input */}
      <div className="relative flex-1 h-full">
        <input
          ref={inputRef}
          type="text"
          value={formulaValue}
          readOnly={readOnly}
          onFocus={() => {
            onFocusFormula();
            setShowSuggestions(true);
          }}
          onBlur={() => setTimeout(() => setShowSuggestions(false), 160)}
          onChange={(e) => {
            onFormulaChange(e.target.value);
            setShowSuggestions(true);
            setActiveSuggIdx(0);
          }}
          onKeyDown={(e) => {
            if (suggestions.length > 0 && showSuggestions) {
              if (e.key === 'ArrowDown') {
                e.preventDefault();
                setActiveSuggIdx((i) => (i + 1) % suggestions.length);
                return;
              }
              if (e.key === 'ArrowUp') {
                e.preventDefault();
                setActiveSuggIdx((i) => (i - 1 + suggestions.length) % suggestions.length);
                return;
              }
              if (e.key === 'Tab') {
                e.preventDefault();
                applySuggestion(suggestions[activeSuggIdx].name);
                return;
              }
            }
            if (e.key === 'Enter') {
              e.preventDefault();
              setShowSuggestions(false);
              onFormulaCommit();
            } else if (e.key === 'Escape') {
              e.preventDefault();
              setShowSuggestions(false);
              onFormulaCancel();
            }
          }}
          placeholder={readOnly ? 'Sheet is protected' : 'Enter value or formula (e.g. =SUM(A1:A10))'}
          className="w-full h-full px-3 font-mono text-xs bg-transparent text-slate-900 dark:text-slate-100 placeholder:text-slate-400 focus:outline-none focus:bg-emerald-50/30 dark:focus:bg-slate-800/40"
        />

        {/* Formula autocomplete dropdown */}
        {suggestions.length > 0 && showSuggestions && (
          <div className="absolute left-0 top-full mt-0.5 w-full max-w-md bg-white dark:bg-slate-900 border border-slate-200 dark:border-slate-700 rounded-md shadow-lg z-50 overflow-hidden">
            {suggestions.map((s, idx) => (
              <button
                key={s.name}
                type="button"
                onMouseDown={(e) => {
                  e.preventDefault();
                  applySuggestion(s.name);
                }}
                className={`w-full text-left px-3 py-2 flex flex-col border-b last:border-b-0 border-slate-100 dark:border-slate-800 ${
                  idx === activeSuggIdx
                    ? 'bg-excel-50 dark:bg-emerald-950/60'
                    : 'hover:bg-slate-50 dark:hover:bg-slate-800'
                }`}
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="font-mono font-semibold text-xs text-excel-700 dark:text-emerald-400">
                    {s.signature}
                  </span>
                  <span className="text-[10px] text-slate-400 shrink-0">{s.category}</span>
                </div>
                <span className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5">
                  {s.description}
                </span>
              </button>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
