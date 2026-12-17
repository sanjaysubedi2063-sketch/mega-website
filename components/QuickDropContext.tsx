'use client';

import { createContext, useCallback, useContext, useRef, type ReactNode } from 'react';

interface StagedTransfer {
  targetPath: string;
  files: File[];
}

interface QuickDropContextValue {
  stageFiles: (targetPath: string, files: File[]) => void;
  consumeStagedFiles: (pathname: string) => File[] | null;
}

const QuickDropContext = createContext<QuickDropContextValue | null>(null);

export function QuickDropProvider({ children }: { children: ReactNode }) {
  const stagedRef = useRef<StagedTransfer | null>(null);

  const stageFiles = useCallback((targetPath: string, files: File[]) => {
    if (!files.length) return;
    stagedRef.current = { targetPath, files };
  }, []);

  const consumeStagedFiles = useCallback((pathname: string): File[] | null => {
    const current = stagedRef.current;
    if (!current) return null;
    const normalizedCurrent = pathname.replace(/\/+$/, '') || '/';
    const normalizedTarget = current.targetPath.replace(/\/+$/, '') || '/';
    if (normalizedCurrent !== normalizedTarget) return null;
    stagedRef.current = null;
    return current.files;
  }, []);

  return (
    <QuickDropContext.Provider value={{ stageFiles, consumeStagedFiles }}>
      {children}
    </QuickDropContext.Provider>
  );
}

export function useQuickDrop(): QuickDropContextValue {
  const ctx = useContext(QuickDropContext);
  if (!ctx) {
    return {
      stageFiles: () => {},
      consumeStagedFiles: () => null,
    };
  }
  return ctx;
}