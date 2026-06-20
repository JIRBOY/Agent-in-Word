import { useState, useCallback } from 'react';
import { getDocumentContent, executeDocCommands, formatSnapshotForPrompt } from '../services/document';
import type { DocumentSnapshot, DocCommand } from '../../types';

/**
 * 文档操作 Hook
 * 封装文档读取、指令执行等操作
 */
export function useDocument() {
  const [snapshot, setSnapshot] = useState<DocumentSnapshot | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const fetchDocument = useCallback(async (): Promise<DocumentSnapshot | null> => {
    setLoading(true);
    setError(null);
    try {
      const s = await getDocumentContent();
      setSnapshot(s);
      return s;
    } catch (err: any) {
      setError(err.message || '读取文档失败');
      return null;
    } finally {
      setLoading(false);
    }
  }, []);

  const applyCommands = useCallback(async (commands: DocCommand[]): Promise<boolean> => {
    setLoading(true);
    setError(null);
    try {
      await executeDocCommands(commands);
      // 执行后刷新文档快照
      await fetchDocument();
      return true;
    } catch (err: any) {
      setError(err.message || '执行指令失败');
      return false;
    } finally {
      setLoading(false);
    }
  }, [fetchDocument]);

  const getPromptContext = useCallback(async (): Promise<string> => {
    const s = snapshot || (await fetchDocument());
    if (!s) return '';
    return formatSnapshotForPrompt(s);
  }, [snapshot, fetchDocument]);

  return {
    snapshot,
    loading,
    error,
    fetchDocument,
    applyCommands,
    getPromptContext,
  };
}
