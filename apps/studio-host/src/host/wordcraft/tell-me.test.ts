import { describe, expect, it } from 'vitest';
import {
  keywordsForCommand,
  loadRecentTellMeIds,
  rankTellMeMatches,
  recordRecentTellMeId,
  type TellMeEntry,
} from './tell-me-model';

describe('Tell Me Command Ranking Model', () => {
  const entries: TellMeEntry[] = [
    {
      id: 'tools:word-count',
      label: '문서 통계',
      category: 'tools',
      keywords: keywordsForCommand('tools:word-count', '문서 통계'),
    },
    {
      id: 'table:create',
      label: '표 만들기',
      category: 'table',
      keywords: keywordsForCommand('table:create', '표 만들기'),
    },
    {
      id: 'view:headings-panel',
      label: '제목 개요',
      category: 'view',
      keywords: keywordsForCommand('view:headings-panel', '제목 개요'),
    },
    {
      id: 'tools:read-aloud',
      label: '소리 내어 읽기',
      category: 'tools',
      keywords: keywordsForCommand('tools:read-aloud', '소리 내어 읽기'),
    },
  ];

  it('ranks label prefix matches ahead of substring and keyword matches', () => {
    const byKoPrefix = rankTellMeMatches('표', entries);
    expect(byKoPrefix[0].id).toBe('table:create');

    const byEnSynonym = rankTellMeMatches('word count', entries);
    expect(byEnSynonym[0].id).toBe('tools:word-count');

    const byKorSynonym = rankTellMeMatches('목차', entries);
    expect(byKorSynonym[0].id).toBe('view:headings-panel');

    const byTts = rankTellMeMatches('tts', entries);
    expect(byTts[0].id).toBe('tools:read-aloud');
  });

  it('handles recently-used persistence safely even without localStorage', () => {
    const updated = recordRecentTellMeId('tools:word-count');
    expect(updated[0]).toBe('tools:word-count');
    expect(Array.isArray(loadRecentTellMeIds())).toBe(true);
  });
});
