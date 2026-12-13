/* ==========================================================================
   오피스 문서 에이전트 · tokens.js
   세 내보내기(DOCX·PPTX·XLSX)가 공유하는 디자인 토큰.
   색·폰트·활자 크기·여백을 여기서만 바꾼다.
   ========================================================================== */
(function (global) {
  'use strict';
  global.DesignTokens = {
    font: {
      ko: '맑은 고딕',
      latin: '맑은 고딕',
      number: '맑은 고딕'
    },
    color: {
      ink: '1A1A1A',
      body: '2B3038',
      muted: '5B6470',
      line: 'E3E6EA',
      lineStrong: 'C9D0D9',
      bg: 'FFFFFF',
      paper: 'FAFAF9',
      accent: '123B6D',
      accentMid: '3C6DA6',
      accentSoft: 'EDF1F7',
      zebra: 'F7F8FA',
      warn: '8A5A00',
      ok: '1E6B4F'
    },
    docx: {
      pageW: 11906, pageH: 16838,       /* A4 twips */
      marginV: 1417, marginH: 1247,     /* 상하 25mm, 좌우 22mm */
      body: 10.5, caption: 9, h1: 20, h2: 12.5, small: 9, tiny: 8
    },
    pptx: {
      title: 20, sectionTitle: 32, body: 16, caption: 9, small: 8.5, tiny: 7.5
    },
    xlsx: {
      body: 10, header: 10, title: 15, note: 9
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);
