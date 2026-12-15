import { describe, expect, it } from 'vitest';
import { analyzeEmailDomain } from '../src/shared/taiwanEmailDomains';

describe('analyzeEmailDomain', () => {
  it('recognizes Taiwan county edu/gov domains and trusted public domains', () => {
    const tcStudent = analyzeEmailDomain('admin@st.tc.edu.tw', '臺中市');
    expect(tcStudent.status).toBe('trusted_edu');
    if (tcStudent.status === 'trusted_edu') {
      expect(tcStudent.matchedCounty).toBe('臺中市');
    }

    const ntcu = analyzeEmailDomain('saaa@mail.ntcu.edu.tw');
    expect(ntcu.status).toBe('trusted_edu');

    const ntpc = analyzeEmailDomain('teacher@apps.ntpc.edu.tw', '新北市');
    expect(ntpc.status).toBe('trusted_edu');

    const chc = analyzeEmailDomain('chief@chc.edu.tw', '彰化縣');
    expect(chc.status).toBe('trusted_edu');

    expect(analyzeEmailDomain('user@gmail.com').status).toBe('trusted_public');
    expect(analyzeEmailDomain('user@yahoo.com.tw').status).toBe('trusted_public');
  });

  it('detects common typo domains and missing .tw in edu domains', () => {
    const gamil = analyzeEmailDomain('test@gamil.com');
    expect(gamil.status).toBe('typo');
    if (gamil.status === 'typo') {
      expect(gamil.suggestedDomain).toBe('gmail.com');
    }

    const yaho = analyzeEmailDomain('test@yahoo.con.tw');
    expect(yaho.status).toBe('typo');
    if (yaho.status === 'typo') {
      expect(yaho.suggestedDomain).toBe('yahoo.com.tw');
    }

    const eduTypo = analyzeEmailDomain('test@st.tc.edu.te');
    expect(eduTypo.status).toBe('typo');
    if (eduTypo.status === 'typo') {
      expect(eduTypo.suggestedDomain).toBe('st.tc.edu.tw');
    }

    const missingTw = analyzeEmailDomain('test@tc.edu');
    expect(missingTw.status).toBe('typo');
    if (missingTw.status === 'typo') {
      expect(missingTw.suggestedDomain).toBe('tc.edu.tw');
    }
  });

  it('detects county mismatch for county edu domains and flags uncommon domains', () => {
    const mismatch = analyzeEmailDomain('admin@st.tc.edu.tw', '彰化縣');
    expect(mismatch.status).toBe('county_mismatch');
    if (mismatch.status === 'county_mismatch') {
      expect(mismatch.matchedCounty).toBe('臺中市');
      expect(mismatch.expectedCounty).toBe('彰化縣');
    }

    const uncommon = analyzeEmailDomain('admin@random-unknown-xyz.org');
    expect(uncommon.status).toBe('uncommon');
  });
});
