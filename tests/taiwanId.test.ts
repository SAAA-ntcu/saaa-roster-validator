import { describe, expect, it } from 'vitest';
import { validateTaiwanId } from '../src/core/taiwanId';

describe('validateTaiwanId', () => {
  it('validates valid Taiwan national IDs and extracts gender', () => {
    const male = validateTaiwanId('A123456789');
    expect(male.valid).toBe(true);
    expect(male.kind).toBe('national_id');
    expect(male.gender).toBe('1');

    const female = validateTaiwanId('A223456781');
    expect(female.valid).toBe(true);
    expect(female.kind).toBe('national_id');
    expect(female.gender).toBe('2');
  });

  it('validates new ARC (8/9) and old ARC (A-D) for foreign/Mainland/HK/Macau/NWOHR residents', () => {
    // New ARC: A800000014 (male: 1+64+1+4=70) and A900000016 (female: 1+72+1+6=80)
    const newArcMale = validateTaiwanId('A800000014');
    expect(newArcMale.valid).toBe(true);
    expect(newArcMale.kind).toBe('new_arc');
    expect(newArcMale.gender).toBe('1');

    const newArcFemale = validateTaiwanId('A900000016');
    expect(newArcFemale.valid).toBe(true);
    expect(newArcFemale.kind).toBe('new_arc');
    expect(newArcFemale.gender).toBe('2');

    // Old ARC: AC00000012 (male C: 1+16+1+2=20) and AD00000014 (female D: 1+24+1+4=30)
    const oldArcMale = validateTaiwanId('AC00000012');
    expect(oldArcMale.valid).toBe(true);
    expect(oldArcMale.kind).toBe('old_arc');
    expect(oldArcMale.gender).toBe('1');

    const oldArcFemale = validateTaiwanId('AD00000014');
    expect(oldArcFemale.valid).toBe(true);
    expect(oldArcFemale.kind).toBe('old_arc');
    expect(oldArcFemale.gender).toBe('2');
  });

  it('classifies foreign passport-like numbers separately from malformed Taiwan IDs', () => {
    const passport = validateTaiwanId('P1234567');
    expect(passport.valid).toBe(false);
    expect(passport.kind).toBe('passport_like');

    expect(validateTaiwanId('A123456788').valid).toBe(false);
    expect(validateTaiwanId('A123456788').kind).toBe('invalid');
    expect(validateTaiwanId('a123456789').kind).toBe('invalid');
  });
});
