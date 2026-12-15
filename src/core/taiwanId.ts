const LETTER_CODE_MAP: Record<string, number> = {
  A: 10, B: 11, C: 12, D: 13, E: 14, F: 15, G: 16, H: 17, I: 34,
  J: 18, K: 19, L: 20, M: 21, N: 22, O: 35, P: 23, Q: 24, R: 25,
  S: 26, T: 27, U: 28, V: 29, W: 32, X: 30, Y: 31, Z: 33,
};

const WEIGHTS = [1, 9, 8, 7, 6, 5, 4, 3, 2, 1, 1] as const;

export interface TaiwanIdValidation {
  valid: boolean;
  kind: 'national_id' | 'new_arc' | 'old_arc' | 'passport_like' | 'invalid';
  gender: '1' | '2' | null;
  reason?: string;
}

export function validateTaiwanId(rawId: string): TaiwanIdValidation {
  const id = rawId.trim();
  if (!id) {
    return { valid: false, kind: 'invalid', gender: null, reason: '身分證字號為空' };
  }

  const isNational = /^[A-Z][12]\d{8}$/.test(id);
  const isNewArc = /^[A-Z][89]\d{8}$/.test(id);
  const isOldArc = /^[A-Z][A-D]\d{8}$/.test(id);

  if (!isNational && !isNewArc && !isOldArc) {
    // Check if it looks like a foreign passport number (6-12 uppercase alphanumeric with both letters and digits)
    if (
      /^[A-Z0-9]{6,12}$/.test(id) &&
      /[A-Z]/.test(id) &&
      /\d/.test(id) &&
      !/^[A-Z][1289A-D]\d{8}$/.test(id)
    ) {
      return {
        valid: false,
        kind: 'passport_like',
        gender: null,
        reason: '非臺灣身分證或新舊式居留證格式，疑似外籍生護照號碼',
      };
    }

    return {
      valid: false,
      kind: 'invalid',
      gender: null,
      reason: '格式不符（應為國民身分證、新式居留證 8/9 或舊式居留證 A–D 共10碼）',
    };
  }

  const firstCode = LETTER_CODE_MAP[id[0]];
  if (firstCode === undefined) {
    return { valid: false, kind: 'invalid', gender: null, reason: '首碼英文字母無效' };
  }

  const d1 = Math.floor(firstCode / 10);
  const d2 = firstCode % 10;

  let secondDigit: number;
  let gender: '1' | '2';
  let kind: TaiwanIdValidation['kind'];

  if (isNational) {
    kind = 'national_id';
    secondDigit = Number(id[1]);
    gender = id[1] === '1' ? '1' : '2';
  } else if (isNewArc) {
    kind = 'new_arc';
    secondDigit = Number(id[1]);
    gender = id[1] === '8' ? '1' : '2';
  } else {
    kind = 'old_arc';
    const secondCode = LETTER_CODE_MAP[id[1]];
    secondDigit = secondCode % 10;
    gender = id[1] === 'A' || id[1] === 'C' ? '1' : '2';
  }

  const digits = [d1, d2, secondDigit, ...id.slice(2).split('').map(Number)];
  const sum = digits.reduce((acc, digit, idx) => acc + digit * WEIGHTS[idx], 0);

  if (sum % 10 !== 0) {
    return {
      valid: false,
      kind: 'invalid',
      gender,
      reason: '檢核碼驗證失敗（可能打字錯誤或少碼/錯碼）',
    };
  }

  return { valid: true, kind, gender };
}
