import { normalizeTai } from './taiwanGeo';

export const COUNTY_EDU_DOMAINS: Record<string, string[]> = {
  臺北市: ['tp.edu.tw'],
  新北市: ['ntpc.edu.tw', 'apps.ntpc.edu.tw'],
  桃園市: ['tyc.edu.tw'],
  臺中市: ['tc.edu.tw', 'st.tc.edu.tw'],
  臺南市: ['tn.edu.tw'],
  高雄市: ['kh.edu.tw', 'kcg.gov.tw'],
  基隆市: ['kl.edu.tw'],
  新竹市: ['hc.edu.tw'],
  新竹縣: ['hcc.edu.tw'],
  苗栗縣: ['mlc.edu.tw'],
  彰化縣: ['chc.edu.tw'],
  南投縣: ['ntct.edu.tw'],
  雲林縣: ['ylc.edu.tw'],
  嘉義市: ['cy.edu.tw'],
  嘉義縣: ['cyc.edu.tw'],
  屏東縣: ['ptc.edu.tw'],
  宜蘭縣: ['ilc.edu.tw'],
  花蓮縣: ['hlc.edu.tw'],
  臺東縣: ['ttct.edu.tw'],
  澎湖縣: ['phc.edu.tw'],
  金門縣: ['km.edu.tw'],
  連江縣: ['matsu.edu.tw'],
};

export const TRUSTED_PUBLIC_DOMAINS: string[] = [
  'gmail.com',
  'yahoo.com.tw',
  'yahoo.com',
  'hotmail.com',
  'outlook.com',
  'live.com',
  'icloud.com',
  'me.com',
  'msa.hinet.net',
  'pchome.com.tw',
  'seed.net.tw',
  'mail.edu.tw',
];

export const KNOWN_TYPO_DOMAINS: Record<string, string> = {
  'gamil.com': 'gmail.com',
  'gmial.com': 'gmail.com',
  'gmal.com': 'gmail.com',
  'gmail.con': 'gmail.com',
  'gmail.cm': 'gmail.com',
  'gmail.co': 'gmail.com',
  'gmail.com.tw': 'gmail.com',
  'yaho.com.tw': 'yahoo.com.tw',
  'yahoo.con.tw': 'yahoo.com.tw',
  'yahoo.com.te': 'yahoo.com.tw',
  'yahoo.cm.tw': 'yahoo.com.tw',
  'hotmial.com': 'hotmail.com',
  'hotmail.con': 'hotmail.com',
  'outlok.com': 'outlook.com',
  'outlook.con': 'outlook.com',
  'iclod.com': 'icloud.com',
  'msa.hinet.ne': 'msa.hinet.net',
};

const ALL_COUNTY_SUFFIXES: { county: string; domain: string }[] = Object.entries(
  COUNTY_EDU_DOMAINS
).flatMap(([county, domains]) => domains.map((domain) => ({ county, domain })));

const TRUSTED_PUBLIC_SET = new Set(TRUSTED_PUBLIC_DOMAINS);

function levenshtein(a: string, b: string): number {
  const m = a.length;
  const n = b.length;
  const dp: number[][] = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0) as number[]);
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return dp[m][n];
}

export type EmailDomainAnalysis =
  | { status: 'typo'; domain: string; suggestedDomain: string; reason: string }
  | { status: 'county_mismatch'; domain: string; matchedCounty: string; expectedCounty: string }
  | { status: 'trusted_edu'; domain: string; matchedCounty?: string }
  | { status: 'trusted_public'; domain: string }
  | { status: 'uncommon'; domain: string };

export function analyzeEmailDomain(email: string, expectedCounty?: string): EmailDomainAnalysis {
  const atIdx = email.lastIndexOf('@');
  const domain = (atIdx >= 0 ? email.slice(atIdx + 1) : email).trim().toLowerCase();

  // 1. Known typo domains
  const knownSuggested = KNOWN_TYPO_DOMAINS[domain];
  if (knownSuggested) {
    return {
      status: 'typo',
      domain,
      suggestedDomain: knownSuggested,
      reason: `常見網域拼字錯誤（疑似應為 @${knownSuggested}）`,
    };
  }

  // 2. Taiwan edu/gov TLD typos: missing .tw or mistyped .edu.te / .edu.wt / trailing dot
  if (/\.edu\.?$/.test(domain)) {
    const candidate = `${domain.replace(/\.+$/, '')}.tw`;
    return {
      status: 'typo',
      domain,
      suggestedDomain: candidate,
      reason: `教育網域疑漏填「.tw」（應為 @${candidate}）`,
    };
  }
  if (/\.edu\.(te|wt|tw\.)$/.test(domain)) {
    const candidate = domain.replace(/\.edu\.(te|wt|tw\.)$/, '.edu.tw');
    return {
      status: 'typo',
      domain,
      suggestedDomain: candidate,
      reason: `教育網域結尾拼字錯誤（應為 @${candidate}）`,
    };
  }

  // 3. Trusted public domains exact or 1-char typo
  if (TRUSTED_PUBLIC_SET.has(domain)) {
    return { status: 'trusted_public', domain };
  }

  if (!domain.endsWith('.edu.tw') && !domain.endsWith('.gov.tw') && domain.length >= 6) {
    for (const trusted of TRUSTED_PUBLIC_DOMAINS) {
      if (levenshtein(domain, trusted) === 1) {
        return {
          status: 'typo',
          domain,
          suggestedDomain: trusted,
          reason: `網域與常見信箱「@${trusted}」僅差 1 字元，疑似拼字錯誤`,
        };
      }
    }
  }

  // 4. Taiwan .edu.tw / .gov.tw domains
  if (domain.endsWith('.edu.tw') || domain.endsWith('.gov.tw')) {
    let matchedCounty: string | undefined;
    // Prefer longest domain match (e.g. st.tc.edu.tw before tc.edu.tw)
    const sortedMatches = ALL_COUNTY_SUFFIXES.filter(
      (entry) => domain === entry.domain || domain.endsWith(`.${entry.domain}`)
    ).sort((a, b) => b.domain.length - a.domain.length);

    if (sortedMatches.length > 0) {
      matchedCounty = sortedMatches[0].county;
    }

    if (expectedCounty && matchedCounty) {
      const expNorm = normalizeTai(expectedCounty);
      if (expNorm !== matchedCounty) {
        return {
          status: 'county_mismatch',
          domain,
          matchedCounty,
          expectedCounty: expNorm,
        };
      }
    }

    return { status: 'trusted_edu', domain, matchedCounty };
  }

  return { status: 'uncommon', domain };
}
