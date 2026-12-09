/**
 * BHI Rate Scraper
 * Logs into hotels.bestholidaysinitaly.com, runs year-long rate searches
 * per destination/hotel batch, downloads XLS files and uploads to Google Drive.
 *
 * Environment variables required:
 *   BHI_USERNAME        — portal login username
 *   BHI_PASSWORD        — portal login password
 *   GOOGLE_CREDENTIALS  — Google service account JSON (stringified)
 *   PORT                — HTTP port for the trigger endpoint (Railway sets this)
 */

const { chromium } = require('playwright');
const { google } = require('googleapis');
const fs = require('fs');
const path = require('path');
const express = require('express');
const { buildPackageProposal } = require('./package-proposal');
const { buildStopSaleReport }  = require('./stop-sale');

// ─── Run log reporting → portal worker → Supabase scraper_runs ────────────────
// Each /run, /proposal, /stopsale request may carry ?run_id=<uuid>. Console output produced
// while handling it (tracked via AsyncLocalStorage) is batched and POSTed to the worker.
const { AsyncLocalStorage } = require('async_hooks');
const runLogStore = new AsyncLocalStorage();
const LOG_URL = process.env.SCRAPER_LOG_URL;        // e.g. https://<worker>/scraper-log
const LOG_SECRET = process.env.SCRAPER_LOG_SECRET;

async function postRunLog(ctx, extra = {}) {
  if (!LOG_URL || !LOG_SECRET) return;
  const lines = ctx.buf.splice(0, ctx.buf.length);
  if (!lines.length && !extra.status && !extra.summary) return;
  try {
    await fetch(LOG_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', 'x-scraper-secret': LOG_SECRET },
      body: JSON.stringify({ run_id: ctx.id, lines, ...extra }),
    });
  } catch (_) { ctx.buf.unshift(...lines); }
}

for (const [fn, level] of [['log', 'info'], ['warn', 'info'], ['error', 'error']]) {
  const orig = console[fn].bind(console);
  console[fn] = (...args) => {
    orig(...args);
    const ctx = runLogStore.getStore();
    if (!ctx) return;
    const msg = args.map(a => typeof a === 'string' ? a : (a && a.stack) || JSON.stringify(a)).join(' ').replace(/\x1b\[[0-9;]*m/g, '').trim();
    if (!msg) return;
    if (ctx.buf.length < 2000) ctx.buf.push({ t: new Date().toISOString(), level, msg: msg.slice(0, 600) });
    if (level === 'error') ctx.hadError = true;
  };
}

/** Run fn with log capture for runId (no-op wrapper if runId is missing/invalid). */
function withRunLog(runId, fn) {
  if (!/^[0-9a-f-]{36}$/i.test(runId || '')) return Promise.resolve().then(fn).catch(e => console.error(`Fatal: ${e.message}`));
  const ctx = { id: runId, buf: [], hadError: false };
  return runLogStore.run(ctx, async () => {
    const timer = setInterval(() => postRunLog(ctx), 10000);
    postRunLog(ctx, { status: 'running' });
    try {
      const out = await fn();
      clearInterval(timer);
      await postRunLog(ctx, { status: ctx.hadError ? 'failed' : 'success' });
      return out;
    } catch (err) {
      clearInterval(timer);
      console.error(`Fatal: ${err.message}`);
      await postRunLog(ctx, { status: 'failed' });
    }
  });
}

// ─── Configuration ──────────────────────────────────────────────────────────

const BASE_URL = 'https://hotels.bestholidaysinitaly.com';
const DOWNLOAD_DIR = path.join(__dirname, 'downloads');

// Google Drive folder IDs — fill these in after creating the folders in Drive
// or run `node setup-drive.js` to create them automatically.
const DRIVE_FOLDERS = {
  laghi:                process.env.DRIVE_FOLDER_LAGHI                || '',
  italissimo_italian_lakes_3: process.env.DRIVE_FOLDER_LAGHI_ITALISSIMO_3S || '',
  toscana:              process.env.DRIVE_FOLDER_TOSCANA              || '',
  sardegna:             process.env.DRIVE_FOLDER_SARDEGNA             || '',
  liguria:              process.env.DRIVE_FOLDER_LIGURIA              || '',
  puglia:               process.env.DRIVE_FOLDER_PUGLIA               || '',
  puglia_5s:            process.env.DRIVE_FOLDER_PUGLIA_5S            || '',
};

// VP 2027 output folder IDs (proposal sheets + stop sale reports land here)
const VP_FOLDERS = {
  laghi:    process.env.VP_2027_FOLDER_LAGHI    || '1KQNpmHcVW0nTbcztgUophIM100PvlLL1',
  toscana:  process.env.VP_2027_FOLDER_TOSCANA  || '10b7Ke_7sGLz0yjTScOtrQzGm2_iscaRh',
  sardegna: process.env.VP_2027_FOLDER_SARDEGNA || '1xvAkRemu8x0ecTGPwWMPJPGhZT6KWfUV',
  liguria:  process.env.VP_2027_FOLDER_LIGURIA  || '1BRuvBcK_uvDtl-gRPL4pAn7h7gKJYAqS',
  puglia:    process.env.VP_2027_FOLDER_PUGLIA    || '1j9DattVahukeWPNvUB1C3DyGpHdG591j',
  puglia_5s: process.env.VP_2027_FOLDER_PUGLIA_5S || '1tcF_wXrUP8MaKU_4efFlD4x6QinUsqf2',
  // Italissimo Italian Lakes — separate proposal folder (reuses laghi 4★ hotel pool for 4★)
  italissimo_italian_lakes_4: process.env.VP_2027_FOLDER_ITALISSIMO_4 || process.env.VP_2027_FOLDER_LAGHI || '1KQNpmHcVW0nTbcztgUophIM100PvlLL1',
  italissimo_italian_lakes_3: process.env.VP_2027_FOLDER_ITALISSIMO_3 || process.env.VP_2027_FOLDER_LAGHI || '1KQNpmHcVW0nTbcztgUophIM100PvlLL1',
};

// Source spreadsheet IDs used by the proposal builder (populated after each scrape)
const PROPOSAL_SS_IDS = {
  laghi: [
    '1QT9lNez2q8gDBN_XbLw4X666lGhvE_W0z0a1DKoaF0s',  // search_236 Como
    '1kmfhfwYbYPrIz4g74W4LGrwvd3m3ouCJcB-UUvxrqbU',  // search_237 Maggiore
    '1DtFDRZUNPFYcOnfDh3CEzXKVU5tk2cpUy2A8AAVdOBA',  // search_240 Garda
  ],
  // For other destinations the XLS files in Drive are the source — IDs added post-scrape
  toscana: [
    '1bEN_Sh3rKd78EBWdcfZqec5JqToKowU5',  // firenze_fiesole_impruneta 2026-11-12
    '19UHyyNxp2M5QwbGOgJzi2UU1OGG3lkXv',  // arezzo_chianciano_terme_lucca 2026-11-12
    '13xhqbz20Jwc_jtSy9Re17EM4M8sf5XlL',  // asciano_siena 2026-11-12
    '1dA2Ez8vnETyZlIQbBKVX6CnNyIPuNv4i',  // reggello_rignano_sull_arno 2026-11-12
    '1DfoIuXY76F2jlDGbh0RU2NbA52qAKAL5',  // val_di_cecina_montecatini_terme 2026-11-12
    '1FoSwCw8e0-IjpOHgJD9LGDS5JJeNyriQ',  // volterra 2026-11-12
  ],
  sardegna: [
    '1BjdXGjDGaMWoiH4p5Cm0oXxX5sw6cPkC',
    '1nl6jGtRSTcjVv75x9SAk-MRvruHpeZxQ',
    '1bMoYG5K2jHwTlT5GHY9hFI-fT8DIGGBU',
    '1dDyPwIeOwnHObDSit8lI4MEbSiGfqtHf',
    '18OtJvCnxawDkmFW94i2oyRelrCjyG0Dl',
    '1TzmTH8PKzJ8JQTNnhbblfaBAulPhBEd1',
    '1bzISGIJAHVrXCDFQmG7GBAG2MW2ZibMt',
    '19OMq93du3D3PZUOmzmTpyZW-6d1V81sv',
    '18zKauGAcckDAqKQ4MYF3PiWZ-4iCELri',
    '1B_TWeI80LrGUy9TM1TGkX51svHAeN9tm',
    '16h3XOjiT6l3bgQggBNwRE1fMWRiY6Lxe',
    '18aCFRJgqG_moh1S_BqZibwHRNtglFL-Q',
    '10GUUQR57dbCjx5AgMICT00w31FtORJ7Z',
    '1HPmTZJ5kIujWyG9gRfZOEFiSUpTvl-LH',
    '1r5qyPcM5i-bfEnd4yeiFZ6OuwECAoUq9',
    '1W1a9V4HEc2WiaGa_6puoLtEQJy65ycbY',
    '1gta8c7bV3IqK8K9LwDqfIxOx-CqNQF4s',
    '1aq_7zznj_kAq7rjZV3WSwr7OEPbMEa08',
    '1OjqictVznbV-6HuSVRPE4hGwTtirl4MT',
    '1zBmVeYbmvH8WyB3tmM7-E8JDsFOvlnAq',
    '110R4HX2ozkBUMvto-__vgIM8s7eVs8Ap',
    '17eKODL_PD38pcN1BOaPMWPQwMLaQEvue',
    '1sqcXBZ0QIBVIkNeGaLLVtSQxV6kQUzKO',
    '1Z41vTdEZ-xLK7Ra5OfFQiM-YB4awpPbq',
    '1H2GBQQgpxZm4FteCPvf1IRPJUQcZdIcF',
    '12fV11v4SovKslJGCS6tZxMPCEJneJejU',
    '1kF3OzIh6-ez6iBU6By6WeWd6kuYcKfit',
    '1lEjlop2pmAXswXO5F96p_JMKZuyYEq_t',
    '1eKEg5iO0X_PmuWlzHQQEBmx8rvop14xi',
    '14HtHs6RblYhsp-t66fRWHI3qYNse8iui',
    '1odPhQp0fuT8Me5iBBj95famdGJOYzHyb',
    '1b8Tp8XshyeU_iAFXvTtKrBPFKPlx9fDn',
    '1vZqLuVdWCOcUFKXpA_Re7Ofs6Np9tlfw',
    '1kZ7a3h2S_MKMwRCOn4I1XW904Ztk--ja',
    '19gfIOM_q0idUpCPn1Cwe1PFYfUZjxT-X',
    '1DzZJArUv42Y2-mvUv2DLe3l2U0d3lwW1',
    '11ZOFXFwYRMJlR5l2xZpmihmn40NG4QuX',
    '1v6TOOJTYsqd_yaY_WHtl5pKrpL1FeoMZ',
    '1KZjXqNP7sER4SmJVQr6-1zp4X-9fyszZ',
    '1p7a3ZwmQHh_shzQ1gC3_R3ovnIX86th9',
    '15tlXXL1SqoN7no83-luZUKUiq6NAImRC',
    '1iqvG7u7stlGH-5r3eYtt5Hnqz-4Zm2Xj',
    '16mF5aq71mOka4vbYe5YNtgKRTTlfSBYb',
    '1Vltb7ykAxGiKx9xj1h8cu8EeKoP16LPW',
    '1DE01fuZFUN9nXSJGijdrPMCrjpD-smZb',
    '1dNyDiCRtxaXmlEDShRa5CmIt1VAKydvu',
    '1CdOCzGbJG2qUBMbLIPoN82w387EQqCJd',
    '12CstZxT6N1RcWEiQILr19GaPLjUCaqQ5',
    '1FD4-0kioReJVYXCTVHI-v9_GiRpt3XhL',
    '1NIFdqKRmYP2MIXRhMpPpYBTF1g5N2l8d',
    '1SML_d7h8ZXLmA5EuJQFY0dS7R00IVIAp',
    '1ZqhGVXtgXJDX83vJxFo1SVAbrOfHAgoS',
    '1VxlRO_tePfAT6IJO5N7Uvp4autgzV8x9',
    '1f9bWjXnmhWOlOPjDneFKNNG2BySlp_cB',
    '1EIBQoOQGoApU5YrtzR0BKQKuPsXf19Ua',
    '1lorYtb4OEOIOotwrY0Hzk5XDweGn6D8o',
    '1mqausZxorMU1o3ddtvZkX34Kx4RQmz7T',
    '1vckiJIyld6sZONQj96GHmEpO0U_DgHSb',
    '10guHqtn-x8I_sWzDCtfxFuFzmhIlaX7o',
    '1WQQYDPQJCH7DNYvpHvZDPFsDKvexrxIY',
    '1B7LFpVbJgGNySegZnhGBEvhSZLd7iKXP',
    '1s79WJtqfBsRsJEVn8yCqWl0xB02YFmdA',
    '168UeebtofhthAOqTVLiGH-ewcRaqNBfP',
    '1d_QL4V5IdUivPaySDZ6Uz6w2MJzlh-_-',
    '1xHhqeQ5TSLmBVBbRnYEEPZpMwXlJ2eTn',
    '17TwCRCAN92xgr7O8gfrTqpKCgsRS3rtn',
    '11mC4u6YL7DoAnmjWo8mYSIziNOdUnMff',
    '1AzPoorXnyXizJecp03oXeK1qKJhlDtZ8',
    '1jyz1w-0PsW5zkHUX9VRZ7dYui9VPa8h_',
    '1LlUiMoh_OhLjDzOvEUk7oe3JWICvYP_0',
    '1KAQq98h-Neavbl2NWIiLTwsL9_9-7vPu',
    '1mj755zgqJMUkf64IUx9u75Re30GgonXi',
    '1SRv3hryvNmUAW4JL8mk9pSyHNQmAe1dy',
    '16dChUyFI3CaS9ELyJSnTs22JCpqWXpDM',
    '1FZHS-McLtcKtVRQv1t3SNVPOPNZ_8Owz',
    '10N6Tmr5v3kEJwhzi5LOUUhSq89vbMKGc',
    '1C9c1g3wImlx8oxJEPqhtynenSLtomKaB',
    '1gab8q9Y4kJ4a_ebOZtmgX2p-JsDRTlMC',
  ],
  liguria: [
    '1_n4BuLjMm3dH3YOGe4jzGlwuWVLwL4Yz',
    '16MrxhGYZEV4HqD9Vqkt62ygsxUTs4mU1',
    '1gLXiz0csWzdPxhdhjDMABlip-9YUA83V',
    '1s4nx4UhOP79KXkhRnIpElL-Fwz6FWjaE',
    '1VxLI4BM-QIRoedwsHZBehS__WxGZ32xx',
    '12rk_JUEsaTfWejyAfSegnTPSKC44KDgc',
    '14-D-dVPoRmwnezB8qWNc7GjkxgsXx2_w',
    '1JWQeYtwIViNZoSvbW_7-3FDWi2wWgtD3',
    '1pUoa7BhUYjegbvU1J3dSZlwtxHPQgaK4',
    '1etROfBIPLu2sH0dRH278zPYRuRwqdr8T',
    '1fsopmQHT1NbHRWKi1lt3WUQf1PhBcUpa',
    '1sL2VFKqdh4gVgciJ2lstvEOt7NJBcnnz',
    '1lY1vo4IWs5Dvp9QhY2wkl4EmJi0LpNvM',
    '1ClOzil_VRNBDwtoo9vUPsyBFsxKNgxEF',
    '18PnG25LnGLYoPJhj_mYgovcBC7J71ZAD',
    '1S2OyPFldCyfu8pohMtZ4MsxSnMOwHW6O',
    '1l_dmo_78w2p7HmAs6OS5t-RI06-Rs4Dx',
    '1FtVKdN36eqa-fW6dH3LUUw39rLPPq07I',
    '1zFm42Z7Syu-JlpUx9425js_xjDrE8syQ',
    '1vvLcbydYzJIhyyPoqabvbaukkZROLmDS',
    '1-qGuBPfefEtVtO7owAUK6Zz1AE4AD0tm',
    '1H-gseAMM7PI-iBGO4MSt0UQ5iKP6sJlt',
    '11Y3lrhZ9DtgaHnQpw-1I2ahkN8jKOCkz',
    '1bl0BTGjajZ9ueUavaTWkeriXogMHJcZX',
    '1Le5ETRqxYpb_uVUPhyHSB0if_DeacKRm',
    '1l3RREIReuuSUde1dYXPFS45Vlzpi5isG',
    '12ZY57j_paVCptgJVtt3bv6npKInnujsK',
    '16gjY4mqqtJCybE3gMaCvhAo-GTt3_CB4',
    '1ikLLURrYIIW7YXpRq0PLp9PBrnTQ3eau',
    '1UjrNgEbIWIXo7j_Ep761jH6w7nDLBAVq',
    '10o58v7i70lAoi32S2rBvXyvESs51BTKL',
    '1nbVtZKGFGY72fA5NuGtjG5Ie5VtU0Hh4',
    '1R9n5BlJiT2DWqoxUOkqBMBiW0IKZpeGp',
    '1OrSTAc8mvtMojlhhr7qDC80IdUbQUfbo',
    '126r-VS-gSjd-34_Ul6_lagBaWd9PxA2y',
    '1Y4-a2-FbDFKjqKp_faO2van_ovOPh4WO',
    '1XLxMHhkTZJA14TtcQRtx5Qb3Q7-66hlD',
    '1wUFHUebtVeLkYiPIqXZ4l2yFBzZR9i7u',
    '19-QEi-Qq-6KHNCS1F8PEnX-wEv6q9B-2',
    '1Q662sS1tDuLkVel_cT61W61950eU9rhu',
    '14ZKnw9xJkshA_MRMUACUpzBLHcChRl9W',
    '1-3yRKm_4fopnBqMscRLAmzBGIQZK_BW5',
    '1swAtFBOygZy3ms0ySZ7yvDpm1Xn5G7na',
    '1ydiHw-YJpAp-JNaZcr5G-YQc-x5_XoDD',
    '1YUAEkB2FzhW4CPbvQR2c5Z2R-zDDX7lN',
    '1iZCcWN-98WDqeW_YgSQZwoxhYE4Ga8fg',
    '1ZXUNvRZa0f_kV7dI6fDnGPYcolutYAgj',
    '1D3ee9iQ3T4SkirN5htN9NaXe0CAUTej4',
    '1K3Sb_R7x422997RfklIaXB2ZLlf8G1os',
    '1oQ8dolALeXtMA4fQPBbhi21KR9TOZpVm',
    '1o-0xrrJAvEdGapAPIA4Irq3Rxc0dppV1',
    '15R0BgWXF9b4bOkG-aqDHfYqzY74WCT72',
    '18dAbGKW2TtyFpYFennpcz_e-DcIQ2tmr',
    '1ImGTCZ9F6VBXUeRbEQAw2O4XHZ8yuNte',
    '1aAZV3uYgdl0w1-oz3Vh2gC_JKdSxKktO',
    '1saZMh2z9o9hxyJ76UgZmJ811wkaIafHs',
    '1lBR3xaa95Swan3stkscAgfW5YoyzGRmE',
    '18NR0PqNhYxUeVoqA9-XhycxjGjoZ-pIc',
    '1GmKkRgFFsDicC-O9Lq7bQ-E2VK1HqCbh',
    '1UWmnxyzUCCpjqFBSzyZgXV3uQbsXan_7',
    '1QfvA-nAlZzjop9bWKyZwQCEf-1qhaRXx',
    '1ytIzLY2Zdqny2gxTJPnQ5oqK9H5dANNF',
    '1o1dosQer6lbprdNPkYjIrSW-B3tOk1_J',
    '1OXoXh0v78AN0OsINeAiTDBu9RDa-QkUD',
    '1TmlLmqfUEM-ugDh48nhizzVZTS4CDnuk',
    '1cEJxuAlMy_89ofKwbJ6W29-REy8H6RRp',
    '1s1yAuTEHJiCCUMB4T_Z51iT59gJECLo1',
    '17DYEt06VxH40akfHn4fe3489pX3tnpUJ',
    '18U1bcd4bxviIgqOPYhlq7viEQcmRJa7e',
    '12Xt7UI-p_SurHS3uikyOw3wvp1c_-UUV',
    '1iwq_IWWHy6Y6qiHfZgJdX6Pz-PHNbgk5',
    '1nIcbYbe3GwIe-MvoBK5xlamxu4_hrlre',
    '1DeJP4cSQ95Vn-oAgpKZh2rVhWsNDcymd',
    '1IYZ8XT_T8zJ2CUA95dHPa_1yndA3eKNW',
    '1Ruog76PpZRVZZ9xv7_myz3lmnRl6505a',
  ],
  puglia: [
    '1DJVaJU1Jabgqa1SgGXB_xpOgD6YMTEHv',  // Matera (4★) 2026-11-24
    '1SEUZV2QT_wBqYMJgONt4-8-aP-QfjFVd',  // Central Puglia – Conversano/Alberobello/Castellana Grotte (4★) 2026-11-24
    '1CTVXULINy9dofRIoFzutknK3uT7-unnW',  // Central Puglia – Giovinazzo/Bari (4★) 2026-11-24
    '1_rlMfyVSHLY1WZRODQQDnlJop6ThFNhX',  // Lecce (4★) 2026-11-24
  ],
  puglia_5s: [
    '1Qium_y_g8JOaJlwtdQr8i7aihodStf9a',  // Matera (5★) 2026-11-24
    '187M01mAj-1D5HSqw8AprcUgk3WMZsZxJ',  // Central Puglia – Polignano/Fasano/Ostuni (5★) 2026-11-24
    '1VamFpkU5m6kQM_FvY4O9c9ZMc3tZ9nVK',  // Lecce-Gallipoli (5★) 2026-11-24
  ],
  // Italissimo 4★ — reuses laghi 4★ hotel pool (SS_4STAR_LAKES_ID env var); these IDs are ignored
  // by the builder but must be non-empty to pass the guard. Add laghi sheets as passthrough.
  italissimo_italian_lakes_4: [
    '1QT9lNez2q8gDBN_XbLw4X666lGhvE_W0z0a1DKoaF0s',  // laghi Como (passthrough — 4★ builder reads SS_4STAR_LAKES_ID directly)
    '1kmfhfwYbYPrIz4g74W4LGrwvd3m3ouCJcB-UUvxrqbU',  // laghi Maggiore (passthrough)
    '1DtFDRZUNPFYcOnfDh3CEzXKVU5tk2cpUy2A8AAVdOBA',  // laghi Garda (passthrough)
  ],
  // Italissimo 3★ — scraped XLS files from Drive (most recent scrape: 2026-11-30)
  italissimo_italian_lakes_3: [
    '18zn7HMLxFWFUjqwV39-DCKxuhGJAJ0xa',  // Lake Maggiore 2026-12-07
    '1MYl-7QQXqg88mk9wzaKoE_XurVnGJTeA',  // Como / Lake Como / Lecco 2026-11-30
    '1CEhTuouKAFxQEdkzRsMeqWTXPOKWLu9m',  // Lake Garda 2026-11-30
  ],
};

// VP 2027 output folder IDs (proposal sheets + stop sale reports land here)

// ─── Search batches (max 3 cities OR 3 hotels per search) ────────────────────
// Each entry has either:
//   cities: [...] — searches by area/city name via the cityNames[] Select2
//   hotels: [...] — searches by specific hotel name via the hotels[] Select2
// The portal enforces a max of 3 items per search submission.

const SEARCH_BATCHES = [
  // ── LAGHI ───────────────────────────────────────────────────────────────────
  {
    destination: 'laghi',
    label: 'Lake Maggiore',
    cities: ['LAGO MAGGIORE'],
  },
  {
    destination: 'laghi',
    label: 'Como / Lake Como / Lecco',
    cities: ['COMO', 'LAGO DI COMO', 'LECCO'],
  },
  {
    destination: 'laghi',
    label: 'Lake Garda (full lake — post-process for SW shore)',
    cities: ['LAGO DI GARDA'],
  },
  {
    destination: 'laghi',
    label: 'Cantù / Montano Lucino hotels',
    hotels: ['COMO HILLS HOTEL - COMO', 'HOTEL CANTURIO - CANTU - COMO', 'HOTEL CRUISE - MONTANO LUCINO - COMO'],
  },
  {
    destination: 'laghi',
    label: 'Como area specific hotels',
    hotels: ['AXOLUTE COMFORT - LAKE COMO', 'INVERIGO HOTEL - INVERIGO - COMO', 'REDS RADAELLI - LECCO'],
  },

  // ── LAGHI — Italissimo 3★ ───────────────────────────────────────────────────
  {
    destination: 'italissimo_italian_lakes_3',
    label: 'Italissimo 3★ — Lake Maggiore',
    cities: ['LAGO MAGGIORE'],
    stars: ['3'],
  },
  {
    destination: 'italissimo_italian_lakes_3',
    label: 'Italissimo 3★ — Como / Lake Como / Lecco',
    cities: ['COMO', 'LAGO DI COMO', 'LECCO'],
    stars: ['3'],
  },
  {
    destination: 'italissimo_italian_lakes_3',
    label: 'Italissimo 3★ — Lake Garda',
    cities: ['LAGO DI GARDA'],
    stars: ['3'],
  },

  // ── TOSCANA ─────────────────────────────────────────────────────────────────
  {
    destination: 'toscana',
    label: 'Firenze / Fiesole / Impruneta',
    cities: ['FIRENZE', 'FIESOLE', 'IMPRUNETA'],
  },
  {
    destination: 'toscana',
    label: 'Arezzo / Chianciano Terme / Lucca',
    cities: ['AREZZO', 'CHIANCIANO TERME', 'LUCCA'],
  },
  {
    destination: 'toscana',
    label: 'Asciano / Siena',
    cities: ['ASCIANO', 'SIENA'],
  },
  {
    destination: 'toscana',
    label: 'Reggello / Rignano sull\'Arno',
    cities: ['REGGELLO', 'RIGNANO SULL\'ARNO'],
  },
  {
    destination: 'toscana',
    label: 'Val di Cecina / Montecatini Terme',
    cities: ['MONTECATINI VAL DI CECINA', 'MONTECATINI TERME'],
  },
  {
    destination: 'toscana',
    label: 'Volterra',
    cities: ['VOLTERRA'],
  },
  {
    destination: 'toscana',
    label: 'Pisa / Pistoia / Montepulciano',
    cities: ['PISA', 'PISTOIA', 'MONTEPULCIANO'],
  },

  // ── SARDEGNA ────────────────────────────────────────────────────────────────
  {
    destination: 'sardegna',
    label: 'Alghero / Castelsardo / Stintino',
    cities: ['ALGHERO', 'CASTELSARDO', 'STINTINO'],
  },
  {
    destination: 'sardegna',
    label: 'Arzachena / Olbia / Porto Rotondo',
    cities: ['ARZACHENA', 'OLBIA', 'PORTO ROTONDO'],
  },
  {
    destination: 'sardegna',
    label: 'Cagliari',
    cities: ['CAGLIARI'],
  },

  // ── LIGURIA ─────────────────────────────────────────────────────────────────
  {
    destination: 'liguria',
    label: 'Alassio / Sanremo / Savona',
    cities: ['ALASSIO', 'SANREMO', 'SAVONA'],
  },
  {
    destination: 'liguria',
    label: 'Ameglia / La Spezia / Portovenere',
    cities: ['AMEGLIA', 'LA SPEZIA', 'PORTOVENERE'],
  },
  {
    destination: 'liguria',
    label: 'Chiavari / Rapallo / Santa Margherita Ligure',
    cities: ['CHIAVARI', 'RAPALLO', 'SANTA MARGHERITA LIGURE'],
  },

  // ── PUGLIA & MATERA 4★ ──────────────────────────────────────────────────────
  // 5-nts: 2 nts Matera + 3 nts Central Puglia
  // 7-nts: 2 nts Matera + 3 nts Central Puglia + 2 nts Lecce
  // 9-nts: 2 nts Matera + 4 nts Central Puglia + 3 nts Lecce
  {
    destination: 'puglia',
    label: 'Matera',
    cities: ['MATERA'],
  },
  {
    destination: 'puglia',
    label: 'Central Puglia — Conversano / Alberobello / Castellana Grotte',
    cities: ['CONVERSANO', 'ALBEROBELLO', 'CASTELLANA GROTTE'],
  },
  {
    destination: 'puglia',
    label: 'Central Puglia — Giovinazzo / Bari',
    cities: ['GIOVINAZZO', 'BARI'],
  },
  {
    destination: 'puglia',
    label: 'Lecce',
    cities: ['LECCE'],
  },

  // ── PUGLIA & MATERA 5★ ──────────────────────────────────────────────────────
  // 5-nts: 2 nts Matera + 3 nts Central Puglia (Polignano a Mare / Fasano / Ostuni)
  // 7-nts: 2 nts Matera + 3 nts Central Puglia + 2 nts Lecce / Gallipoli
  {
    destination: 'puglia_5s',
    label: 'Matera 5★',
    cities: ['MATERA'],
    stars: ['5'],
  },
  {
    destination: 'puglia_5s',
    label: 'Central Puglia 5★ — Polignano a Mare / Fasano / Ostuni',
    cities: ['POLIGNANO A MARE', 'FASANO', 'OSTUNI'],
    stars: ['5'],
  },
  {
    destination: 'puglia_5s',
    label: 'Lecce / Gallipoli 5★',
    cities: ['LECCE', 'GALLIPOLI'],
    stars: ['5'],
  },
];

// ─── Google Drive helper ─────────────────────────────────────────────────────

function getDriveClient() {
  const creds = JSON.parse(process.env.GOOGLE_CREDENTIALS || '{}');
  const auth = new google.auth.GoogleAuth({
    credentials: creds,
    scopes: ['https://www.googleapis.com/auth/drive'],
  });
  return google.drive({ version: 'v3', auth });
}

async function uploadToDrive(filePath, fileName, folderId) {
  if (!folderId) {
    console.warn(`  ⚠  No Drive folder configured — skipping upload of ${fileName}`);
    return null;
  }
  const drive = getDriveClient();
  const res = await drive.files.create({
    supportsAllDrives: true,
    requestBody: {
      name: fileName,
      parents: [folderId],
    },
    media: {
      mimeType: 'application/vnd.ms-excel',
      body: fs.createReadStream(filePath),
    },
    fields: 'id, name, webViewLink',
  });
  return res.data;
}

/** Destination details sent by the ops portal for destinations defined there. */
function parseDestMeta(q, dest) {
  const customCities = (q.cities || '').split(',').map(c => c.trim().toUpperCase()).filter(Boolean);
  const nights = (q.nights || '').split(',').map(n => parseInt(n, 10)).filter(n => n > 0);
  const expCost = parseFloat(q.exp);
  const isCustom = customCities.length > 0 && !SEARCH_BATCHES.some(b => b.destination === dest);
  return { customCities, nights, expCost: Number.isFinite(expCost) ? expCost : 0, label: q.label || dest, tier: q.tier || '', isCustom };
}

// ─── Client folders (Proposals / <Client> / <Destination>) ────────────────────
// Rate files for a run land in Proposals/<Client>/<Destination>/, and proposals +
// stop sale reports land in Proposals/<Client>/. Set PROPOSALS_ROOT_FOLDER to override.
const PROPOSALS_ROOT_FOLDER = process.env.PROPOSALS_ROOT_FOLDER || '1SytzvMMFjhToxZb8HBt9tAEmmIA7pm-N';

function sanitizeFolderName(name) {
  return String(name || '').replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
}

async function ensureFolder(drive, name, parentId) {
  const safe = sanitizeFolderName(name);
  const esc = safe.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
  const found = await drive.files.list({
    q: `'${parentId}' in parents and name='${esc}' and mimeType='application/vnd.google-apps.folder' and trashed=false`,
    fields: 'files(id, name)',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });
  if (found.data.files && found.data.files.length) return found.data.files[0].id;
  const created = await drive.files.create({
    supportsAllDrives: true,
    requestBody: { name: safe, mimeType: 'application/vnd.google-apps.folder', parents: [parentId] },
    fields: 'id',
  });
  return created.data.id;
}

/** Returns { clientFolderId, rateFolderId } or throws with a clear message. */
async function resolveClientFolders(client, destination) {
  const drive = getDriveClient();
  try {
    const clientFolderId = await ensureFolder(drive, client, PROPOSALS_ROOT_FOLDER);
    const rateFolderId = await ensureFolder(drive, destination, clientFolderId);
    return { clientFolderId, rateFolderId };
  } catch (err) {
    throw new Error(`Cannot use Proposals folder (${PROPOSALS_ROOT_FOLDER}) — is it shared with the service account as Editor? ${err.message}`);
  }
}

/** Build search batches for a destination defined in the ops portal (max 3 cities per search). */
function buildCustomBatches(destination, label, cities, stars) {
  const batches = [];
  for (let i = 0; i < cities.length; i += 3) {
    const chunk = cities.slice(i, i + 3);
    const b = { destination, label: `${label || destination} — ${chunk.join(' / ')}`, cities: chunk };
    if (stars && stars.length) b.stars = stars;
    batches.push(b);
  }
  return batches;
}


// ─── Scraper core ─────────────────────────────────────────────────────────────

async function login(page) {
  console.log('  → Navigating to login page…');
  // Use 'domcontentloaded' — more reliable than 'networkidle' for portals with
  // persistent background polling that never fully settle
  await page.goto(BASE_URL, { waitUntil: 'domcontentloaded', timeout: 60000 });

  // Wait for the login form to actually appear
  await page.waitForSelector('input[type="password"]', { timeout: 30000 });
  console.log('  → Login form found, filling credentials…');

  await page.fill('input[name="username"], input[type="text"]:first-of-type', process.env.BHI_USERNAME);
  await page.fill('input[name="password"], input[type="password"]', process.env.BHI_PASSWORD);
  await page.click('button[type="submit"], input[type="submit"]');

  // Wait for the page to change after login rather than a nav event
  await page.waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 60000 })
    .catch(() => page.waitForTimeout(5000)); // fallback: just wait 5s if no nav fires
  console.log('  ✓ Logged in — current URL:', page.url());
}

async function runBatch(page, batch, downloadDir) {
  batch._chosen = new Set(); // options picked in this run (reset: batches are module-level objects)
  const _items = batch.cities || batch.hotels || [];
  console.log(`\n  🔍  ${batch.label} (${_items.length} ${batch.cities ? 'cit' + (_items.length > 1 ? 'ies' : 'y') : 'hotel' + (_items.length > 1 ? 's' : '')})`);

  // ── Step 1: record the existing XLS href on status.php so we can detect
  // when the portal has generated a NEW file for this batch. Without this,
  // we risk downloading a stale result from a previous search.
  let previousXlsHref = null;
  try {
    await page.goto(`${BASE_URL}/status.php`, { waitUntil: 'domcontentloaded', timeout: 30000 });
    const existingLink = page.locator('a[href$=".xls"], a[href$=".xlsx"]').first();
    if (await existingLink.count() > 0) {
      previousXlsHref = await existingLink.getAttribute('href').catch(() => null);
      if (previousXlsHref) console.log(`    ℹ Existing XLS on status page: ${previousXlsHref}`);
    }
  } catch (_) { /* status page may be empty on first run */ }

  // ── Step 2: fill the search form on index.php
  await page.goto(`${BASE_URL}/index.php`, { waitUntil: 'domcontentloaded', timeout: 60000 });

  // The "Select Hotels" field is a Select2 multi-select widget.
  // The underlying element is <select id="hotels-select">.
  await page.waitForSelector('#hotels-select', { timeout: 15000 });

  // ── Step 2a: set required form fields before hotel selection
  // rooms[0][type] = dbl (double room) — the native <select> is hidden by Select2,
  // so we set it via JavaScript directly instead of page.selectOption.
  await page.evaluate(() => {
    const sel = document.querySelector('select[name="rooms[0][type]"]');
    if (sel) {
      // Log available options for debugging
      console.log('rooms[0][type] options:', [...sel.options].map(o => `${JSON.stringify(o.value)}=${o.text}`).join(', '));
      // Try direct value assignment first
      sel.value = 'DBL';
      // Also iterate and force-select any option whose value or text contains 'DBL'
      let found = false;
      for (const opt of sel.options) {
        if (opt.value === 'DBL' || opt.value.toUpperCase().includes('DBL') || opt.text.toUpperCase().includes('DBL')) {
          opt.selected = true;
          found = true;
        } else {
          opt.selected = false;
        }
      }
      console.log('rooms[0][type] dbl found:', found, 'current value:', sel.value);
      sel.dispatchEvent(new Event('change', { bubbles: true }));
    }
  }).catch(e => console.warn('    ⚠ Could not set room type via JS:', e.message));
  console.log('    ✓ Set room type: dbl (via JS)');
  // rooms[0][count] = 5
  await page.fill('input[name="rooms[0][count]"]', '5').catch(e => console.warn('    ⚠ Could not set room count:', e.message));
  // treatments[] = breakfast included — open the Select2 dropdown and pick it
  try {
    const treatmentsSearchBox = page.locator('textarea.select2-search__field[aria-label="Search"]').nth(2);
    await treatmentsSearchBox.click();
    await treatmentsSearchBox.type('breakfast', { delay: 80 });
    await page.waitForFunction(() => {
      const opts = document.querySelectorAll('.select2-results__option');
      return opts.length > 0 && ![...opts].every(o => o.textContent.includes('Searching'));
    }, { timeout: 8000 }).catch(() => null);
    const treatmentOpts = await page.locator('.select2-results__option').all();
    for (const opt of treatmentOpts) {
      const text = (await opt.textContent() || '').toLowerCase();
      if (text.includes('breakfast')) { await opt.click(); break; }
    }
    console.log('    ✓ Set treatment: breakfast');
  } catch (e) { console.warn('    ⚠ Could not set treatment:', e.message); }
  // stars[] — uncheck all first, then check only the desired values
  // (portal may pre-select multiple stars by default)
  const starValues = Array.isArray(batch.stars) ? batch.stars : ['4'];
  const allStarBoxes = await page.locator('input[name="stars[]"]').all();
  for (const box of allStarBoxes) {
    await box.uncheck().catch(() => {});
  }
  for (const sv of starValues) {
    await page.check(`input[name="stars[]"][value="${sv}"]`).catch(e => console.warn(`    ⚠ Could not set stars=${sv}:`, e.message));
  }
  // checkin / checkout dates
  await page.fill('input[name="checkin"]', '2027-01-01').catch(e => console.warn('    ⚠ Could not set checkin:', e.message));
  await page.fill('input[name="checkout"]', '2027-12-31').catch(e => console.warn('    ⚠ Could not set checkout:', e.message));
  // contract = BESTPRICE
  await page.check('input[name="contract"][value="BESTPRICE"]').catch(e => console.warn('    ⚠ Could not set contract:', e.message));
  console.log(`    ✓ Form fields set: rooms=5, type=dbl, board=breakfast, stars=${starValues.join('+')}, contract=BESTPRICE, 2027-01-01→2027-12-31`);

  // ── Step 2b: select cities OR hotels in the appropriate Select2 widget
  // city search  → cityNames[] Select2  (nth(0) = cities)
  // hotel search → hotels[]   Select2  (nth(1) = hotels)
  const isCitySearch = Array.isArray(batch.cities) && batch.cities.length > 0;
  const items = isCitySearch ? batch.cities : (batch.hotels || []);
  const widgetIndex = isCitySearch ? 0 : 1;
  const widgetLabel = isCitySearch ? 'city' : 'hotel';
  console.log(`    → Search mode: ${widgetLabel} (${items.length} item${items.length > 1 ? 's' : ''})`);

  let selectedCount = 0;
  for (const itemName of items) {
    console.log(`    → Selecting ${widgetLabel}: ${itemName}`);

    const searchBox = page.locator('textarea.select2-search__field[aria-label="Search"]').nth(widgetIndex);
    await searchBox.click();
    await searchBox.fill('');

    // For cities: search the full name; for hotels: use first word of the name before the dash
    const searchTerm = isCitySearch
      ? itemName.split(' ')[0].substring(0, 15)
      : itemName.split(' - ')[0].trim().split(' ')[0].substring(0, 10);
    console.log(`    → Search term: "${searchTerm}"`);
    await searchBox.type(searchTerm, { delay: 80 });

    await page.waitForFunction(() => {
      const opts = document.querySelectorAll('.select2-results__option');
      return opts.length > 0 && ![...opts].every(o => o.textContent.includes('Searching'));
    }, { timeout: 10000 }).catch(() => null);

    const options = await page.locator('.select2-results__option').all();
    const targetLower = itemName.toLowerCase();
    const targetParts = targetLower.split(' - ').map(s => s.trim());
    let matched = false;

    // Option labels look like "TOWN - PROVINCE" (cities) or "HOTEL - TOWN - PROVINCE".
    // A plain "contains" match picks the wrong entry (e.g. "CAGLIARI" → "ARBUS - CAGLIARI",
    // "SIENA" → "ASCIANO - SIENA", "OLBIA" → "ARZACHENA - OLBIA-TEMPIO"), so rank candidates:
    //   1. exact label   2. first segment equals target   3. label starts with target
    //   4. all parts contained (legacy)   5. first part contained (legacy fallback)
    // Options already chosen in this batch are skipped so one town can't be picked twice.
    const optTexts = [];
    for (const opt of options) optTexts.push((await opt.textContent() || '').trim());
    const norm = t => t.toLowerCase().replace(/\s+/g, ' ').trim();
    const tgt = norm(itemName);
    const tgtFirst = targetParts[0];
    const rankers = [
      t => norm(t) === tgt,
      t => norm(t).split(' - ')[0] === tgtFirst,
      t => norm(t).startsWith(tgtFirst),
      t => targetParts.every(part => norm(t).includes(part)),
      t => norm(t).includes(tgtFirst),
    ];
    let pickedIdx = -1, pickedRank = -1;
    for (let r = 0; r < rankers.length && pickedIdx < 0; r++) {
      pickedIdx = optTexts.findIndex(t => rankers[r](t) && !batch._chosen.has(norm(t)));
      if (pickedIdx >= 0) pickedRank = r;
    }
    if (pickedIdx >= 0) {
      await options[pickedIdx].click();
      batch._chosen.add(norm(optTexts[pickedIdx]));
      matched = true;
      selectedCount++;
      console.log(`    ${pickedRank <= 2 ? '✓' : '⚠'} Matched (rank ${pickedRank + 1}): "${optTexts[pickedIdx]}"  [candidates: ${optTexts.slice(0, 8).join(' | ')}]`);
    }
    if (!matched) {
      console.warn(`    ✗ No match for: ${itemName} — skipping`);
    }
    // Close the Select2 dropdown by clicking outside it (top-left corner of page,
    // away from any dropdown options). Escape alone is unreliable in headless mode.
    await page.evaluate(() => {
      const open = document.querySelector('.select2-container--open');
      if (open) {
        // Click the body at a safe coordinate to close the dropdown
        document.body.click();
        // Also dispatch a mousedown on body which Select2 listens to for close
        document.body.dispatchEvent(new MouseEvent('mousedown', { bubbles: true }));
      }
    });
    await page.waitForTimeout(500);
  }

  // If nothing was selected, skip submission
  if (selectedCount === 0) {
    console.warn(`    ⚠ Nothing selected for batch "${batch.label}" — skipping search submission`);
    return null;
  }

  // ── Step 2c: After Select2 interactions, force the chosen values back into
  // the underlying <select> elements so the button-click POST body picks them up.
  // The city <select> starts with 0 options (AJAX-loaded lazily by Select2), so we
  // must CREATE new <option> elements for each selected value rather than just marking
  // existing ones as selected.
  const syncResult = await page.evaluate(() => {
    // Helper: sync Select2 chosen items back to the native <select>
    // Creates <option> elements if they don't already exist (needed for AJAX selects).
    function syncSelect2ToNative(selectEl) {
      if (!selectEl) return { name: 'null', synced: [] };
      let values = [];

      // Try jQuery Select2 data model first
      try {
        if (window.jQuery) {
          const $sel = window.jQuery(selectEl);
          const data = $sel.select2('data');
          if (data && data.length > 0) {
            values = data.map(d => ({ id: String(d.id), text: String(d.text || d.id) }));
          }
        }
      } catch(e) { console.warn('jQuery Select2 data() failed:', e.message); }

      // Fallback: read the .select2-selection__choice elements (carry title=value)
      // IMPORTANT: scope to this select's own container, not document-wide,
      // otherwise choices from other widgets (e.g. treatments) bleed in.
      if (values.length === 0) {
        const container = selectEl.nextElementSibling || // Select2 injects sibling span
                          selectEl.closest('.select2-container');
        const scope = container || selectEl.parentElement;
        const choiceEls = scope.querySelectorAll(
          '.select2-selection__choice[data-value], .select2-selection__choice[title]'
        );
        for (const ch of choiceEls) {
          const v = ch.getAttribute('data-value') || ch.getAttribute('title') || ch.textContent.trim();
          if (v) values.push({ id: v, text: v });
        }
      }

      if (values.length === 0) {
        console.warn(`No Select2 values found for ${selectEl.name}`);
        return { name: selectEl.name, synced: [] };
      }

      // Deselect all existing options
      for (const opt of selectEl.options) opt.selected = false;

      for (const item of values) {
        // Find or create the option
        let opt = [...selectEl.options].find(o => o.value === item.id);
        if (!opt) {
          opt = document.createElement('option');
          opt.value = item.id;
          opt.text = item.text;
          selectEl.appendChild(opt);
        }
        opt.selected = true;
      }

      console.log(`Synced ${selectEl.name}:`, values.map(v => v.id).join(' | '));
      return { name: selectEl.name, synced: values.map(v => v.id) };
    }

    const results = [];
    // Sync city select (cityNames[])
    const citySelect = document.querySelector('select[name="cityNames[]"]');
    results.push(syncSelect2ToNative(citySelect));

    // Sync hotel select (hotels[])
    const hotelSelect = document.querySelector('select[name="hotels[]"]');
    results.push(syncSelect2ToNative(hotelSelect));

    // Sync treatments select
    const treatSelect = document.querySelector('select[name="treatments[]"]');
    results.push(syncSelect2ToNative(treatSelect));

    return results;
  });
  console.log('    ✓ Select2 sync results:', JSON.stringify(syncResult));

  // ── Step 3: submit and wait for a *new* XLS on status.php
  // The portal uses JS that calls event.preventDefault() on the form submit, so a
  // normal button click fires no network request.  We POST manually via fetch()
  // from inside the page (same session cookies), building the body ourselves because
  // FormData(form) only captures native inputs — Select2 widgets keep their values in
  // their own JS state and do NOT update the underlying <select> elements in a way
  // that FormData can read.  Instead we read every <select> for its selectedOptions and
  // combine them with the fixed fields we set directly on native inputs.
  // ── DOM diagnostic: inspect all selects and form structure ──────────────────
  console.log('    → Inspecting DOM structure before submit…');
  const domDiag = await page.evaluate(() => {
    // All selects anywhere in document
    const allSelects = [...document.querySelectorAll('select')].map(s => ({
      name: s.name, id: s.id,
      inForm: !!s.closest('form'),
      selectedValues: [...s.selectedOptions].map(o => o.value),
      totalOptions: s.options.length,
    }));
    // All forms
    const allForms = [...document.querySelectorAll('form')].map(f => ({
      action: f.action, id: f.id,
      inputNames: [...f.querySelectorAll('input,select,textarea')].map(el => el.name || el.id),
    }));
    // Select2 chosen items (the visible tags)
    const s2items = [...document.querySelectorAll('.select2-selection__choice')].map(el => el.getAttribute('title') || el.textContent.trim());
    // Find the actual JS submit handler source if possible
    const btn = document.querySelector('button[name="action"][value="schedule-search"], button[type="submit"], input[type="submit"]');
    return { allSelects, allForms, s2items, btnFound: btn ? btn.outerHTML.substring(0, 200) : null, url: window.location.href };
  });
  console.log(`    🔍 DOM diag: ${JSON.stringify(domDiag, null, 2)}`);

  // ── Submit via Playwright button click ─────────────────────────────────────
  // The portal uses JS event.preventDefault() and custom submit handling.
  // Direct fetch POST returns 200 with the same page (not accepted).
  // Clicking the actual button via Playwright triggers the proper form submission.
  console.log('    → Clicking "Schedule search by year" button…');

  // Find and click the schedule-search button
  const scheduleBtn = page.locator('button[name="action"][value="schedule-search"]');
  const btnCount = await scheduleBtn.count();
  console.log(`    → Schedule button count: ${btnCount}`);

  if (btnCount === 0) {
    throw new Error('Schedule search button not found on page');
  }

  // Click and wait for navigation (portal redirects on success)
  try {
    await Promise.all([
      page.waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 30000 }),
      scheduleBtn.click(),
    ]);
    console.log(`    ✓ Navigation after click — URL: ${page.url()}`);
  } catch (e) {
    // If navigation didn't happen, check what happened
    console.warn(`    ⚠ No navigation after click: ${e.message}`);
    // Check if we're still on the search page (may mean it was submitted via AJAX)
    const currentUrl = page.url();
    console.log(`    → Current URL after click: ${currentUrl}`);
  }

  const postClickUrl = page.url();
  if (postClickUrl.includes('status.php') || postClickUrl.includes('index.php')) {
    console.log('    ✓ Submission accepted — redirected to portal page');
  } else if (postClickUrl.includes('login') || postClickUrl.includes('Login')) {
    throw new Error('Session expired after submit — redirected to login');
  }

  // Poll for an XLS link that is DIFFERENT from the one we recorded before the search.
  // This ensures we download the result of THIS search, not a previous one.
  // The portal takes ~2.5 hours to process, so we reload status.php every 30s
  // rather than relying on the page to auto-update, with a 4-hour total timeout.
  console.log('    → Waiting for new XLS download link on status page…');
  const POLL_INTERVAL_MS = 30000;   // reload status.php every 30 seconds
  const POLL_TIMEOUT_MS  = 14400000; // 4 hours total timeout
  const pollStart = Date.now();
  let newXlsHref = null;
  while (Date.now() - pollStart < POLL_TIMEOUT_MS) {
    await page.goto(`${BASE_URL}/status.php`, { waitUntil: 'domcontentloaded', timeout: 30000 });
    const link = page.locator('a[href$=".xls"], a[href$=".xlsx"]').first();
    if (await link.count() > 0) {
      const href = await link.getAttribute('href').catch(() => null);
      if (href && href !== previousXlsHref) {
        newXlsHref = href;
        console.log(`    ✓ XLS found: ${href}`);
        break;
      }
    }
    const elapsed = Math.round((Date.now() - pollStart) / 60000);
    console.log(`    ⏳ No new XLS yet (${elapsed}m elapsed) — checking again in 30s…`);
    await page.waitForTimeout(POLL_INTERVAL_MS);
  }
  if (!newXlsHref) {
    throw new Error(`Timeout waiting for new XLS after ${POLL_TIMEOUT_MS / 60000} minutes`);
  }

  // We're already on status.php (last reload in the poll loop) with the new XLS visible.
  const downloadLink = page.locator(`a[href="${newXlsHref}"]`).first();

  const date = new Date().toISOString().slice(0, 10);
  const safeName = batch.label.replace(/[^a-z0-9]+/gi, '_').toLowerCase();
  const fileName = `bhi_rates_${batch.destination}_${safeName}_${date}.xls`;
  const filePath = path.join(downloadDir, fileName);

  console.log('    → Downloading XLS…');
  const [download] = await Promise.all([
    page.waitForEvent('download'),
    downloadLink.click(),
  ]);
  await download.saveAs(filePath);
  console.log(`  ✓ Downloaded → ${fileName}`);
  return { filePath, fileName };
}

// ─── Main ─────────────────────────────────────────────────────────────────────

async function runScraper(targetDestination = null, startFrom = 0, endAt = null, opts = {}) {
  fs.mkdirSync(DOWNLOAD_DIR, { recursive: true });

  const browser = await chromium.launch({
    headless: true,
    args: ['--no-sandbox', '--disable-setuid-sandbox'],
  });

  const context = await browser.newContext({
    acceptDownloads: true,
  });
  const page = await context.newPage();

  const results = [];
  const errors = [];

  try {
    await login(page);

    let batches = targetDestination
      ? SEARCH_BATCHES.filter(b => b.destination === targetDestination)
      : SEARCH_BATCHES;
    // Destination defined in the ops portal (not hard-coded above): build searches from its cities
    if (targetDestination && batches.length === 0 && opts.customCities && opts.customCities.length) {
      batches = buildCustomBatches(targetDestination, opts.customLabel, opts.customCities, opts.customStars);
    }

    // Apply from/to slice for splitting long runs
    const totalBatches = batches.length;
    batches = batches.slice(startFrom, endAt !== null ? endAt : undefined);

    console.log(`\n📋  Running ${batches.length} of ${totalBatches} batch(es) (from=${startFrom}, to=${endAt ?? totalBatches})…`);

    for (const batch of batches) {
      try {
        const batchResult = await runBatch(page, batch, DOWNLOAD_DIR);

        // If all hotels were skipped, runBatch returns null — nothing to upload
        if (!batchResult) {
          console.log(`  ⏭  Batch "${batch.label}" skipped — no hotels matched`);
          continue;
        }

        const { filePath, fileName } = batchResult;

        // Upload to Drive
        const folderId = opts.rateFolderId || DRIVE_FOLDERS[batch.destination];
        console.log(`  ☁  Uploading to Drive (${batch.destination})…`);
        const driveFile = await uploadToDrive(filePath, fileName, folderId);
        if (driveFile) {
          console.log(`  ✓ Drive: ${driveFile.webViewLink}`);
          results.push({ batch: batch.label, file: fileName, drive: driveFile.webViewLink, driveId: driveFile.id });
        } else {
          results.push({ batch: batch.label, file: fileName, drive: null });
        }

        // Small pause between searches to be polite to the server
        await page.waitForTimeout(2000);
      } catch (err) {
        console.error(`  ✗ Error on "${batch.label}": ${err.message}`);
        errors.push({ batch: batch.label, error: err.message });
      }
    }
  } finally {
    await browser.close();
  }

  return { results, errors };
}

// ─── Express trigger endpoint ─────────────────────────────────────────────────
// GET /run          → run all destinations
// GET /run/laghi    → run only Laghi batches
// GET /run/toscana  → run only Toscana batches
// etc.
// GET /health       → health check

const app = express();
app.use(express.json());

// ─── CORS (ops portal on GitHub Pages calls this) ────────────────────────────
app.use((req, res, next) => {
  res.setHeader('Access-Control-Allow-Origin', '*');
  res.setHeader('Access-Control-Allow-Methods', 'GET,POST,OPTIONS');
  res.setHeader('Access-Control-Allow-Headers', 'Content-Type');
  if (req.method === 'OPTIONS') return res.sendStatus(204);
  next();
});

// ─── Scheduled-task toggle endpoints (for the ops portal schedule card) ──────
const CLAUDE_API_KEY  = process.env.ANTHROPIC_API_KEY || '';
const CLAUDE_TRIGGERS = [
  'trig_01JVSTuTJi9nnvRz59RACmG8',  // VP 2027 rate scraper — Sunday 18:00
  'trig_01Nsdcd48kQABDhkMLE8NpnR',  // VP 2027 package proposals — Monday 07:00
];

async function claudeTriggerReq(method, path, body) {
  const res = await fetch(`https://api.anthropic.com${path}`, {
    method,
    headers: {
      'x-api-key':         CLAUDE_API_KEY,
      'anthropic-version': '2023-06-01',
      'content-type':      'application/json',
    },
    ...(body ? { body: JSON.stringify(body) } : {}),
  });
  if (!res.ok) throw new Error(`Claude API ${res.status}: ${await res.text()}`);
  return res.json();
}

// GET /triggers/status → { triggers: [ {id, name, enabled, next_run_at}, … ] }
app.get('/triggers/status', async (req, res) => {
  try {
    if (!CLAUDE_API_KEY) return res.status(503).json({ error: 'ANTHROPIC_API_KEY not configured' });
    const data = await claudeTriggerReq('GET', '/v1/routines?limit=50');
    const triggers = (data.data || [])
      .filter(t => CLAUDE_TRIGGERS.includes(t.id))
      .map(t => ({ id: t.id, name: t.name, enabled: t.enabled, next_run_at: t.next_run_at || null }));
    res.json({ triggers });
  } catch (e) {
    console.error('GET /triggers/status error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

// POST /triggers/toggle  { id, enabled }  → { id, enabled }
app.post('/triggers/toggle', async (req, res) => {
  try {
    if (!CLAUDE_API_KEY) return res.status(503).json({ error: 'ANTHROPIC_API_KEY not configured' });
    const { id, enabled } = req.body || {};
    if (!id || !CLAUDE_TRIGGERS.includes(id)) return res.status(400).json({ error: 'unknown trigger id' });
    const data = await claudeTriggerReq('PATCH', `/v1/routines/${id}`, { enabled: !!enabled });
    res.json({ id: data.id, enabled: data.enabled });
  } catch (e) {
    console.error('POST /triggers/toggle error:', e.message);
    res.status(500).json({ error: e.message });
  }
});

app.get('/', (req, res) => res.json({
  service: 'BHI Rate Scraper',
  endpoints: {
    health:       'GET /health',
    run_all:      'GET /run',
    run_dest:     'GET /run/:destination  (laghi | toscana | sardegna | liguria)',
    list_files:   'GET /files',
    download:     'GET /files/:filename',
  },
}));

app.get('/health', (req, res) => res.json({ status: 'ok', ts: new Date().toISOString() }));

// Debug: login and dump all interactive elements on the search page (async)
// GET /debug/form  → starts the inspection, returns immediately
// GET /debug/result → returns the saved JSON once it's ready
const DEBUG_FILE = path.join(DOWNLOAD_DIR, '_debug_form.json');

app.get('/debug/form', (req, res) => {
  res.json({ status: 'started', poll: '/debug/result', note: 'check /debug/result in ~90 seconds' });
  // Run in background
  (async () => {
    const browser = await chromium.launch({ headless: true, args: ['--no-sandbox', '--disable-setuid-sandbox'] });
    try {
      const context = await browser.newContext();
      const page = await context.newPage();
      await login(page);
      await page.waitForTimeout(3000); // let JS widgets initialise
      const info = await page.evaluate(() => {
        const elements = Array.from(document.querySelectorAll(
          'input, select, textarea, button, [role="combobox"], [role="listbox"], [role="textbox"], [contenteditable]'
        ));
        return elements.map(el => ({
          tag: el.tagName,
          type: el.type || '',
          name: el.name || '',
          id: el.id || '',
          placeholder: el.placeholder || '',
          className: (el.className || '').substring(0, 100),
          role: el.getAttribute('role') || '',
          ariaLabel: el.getAttribute('aria-label') || '',
          text: (el.textContent || '').trim().substring(0, 80),
          visible: el.offsetParent !== null,
        }));
      });
      const formHtml = await page.evaluate(() => {
        const form = document.querySelector('form');
        return form ? form.outerHTML.substring(0, 6000) : document.body.innerHTML.substring(0, 6000);
      });
      fs.mkdirSync(DOWNLOAD_DIR, { recursive: true });
      fs.writeFileSync(DEBUG_FILE, JSON.stringify({ url: page.url(), ts: new Date().toISOString(), elements: info, formHtmlSnippet: formHtml }, null, 2));
      console.log('  ✓ Debug form dump saved to _debug_form.json');
    } catch (err) {
      fs.writeFileSync(DEBUG_FILE, JSON.stringify({ error: err.message, ts: new Date().toISOString() }, null, 2));
      console.error('  ✗ Debug error:', err.message);
    } finally {
      await browser.close();
    }
  })();
});

app.get('/debug/result', (req, res) => {
  if (!fs.existsSync(DEBUG_FILE)) {
    return res.json({ status: 'not ready yet — try again in 30 seconds' });
  }
  const data = JSON.parse(fs.readFileSync(DEBUG_FILE, 'utf8'));
  res.json(data);
});

// GET /debug/submit  → logs in, selects FIRENZE, and captures the actual POST that the portal JS fires
const DEBUG_SUBMIT_FILE = path.join(DOWNLOAD_DIR, '_debug_submit.json');
app.get('/debug/submit', (req, res) => {
  res.json({ status: 'started', poll: '/debug/submit-result', note: 'check in ~120 seconds' });
  (async () => {
    const browser = await chromium.launch({ headless: true, args: ['--no-sandbox', '--disable-setuid-sandbox'] });
    try {
      const context = await browser.newContext();
      const page = await context.newPage();

      // Intercept outgoing requests to capture the actual POST body
      const capturedRequests = [];
      page.on('request', req => {
        if (req.method() === 'POST') {
          capturedRequests.push({ url: req.url(), postData: req.postData(), headers: req.headers() });
        }
      });

      await login(page);
      await page.waitForTimeout(3000);

      // Capture full search form HTML (second form)
      const searchFormHtml = await page.evaluate(() => {
        const forms = document.querySelectorAll('form');
        return [...forms].map((f, i) => ({ index: i, id: f.id, html: f.outerHTML.substring(0, 3000) }));
      });

      // Capture all submit button values
      const buttons = await page.evaluate(() =>
        [...document.querySelectorAll('button[type="submit"], input[type="submit"]')].map(b => ({
          name: b.name, value: b.value, text: b.textContent.trim(), outerHTML: b.outerHTML.substring(0, 200)
        }))
      );

      // Capture rooms[0][type] options
      const roomTypeOptions = await page.evaluate(() => {
        const sel = document.querySelector('select[name="rooms[0][type]"]');
        return sel ? [...sel.options].map(o => ({ value: o.value, text: o.text, selected: o.selected })) : [];
      });

      // Try selecting FIRENZE in city select
      const citySearchBox = page.locator('textarea.select2-search__field[aria-label="Search"]').nth(0);
      await citySearchBox.click();
      await citySearchBox.type('FIRE', { delay: 80 });
      await page.waitForTimeout(2000);
      const opts = await page.locator('.select2-results__option').all();
      const optTexts = [];
      for (const o of opts) optTexts.push((await o.textContent() || '').trim());
      if (opts.length > 0) await opts[0].click();
      await page.waitForTimeout(500);

      // Check what's now in the city select's selectedOptions
      const citySelectState = await page.evaluate(() => {
        const sel = document.querySelector('select[name="cityNames[]"]');
        return sel ? {
          selectedValues: [...sel.selectedOptions].map(o => o.value),
          totalOptions: sel.options.length,
          // Also check jQuery Select2 data
          jqueryData: window.jQuery ? (() => { try { return window.jQuery(sel).select2('data').map(d => ({ id: d.id, text: d.text })); } catch(e) { return 'error: ' + e.message; } })() : 'no jQuery',
        } : 'select not found';
      });

      // Now click the "Schedule search by year" button to trigger the portal's own JS POST
      // and capture what it sends
      const schedBtn = page.locator('button[type="submit"]:has-text("Schedule")');
      if (await schedBtn.count() > 0) {
        await schedBtn.click();
        await page.waitForTimeout(2000);
      }

      fs.writeFileSync(DEBUG_SUBMIT_FILE, JSON.stringify({
        ts: new Date().toISOString(),
        searchFormHtml,
        buttons,
        roomTypeOptions,
        cityDropdownOptions: optTexts,
        citySelectState,
        capturedPOSTs: capturedRequests,
      }, null, 2));
      console.log('✓ debug/submit saved');
    } catch(e) {
      fs.writeFileSync(DEBUG_SUBMIT_FILE, JSON.stringify({ error: e.message }));
    } finally {
      await browser.close();
    }
  })();
});

app.get('/debug/submit-result', (req, res) => {
  if (!fs.existsSync(DEBUG_SUBMIT_FILE)) return res.json({ status: 'not ready' });
  res.json(JSON.parse(fs.readFileSync(DEBUG_SUBMIT_FILE, 'utf8')));
});

// GET /debug/html → login and return raw page HTML (no interactions)
const DEBUG_HTML_FILE = path.join(DOWNLOAD_DIR, '_debug_html.txt');
app.get('/debug/html', (req, res) => {
  res.json({ status: 'started', poll: '/debug/html-result', note: 'check in ~60 seconds' });
  (async () => {
    const browser = await chromium.launch({ headless: true, args: ['--no-sandbox', '--disable-setuid-sandbox'] });
    try {
      const context = await browser.newContext();
      const page = await context.newPage();
      await login(page);
      await page.waitForTimeout(3000);
      const html = await page.content();
      fs.mkdirSync(DOWNLOAD_DIR, { recursive: true });
      fs.writeFileSync(DEBUG_HTML_FILE, html);
      console.log('✓ debug/html saved, length:', html.length);
    } catch(e) {
      fs.writeFileSync(DEBUG_HTML_FILE, 'ERROR: ' + e.message);
    } finally {
      await browser.close();
    }
  })();
});

app.get('/debug/html-result', (req, res) => {
  if (!fs.existsSync(DEBUG_HTML_FILE)) return res.json({ status: 'not ready' });
  const html = fs.readFileSync(DEBUG_HTML_FILE, 'utf8');
  if (html.startsWith('ERROR:')) return res.json({ error: html });
  const btnMatches = [...html.matchAll(/<button[^>]*name="action"[^>]*value="([^"]*)"[^>]*>([\s\S]*?)<\/button>/gi)];
  const formMatch = html.match(/<form[^>]*id="search"[\s\S]*?<\/form>/i) || html.match(/<form[\s\S]{0,200}schedule-search[\s\S]*?<\/form>/i);
  const roomTypeMatch = html.match(/<select[^>]*name="rooms\[0\]\[type\]"[\s\S]*?<\/select>/i);
  // Extract all inline <script> blocks to find the submit handler
  const scriptMatches = [...html.matchAll(/<script(?![^>]*src)[^>]*>([\s\S]*?)<\/script>/gi)];
  const submitScript = scriptMatches.map(m => m[1]).find(s => s.includes('schedule-search') || s.includes('preventDefault') || s.includes('submit'));
  res.send(
    'BUTTONS WITH name=action:\n' + btnMatches.map(m => `  value="${m[1]}" text="${m[2].trim().substring(0,50)}"`).join('\n') +
    '\n\nROOM TYPE SELECT:\n' + (roomTypeMatch ? roomTypeMatch[0].substring(0, 500) : 'not found') +
    '\n\nSEARCH FORM (first 3000 chars):\n' + (formMatch ? formMatch[0].substring(0, 3000) : 'not found by id=search') +
    '\n\nSUBMIT HANDLER SCRIPT:\n' + (submitScript ? submitScript.substring(0, 3000) : 'not found in inline scripts') +
    '\n\nHTML LENGTH: ' + html.length
  );
});

// Dump every option from the hotels-select dropdown as plain text (one per line)
app.get('/debug/hotels', (req, res) => {
  res.json({ status: 'started', poll: '/debug/hotels-result' });
  (async () => {
    const browser = await chromium.launch({ headless: true, args: ['--no-sandbox', '--disable-setuid-sandbox'] });
    try {
      const context = await browser.newContext();
      const page = await context.newPage();
      await login(page);
      await page.waitForSelector('#hotels-select', { timeout: 15000 });
      fs.mkdirSync(DOWNLOAD_DIR, { recursive: true });

      // Now we know the endpoint: hotel_search.php?term=<query>
      // minimumInputLength: 2, so use 2-letter prefixes (aa, ab, ... zz)
      const allHotels = new Map(); // text -> id (deduplicate)
      const alpha = 'abcdefghijklmnopqrstuvwxyz';
      const queries = [];
      for (const a of alpha) for (const b of alpha) queries.push(a + b);

      for (const term of queries) {
        const results = await page.evaluate(async ({ baseUrl, term }) => {
          const r = await fetch(`${baseUrl}/hotel_search.php?term=${encodeURIComponent(term)}`, { credentials: 'include' });
          const text = await r.text();
          try { return JSON.parse(text); } catch(e) { return { error: text.substring(0, 200) }; }
        }, { baseUrl: BASE_URL, term });

        const items = (results && results.results) ? results.results : (Array.isArray(results) ? results : []);
        for (const item of items) {
          if (item.text && !allHotels.has(item.text)) allHotels.set(item.text, item.id || '');
        }
        if (items.length > 0) console.log(`  ${term}: ${items.length} results (total unique: ${allHotels.size})`);
        await page.waitForTimeout(100);
      }
      console.log(`  → Finished a-z sweep, total unique hotels: ${allHotels.size}`);

      const hotels = [...allHotels.keys()].sort();
      const outPath = path.join(DOWNLOAD_DIR, '_hotels_list.txt');
      fs.writeFileSync(outPath, hotels.join('\n'));
      fs.writeFileSync(path.join(DOWNLOAD_DIR, '_hotels_list.json'), JSON.stringify({ count: hotels.length, hotels }, null, 2));
      console.log(`  ✓ Hotels list saved: ${hotels.length} entries`);
    } catch (err) {
      fs.writeFileSync(path.join(DOWNLOAD_DIR, '_hotels_list.json'), JSON.stringify({ error: err.message }));
      console.error('  ✗ Hotels list error:', err.message);
    } finally {
      await browser.close();
    }
  })();
});

app.get('/debug/scriptsjs', (req, res) => {
  const f = path.join(DOWNLOAD_DIR, '_scripts.js');
  if (!fs.existsSync(f)) return res.json({ status: 'not ready' });
  res.setHeader('Content-Type', 'text/plain');
  res.send(fs.readFileSync(f));
});

app.get('/debug/netlog', (req, res) => {
  const f = path.join(DOWNLOAD_DIR, '_network_requests.json');
  if (!fs.existsSync(f)) return res.json({ status: 'not ready' });
  res.setHeader('Content-Type', 'application/json');
  res.send(fs.readFileSync(f));
});

app.get('/debug/s2config', (req, res) => {
  const f = path.join(DOWNLOAD_DIR, '_select2_config.json');
  if (!fs.existsSync(f)) return res.json({ status: 'not ready' });
  res.setHeader('Content-Type', 'application/json');
  res.send(fs.readFileSync(f));
});

app.get('/debug/hotels-result', (req, res) => {
  const jsonPath = path.join(DOWNLOAD_DIR, '_hotels_list.json');
  const txtPath = path.join(DOWNLOAD_DIR, '_hotels_list.txt');
  if (!fs.existsSync(jsonPath)) return res.json({ status: 'not ready yet' });
  const data = JSON.parse(fs.readFileSync(jsonPath, 'utf8'));
  if (data.error) return res.status(500).json(data);
  // Return as plain text for easy reading
  if (req.query.format === 'json') return res.json(data);
  res.setHeader('Content-Type', 'text/plain');
  res.send(fs.readFileSync(txtPath, 'utf8'));
});

// List all downloaded files
app.get('/files', (req, res) => {
  try {
    if (!fs.existsSync(DOWNLOAD_DIR)) {
      return res.json({ files: [], message: 'No files downloaded yet. Run /run first.' });
    }
    const files = fs.readdirSync(DOWNLOAD_DIR)
      .filter(f => f.endsWith('.xls') || f.endsWith('.xlsx'))
      .map(f => {
        const stat = fs.statSync(path.join(DOWNLOAD_DIR, f));
        return {
          name: f,
          size: `${(stat.size / 1024).toFixed(1)} KB`,
          downloaded: stat.mtime.toISOString().slice(0, 16).replace('T', ' '),
          url: `/files/${f}`,
        };
      })
      .sort((a, b) => b.downloaded.localeCompare(a.downloaded));
    res.json({ count: files.length, files });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// Download a specific file
app.get('/files/:filename', (req, res) => {
  const filePath = path.join(DOWNLOAD_DIR, path.basename(req.params.filename));
  if (!fs.existsSync(filePath)) {
    return res.status(404).json({ error: 'File not found' });
  }
  res.download(filePath);
});

// GET /proposal/:dest?sale=...&client=...  → build VP proposal only (no scrape, no stop sale)
app.get('/proposal/:destination?', async (req, res) => {
  const dest     = req.params.destination || 'laghi';
  const saleName = req.query.sale || null;
  const runDate  = new Date().toISOString().slice(0, 10);
  const meta     = parseDestMeta(req.query, dest);
  const client   = sanitizeFolderName(req.query.client || '');
  console.log(`\n📊  VP proposal triggered — destination: ${dest}, sale: ${saleName || '(none)'}`);
  res.json({ status: 'started', destination: dest, sale: saleName, ts: new Date().toISOString() });

  withRunLog(req.query.run_id, async () => {
  let vpFolder = VP_FOLDERS[dest];
  let rateFolderId = null;
  if (client) {
    try { const f = await resolveClientFolders(client, dest); vpFolder = f.clientFolderId; rateFolderId = f.rateFolderId; }
    catch (err) { console.error(`  ✗ ${err.message}`); return; }
  }
  if (!vpFolder) {
    console.log(`  ⚠  No VP folder configured for ${dest} — set VP_2027_FOLDER_${dest.toUpperCase()} env var`);
    return;
  }

  const ssIds = PROPOSAL_SS_IDS[dest] || [];
  const genericOpts = (meta.isCustom && rateFolderId)
    ? { label: meta.label, tier: meta.tier, nights: meta.nights, expCost: meta.expCost, rateFolderId }
    : null;
  if (!genericOpts && ssIds.length === 0) {
    console.log(`  ⚠  No source spreadsheet IDs for ${dest} — populate PROPOSAL_SS_IDS.${dest} in scraper.js`);
    return;
  }

  await buildPackageProposal(dest, ssIds, vpFolder, runDate, saleName, genericOpts)
    .then(file => {
      if (file) console.log(`\n📋  VP proposal ready (${dest}): ${file.webViewLink}`);
    })
    .catch(err => console.error(`Package proposal error (${dest}):`, err.message));
  });
});

// GET /stopsale/:dest?sale=...&client=...  → build stop sale report only (no scrape)
app.get('/stopsale/:destination?', async (req, res) => {
  const dest      = req.params.destination || 'laghi';
  const saleName  = req.query.sale || null;
  const runDate   = new Date().toISOString().slice(0, 10);
  const meta      = parseDestMeta(req.query, dest);
  const client    = sanitizeFolderName(req.query.client || '');
  let rateFolder  = DRIVE_FOLDERS[dest];
  let vpFolder    = VP_FOLDERS[dest];
  console.log(`\n🛑  Stop sale triggered — destination: ${dest}, sale: ${saleName || '(none)'}`);
  res.json({ status: 'started', destination: dest, sale: saleName, ts: new Date().toISOString() });

  withRunLog(req.query.run_id, async () => {
  if (client) {
    try { const f = await resolveClientFolders(client, dest); rateFolder = f.rateFolderId; vpFolder = f.clientFolderId; }
    catch (err) { console.error(`  ✗ ${err.message}`); return; }
  }
  if (!rateFolder || !vpFolder) {
    console.log(`  ⚠  Drive folder IDs not configured for ${dest}`);
    return;
  }

  await buildStopSaleReport(dest, rateFolder, vpFolder, runDate, saleName, meta.isCustom ? { label: meta.label, nights: meta.nights } : {})
    .then(file => {
      if (file) console.log(`\n🛑  Stop sale report ready (${dest}): ${file.webViewLink}`);
    })
    .catch(err => console.error(`Stop sale report error (${dest}):`, err.message));
  });
});

// Global lock — only one scrape (or stopsale/proposal) may use the browser at a time.
// If a second /run request arrives while one is in progress, it is queued and will
// start automatically once the current scrape finishes.
let scrapeQueue = Promise.resolve();

app.get('/run/:destination?', async (req, res) => {
  const dest = req.params.destination || null;
  const startFrom = parseInt(req.query.from || '0', 10) || 0;
  const endAt     = req.query.to !== undefined ? (parseInt(req.query.to, 10) || null) : null;
  const skipProposal = req.query.proposal === 'false';

  const client = sanitizeFolderName(req.query.client || '');
  const meta = parseDestMeta(req.query, dest);
  const customCities = meta.customCities;
  const customStars  = (String(req.query.tier || '').match(/\d/) || []).slice(0, 1);
  const customLabel  = meta.label;

  console.log(`\n🚀  Scrape triggered — destination: ${dest || 'ALL'}, from=${startFrom}, to=${endAt ?? 'end'}, proposal=${!skipProposal}`);
  res.json({ status: 'queued', destination: dest || 'all', from: startFrom, to: endAt, ts: new Date().toISOString() });

  // Chain onto the global queue so concurrent /run requests run sequentially
  const runId = req.query.run_id;
  scrapeQueue = scrapeQueue.then(() => withRunLog(runId, () => Promise.resolve().then(async () => {
      // With a client name, files go to Proposals/<Client>/<Destination>/ and outputs to Proposals/<Client>/
      let folders = null;
      if (client && dest) {
        try { folders = await resolveClientFolders(client, dest); console.log(`  📁  Client folder: ${client} → ${folders.clientFolderId}`); }
        catch (err) { console.error(`  ✗ ${err.message}`); throw err; }
      }
      const out = await runScraper(dest, startFrom, endAt, {
        rateFolderId: folders && folders.rateFolderId,
        customCities, customStars, customLabel,
      });
      return { ...out, folders };
    })
    .then(async ({ results, errors, folders }) => {
      console.log(`\n✅  Scrape complete. ${results.length} succeeded, ${errors.length} failed.`);
      if (errors.length) console.error('Errors:', errors);

      // Skip post-processing if ?proposal=false (not the final chunk of a split run)
      if (skipProposal) return;

      const runDate = new Date().toISOString().slice(0, 10);
      const saleName = req.query.sale || null;  // e.g. ?sale=VP+Flash+Jan+2027

      // Destinations to process (run for the requested dest, or all if unspecified)
      const destinations = dest ? [dest] : ['laghi','toscana','sardegna','liguria','puglia','puglia_5s'];

      for (const d of destinations) {
        const vpFolder   = (folders && folders.clientFolderId) || VP_FOLDERS[d];
        const rateFolder = (folders && folders.rateFolderId) || DRIVE_FOLDERS[d];

        // 1. Build VP package proposal (uses Google Sheets as source for Laghi;
        //    XLS Drive files as source for other destinations when IDs are available)
        const genericOpts = (meta.isCustom && d === dest) ? {
          label: meta.label, tier: meta.tier, nights: meta.nights, expCost: meta.expCost,
          rateFolderId: folders && folders.rateFolderId,
          fileIds: (results || []).map(r => r.driveId).filter(Boolean),
        } : null;
        if (vpFolder && ((PROPOSAL_SS_IDS[d] && PROPOSAL_SS_IDS[d].length > 0) || genericOpts)) {
          console.log(`\n📊  Building VP 2027 package proposal — ${d}…`);
          try {
            const proposalFile = await buildPackageProposal(d, PROPOSAL_SS_IDS[d] || [], vpFolder, runDate, saleName, genericOpts);
            if (proposalFile) console.log(`\n📋  VP proposal ready (${d}): ${proposalFile.webViewLink}`);
          } catch (err) {
            console.error(`Package proposal error (${d}):`, err.message);
          }
        } else {
          console.log(`\n📊  Skipping proposal for ${d} — no source spreadsheet IDs configured yet`);
        }

        // 2. Build stop sale report (reads XLS files from Drive rate folder)
        if (rateFolder && vpFolder) {
          console.log(`\n🛑  Building stop sale report — ${d}…`);
          try {
            const ssFile = await buildStopSaleReport(d, rateFolder, vpFolder, runDate, saleName, (meta.isCustom && d === dest) ? { label: meta.label, nights: meta.nights } : {});
            if (ssFile) console.log(`\n🛑  Stop sale report ready (${d}): ${ssFile.webViewLink}`);
          } catch (err) {
            console.error(`Stop sale report error (${d}):`, err.message);
          }
        } else {
          console.log(`\n🛑  Skipping stop sale for ${d} — Drive folder IDs not configured`);
        }
      }
    })
    ));
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`\n🏨  BHI Rate Scraper ready on port ${PORT}`);
  console.log(`   Health:  GET /health`);
  console.log(`   Run all: GET /run`);
  console.log(`   Run one: GET /run/laghi | /run/toscana | /run/sardegna | /run/liguria\n`);
});
