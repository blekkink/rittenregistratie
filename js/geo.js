// Locatie bepalen (GPS) en omzetten naar een adres.
// Nederland: PDOK Locatieserver (Kadaster, BAG-adressen). Buitenland of geen adres dichtbij:
// OpenStreetMap Nominatim. Er wordt alleen een coördinaat verstuurd, verder niets.

const PDOK_URL = 'https://api.pdok.nl/bzk/locatieserver/search/v3_1/reverse';
const NOMINATIM_URL = 'https://nominatim.openstreetmap.org/reverse';

const MESSAGES = {
  1: 'Geen toestemming voor je locatie. Sta locatie toe voor deze app (iPhone: Instellingen › Privacy en beveiliging › Locatievoorzieningen › Safari-websites › ‘Bij gebruik van app’).',
  2: 'Je locatie is nu niet beschikbaar (geen GPS-ontvangst?).',
  3: 'Het bepalen van je locatie duurde te lang.',
};

/**
 * Bepaalt de huidige positie. Volgt de GPS maximaal `maxWait` ms en stopt zodra de
 * nauwkeurigheid goed genoeg is. Geeft { lat, lon, acc, time } (acc in meters, time in ms).
 * Met `signal` (AbortController) stop je eerder; je krijgt dan de beste positie tot dat moment.
 */
export function locate({ onProgress, maxWait = 12000, goodAccuracy = 25, signal } = {}) {
  return new Promise((resolve, reject) => {
    if (!('geolocation' in navigator)) {
      reject(new Error('Dit toestel of deze browser kan geen locatie bepalen.'));
      return;
    }
    let best = null;
    let done = false;
    let watchId = null;
    let timer = null;
    const finish = (error) => {
      if (done) return;
      done = true;
      clearTimeout(timer);
      if (watchId != null) navigator.geolocation.clearWatch(watchId);
      if (best) resolve(best);
      else reject(error || new Error(MESSAGES[3]));
    };
    if (signal) {
      const onAbort = () => finish(new Error('Het bepalen van je locatie is afgebroken.'));
      if (signal.aborted) {
        onAbort();
        return;
      }
      signal.addEventListener('abort', onAbort, { once: true });
    }
    const onPosition = (pos) => {
      if (done) return;
      const c = pos.coords;
      const p = { lat: c.latitude, lon: c.longitude, acc: Math.round(c.accuracy || 0), time: Date.now() };
      if (!best || p.acc <= best.acc) {
        best = p;
        if (onProgress) onProgress(p);
      }
      if (p.acc <= goodAccuracy) finish();
    };
    const onError = (e) => {
      if (e.code === 1 || !best) finish(new Error(MESSAGES[e.code] || e.message || MESSAGES[2]));
    };
    try {
      watchId = navigator.geolocation.watchPosition(onPosition, onError, {
        enableHighAccuracy: true,
        maximumAge: 0,
        timeout: maxWait,
      });
    } catch (e) {
      finish(e);
      return;
    }
    timer = setTimeout(() => finish(), maxWait);
  });
}

async function fetchJson(url, timeoutMs = 8000) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  try {
    const res = await fetch(url, { signal: ctrl.signal, headers: { Accept: 'application/json' } });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return await res.json();
  } finally {
    clearTimeout(timer);
  }
}

export function formatPostcode(pc) {
  const raw = String(pc || '').trim();
  const m = raw.replace(/\s+/g, '').toUpperCase().match(/^(\d{4})([A-Z]{2})$/);
  return m ? `${m[1]} ${m[2]}` : raw;
}

function formatPdok(d) {
  if (d.straatnaam && d.woonplaatsnaam) {
    const nr = d.huis_nlt || d.huisnummer || '';
    const street = nr ? `${d.straatnaam} ${nr}` : d.straatnaam;
    const town = [formatPostcode(d.postcode), d.woonplaatsnaam].filter(Boolean).join(' ');
    return `${street}, ${town}`;
  }
  return String(d.weergavenaam || '').replace(/\b(\d{4})([A-Z]{2})\b/, '$1 $2');
}

function formatNominatim(j) {
  const a = (j && j.address) || {};
  const road = a.road || a.pedestrian || a.footway || a.cycleway || a.path || a.square || a.place || a.neighbourhood || a.suburb || '';
  const street = road ? (a.house_number ? `${road} ${a.house_number}` : road) : '';
  const city = a.city || a.town || a.village || a.municipality || a.hamlet || '';
  const pc = a.country_code === 'nl' ? formatPostcode(a.postcode) : a.postcode || '';
  const town = [pc, city].filter(Boolean).join(' ');
  const country = a.country_code && a.country_code !== 'nl' ? a.country : '';
  return [street, town, country].filter(Boolean).join(', ') || (j && j.display_name) || '';
}

/** Zoekt het adres bij een coördinaat. Geeft { address, source, distance }. */
export async function reverseGeocode(lat, lon) {
  const la = lat.toFixed(6);
  const lo = lon.toFixed(6);
  let pdok = null;
  let firstError = null;
  try {
    const fields = 'weergavenaam,straatnaam,huis_nlt,huisnummer,postcode,woonplaatsnaam,afstand';
    const j = await fetchJson(`${PDOK_URL}?lat=${la}&lon=${lo}&type=adres&rows=1&fl=${fields}`);
    const d = j && j.response && j.response.docs && j.response.docs[0];
    if (d) {
      pdok = { address: formatPdok(d), source: 'PDOK', distance: d.afstand != null ? Math.round(d.afstand) : null };
      // Ver van het dichtstbijzijnde Nederlandse adres (bijv. in het buitenland): probeer OpenStreetMap.
      if (pdok.distance == null || pdok.distance <= 150) return pdok;
    }
  } catch (e) {
    firstError = e;
  }
  try {
    const j = await fetchJson(`${NOMINATIM_URL}?format=jsonv2&lat=${la}&lon=${lo}&zoom=18&addressdetails=1&accept-language=nl`);
    const address = formatNominatim(j);
    if (address) return { address, source: 'OpenStreetMap', distance: null };
  } catch (e) {
    firstError = firstError || e;
  }
  if (pdok) return pdok;
  throw firstError || new Error('Geen adres gevonden voor deze locatie.');
}

export function distanceMeters(lat1, lon1, lat2, lon2) {
  const rad = Math.PI / 180;
  const dLat = (lat2 - lat1) * rad;
  const dLon = (lon2 - lon1) * rad;
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLon / 2) ** 2;
  return 2 * 6371000 * Math.asin(Math.min(1, Math.sqrt(a)));
}

/** Dichtstbijzijnde vaste locatie binnen `radius` meter, of null. */
export function matchPlace(lat, lon, places, radius = 150) {
  let best = null;
  for (const p of places || []) {
    if (!Number.isFinite(p.lat) || !Number.isFinite(p.lon)) continue;
    const d = distanceMeters(lat, lon, p.lat, p.lon);
    if (d <= radius && (!best || d < best.distance)) best = { place: p, distance: d };
  }
  return best;
}
