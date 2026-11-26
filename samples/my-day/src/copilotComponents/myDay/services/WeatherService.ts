import type { IWeather } from '../models/myDay';

/**
 * Live current conditions from Open-Meteo (https://open-meteo.com) - free and
 * keyless. Only the city / country name and the resolved coordinates are sent.
 */
const GEOCODING_URL = 'https://geocoding-api.open-meteo.com/v1/search';
const FORECAST_URL = 'https://api.open-meteo.com/v1/forecast';
const AIR_QUALITY_URL = 'https://air-quality-api.open-meteo.com/v1/air-quality';

interface IGeocodingResult {
  name: string;
  latitude: number;
  longitude: number;
  country?: string;
  country_code?: string;
  admin1?: string;
}

/** WMO weather interpretation codes (used by Open-Meteo) to a short condition. */
export const describeWeatherCode = (code: number): string => {
  if (code === 0) return 'Clear';
  if (code === 1) return 'Mainly clear';
  if (code === 2) return 'Partly cloudy';
  if (code === 3) return 'Overcast';
  if (code === 45 || code === 48) return 'Fog';
  if (code >= 51 && code <= 57) return 'Drizzle';
  if (code >= 61 && code <= 67) return 'Rain';
  if (code >= 71 && code <= 77) return 'Snow';
  if (code >= 80 && code <= 82) return 'Rain showers';
  if (code === 85 || code === 86) return 'Snow showers';
  if (code >= 95) return 'Thunderstorm';
  return 'Clear';
};

/** US AQI bands. */
export const describeAirQuality = (aqi: number): string => {
  if (aqi <= 50) return 'Good';
  if (aqi <= 100) return 'Moderate';
  if (aqi <= 150) return 'Unhealthy for sensitive groups';
  if (aqi <= 200) return 'Unhealthy';
  if (aqi <= 300) return 'Very unhealthy';
  return 'Hazardous';
};

const getJson = async <T>(url: string, signal?: AbortSignal): Promise<T> => {
  const response = await fetch(url, { signal });
  if (!response.ok) {
    throw new Error(`Weather service returned ${response.status}`);
  }
  return (await response.json()) as T;
};

/** Prefers the geocoding match in the requested country (by name or ISO code). */
const pickLocation = (results: IGeocodingResult[], country: string): IGeocodingResult | undefined => {
  const wanted = country.trim().toLowerCase();
  if (wanted) {
    const match = results.find(
      (r) => r.country?.toLowerCase() === wanted || r.country_code?.toLowerCase() === wanted
    );
    if (match) {
      return match;
    }
  }
  return results[0];
};

/**
 * Resolves `city` (optionally narrowed by `country`) and returns its current
 * weather, or `undefined` when the place cannot be found.
 */
export const fetchWeather = async (city: string, country: string, signal?: AbortSignal): Promise<IWeather | undefined> => {
  const name = city.trim();
  if (!name) {
    return undefined;
  }

  const geo = await getJson<{ results?: IGeocodingResult[] }>(
    `${GEOCODING_URL}?name=${encodeURIComponent(name)}&count=10&language=en&format=json`,
    signal
  );
  const place = pickLocation(geo.results ?? [], country);
  if (!place) {
    return undefined;
  }

  const coords = `latitude=${place.latitude}&longitude=${place.longitude}`;
  const [current, air] = await Promise.all([
    getJson<{ current?: { temperature_2m?: number; weather_code?: number } }>(
      `${FORECAST_URL}?${coords}&current=temperature_2m,weather_code&timezone=auto`,
      signal
    ),
    // Air quality is a nice-to-have; the card still renders without it.
    getJson<{ current?: { us_aqi?: number } }>(`${AIR_QUALITY_URL}?${coords}&current=us_aqi`, signal).catch(
      () => undefined
    )
  ]);

  const temperatureC = current.current?.temperature_2m;
  if (temperatureC === undefined) {
    return undefined;
  }
  const aqi = air?.current?.us_aqi;

  return {
    temperatureC: Math.round(temperatureC),
    temperatureF: Math.round((temperatureC * 9) / 5 + 32),
    condition: describeWeatherCode(current.current?.weather_code ?? 0),
    location: [place.name, place.admin1 || place.country].filter(Boolean).join(', '),
    airQualityIndex: aqi === undefined ? undefined : Math.round(aqi),
    airQualityLabel: aqi === undefined ? undefined : describeAirQuality(aqi)
  };
};
