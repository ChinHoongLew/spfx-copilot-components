import { describeAirQuality, describeWeatherCode, fetchWeather } from './WeatherService';

describe('WeatherService', () => {
  const realFetch = window.fetch;
  afterEach(() => { window.fetch = realFetch; });

  const respond = (routes: Record<string, unknown>): void => {
    window.fetch = jest.fn((input: RequestInfo | URL) => {
      const url = String(input);
      const key = Object.keys(routes).find(k => url.indexOf(k) !== -1);
      return Promise.resolve({ ok: key !== undefined, status: key ? 200 : 404, json: () => Promise.resolve(key ? routes[key] : {}) } as Response);
    }) as typeof fetch;
  };

  test('maps WMO codes and AQI bands', () => {
    expect(describeWeatherCode(2)).toBe('Partly cloudy');
    expect(describeWeatherCode(63)).toBe('Rain');
    expect(describeWeatherCode(95)).toBe('Thunderstorm');
    expect(describeAirQuality(42)).toBe('Good');
    expect(describeAirQuality(120)).toBe('Unhealthy for sensitive groups');
  });

  test('prefers the geocoding match in the requested country', async () => {
    respond({
      'geocoding-api': { results: [
        { name: 'Petaling Jaya', latitude: 1, longitude: 1, country: 'Indonesia', country_code: 'ID' },
        { name: 'Petaling Jaya', latitude: 3.1, longitude: 101.6, country: 'Malaysia', country_code: 'MY', admin1: 'Selangor' }
      ] },
      'api.open-meteo.com/v1/forecast': { current: { temperature_2m: 31.4, weather_code: 80 } },
      'air-quality-api': { current: { us_aqi: 57 } }
    });
    const weather = await fetchWeather('Petaling Jaya', 'Malaysia');
    expect(weather).toEqual({
      temperatureC: 31, temperatureF: 89, condition: 'Rain showers', location: 'Petaling Jaya, Selangor',
      airQualityIndex: 57, airQualityLabel: 'Moderate'
    });
    expect(String((window.fetch as jest.Mock).mock.calls[1][0])).toContain('latitude=3.1&longitude=101.6');
  });

  test('still returns weather when air quality is unavailable, and nothing for an unknown place', async () => {
    respond({
      'geocoding-api': { results: [{ name: 'Oslo', latitude: 59.9, longitude: 10.7, country: 'Norway' }] },
      'api.open-meteo.com/v1/forecast': { current: { temperature_2m: -3, weather_code: 71 } }
    });
    expect(await fetchWeather('Oslo', '')).toMatchObject({ temperatureC: -3, condition: 'Snow', airQualityIndex: undefined });

    respond({ 'geocoding-api': {} });
    expect(await fetchWeather('Nowhere', '')).toBeUndefined();
  });
});
