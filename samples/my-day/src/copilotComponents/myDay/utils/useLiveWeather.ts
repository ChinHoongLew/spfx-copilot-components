import * as React from 'react';

import type { IWeather } from '../models/myDay';
import { fetchWeather } from '../services/WeatherService';

/** Wait for typing in the settings drawer to settle before calling the weather service. */
const DEBOUNCE_MS = 700;

/**
 * Loads live current weather for `city` / `country` while `enabled`.
 * Returns `undefined` while loading, when disabled, or when the place or
 * service is unavailable (the weather card is then simply hidden).
 */
export const useLiveWeather = (enabled: boolean, city: string, country: string): IWeather | undefined => {
  const [weather, setWeather] = React.useState<IWeather | undefined>(undefined);

  React.useEffect(() => {
    if (!enabled || !city.trim()) {
      setWeather(undefined);
      return;
    }
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : undefined;
    const timer = window.setTimeout(() => {
      fetchWeather(city, country, controller?.signal).then(
        (result) => setWeather(result),
        (error: unknown) => {
          if ((error as { name?: string })?.name === 'AbortError') return;
          console.warn('[My Day] Could not load weather', error);
          setWeather(undefined);
        }
      );
    }, DEBOUNCE_MS);
    return () => {
      window.clearTimeout(timer);
      controller?.abort();
    };
  }, [enabled, city, country]);

  return weather;
};
