import { SPHttpClient } from '@microsoft/sp-http';

export type SeasonalThemeKey = 'Natal';

export interface ISeasonalThemeConfiguration {
  theme: SeasonalThemeKey;
  enabled: boolean;
  startDay: string;
  endDay: string;
}

export const SEASONAL_REFRESH_MS = 5 * 60 * 1000;
export const SEASONAL_REQUEST_TIMEOUT_MS = 10000;
const BRASILIA_TIME_ZONE = 'America/Sao_Paulo';

const dayKey = (year: number, month: number, day: number): string | undefined => {
  const date = new Date(Date.UTC(year, month - 1, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return undefined;
  return `${year.toString().padStart(4, '0')}-${month.toString().padStart(2, '0')}-${day.toString().padStart(2, '0')}`;
};

// As colunas são Somente data: seu dia de calendário não deve recuar ao converter meia-noite UTC para Brasília.
export const readSharePointCalendarDay = (value: unknown): string | undefined => {
  if (typeof value !== 'string') return undefined;
  const match = /^(\d{4})-(\d{2})-(\d{2})(?:T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?)?$/.exec(value);
  return match ? dayKey(Number(match[1]), Number(match[2]), Number(match[3])) : undefined;
};

export const getBrasiliaCalendarDay = (now: Date): string | undefined => {
  try {
    const formatted = new Intl.DateTimeFormat('en-GB', {
      timeZone: BRASILIA_TIME_ZONE, day: '2-digit', month: '2-digit', year: 'numeric'
    }).format(now);
    const match = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(formatted);
    return match ? dayKey(Number(match[3]), Number(match[2]), Number(match[1])) : undefined;
  } catch {
    return undefined;
  }
};

export const resolveSeasonalTheme = (configuration: ISeasonalThemeConfiguration | undefined, now = new Date()): SeasonalThemeKey | undefined => {
  if (!configuration?.enabled) return undefined;
  const today = getBrasiliaCalendarDay(now);
  return today && today >= configuration.startDay && today <= configuration.endDay ? configuration.theme : undefined;
};

// Um único agendamento de controle, no máximo cinco minutos, também alcança a próxima virada de dia em Brasília.
export const getSeasonalRefreshDelay = (now = new Date()): number => {
  try {
    const time = new Intl.DateTimeFormat('en-GB', {
      timeZone: BRASILIA_TIME_ZONE, hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false
    }).format(now).split(':').map(Number);
    if (time.length !== 3 || time.some(value => !Number.isFinite(value))) return SEASONAL_REFRESH_MS;
    const untilMidnight = ((24 - time[0] % 24) * 3600 - time[1] * 60 - time[2]) * 1000 - now.getMilliseconds();
    return Math.max(1, Math.min(SEASONAL_REFRESH_MS, untilMidnight));
  } catch {
    return SEASONAL_REFRESH_MS;
  }
};

export const getDevelopmentSeasonalPreview = (isServedFromLocalhost: boolean): SeasonalThemeKey | 'Original' | undefined => {
  // DEBUG é substituído pelo toolchain SPFx. A URL, sozinha, nunca habilita a prévia em produção.
  if (typeof DEBUG === 'undefined' || !DEBUG || !isServedFromLocalhost) return undefined;
  const preview = new URLSearchParams(window.location.search).get('grunnerThemePreview');
  return preview === 'Natal' || preview === 'Original' ? preview : undefined;
};

const isRecord = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object';

export const loadSeasonalThemeConfiguration = async (
  client: SPHttpClient, webUrl: string, signal: AbortSignal
): Promise<ISeasonalThemeConfiguration | undefined> => {
  try {
    const url = `${webUrl}/_api/web/lists/getbytitle('ConfiguracoesIntranet')/items?$select=Title,TemaAtivo,DataInicio,DataFim&$filter=Title eq 'Natal'&$top=2`;
    const response = await client.get(url, SPHttpClient.configurations.v1, { signal, cache: 'no-store' });
    if (!response.ok || signal.aborted) return undefined;
    const data: unknown = await response.json();
    if (!isRecord(data) || !Array.isArray(data.value) || data.value.length !== 1) return undefined;
    const item: unknown = data.value[0];
    if (!isRecord(item) || typeof item.Title !== 'string' || item.Title.trim().toLowerCase() !== 'natal'
      || typeof item.TemaAtivo !== 'boolean') return undefined;
    const startDay = readSharePointCalendarDay(item.DataInicio);
    const endDay = readSharePointCalendarDay(item.DataFim);
    if (!startDay || !endDay || startDay > endDay) return undefined;
    return { theme: 'Natal', enabled: item.TemaAtivo, startDay, endDay };
  } catch {
    // Configuração opcional: ausência da lista, falta de acesso e falha de rede preservam o cabeçalho original.
    return undefined;
  }
};
