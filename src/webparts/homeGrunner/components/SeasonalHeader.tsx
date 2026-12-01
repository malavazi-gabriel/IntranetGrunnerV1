import * as React from 'react';
import { createPortal } from 'react-dom';
import { SPHttpClient } from '@microsoft/sp-http';
import styles from './HomeGrunner.module.scss';
import {
  getDevelopmentSeasonalPreview, getSeasonalRefreshDelay, ISeasonalThemeConfiguration,
  loadSeasonalThemeConfiguration, resolveSeasonalTheme, SEASONAL_REQUEST_TIMEOUT_MS, SeasonalThemeKey
} from '../services/SeasonalThemeService';

interface ISeasonalHeaderProps {
  className: string;
  client: SPHttpClient;
  webUrl: string;
  isServedFromLocalhost: boolean;
  avatarDecorationTarget?: React.RefObject<HTMLSpanElement>;
  greetingTarget?: React.RefObject<HTMLSpanElement>;
  children: React.ReactNode;
}

const colors = ['#ed7276', '#acd56d', '#f3d47b', '#84c4e8'];
const lights = Array.from({ length: 18 }, (_, index) => ({
  '--light-color': colors[index % colors.length], animationDuration: `${4 + index % 4 * 0.8}s`,
  animationDelay: `${-index % 5 * 0.8}s`
} as React.CSSProperties));
const snowflakes = Array.from({ length: 24 }, (_, index) => ({
  left: `${1 + index * 37 % 97}%`, width: `${3 + index % 4 * 1.3}px`,
  animationDuration: `${7 + index % 7 * 1.75}s`, animationDelay: `${-(index * 11 % 17)}s`,
  '--snow-size': `${3 + index % 4 * 1.3}px`, '--snow-drift': `${(index % 2 ? -1 : 1) * (8 + index % 5 * 7)}px`,
  '--snow-opacity': 0.28 + index * 7 % 5 * 0.07
} as React.CSSProperties));

// Geometria pequena e fixa; o React não participa dos frames da simulação.
const LIGHT_SEGMENTS = 48;
const LIGHT_MAX_DISPLACEMENT = 7;
const LIGHT_INFLUENCE_RADIUS = 125;
const LIGHT_POINTER_REACH = 38;
const LIGHT_INPUT_RELEASE_SECONDS = 0.045;
const clamp = (value: number, limit: number): number => Math.max(-limit, Math.min(limit, value));
const restingLightY = (position: number): number => 3 + 20 * position * (1 - position);

const ChristmasLightString = React.memo(() => {
  const rootRef = React.useRef<HTMLDivElement>(null);
  const cordRef = React.useRef<SVGPathElement>(null);

  React.useLayoutEffect(() => {
    const root = rootRef.current;
    const cord = cordRef.current;
    const header = root?.closest('header');
    if (!root || !cord || !header) return;
    const bulbs = Array.from(root.querySelectorAll<HTMLElement>(`.${styles.christmasBulbMount}`));
    const offsets = new Float64Array(LIGHT_SEGMENTS + 1);
    const velocities = new Float64Array(LIGHT_SEGMENTS + 1);
    const pendingImpulses = new Float64Array(LIGHT_SEGMENTS + 1);
    const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)');
    const mouseAvailable = window.matchMedia('(min-width: 851px) and (hover: hover) and (pointer: fine)');
    let bounds = root.getBoundingClientRect();
    let frame: number | undefined;
    let previousFrame: number | undefined;
    let previousPointer: { x: number; y: number; time: number } | undefined;

    const canInteract = (): boolean => !document.hidden && !reducedMotion.matches && mouseAvailable.matches && bounds.width > 0;
    const draw = (): void => {
      const width = bounds.width;
      if (width <= 0) return;
      // Segmentos curtos com junções arredondadas evitam overshoot da curva além dos 7 px.
      cord.setAttribute('d', Array.from(offsets, (offset, index) =>
        `${index ? 'L' : 'M'}${(width * index / LIGHT_SEGMENTS).toFixed(3)},${(restingLightY(index / LIGHT_SEGMENTS) + offset).toFixed(3)}`
      ).join(' '));
      const visibleCount = window.innerWidth <= 480 ? 10 : window.innerWidth <= 850 ? 12 : lights.length;
      bulbs.forEach((bulb, index) => {
        if (index >= visibleCount) return;
        const position = (index + 0.5) / visibleCount;
        const segment = position * LIGHT_SEGMENTS;
        const left = Math.floor(segment);
        const fraction = segment - left;
        const leftY = restingLightY(left / LIGHT_SEGMENTS) + offsets[left];
        const rightY = restingLightY((left + 1) / LIGHT_SEGMENTS) + offsets[left + 1];
        const y = leftY + (rightY - leftY) * fraction;
        const velocity = velocities[left] + (velocities[left + 1] - velocities[left]) * fraction;
        const tilt = clamp(Math.atan2(rightY - leftY, width / LIGHT_SEGMENTS) * 180 / Math.PI + velocity * 0.12, 7);
        bulb.style.transform = `translate3d(${(width * position - 3.5).toFixed(3)}px,${y.toFixed(3)}px,0) rotate(${tilt.toFixed(3)}deg)`;
      });
    };
    const clearPointer = (): void => { previousPointer = undefined; pendingImpulses.fill(0); };
    const reset = (): void => {
      if (frame !== undefined) window.cancelAnimationFrame(frame);
      frame = undefined;
      previousFrame = undefined;
      clearPointer();
      offsets.fill(0);
      velocities.fill(0);
      draw();
    };
    const animate = (timestamp: number): void => {
      frame = undefined;
      if (!canInteract()) { reset(); return; }
      const elapsed = previousFrame === undefined ? 1 / 60 : Math.max(0, Math.min((timestamp - previousFrame) / 1000, 1 / 30));
      previousFrame = timestamp;
      // Passos limitados tornam a mola estável mesmo após frames demorados.
      const steps = Math.max(1, Math.ceil(elapsed * 120));
      const step = elapsed / steps;
      const release = 1 - Math.exp(-step / LIGHT_INPUT_RELEASE_SECONDS);
      let moving = false;
      for (let index = 1; index < LIGHT_SEGMENTS; index++) {
        for (let substep = 0; substep < steps; substep++) {
          // Transfere somente o impulso recebido: a energia não depende de quantos frames há entre eventos.
          const transferred = pendingImpulses[index] * release;
          pendingImpulses[index] -= transferred;
          velocities[index] = clamp(velocities[index] + transferred - (150 * offsets[index] + 24 * velocities[index]) * step, 45);
          const next = offsets[index] + velocities[index] * step;
          offsets[index] = clamp(next, LIGHT_MAX_DISPLACEMENT);
          if (next !== offsets[index]) velocities[index] = 0;
        }
        if (Math.abs(offsets[index]) > 0.015 || Math.abs(velocities[index]) > 0.15 || Math.abs(pendingImpulses[index]) > 0.02) moving = true;
      }
      if (moving) {
        draw();
        frame = window.requestAnimationFrame(animate);
      } else {
        offsets.fill(0);
        velocities.fill(0);
        pendingImpulses.fill(0);
        previousFrame = undefined;
        draw();
      }
    };
    const updateBounds = (): void => {
      bounds = root.getBoundingClientRect();
      reset();
    };
    const onPointerMove = (event: PointerEvent): void => {
      if (event.pointerType !== 'mouse' || !canInteract()) return;
      const x = event.clientX - bounds.left;
      const y = event.clientY - bounds.top;
      if (x < 0 || x > bounds.width || Math.abs(y - restingLightY(x / bounds.width)) >= LIGHT_POINTER_REACH) { clearPointer(); return; }
      const pointer = { x, y, time: event.timeStamp };
      if (!previousPointer) { previousPointer = pointer; return; }
      if (previousPointer.x === x && previousPointer.y === y) return;
      const previous = previousPointer;
      previousPointer = pointer;
      const seconds = (pointer.time - previous.time) / 1000;
      // Descarta saltos de entrada após pausas; não armazena força por tempo parado.
      if (seconds <= 0 || seconds > 0.15) return;
      const midpointX = (x + previous.x) / 2;
      const midpointY = (y + previous.y) / 2;
      const proximity = Math.max(0, 1 - Math.abs(midpointY - restingLightY(midpointX / bounds.width)) / LIGHT_POINTER_REACH);
      const impulse = clamp((y - previous.y + (x - previous.x) * 0.26) * 10, 1350 * Math.min(seconds, 0.08)) * proximity;
      if (Math.abs(impulse) < 0.001) return;
      for (let index = 1; index < LIGHT_SEGMENTS; index++) {
        const position = index / LIGHT_SEGMENTS;
        const distance = Math.abs(bounds.width * position - midpointX) / LIGHT_INFLUENCE_RADIUS;
        if (distance >= 1) continue;
        const influence = Math.pow(1 - distance * distance, 2) * Math.sin(Math.PI * position);
        pendingImpulses[index] = clamp(pendingImpulses[index] + impulse * influence, 120);
      }
      if (frame === undefined) frame = window.requestAnimationFrame(animate);
    };
    const onScroll = (): void => { bounds = root.getBoundingClientRect(); clearPointer(); };
    const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(updateBounds) : undefined;
    observer?.observe(root);
    header.addEventListener('pointerenter', onScroll, { passive: true });
    header.addEventListener('pointermove', onPointerMove, { passive: true });
    header.addEventListener('pointerleave', clearPointer, { passive: true });
    window.addEventListener('scroll', onScroll, { passive: true, capture: true });
    window.addEventListener('resize', updateBounds, { passive: true });
    document.addEventListener('visibilitychange', updateBounds);
    reducedMotion.addEventListener('change', updateBounds);
    mouseAvailable.addEventListener('change', updateBounds);
    draw();
    return () => {
      if (frame !== undefined) window.cancelAnimationFrame(frame);
      observer?.disconnect();
      header.removeEventListener('pointerenter', onScroll);
      header.removeEventListener('pointermove', onPointerMove);
      header.removeEventListener('pointerleave', clearPointer);
      window.removeEventListener('scroll', onScroll, true);
      window.removeEventListener('resize', updateBounds);
      document.removeEventListener('visibilitychange', updateBounds);
      reducedMotion.removeEventListener('change', updateBounds);
      mouseAvailable.removeEventListener('change', updateBounds);
    };
  }, []);

  return (
    <div ref={rootRef} className={styles.christmasLights} aria-hidden="true">
      <svg className={styles.christmasCord} focusable="false"><path ref={cordRef} /></svg>
      <div>
        {lights.map((style, index) => (
          <span key={index} className={styles.christmasBulbMount}>
            <span className={styles.christmasBulb} style={style} />
          </span>
        ))}
      </div>
    </div>
  );
});
ChristmasLightString.displayName = 'ChristmasLightString';

const ChristmasDecorations = React.memo(() => (
  <div className={styles.seasonalDecorations}>
    <ChristmasLightString />
    <div className={styles.christmasSnow} aria-hidden="true">
      {snowflakes.map((style, index) => <span key={index} className={styles.christmasSnowflake} style={style} />)}
    </div>
  </div>
));
ChristmasDecorations.displayName = 'ChristmasDecorations';

let christmasHatInstance = 0;
const ChristmasAvatarHat = React.memo(() => {
  // React 17: IDs locais e estáveis evitam colisões entre gradientes de múltiplas Home.
  const [id] = React.useState(() => `grunner-hat-${++christmasHatInstance}`);
  return (
    <svg className={styles.christmasAvatarHat} viewBox="0 -38 100 60" aria-hidden="true" focusable="false">
      <defs>
        <linearGradient id={`${id}-cloth`} x1="14" y1="-24" x2="80" y2="10" gradientUnits="userSpaceOnUse">
          <stop stopColor="#a51e33" />
          <stop offset="0.34" stopColor="#e34753" />
          <stop offset="0.67" stopColor="#c82e40" />
          <stop offset="1" stopColor="#871b2c" />
        </linearGradient>
        <linearGradient id={`${id}-fold`} x1="24" y1="-22" x2="46" y2="-2" gradientUnits="userSpaceOnUse">
          <stop stopColor="#731528" stopOpacity="0.65" />
          <stop offset="1" stopColor="#a32135" stopOpacity="0" />
        </linearGradient>
        <linearGradient id={`${id}-sheen`} x1="29" y1="-32" x2="65" y2="-13" gradientUnits="userSpaceOnUse">
          <stop stopColor="#ffd0c4" stopOpacity="0.27" />
          <stop offset="1" stopColor="#f78682" stopOpacity="0" />
        </linearGradient>
        <linearGradient id={`${id}-fur`} x1="48" y1="-15" x2="50" y2="15" gradientUnits="userSpaceOnUse">
          <stop stopColor="#fffef7" />
          <stop offset="0.55" stopColor="#f5f4e9" />
          <stop offset="1" stopColor="#d4ddd1" />
        </linearGradient>
        <radialGradient id={`${id}-puff`} cx="0.33" cy="0.25" r="0.78">
          <stop stopColor="#fffef9" />
          <stop offset="0.64" stopColor="#f5f4e9" />
          <stop offset="1" stopColor="#cfd8cb" />
        </radialGradient>
        <filter id={`${id}-contact`} x="-20%" y="-100%" width="140%" height="300%" colorInterpolationFilters="sRGB">
          <feGaussianBlur stdDeviation="1.3" />
        </filter>
      </defs>
      {/* O arco de apoio e o pivô compartilham o centro do avatar circular. */}
      <path d="M11.7 14.5A53.2 53.2 0 0 1 88.3 14.5" fill="none" stroke="#0c180e" strokeOpacity="0.35" strokeWidth="3.2" filter={`url(#${id}-contact)`} />
      <path fill={`url(#${id}-cloth)`} d="M8 9C11-2 18-14 31-21C24-21 17-17 13-9C11-5 5-8 6-14C9-27 26-37 43-34C65-32 82-12 94 10C66-6 34-9 8 9Z" />
      <path fill={`url(#${id}-fold)`} d="M31-21C24-13 23-5 27 1L48-7C43-15 39-20 31-21Z" />
      <path fill="#74192a" opacity="0.22" d="M62-24C76-14 87-2 94 10L80 4C76-8 71-17 62-24Z" />
      <path fill={`url(#${id}-sheen)`} d="M23-28C36-36 54-26 68-13C51-25 36-31 23-28Z" />
      <path d="M30-19C27-14 27-8 30-4" fill="none" stroke="#f7797d" strokeOpacity="0.4" strokeWidth="1.3" strokeLinecap="round" />
      <path fill={`url(#${id}-fur)`} d="M4.2 5.3C14.8-7.2 31.4-14.5 50-14.5C68.6-14.5 85.2-7.2 95.8 5.3C98.5 8.7 94.5 15.6 90.9 15L88.3 13.05A53.2 53.2 0 0 0 11.7 13.05C7.6 16.1 1.7 9.3 4.2 5.3Z" />
      <path d="M6.5 5.9C18-6.2 33-12.6 50-12.6C67-12.6 82-6.2 93.5 5.9" fill="none" stroke="#fffef8" strokeOpacity="0.85" strokeWidth="1.6" strokeLinecap="round" />
      <path d="M12.4 13A53 53 0 0 1 87.6 13" fill="none" stroke="#b9c8b8" strokeOpacity="0.45" strokeWidth="0.9" />
      <path d="M15 2L16.8-0.3M25-5L26-7.2M38-9L38.4-11M52-10.6L52-12.5M65-8L64.5-10M78-2L77-4.3M88 5L86.6 3" fill="none" stroke="#fffef8" strokeOpacity="0.65" strokeWidth="1.2" strokeLinecap="round" />
      <path fill={`url(#${id}-puff)`} d="M4.2-15.2C6-17 8.8-17.4 10.2-16.7C12-17 14.5-15.5 14.9-13.6C16.4-12.4 17.1-10.3 16.3-8.5C16.8-6.2 15.6-4 13.5-3.4C12.1-1.9 9.5-1.6 7.7-2.7C5.5-2.5 3.4-4.3 3.2-6.4C1.9-8 2.4-10.6 3.4-11.6C2.9-13 3.4-14.6 4.2-15.2Z" />
      <path d="M5.6-12.5C6.3-14.2 8-14.8 9.5-14M4.8-7.5C4.5-5.7 6-4.2 7.5-4.4M11.8-4.1C13.5-4.6 14.4-5.5 14.7-7" fill="none" stroke="#fffef8" strokeOpacity="0.8" strokeWidth="1.1" strokeLinecap="round" />
    </svg>
  );
});
ChristmasAvatarHat.displayName = 'ChristmasAvatarHat';

const ChristmasGreeting = React.memo(() => (
  <span className={styles.christmasGreeting}>
    <svg width="11" height="11" viewBox="0 0 16 16" aria-hidden="true" focusable="false"><path d="M8 0L10 6L16 8L10 10L8 16L6 10L0 8L6 6Z" fill="currentColor" /></svg>
    <span>Feliz Natal e Boas Festas!</span>
  </span>
));
ChristmasGreeting.displayName = 'ChristmasGreeting';

// Registro de renderizadores sazonais. Somente Natal está implementado.
const decorations: Record<SeasonalThemeKey, React.ComponentType> = { Natal: ChristmasDecorations };

const SeasonalHeader: React.FunctionComponent<ISeasonalHeaderProps> = ({ className, client, webUrl, isServedFromLocalhost, avatarDecorationTarget, greetingTarget, children }) => {
  const [theme, setTheme] = React.useState<SeasonalThemeKey>();

  React.useEffect(() => {
    const preview = getDevelopmentSeasonalPreview(isServedFromLocalhost);
    if (preview) {
      setTheme(preview === 'Natal' ? 'Natal' : undefined);
      return;
    }
    let stopped = false;
    let configuration: ISeasonalThemeConfiguration | undefined;
    let timer: number | undefined;
    let requestTimeout: number | undefined;
    const requests = new Set<AbortController>();

    const evaluate = (): void => {
      if (!stopped) setTheme(resolveSeasonalTheme(configuration));
    };
    const refresh = async (): Promise<void> => {
      if (stopped) return;
      evaluate();
      if (timer !== undefined) window.clearTimeout(timer);
      timer = undefined;
      if (document.hidden) return;
      timer = window.setTimeout(() => { refresh().catch(() => { if (!stopped) setTheme(undefined); }); }, getSeasonalRefreshDelay());
      if (requests.size > 0) return;
      const controller = new AbortController();
      requests.add(controller);
      try {
        const next = await Promise.race([
          loadSeasonalThemeConfiguration(client, webUrl, controller.signal),
          new Promise<undefined>(resolve => {
            requestTimeout = window.setTimeout(() => { controller.abort(); resolve(undefined); }, SEASONAL_REQUEST_TIMEOUT_MS);
          })
        ]);
        if (!stopped) {
          configuration = next;
          evaluate();
        }
      } finally {
        if (requestTimeout !== undefined) window.clearTimeout(requestTimeout);
        requestTimeout = undefined;
        requests.delete(controller);
      }
    };
    const onVisibility = (): void => { refresh().catch(() => { if (!stopped) setTheme(undefined); }); };
    document.addEventListener('visibilitychange', onVisibility);
    window.addEventListener('focus', onVisibility);
    refresh().catch(() => { if (!stopped) setTheme(undefined); });
    return () => {
      stopped = true;
      requests.forEach(request => request.abort());
      if (timer !== undefined) window.clearTimeout(timer);
      if (requestTimeout !== undefined) window.clearTimeout(requestTimeout);
      document.removeEventListener('visibilitychange', onVisibility);
      window.removeEventListener('focus', onVisibility);
    };
  }, [client, webUrl, isServedFromLocalhost]);

  const Decoration = theme ? decorations[theme] : undefined;
  return (
    <>
      <header className={theme === 'Natal' ? `${className} ${styles.headerChristmas}` : className}>
        {children}
        {Decoration && <Decoration />}
      </header>
      {theme === 'Natal' && avatarDecorationTarget?.current && createPortal(<ChristmasAvatarHat />, avatarDecorationTarget.current)}
      {theme === 'Natal' && greetingTarget?.current && createPortal(<ChristmasGreeting />, greetingTarget.current)}
    </>
  );
};

export default SeasonalHeader;
