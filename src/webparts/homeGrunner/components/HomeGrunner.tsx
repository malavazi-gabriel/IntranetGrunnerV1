import * as React from 'react';
import styles from './HomeGrunner.module.scss';
import { IHomeGrunnerProps } from './IHomeGrunnerProps';
import { SPHttpClient, ISPHttpClientOptions } from '@microsoft/sp-http';
import { MenuChamados } from '../../../shared/components/MenuChamado/MenuChamados';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { FocusTrapZone } from '@fluentui/react/lib/FocusTrapZone';
import SeasonalHeader from './SeasonalHeader';

const logoGrunner = "https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SiteAssets/Logos/logo-grunner.png";
const logoCompleta = "https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SiteAssets/Logos/logo.png";

const HeaderProfileAvatar: React.FunctionComponent<{ photoUrl: string }> = ({ photoUrl }) => {
  const [failedPhotoUrl, setFailedPhotoUrl] = React.useState<string>();
  return failedPhotoUrl === photoUrl ? (
    <svg className={`${styles.userAvatar} ${styles.userAvatarFallback}`} viewBox="0 0 85 85" role="img" aria-label="Perfil do colaborador sem foto">
      <circle cx="42.5" cy="30" r="14" fill="currentColor" opacity="0.8" />
      <path d="M14 82V72C14 56 26 49 42.5 49S71 56 71 72V82Z" fill="currentColor" opacity="0.8" />
    </svg>
  ) : <img src={photoUrl} alt="Perfil" className={styles.userAvatar} onError={() => setFailedPhotoUrl(photoUrl)} />;
};

interface INewsVideo {
  url: string;
  isMp4: boolean;
  embedUrl?: string;
}

interface INoticiaLink {
  ID: number;
  Title: string;
  Resumo?: string;
  Created?: string;
  StatusNoticia?: unknown;
  ConteudoNoticia?: string;
  VideoURL?: unknown;
}

const getHyperlinkUrl = (value: unknown): string => {
  if (typeof value === 'string') return value.trim();
  if (value && typeof value === 'object') {
    const url = (value as { Url?: unknown }).Url;
    if (typeof url === 'string') return url.trim();
  }
  return '';
};

const getNewsVideo = (value: unknown): INewsVideo => {
  const url = getHyperlinkUrl(value);
  try {
    if (!url) return { url: '', isMp4: false };
    const parsed = new URL(url, window.location.href);
    if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') return { url: '', isMp4: false };
    const video: INewsVideo = { url, isMp4: /\.mp4$/i.test(parsed.pathname) };
    const host = parsed.hostname.toLowerCase().replace(/^(www\.|m\.|music\.)/, '');
    if (host !== 'youtu.be' && host !== 'youtube.com' && host !== 'youtube-nocookie.com') return video;

    const parts = parsed.pathname.split('/').filter(Boolean);
    const id = host === 'youtu.be' ? parts[0]
      : parts[0] === 'watch' ? parsed.searchParams.get('v')
        : ['embed', 'shorts', 'live', 'v'].indexOf(parts[0]) !== -1 ? parts[1] : '';
    if (!id || !/^[\w-]{11}$/.test(id)) return video;

    const embed = new URL(`https://${host === 'youtube-nocookie.com' ? host : 'www.youtube.com'}/embed/${id}`);
    ['end', 'list', 'index', 'rel', 'cc_load_policy', 'hl'].forEach(key => {
      const parameter = parsed.searchParams.get(key);
      if (parameter) embed.searchParams.set(key, parameter);
    });
    const time = parsed.searchParams.get('start') || parsed.searchParams.get('t')
      || new URLSearchParams(parsed.hash.slice(1)).get('t') || '';
    const timeParts = /^(?:(\d+)h)?(?:(\d+)m)?(?:(\d+)s)?$/.exec(time);
    const seconds = /^\d+$/.test(time) ? Number(time) : timeParts
      ? Number(timeParts[1] || 0) * 3600 + Number(timeParts[2] || 0) * 60 + Number(timeParts[3] || 0) : 0;
    if (seconds > 0) embed.searchParams.set('start', seconds.toString());
    video.embedUrl = embed.toString();
    return video;
  } catch {
    return { url: '', isMp4: false };
  }
};

interface INewsVideoCoverProps {
  url: string;
  banner: boolean;
  paused: boolean;
  hasCover: boolean;
  playerRef?: React.RefObject<HTMLVideoElement>;
  muted?: boolean;
  onMutedChange?: (muted: boolean) => void;
  playbackLocked?: () => boolean;
  hideVideo?: boolean;
}

// A fonte só é atribuída após a interseção; cards com capa nem montam este componente.
const NewsVideoCover: React.FunctionComponent<INewsVideoCoverProps> = ({
  url, banner, paused, hasCover, playerRef, muted = true, onMutedChange, playbackLocked, hideVideo = false
}) => {
  const layerRef = React.useRef<HTMLDivElement>(null);
  const internalVideoRef = React.useRef<HTMLVideoElement>(null);
  const videoRef = playerRef || internalVideoRef;
  const [visible, setVisible] = React.useState(false);
  const [pageVisible, setPageVisible] = React.useState(!document.hidden);
  const [reducedMotion, setReducedMotion] = React.useState(() => window.matchMedia('(prefers-reduced-motion: reduce)').matches);
  const [loadRequested, setLoadRequested] = React.useState(false);
  const [frameReady, setFrameReady] = React.useState(false);
  const [failed, setFailed] = React.useState(false);
  const [autoplayBlocked, setAutoplayBlocked] = React.useState(false);
  const canPlay = banner && visible && pageVisible && !paused && !reducedMotion && !failed;

  React.useEffect(() => {
    const layer = layerRef.current;
    if (!layer) return;
    const motionQuery = window.matchMedia('(prefers-reduced-motion: reduce)');
    const onVisibilityChange = (): void => setPageVisible(!document.hidden);
    const onMotionChange = (): void => setReducedMotion(motionQuery.matches);
    const observer = typeof IntersectionObserver !== 'undefined' ? new IntersectionObserver(entries => {
      setVisible(entries.some(entry => entry.isIntersecting && entry.intersectionRatio > 0));
    }) : undefined;
    // IntersectionObserver também considera o recorte do contêiner rolável da Home.
    if (observer) observer.observe(layer);
    document.addEventListener('visibilitychange', onVisibilityChange);
    motionQuery.addEventListener('change', onMotionChange);
    return () => {
      observer?.disconnect();
      document.removeEventListener('visibilitychange', onVisibilityChange);
      motionQuery.removeEventListener('change', onMotionChange);
    };
  }, []);

  React.useEffect(() => {
    if (visible && pageVisible && !paused && (!banner || !reducedMotion || !hasCover)) setLoadRequested(true);
  }, [visible, pageVisible, paused, banner, reducedMotion, hasCover]);

  React.useEffect(() => {
    const video = videoRef.current;
    if (!video) return;
    let cancelled = false;
    if (canPlay && !playbackLocked?.()) {
      setAutoplayBlocked(false);
      // Uma pausa ou a política de autoplay pode rejeitar play(); a rejeição é consumida.
      try {
        const playback = video.play();
        if (playback) playback.catch(() => { if (!cancelled) setAutoplayBlocked(true); });
      } catch {
        setAutoplayBlocked(true);
      }
    } else {
      video.pause();
    }
    return () => {
      cancelled = true;
      video.pause();
    };
  }, [canPlay, loadRequested, videoRef, playbackLocked]);

  React.useEffect(() => {
    if (!loadRequested || frameReady || failed || !visible || !pageVisible || paused
      || (hasCover && (reducedMotion || autoplayBlocked))) return;
    const timeout = window.setTimeout(() => setFailed(true), 15000);
    return () => window.clearTimeout(timeout);
  }, [loadRequested, frameReady, failed, visible, pageVisible, paused, hasCover, reducedMotion, autoplayBlocked]);

  React.useEffect(() => {
    const video = videoRef.current;
    return () => {
      if (video) {
        video.pause();
        video.removeAttribute('src');
        video.load();
      }
    };
  }, [loadRequested, failed, videoRef]);

  const onFrameReady = (event: React.SyntheticEvent<HTMLVideoElement>): void => {
    const video = event.currentTarget;
    if (video.readyState < 2 || video.seeking) return;
    setFrameReady(true);
    if (!canPlay || autoplayBlocked) {
      video.pause();
      video.preload = 'none';
    }
  };

  return (
    <div ref={layerRef} className={styles.newsVideoLayer} aria-hidden="true">
      {loadRequested && !failed && (
        <video
          ref={videoRef}
          className={styles.newsCoverVideo}
          style={{ opacity: frameReady && !hideVideo && !(hasCover && (reducedMotion || autoplayBlocked)) ? 1 : 0 }}
          src={url}
          autoPlay={canPlay && !autoplayBlocked}
          controls={false}
          muted={banner ? muted : true}
          loop={banner}
          playsInline
          preload={canPlay && !autoplayBlocked ? 'auto' : frameReady || (hasCover && autoplayBlocked) ? 'none' : 'metadata'}
          tabIndex={-1}
          onVolumeChange={event => {
            if (banner) onMutedChange?.(event.currentTarget.muted || event.currentTarget.volume === 0);
          }}
          onPlay={event => {
            if (!canPlay || playbackLocked?.()) event.currentTarget.pause();
          }}
          onLoadedMetadata={event => {
            const video = event.currentTarget;
            if (video.currentTime === 0 && (!canPlay || autoplayBlocked)
              && video.readyState < 2 && Number.isFinite(video.duration) && video.duration > 0) {
              try {
                // Um seek curto solicita o primeiro frame sem iniciar reprodução.
                video.currentTime = Math.min(0.01, video.duration / 2);
              } catch {
                setFailed(true);
              }
            }
          }}
          onLoadedData={onFrameReady}
          onSeeked={onFrameReady}
          onError={() => setFailed(true)}
        />
      )}
    </div>
  );
};

interface INewsArticleVideoProps {
  video: INewsVideo;
  image: string;
  playerRef: React.RefObject<HTMLVideoElement>;
  suspended: boolean;
  playbackLocked: () => boolean;
}

const NewsArticleVideo: React.FunctionComponent<INewsArticleVideoProps> = ({ video, image, playerRef, suspended, playbackLocked }) => {
  const [failed, setFailed] = React.useState(false);
  React.useEffect(() => {
    const player = playerRef.current;
    return () => {
      if (player) {
        player.pause();
        player.removeAttribute('src');
        player.load();
      }
    };
  }, [playerRef]);
  React.useEffect(() => {
    if (suspended) playerRef.current?.pause();
  }, [suspended, playerRef]);
  return (
    <div style={{ marginBottom: '30px' }}>
      {failed ? (
        <p role="status">Não foi possível carregar o vídeo. <a href={video.url} target="_blank" rel="noopener noreferrer">Abrir vídeo original</a></p>
      ) : video.embedUrl ? (
        <iframe
          width="100%"
          height="450"
          src={suspended ? 'about:blank' : video.embedUrl}
          title="Vídeo da Matéria"
          frameBorder="0"
          allow="accelerometer; clipboard-write; encrypted-media; gyroscope; picture-in-picture"
          allowFullScreen
          onError={() => setFailed(true)}
          style={{ borderRadius: '12px', boxShadow: '0 10px 25px rgba(0,0,0,0.1)' }}
        />
      ) : (
        <video
          ref={playerRef}
          src={video.url}
          poster={image || undefined}
          width="100%"
          controls
          playsInline
          preload="metadata"
          onPlay={event => {
            if (suspended || playbackLocked()) event.currentTarget.pause();
          }}
          onError={() => setFailed(true)}
          style={{ borderRadius: '12px', boxShadow: '0 10px 25px rgba(0,0,0,0.1)', backgroundColor: '#000' }}
        >
          Seu navegador não suporta a exibição deste vídeo.
        </video>
      )}
    </div>
  );
};

const NewsVideoIcon: React.FunctionComponent<{ icon: 'volume' | 'muted' | 'maximize' | 'close' }> = ({ icon }) => (
  <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" focusable="false">
    {icon === 'volume' || icon === 'muted' ? (
      <>
        <path d="M11 5 6 9H3v6h3l5 4V5Z" />
        {icon === 'muted' ? <path d="m16 9 6 6m0-6-6 6" /> : (
          <><path d="M15 8a6 6 0 0 1 0 8" /><path d="M18 5a10 10 0 0 1 0 14" /></>
        )}
      </>
    ) : <path d={icon === 'maximize' ? 'M8 3H3v5m13-5h5v5M3 16v5h5m13-5v5h-5' : 'm6 6 12 12M18 6 6 18'} />}
  </svg>
);

interface INewsVideoModalData {
  url: string;
  title: string;
  image: string;
}

interface INewsVideoModalProps {
  video: INewsVideoModalData;
  onClose: () => void;
}

const NewsVideoModal: React.FunctionComponent<INewsVideoModalProps> = ({ video, onClose }) => {
  const playerRef = React.useRef<HTMLVideoElement>(null);
  const closeButtonRef = React.useRef<HTMLButtonElement>(null);
  const closingRef = React.useRef(false);
  const initializedRef = React.useRef(false);
  const [failed, setFailed] = React.useState(false);
  const close = React.useCallback((): void => {
    if (closingRef.current) return;
    closingRef.current = true;
    const player = playerRef.current;
    if (player) {
      player.muted = true;
      player.pause();
    }
    onClose();
  }, [onClose]);

  React.useLayoutEffect(() => {
    closeButtonRef.current?.focus({ preventScroll: true });
  }, []);

  React.useEffect(() => {
    const player = playerRef.current;
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        event.preventDefault();
        event.stopPropagation();
        close();
      }
    };
    document.addEventListener('keydown', onKeyDown, true);
    return () => {
      closingRef.current = true;
      document.removeEventListener('keydown', onKeyDown, true);
      if (player) {
        player.muted = true;
        player.pause();
        player.removeAttribute('src');
        player.load();
      }
    };
  }, [close]);

  return (
    <div className={`${styles.modalOverlay} ${styles.newsVideoModalOverlay}`} onClick={event => {
      if (event.target === event.currentTarget) close();
    }}>
      <FocusTrapZone
        className={styles.newsVideoModalContent}
        role="dialog"
        aria-modal="true"
        aria-label={`Vídeo: ${video.title}`}
        firstFocusableTarget="button"
        disableFirstFocus
        disableRestoreFocus
        isClickableOutsideFocusTrap
      >
        <button ref={closeButtonRef} type="button" className={`${styles.bannerVideoControlButton} ${styles.newsVideoCloseButton}`} onClick={close} aria-label="Fechar vídeo" title="Fechar vídeo">
          <NewsVideoIcon icon="close" />
        </button>
        {failed ? (
          <p className={styles.newsVideoModalError} role="status">Não foi possível carregar o vídeo. <a href={video.url} target="_blank" rel="noopener noreferrer">Abrir vídeo original</a></p>
        ) : (
          <video
            ref={playerRef}
            className={styles.newsModalVideo}
            src={video.url}
            poster={video.image || undefined}
            controls
            playsInline
            preload="metadata"
            aria-label={video.title}
            onLoadedMetadata={event => {
              const player = event.currentTarget;
              if (closingRef.current || initializedRef.current) return;
              // Inicializa uma vez por abertura; tela cheia nativa mantém o mesmo player.
              initializedRef.current = true;
              player.muted = false;
              try {
                player.currentTime = 0;
                const playback = player.play();
                if (playback) playback.then(() => {
                  if (closingRef.current) { player.muted = true; player.pause(); }
                }).catch(() => player.pause());
              } catch {
                player.pause();
              }
            }}
            onPlay={event => {
              if (closingRef.current) { event.currentTarget.muted = true; event.currentTarget.pause(); }
            }}
            onError={event => {
              event.currentTarget.muted = true;
              event.currentTarget.pause();
              if (!closingRef.current) setFailed(true);
            }}
          >Seu navegador não suporta a exibição deste vídeo.</video>
        )}
      </FocusTrapZone>
    </div>
  );
};

interface IHomeGrunnerState {
  isChamadoModalOpen: boolean;
  noticiasReais: any[];
  noticiaDirecionada?: INoticiaLink;
  aniversariantesReais: any[];
  eventosReais: any[];
  loading: boolean;
  isModalOpen: boolean;
  currentNoticiaId: number | null;
  novoComentario: string;
  comentariosDaNoticia: any[];
  loadingComentarios: boolean;
  todasCurtidas: any[];
  todosComentarios: any[];
  isMobileMenuOpen: boolean;
  expandedNoticiaId: number | null;
  limiteNoticias: number;
  mostrarTodosAniversariantes: boolean;

  isTiMenuOpen: boolean;
  isMeusChamadosModalOpen: boolean;
  meusChamados: any[];
  loadingChamados: boolean;

  expandedTicketIndex: number | null;
  novoComentarioChamado: string;
  enviandoComentarioChamado: boolean;

  comentariosDoChamado: any[];
  loadingHistorico: boolean;

  isMarketingUser: boolean;

  //ESTADOS DA NOTIFICAÇÃO
  unreadTicketsCount: number;
  isNotificacaoOpen: boolean;

  //VARIÁVEIS NOVAS De IFRAME 
  isIframeModalOpen: boolean;
  iframeUrl: string;
  iframeTitle: string;

  isImageModalOpen: boolean;
  currentImageUrl: string;
  isBannerMuted: boolean;
  videoModal: INewsVideoModalData | null;

  filtroCelebracao: 'todos' | 'nascimento' | 'empresa';
  loadingCelebracoes: boolean;

  isQualidadeUser: boolean;
  isMenuProcedimentosOpen: boolean;

  isSidebarCollapsed: boolean;

}

export default class HomeGrunner extends React.Component<IHomeGrunnerProps, IHomeGrunnerState> {
  private footerObserver?: MutationObserver;
  private bannerVideoRef = React.createRef<HTMLVideoElement>();
  private articleVideoRef = React.createRef<HTMLVideoElement>();
  private videoModalActive = false;
  private videoModalTrigger?: HTMLElement;
  private videoModalScrollPositions: { element: HTMLElement; top: number; left: number }[] = [];
  private videoModalRestoreFrame?: number;
  private conteudoNoticiasCache = new WeakMap<object, { html: string; temConteudo: boolean }>();
  private readonly camposNoticias = 'ID,Title,Resumo,ImagemURL,VideoURL,LinkNoticia,ConteudoNoticia,StatusNoticia,Created,Attachments,AttachmentFiles/ServerRelativeUrl';
  private contentAreaRef = React.createRef<HTMLDivElement>();
  private avatarDecorationRef = React.createRef<HTMLSpanElement>();
  private seasonalGreetingRef = React.createRef<HTMLSpanElement>();
  private newsSectionRef = React.createRef<HTMLElement>();
  private noticiaLinkId?: number;
  private direcionamentoStatus: 'pending' | 'processing' | 'done' = 'pending';
  private direcionamentoFrame?: number;
  private noticiasRequestSeq = 0;
  private disposed = false;

  constructor(props: IHomeGrunnerProps) {
    super(props);
    this.state = {
      isChamadoModalOpen: false,
      noticiasReais: [],
      aniversariantesReais: [],
      eventosReais: [],
      loading: true,
      isModalOpen: false,
      currentNoticiaId: null,
      novoComentario: "",
      comentariosDaNoticia: [],
      loadingComentarios: false,
      todasCurtidas: [],
      todosComentarios: [],
      isMobileMenuOpen: false,
      expandedNoticiaId: null,
      limiteNoticias: 7,
      mostrarTodosAniversariantes: false,

      isTiMenuOpen: false,
      isMeusChamadosModalOpen: false,
      meusChamados: [],
      loadingChamados: false,
      expandedTicketIndex: null,
      novoComentarioChamado: "",
      enviandoComentarioChamado: false,

      comentariosDoChamado: [],
      loadingHistorico: false,

      isMarketingUser: false,

      // INICIALIZANDO AS NOTIFICAÇÕES
      unreadTicketsCount: 0,
      isNotificacaoOpen: false,

      // INICIALIZANDO O IFRAME
      isIframeModalOpen: false,
      iframeUrl: '',
      iframeTitle: '',

      filtroCelebracao: 'todos',
      loadingCelebracoes: true,

      isImageModalOpen: false,
      currentImageUrl: '',
      isBannerMuted: true,
      videoModal: null,

      isQualidadeUser: false,
      isMenuProcedimentosOpen: false,

      isSidebarCollapsed: false,
    };
  }

  private shouldHideSharePointChrome = (): boolean => {
    const search = window.location.search.toLowerCase();
    const isEditMode = search.includes('mode=edit');
    const isEmbedded = search.includes('env=embedded') || search.includes('mode=embed');
    const forceAdmin = search.includes('admin=1');
    return isEmbedded && !isEditMode && !forceAdmin;
  }

  private collapseElement = (element: HTMLElement | null): void => {
    if (!element) return;
    element.style.setProperty('display', 'none', 'important');
    element.style.setProperty('visibility', 'hidden', 'important');
    element.style.setProperty('height', '0', 'important');
    element.style.setProperty('min-height', '0', 'important');
    element.style.setProperty('max-height', '0', 'important');
    element.style.setProperty('margin', '0', 'important');
    element.style.setProperty('padding', '0', 'important');
    element.style.setProperty('overflow', 'hidden', 'important');
    element.style.setProperty('opacity', '0', 'important');
    element.style.setProperty('pointer-events', 'none', 'important');
  }

  private hideSharePointFooter = (): void => {
    const selectors = [
      '[data-automation-id="page-bottom-actions"]',
      '[data-automation-id="page-bottom-bar"]',
      '#sp-page-footer',
      '[data-automation-id="socialBar"]',
      '.CommentsWrapper',
      '[id*="Page_CommentsWrapper"]',
      '[id^="Page_CommentsWrapper"]',
      '[data-sp-feature-tag="Comments"]'
    ];
    const elements = document.querySelectorAll(selectors.join(','));
    elements.forEach((node) => {
      const el = node as HTMLElement;
      const parent = el.parentElement as HTMLElement | null;
      const grandParent = parent?.parentElement as HTMLElement | null;
      this.collapseElement(el);
      this.collapseElement(parent);
      this.collapseElement(grandParent);
    });
  }

  private hideSharePointAppBar = (): void => {
    const selectors = [
      '#sp-appBar',
      '[data-automation-id="sp-appBar"]',
      'div[class^="appBar_"]',
      'div[class*="sp-appBar"]'
    ];
    const elements = document.querySelectorAll(selectors.join(','));
    elements.forEach((node) => {
      const el = node as HTMLElement;
      this.collapseElement(el);
    });
  }

  private fixSharePointCanvasSpacing = (): void => {
    const selectors = [
      '#workbenchPageContent',
      '#spPageCanvasContent',
      '.SPCanvas-canvas',
      '.CanvasZone',
      '.CanvasSection',
      '.ControlZone',
      'div[data-automation-id="CanvasZone"] > div'
    ];
    const elements = document.querySelectorAll(selectors.join(','));
    elements.forEach((node) => {
      const el = node as HTMLElement;
      el.style.setProperty('margin-left', '0', 'important');
      el.style.setProperty('padding-left', '0', 'important');
      el.style.setProperty('max-width', '100%', 'important');
      el.style.setProperty('width', '100%', 'important');
    });
    document.body?.style.setProperty('overflow-x', 'hidden', 'important');
  }

  private abrirModalFormulario = (url: string, titulo: string, e: React.MouseEvent) => {
    e.preventDefault();
    this.setState({
      isIframeModalOpen: true,
      iframeUrl: url,
      iframeTitle: titulo
    });
  }

  private abrirModalImagem = (url: string, e?: React.MouseEvent) => {
    if (e) e.stopPropagation(); // Evita que clique na imagem dispare o botão do card
    this.setState({
      isImageModalOpen: true,
      currentImageUrl: url
    });
  }

  private fecharModalImagem = () => {
    this.setState({
      isImageModalOpen: false,
      currentImageUrl: ''
    });
  }

  private isNewsPlaybackLocked = (): boolean => this.videoModalActive;

  private handleBannerMutedChange = (muted: boolean): void => {
    if (this.state.isBannerMuted !== muted) this.setState({ isBannerMuted: muted });
  }

  private toggleBannerAudio = (event: React.MouseEvent<HTMLButtonElement>): void => {
    event.stopPropagation();
    if (this.videoModalActive) return;
    const muted = !this.state.isBannerMuted;
    const player = this.bannerVideoRef.current;
    if (player) {
      player.muted = muted;
      if (!muted && player.volume === 0) player.volume = 1;
    }
    this.setState({ isBannerMuted: muted });
  }

  private abrirModalVideo = (noticia: any, event?: React.MouseEvent<HTMLElement>, origem?: HTMLElement): void => {
    event?.stopPropagation();
    const trigger = event?.currentTarget || origem;
    const video = getNewsVideo(noticia.VideoURL);
    if (!video.isMp4 || this.videoModalActive || !trigger) return;
    if (this.videoModalRestoreFrame !== undefined) {
      window.cancelAnimationFrame(this.videoModalRestoreFrame);
      this.videoModalRestoreFrame = undefined;
    }
    // Inclui a área rolável da Home e os ancestrais do canvas SharePoint.
    this.videoModalScrollPositions = [];
    for (let element: HTMLElement | null = trigger; element; element = element.parentElement) {
      this.videoModalScrollPositions.push({ element, top: element.scrollTop, left: element.scrollLeft });
    }
    // O bloqueio síncrono também impede play() pendente antes do próximo render.
    this.videoModalActive = true;
    const player = this.bannerVideoRef.current;
    if (player) { player.muted = true; player.pause(); }
    this.articleVideoRef.current?.pause();
    this.videoModalTrigger = trigger;
    this.setState({
      isBannerMuted: true,
      videoModal: { url: video.url, title: noticia.Title, image: this.getImagemNoticia(noticia) }
    });
  }

  private fecharModalVideo = (): void => {
    // O modal já foi silenciado e pausado; a posição do banner permanece intacta.
    const player = this.bannerVideoRef.current;
    if (player) player.muted = true;
    const trigger = this.videoModalTrigger;
    const scrollPositions = this.videoModalScrollPositions;
    this.videoModalScrollPositions = [];
    this.setState({ videoModal: null, isBannerMuted: true }, () => {
      this.videoModalActive = false;
      this.videoModalTrigger = undefined;
      this.videoModalRestoreFrame = window.requestAnimationFrame(() => {
        this.videoModalRestoreFrame = undefined;
        if (trigger?.isConnected) trigger.focus({ preventScroll: true });
        scrollPositions.forEach(({ element, top, left }) => {
          if (element.isConnected) {
            element.scrollTop = top;
            element.scrollLeft = left;
          }
        });
      });
    });
  }

  public componentDidMount(): void {
    this.noticiaLinkId = this.getNoticiaIdDaUrl();
    this.carregarDadosIniciais();

    window.addEventListener('abrirMeusChamadosGrunner', this.abrirModalMeusChamados as EventListener);

    if (this.shouldHideSharePointChrome()) {
      const applyFixes = (): void => {
        this.hideSharePointFooter();
        this.hideSharePointAppBar();
        this.fixSharePointCanvasSpacing();
      };
      applyFixes();
      window.setTimeout(applyFixes, 500);
      window.setTimeout(applyFixes, 1500);

      this.footerObserver = new MutationObserver(() => {
        applyFixes();
      });

      if (document.body) {
        this.footerObserver.observe(document.body, { childList: true, subtree: true });
      }
    }
  }

  public componentWillUnmount(): void {
    this.disposed = true;
    if (this.direcionamentoFrame !== undefined) window.cancelAnimationFrame(this.direcionamentoFrame);
    if (this.videoModalRestoreFrame !== undefined) window.cancelAnimationFrame(this.videoModalRestoreFrame);
    this.videoModalScrollPositions = [];
    this.videoModalActive = true;
    if (this.bannerVideoRef.current) {
      this.bannerVideoRef.current.muted = true;
      this.bannerVideoRef.current.pause();
    }
    this.articleVideoRef.current?.pause();
    if (this.footerObserver) {
      this.footerObserver.disconnect();
    }
  }

  private carregarDadosIniciais = async () => {
    // 1º OBRIGATÓRIO: Descobre se é o Marketing antes de buscar as notícias
    await this.verificarSeMarketing();

    // 2º Busca as informações já sabendo quem é o usuário
    await Promise.all([
      this.buscarNoticias(),
      this.buscarCelebracoesDoGraph(),
      this.buscarEventos(),
      this.buscarEngajamento(),
      this.buscarChamadosEmBackground(),
      this.verificarAcessoQualidade()
    ]);
    this.setState({ loading: false });
  }

  /*   // TRAVA DE TESTE: Bloqueia para a empresa, libera só para a sua máquina
    private verificarSeMarketing = async () => {
      try {
        // Pega o e-mail de quem está acessando a página agora
        const emailLogado = this.props.context.pageContext.user.email.toLowerCase().trim();
  
        // O seu e-mail exato para liberar o teste na produção
        const meuEmailDeTeste = "malavazi.gabriel@grunnertec.com.br"; 
  
        // TRAVA DE SEGURANÇA: Só libera se o e-mail for exatamente o seu
        const isMarketing = (emailLogado === meuEmailDeTeste);
  
        this.setState({ isMarketingUser: isMarketing });
      } catch (error) {
        console.error("Erro ao verificar o e-mail do usuário:", error);
      }
    } */

  // TRAVA INTELIGENTE: Libera para você e para qualquer pessoa do Marketing
  private verificarSeMarketing = async () => {
    try {
      // Pega o e-mail de quem está acessando a página agora
      const emailLogado = this.props.context.pageContext.user.email.toLowerCase().trim();
      const meuEmailDeTeste = "malavazi.gabriel@grunnertec.com.br";

      // 1. Você sempre tem acesso garantido
      let isMarketing = (emailLogado === meuEmailDeTeste);

      // 2. Se não for você, vamos perguntar pro Entra ID (Azure AD) o departamento da pessoa
      if (!isMarketing) {
        const client = await this.props.context.msGraphClientFactory.getClient("3");

        // Busca os dados do usuário atual (me)
        const userProfile = await client.api('/me').select('department,jobTitle').get();

        const departamento = userProfile.department ? userProfile.department.toLowerCase() : "";
        const cargo = userProfile.jobTitle ? userProfile.jobTitle.toLowerCase() : "";

        // 3. Valida se a palavra "marketing" está no departamento ou cargo
        isMarketing = departamento.includes("marketing") || cargo.includes("marketing");
      }

      this.setState({ isMarketingUser: isMarketing });
    } catch (error) {
      console.error("Erro ao verificar o departamento do usuário:", error);
      // Fallback: se der qualquer erro na API, por segurança, bloqueia a visualização de rascunhos
      this.setState({ isMarketingUser: false });
    }
  }

  // =======================================================================
  // FUNÇÃO DE IMPRESSÃO - BANNER FULL WIDTH COM MOLDURA (SEM CORTES)
  // =======================================================================
  private imprimirCartaz = (noticia: any): void => {
    if (!noticia) {
      console.error("Nenhuma notícia selecionada para impressão.");
      return;
    }

    const imagemURL = this.getImagemNoticia(noticia);
    const dataPublicacao = noticia.Created ? new Date(noticia.Created).toLocaleDateString('pt-BR') : new Date().toLocaleDateString('pt-BR');
    const logoPrint = logoCompleta || "";

    const conteudoCompleto = noticia.ConteudoNoticia || noticia.Resumo || '<p>Conteúdo não disponível.</p>';

    const printWindow = window.open('', '_blank', 'width=900,height=1200');
    if (!printWindow) {
      alert("Por favor, permita pop-ups para visualizar o cartaz de impressão.");
      return;
    }

    printWindow.document.write(`
      <!DOCTYPE html>
      <html lang="pt-BR">
      <head>
        <meta charset="UTF-8">
        <title>Cartaz Grunner - ${noticia.Title}</title>
        <style>
          * { margin: 0; padding: 0; box-sizing: border-box; }
          body { 
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; 
            background: #fff; 
            color: #171E0D; 
            -webkit-print-color-adjust: exact !important; 
            print-color-adjust: exact !important; 
          }
          
          @page { size: A4 portrait; margin: 0; }
          
          .page-container {
            width: 210mm;
            margin: 0 auto;
            padding: 15mm;
            background: #fff;
            display: flex;
            flex-direction: column;
            min-height: 297mm;
          }

          .top-header {
            background-color: #2E5C31;
            border-radius: 12px;
            padding: 15px 25px;
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 25px;
          }

          .top-header img { 
            height: 35px; 
            width: auto; 
          }

          .badge-oficial {
            background-color: #A6CE39;
            color: #171E0D;
            font-weight: 800;
            font-size: 13px;
            padding: 8px 18px;
            border-radius: 30px;
            text-transform: uppercase;
          }

          .title-section { margin-bottom: 20px; }
          
          .title-section h1 {
            font-size: 22pt;
            font-weight: 900;
            color: #2E5C31;
            text-transform: uppercase;
            line-height: 1.2;
            margin-bottom: 12px;
          }

          .date-location {
            font-size: 10pt;
            color: #6B7280;
            font-weight: 700;
            text-transform: uppercase;
            display: flex;
            align-items: center;
            gap: 12px;
          }

          .date-location::after {
            content: "";
            flex: 1;
            height: 1px;
            background-color: #E5E7EB;
          }

          /* O CORAÇÃO DO ENQUADRAMENTO (MOLDURA LARGA E ESTICADA) */
          .image-wrapper {
            width: 100%;
            margin-bottom: 25px;
          }

          .image-container {
            background-color: #F8FAFC; 
            padding: 10px; 
            border-radius: 12px;
            box-shadow: 0 6px 20px rgba(0, 0, 0, 0.12); 
            border: 1px solid #E5E7EB;
            width: 100%; /* Obriga o quadro cinza a usar 100% da largura da folha */
          }
          
          .image-container img {
            width: 100%; /* Obriga a imagem a esticar junto com o quadro */
            height: auto; /* Deixa a altura crescer naturalmente para não distorcer */
            border-radius: 8px; 
            display: block;
          }

          /* ÁREA DE CONTEÚDO */
          .content-area {
            font-size: 11.5pt;
            line-height: 1.6;
            color: #374151;
            margin-bottom: 30px;
          }

          .content-area p { margin-bottom: 15px; }
          .content-area ul, .content-area ol { margin-bottom: 15px; padding-left: 25px; }
          .content-area li { margin-bottom: 8px; }
          .content-area strong { color: #171E0D; }
          
          .content-area img { 
            max-width: 100%; 
            height: auto; 
            display: block; 
            margin: 10px auto; 
            border-radius: 8px; 
          }

          .footer-box {
            background-color: #F8FAFC;
            border: 1px solid #E5E7EB;
            border-radius: 8px;
            padding: 14px;
            text-align: center;
            font-size: 9pt;
            font-weight: 800;
            color: #9CA3AF;
            text-transform: uppercase;
            margin-top: auto; 
          }
        </style>
      </head>
      <body>
        <div class="page-container">
          
          <div class="top-header">
            <img src="${logoPrint}" alt="Grunner" />
            <div class="badge-oficial">Comunicado Oficial</div>
          </div>

          <div class="title-section">
            <h1>${noticia.Title}</h1>
            <div class="date-location">Lençóis Paulista, ${dataPublicacao}</div>
          </div>
          
          ${imagemURL ? `<div class="image-wrapper">
            <div class="image-container">
              <img src="${imagemURL.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')}" alt="Arte da Notícia" onerror="this.closest('.image-wrapper').remove()" />
            </div>
          </div>` : ''}
          
          <div class="content-area">
            ${conteudoCompleto}
          </div>

          <div class="footer-box">
            Documento de Comunicação Interna - Intranet Grunner
          </div>

        </div>

        <script>
          window.onload = function() {
            setTimeout(function() {
              window.print();
              setTimeout(function() { window.close(); }, 500);
            }, 300);
          }
        </script>
      </body>
      </html>
    `);

    printWindow.document.close();
  }

  // ==== NOVO MOTOR DE BUSCA: ENTRA ID ====
  private buscarCelebracoesDoGraph = async () => {
    try {
      const client: MSGraphClientV3 = await this.props.context.msGraphClientFactory.getClient("3");

      const response = await client.api('/users')
        .version('v1.0')
        .select('displayName,mail,jobTitle,onPremisesExtensionAttributes')
        .filter('accountEnabled eq true')
        .top(999)
        .get();

      // Congela a data de hoje sem horas para a matemática ser perfeita
      const hoje = new Date();
      hoje.setHours(0, 0, 0, 0);

      // FUNÇÃO DO RADAR: Calcula quantos dias faltam para a data
      const calcularDiasFaltantes = (dia: number, mes: number): number => {
        const anoAtual = hoje.getFullYear();
        let dataComemoracao = new Date(anoAtual, mes - 1, dia);

        // Se a data já passou este ano, a próxima será só ano que vem
        if (dataComemoracao < hoje) {
          dataComemoracao.setFullYear(anoAtual + 1);
        }

        // Converte a diferença de milissegundos para dias
        const diffTime = dataComemoracao.getTime() - hoje.getTime();
        return Math.ceil(diffTime / (1000 * 60 * 60 * 24));
      };

      const celebracoesMap = response.value.reduce((acc: any[], user: any) => {
        const attrs = user.onPremisesExtensionAttributes;

        // 1. Processa Aniversário de Vida (extensionAttribute1: DD/MM)
        if (attrs?.extensionAttribute1) {
          const [diaStr, mesStr] = attrs.extensionAttribute1.split('/');
          const diasFaltantes = calcularDiasFaltantes(parseInt(diaStr), parseInt(mesStr));

          // Pega se for hoje (0) ou até os próximos 30 dias
          if (diasFaltantes >= 0 && diasFaltantes <= 30) {
            acc.push({
              Title: user.displayName,
              Dia: diaStr,
              Mes: mesStr,
              Setor: user.jobTitle || "Grunner",
              Email: user.mail,
              Tipo: 'nascimento',
              DiasFaltantes: diasFaltantes // <-- Essa é a nossa nova arma secreta
            });
          }
        }

        // 2. Processa Tempo de Empresa (extensionAttribute10: DD/MM/YYYY)
        if (attrs?.extensionAttribute10) {
          const [diaStr, mesStr, anoStr] = attrs.extensionAttribute10.split('/');
          const diasFaltantes = calcularDiasFaltantes(parseInt(diaStr), parseInt(mesStr));

          if (diasFaltantes >= 0 && diasFaltantes <= 30) {
            // Calcula a idade de empresa baseada no ano em que a comemoração vai cair
            const anoDaCelebracao = diasFaltantes > 0 && parseInt(mesStr) < hoje.getMonth() + 1 ? hoje.getFullYear() + 1 : hoje.getFullYear();
            const anosDeEmpresa = anoDaCelebracao - parseInt(anoStr);

            // Regra adicionada: Ignora quem está fazendo 0 anos (recém-admitidos)
            if (anosDeEmpresa > 0) {
              acc.push({
                Title: user.displayName,
                Dia: diaStr,
                Mes: mesStr,
                Setor: user.jobTitle || "Grunner",
                Email: user.mail,
                Tipo: 'empresa',
                Anos: anosDeEmpresa,
                DiasFaltantes: diasFaltantes
              });
            }
          }
        }
        return acc;
      }, []);

      // Ordena do mais próximo (hoje) para o mais distante (daqui a 30 dias)
      this.setState({
        aniversariantesReais: celebracoesMap.sort((a: any, b: any) => a.DiasFaltantes - b.DiasFaltantes),
        loadingCelebracoes: false
      });

    } catch (error) {
      console.error("Erro ao buscar dados do Entra ID:", error);
      this.setState({ loadingCelebracoes: false });
    }
  }

  // ==== NOVA FUNÇÃO: BUSCAR CHAMADOS SILENCIOSAMENTE PARA O BANNER ====
  private buscarChamadosEmBackground = async () => {
    const rawEmail = this.props.context.pageContext.user.email || "";
    const apiUrl = `https://admin.grunnertec.com.br/api/clickup/meus-chamados?email=${rawEmail.toLowerCase().trim()}`;

    try {
      const response = await fetch(apiUrl);
      const data = await response.json();

      if (data.sucesso && Array.isArray(data.chamados)) {
        this.setState({ meusChamados: data.chamados }, this.recalcularNotificacoes);
      }
    } catch (error) {
      console.error("Erro ao buscar chamados no background", error);
    }
  }

  // ==== FUNÇÃO: RECALCULAR A MATEMÁTICA DO SININHO ====
  private recalcularNotificacoes = () => {
    let unreadCount = 0;

    // Função auxiliar para converter datas de forma segura para milissegundos
    const parseDateSafe = (d: any) => {
      if (!d || d === '0') return 0;
      // Se for apenas números (timestamp), converte direto. Se for string ISO (ex: 2024-09...), usa o getTime()
      return /^\d+$/.test(String(d)) ? Number(d) : new Date(d).getTime();
    };

    this.state.meusChamados.forEach((ticket: any) => {
      const lastSeen = localStorage.getItem(`grunner_visto_${ticket.id}`);
      const isEscondido = localStorage.getItem(`grunner_escondido_${ticket.id}`) === "true";
      const isEncerrado = ticket.status.toLowerCase().includes('encerrado') || ticket.status.toLowerCase().includes('conclu');

      if (isEscondido && isEncerrado) return; // Se escondeu e tá fechado, ignora

      // Substituímos o parseInt pela nova função segura
      const dataClickUp = parseDateSafe(ticket.dataAtualizacao);
      const dataLida = parseDateSafe(lastSeen);

      // Agora a comparação será feita com timestamps perfeitos (ex: 1726927200000 > 1726920000000)
      if (dataClickUp > dataLida) {
        unreadCount++;
      }
    });

    this.setState({ unreadTicketsCount: unreadCount });
  }

  private abrirModalMeusChamados = async () => {
    this.setState({
      isMeusChamadosModalOpen: true,
      isNotificacaoOpen: false,
      loadingChamados: true,
      meusChamados: [],
      expandedTicketIndex: null,
      novoComentarioChamado: "",
      comentariosDoChamado: []
    });

    const rawEmail = this.props.context.pageContext.user.email || "";
    const userEmail = rawEmail.toLowerCase().trim();

    const apiUrl = `https://admin.grunnertec.com.br/api/clickup/meus-chamados?email=${userEmail}`;

    try {
      const response = await fetch(apiUrl);
      const data = await response.json();

      this.setState({
        meusChamados: data.sucesso && Array.isArray(data.chamados) ? data.chamados : [],
        loadingChamados: false
      });
    } catch (error) {
      this.setState({ loadingChamados: false, meusChamados: [] });
    }
  }

  // ==== FUNÇÃO ATUALIZADA: ABRIR DETALHES E MARCAR COMO LIDO ====
  private toggleDetalhesChamado = async (index: number, idChamado: string) => {
    const ticket = this.state.meusChamados[index];

    if (this.state.expandedTicketIndex === index) {
      this.setState({ expandedTicketIndex: null, comentariosDoChamado: [] });
      return;
    }

    // Salva a data da última atualização vista no navegador (para apagar a bolinha vermelha)
    if (ticket.dataAtualizacao) {
      localStorage.setItem(`grunner_visto_${idChamado}`, ticket.dataAtualizacao);
    }

    this.setState({
      expandedTicketIndex: index,
      loadingHistorico: true,
      comentariosDoChamado: []
    }, this.recalcularNotificacoes);

    this.carregarHistoricoDoChamado(idChamado);
  }

  // ==== NOVA FUNÇÃO: OCULTAR CHAMADO ENCERRADO ====
  private dispensarChamado = (idChamado: string) => {
    if (window.confirm("Deseja ocultar este chamado da sua lista?")) {
      localStorage.setItem(`grunner_escondido_${idChamado}`, "true");
      this.setState({ expandedTicketIndex: null }, this.recalcularNotificacoes);
      this.setState({ expandedTicketIndex: null }); // Fecha a sanfona
      this.forceUpdate(); // Força a tela a desenhar de novo para o chamado sumir
    }
  }

  private carregarHistoricoDoChamado = async (idChamado: string) => {
    try {
      const apiUrl = `https://admin.grunnertec.com.br/api/clickup/comentarios?idChamado=${idChamado}`;
      const response = await fetch(apiUrl);
      const data = await response.json();

      if (data.sucesso) {
        this.setState({ comentariosDoChamado: data.comentarios, loadingHistorico: false });
      } else {
        this.setState({ loadingHistorico: false });
      }
    } catch (error) {
      console.error("Erro ao carregar chat:", error);
      this.setState({ loadingHistorico: false });
    }
  }

  private enviarComentarioChamado = async (idChamado: string) => {
    if (!this.state.novoComentarioChamado.trim()) return;

    this.setState({ enviandoComentarioChamado: true });

    const rawEmail = this.props.context.pageContext.user.email || "";
    const userEmail = rawEmail.toLowerCase().trim();
    const apiUrl = `https://admin.grunnertec.com.br/api/clickup/comentar`;

    try {
      const response = await fetch(apiUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          idChamado: idChamado,
          comentario: this.state.novoComentarioChamado,
          email: userEmail
        })
      });

      const result = await response.json();

      if (result.sucesso) {
        this.setState({ novoComentarioChamado: "", enviandoComentarioChamado: false });
        this.carregarHistoricoDoChamado(idChamado);
      } else {
        alert("Ocorreu um erro ao enviar: " + result.mensagem);
        this.setState({ enviandoComentarioChamado: false });
      }
    } catch (error) {
      alert("Erro de comunicação com o servidor.");
      this.setState({ enviandoComentarioChamado: false });
    }
  }

  private verificarAcessoQualidade = async (): Promise<void> => {
    try {
      const emailUsuario = this.props.context.pageContext.user.email;
      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/sitegroups/getbyname('Qualidade - Gestão de Documentos')/users?$select=Email`;
      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const data = await response.json();
      const isQualidadeUser = data.value?.some((user: any) => user.Email?.toLowerCase() === emailUsuario.toLowerCase());
      this.setState({ isQualidadeUser });
    } catch (error) {
      console.warn('Usuário não pertence ao grupo de Qualidade ou grupo não existe.');
    }
  }

  private getNoticiaIdDaUrl = (): number | undefined => {
    const values = new URLSearchParams(window.location.search).getAll('noticiaId');
    if (values.length !== 1 || !/^\d+$/.test(values[0].trim())) return undefined;
    const id = Number(values[0]);
    return Number.isSafeInteger(id) && id > 0 && id <= 2147483647 ? id : undefined;
  }

  private getFiltroVisibilidadeNoticias = (): string => {
    return this.state.isMarketingUser ? '' : "(StatusNoticia eq 'Publicado' or StatusNoticia eq null)";
  }

  private podeExibirNoticia = (noticia: INoticiaLink): boolean => {
    return this.state.isMarketingUser || noticia.StatusNoticia === 'Publicado' || noticia.StatusNoticia === null;
  }

  private buscarNoticiaPorId = async (id: number): Promise<INoticiaLink | undefined> => {
    try {
      const visibilidade = this.getFiltroVisibilidadeNoticias();
      const filtro = `ID eq ${id}${visibilidade ? ` and ${visibilidade}` : ''}`;
      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('NoticiasGrunner')/items?$select=${this.camposNoticias}&$expand=AttachmentFiles&$filter=${filtro}&$top=1`;
      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok || this.disposed) return undefined;
      const data = await response.json() as { value?: INoticiaLink[] };
      const noticia = Array.isArray(data.value) ? data.value.find(item => item.ID === id) : undefined;
      return noticia && this.podeExibirNoticia(noticia) ? noticia : undefined;
    } catch {
      if (!this.disposed) console.warn('Não foi possível consultar a notícia solicitada.');
      return undefined;
    }
  }

  private getOutrasNoticias = (): INoticiaLink[] => {
    const noticias: INoticiaLink[] = this.state.noticiasReais;
    const outras = noticias.slice(1);
    const direcionada = this.state.noticiaDirecionada;
    if (!direcionada || !this.podeExibirNoticia(direcionada) || noticias.some(item => item.ID === direcionada.ID)) return outras;
    // O destaque e a ordem dos itens paginados permanecem intactos.
    const data = Date.parse(direcionada.Created || '');
    const index = outras.findIndex(item => data > Date.parse(item.Created || ''));
    const posicao = index < 0 ? outras.length : index;
    return [...outras.slice(0, posicao), direcionada, ...outras.slice(posicao)];
  }

  private direcionarNoticiaDaUrl = async (): Promise<void> => {
    const id = this.noticiaLinkId;
    if (!id || this.disposed || this.direcionamentoStatus !== 'pending') return;
    this.direcionamentoStatus = 'processing';
    try {
      const carregada = this.state.noticiasReais.find((item: INoticiaLink) => item.ID === id) as INoticiaLink | undefined;
      const encontrada = carregada || await this.buscarNoticiaPorId(id);
      if (this.disposed) return;
      const atualizada = this.state.noticiasReais.find((item: INoticiaLink) => item.ID === id) as INoticiaLink | undefined;
      const noticia = atualizada || encontrada;
      if (!noticia || !this.podeExibirNoticia(noticia)) {
        this.direcionamentoStatus = 'done';
        return;
      }
      this.setState({
        noticiaDirecionada: noticia,
        expandedNoticiaId: this.noticiaPodeExpandir(noticia) ? noticia.ID : null
      }, () => {
        if (this.disposed) return;
        this.direcionamentoFrame = window.requestAnimationFrame(() => {
          this.direcionamentoFrame = undefined;
          this.direcionamentoStatus = 'done';
          if (this.disposed) return;
          const area = this.contentAreaRef.current;
          const publicacao = this.newsSectionRef.current?.querySelector<HTMLElement>(`[data-noticia-id="${id}"]`);
          if (!area || !publicacao) return;
          // Alinha o canvas visível do SharePoint e depois sua área interna de rolagem.
          area.scrollIntoView({ block: 'start', inline: 'nearest', behavior: 'auto' });
          area.scrollTop = Math.max(0, area.scrollTop + publicacao.getBoundingClientRect().top - area.getBoundingClientRect().top - area.clientTop);
          if (getNewsVideo(noticia.VideoURL).isMp4 && !this.noticiaTemConteudo(noticia)) {
            this.direcionamentoFrame = window.requestAnimationFrame(() => {
              this.direcionamentoFrame = undefined;
              if (this.disposed || !publicacao.isConnected) return;
              const origem = publicacao.querySelector<HTMLElement>('button[aria-haspopup="dialog"]') || publicacao;
              this.abrirModalVideo(noticia, undefined, origem);
            });
          }
        });
      });
    } catch {
      this.direcionamentoStatus = 'done';
      if (!this.disposed) console.warn('Não foi possível direcionar a notícia solicitada.');
    }
  }

  private buscarNoticias = async () => {
    const request = ++this.noticiasRequestSeq;
    try {
      // MÁGICA DE PROTEÇÃO: 
      // Se for marketing: traz TUDO (rascunhos e publicados).
      // Se não for marketing: traz apenas os 'Publicado' OU os antigos que estão em branco (null).
      const visibilidade = this.getFiltroVisibilidadeNoticias();
      const filtroStatus = visibilidade ? `&$filter=${visibilidade}` : '';

      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('NoticiasGrunner')/items?$select=${this.camposNoticias}&$expand=AttachmentFiles&$top=${this.state.limiteNoticias}&$orderby=Created desc${filtroStatus}`;

      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      if (!response.ok) throw new Error('Falha ao consultar notícias.');
      const data = await response.json();
      const noticias = data?.value as INoticiaLink[] | undefined;
      if (!Array.isArray(noticias) || this.disposed || request !== this.noticiasRequestSeq) return;
      const anterior = this.state.noticiaDirecionada;
      const candidata = anterior ? noticias.find(item => item.ID === anterior.ID) || await this.buscarNoticiaPorId(anterior.ID) : undefined;
      const direcionada = candidata && this.podeExibirNoticia(candidata) ? candidata : undefined;
      if (this.disposed || request !== this.noticiasRequestSeq) return;
      this.setState(prevState => {
        const expandida = noticias.find(noticia => noticia.ID === prevState.expandedNoticiaId)
          || (direcionada?.ID === prevState.expandedNoticiaId ? direcionada : undefined);
        const perdeuAcesso = prevState.noticiaDirecionada?.ID === prevState.expandedNoticiaId && !expandida;
        return {
          noticiasReais: noticias,
          noticiaDirecionada: direcionada,
          expandedNoticiaId: perdeuAcesso || (expandida && !this.noticiaPodeExpandir(expandida)) ? null : prevState.expandedNoticiaId
        };
      }, () => {
        this.direcionarNoticiaDaUrl().catch(() => { this.direcionamentoStatus = 'done'; });
      });
    } catch (e) {
      console.error("Erro ao buscar notícias:", e);
      if (!this.disposed && request === this.noticiasRequestSeq) {
        this.direcionarNoticiaDaUrl().catch(() => { this.direcionamentoStatus = 'done'; });
      }
    }
  }
  private carregarMaisNoticias = () => {
    this.setState((prevState) => ({
      limiteNoticias: prevState.limiteNoticias + 3
    }), this.buscarNoticias);
  }

  private buscarEngajamento = async () => {
    try {
      const urlCurtidas = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('CurtidasGrunner')/items?$select=ID,NoticiaID,UsuarioEmail,UsuarioNome&$top=5000`;

      const urlComentarios = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('ComentariosGrunner')/items?$select=ID,NoticiaID,Autor,Comentario,Created&$top=5000`;

      const [respCurtidas, respComentarios] = await Promise.all([
        this.props.context.spHttpClient.get(urlCurtidas, SPHttpClient.configurations.v1),
        this.props.context.spHttpClient.get(urlComentarios, SPHttpClient.configurations.v1)
      ]);

      const dataCurtidas = await respCurtidas.json();
      const dataComentarios = await respComentarios.json();

      this.setState({
        todasCurtidas: dataCurtidas?.value || [],
        todosComentarios: dataComentarios?.value || []
      });
    } catch (e) {
      console.error("Erro ao buscar engajamento:", e);
    }
  }

  private buscarAniversariantes = async () => {
    try {
      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('AniversariantesGrunner')/items?$select=Title,Dia,Setor,Email&$top=100`;
      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const data = await response.json();
      if (data?.value) this.setState({ aniversariantesReais: data.value });
    } catch (e) {
      console.error("Erro ao buscar aniversariantes:", e);
    }
  }

  private buscarEventos = async () => {
    try {
      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('EventosGrunner')/items?$select=Title,Dia,Mes,Local,ImagemTema&$top=20`;
      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const data = await response.json();

      if (data?.value) {
        const eventosOrdenados = data.value.sort((a: any, b: any) => Number(a.Dia) - Number(b.Dia));
        this.setState({ eventosReais: eventosOrdenados });
      }
    } catch (e) {
      console.error("Erro ao buscar eventos:", e);
    }
  }

  private isAniversarianteDaSemana = (diaStr: string): boolean => {
    const dia = parseInt(diaStr, 10);
    if (isNaN(dia)) return false;

    const hoje = new Date();
    const diasDaSemana: number[] = [];

    const domingo = new Date(hoje);
    domingo.setDate(hoje.getDate() - hoje.getDay());

    for (let i = 0; i < 7; i++) {
      const dataDaSemana = new Date(domingo);
      dataDaSemana.setDate(domingo.getDate() + i);
      diasDaSemana.push(dataDaSemana.getDate());
    }

    return diasDaSemana.indexOf(dia) !== -1;
  }

  private handleLike = async (noticiaId: number) => {
    const userEmail = this.props.context.pageContext.user.email.toLowerCase();
    const userName = this.props.userDisplayName;

    const likeExistente = this.state.todasCurtidas.find(
      c => c.NoticiaID === noticiaId.toString() && c.UsuarioEmail.toLowerCase() === userEmail
    );

    const totalAtualNaTela = this.getLikesCount(noticiaId);
    const novoTotalCurtidas = likeExistente ? (totalAtualNaTela - 1) : (totalAtualNaTela + 1);

    try {
      // 1. Grava no Histórico
      if (likeExistente) {
        const urlDelete = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('CurtidasGrunner')/items(${likeExistente.ID})`;
        await this.props.context.spHttpClient.post(urlDelete, SPHttpClient.configurations.v1, {
          headers: { 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }
        });
      } else {
        const urlPost = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('CurtidasGrunner')/items`;
        const body = JSON.stringify({
          Title: `Like-${noticiaId}`,
          NoticiaID: noticiaId.toString(),
          UsuarioEmail: userEmail,
          UsuarioNome: userName
        });
        await this.props.context.spHttpClient.post(urlPost, SPHttpClient.configurations.v1, { body: body });
      }

      // 2. Atualiza a Notícia (MERGE)
      const urlUpdateNoticia = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('NoticiasGrunner')/items(${noticiaId})`;
      await this.props.context.spHttpClient.post(urlUpdateNoticia, SPHttpClient.configurations.v1, {
        headers: {
          'X-HTTP-Method': 'MERGE',
          'IF-MATCH': '*'
        },
        body: JSON.stringify({
          TotalCurtidas: novoTotalCurtidas > 0 ? novoTotalCurtidas : 0
        })
      });

      // 3. Recarrega os dados na tela
      this.buscarEngajamento();

    } catch (e) {
      console.error("Erro ao processar curtida:", e);
    }
  }

  private getTextQuemCurtiu = (noticiaId: number) => {
    const curtidas = this.state.todasCurtidas.filter(c => c.NoticiaID === noticiaId.toString());
    if (curtidas.length === 0) return "Seja o primeiro a curtir!";
    const nomes = curtidas.map(c => c.UsuarioNome || c.UsuarioEmail.split('@')[0]);
    return `Curtido por:\n${nomes.join('\n')}`;
  }

  private openCommentModal = (id: number) => {
    this.setState({ isModalOpen: true, currentNoticiaId: id, novoComentario: "" });
    this.buscarComentarios(id);
  }

  private buscarComentarios = async (noticiaId: number) => {
    this.setState({ loadingComentarios: true, comentariosDaNoticia: [] });
    try {
      const url = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('ComentariosGrunner')/items?$filter=NoticiaID eq '${noticiaId}'&$orderby=Created desc`;
      const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
      const data = await response.json();

      if (data?.value) {
        this.setState({ comentariosDaNoticia: data.value, loadingComentarios: false });
      } else {
        this.setState({ loadingComentarios: false });
      }
    } catch (e) {
      console.error("Erro ao buscar comentários:", e);
      this.setState({ loadingComentarios: false });
    }
  }

  private enviarComentario = async () => {
    if (!this.state.novoComentario || !this.state.currentNoticiaId) return;

    const noticiaId = this.state.currentNoticiaId;
    const totalAtualNaTela = this.getCommentsCount(noticiaId);
    const novoTotalComentarios = totalAtualNaTela + 1;

    try {
      // 1. Grava no Histórico
      const urlPost = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('ComentariosGrunner')/items`;
      const body = JSON.stringify({
        Title: `Comentário-${noticiaId}`,
        NoticiaID: noticiaId.toString(),
        Comentario: this.state.novoComentario,
        Autor: this.props.userDisplayName
      });
      await this.props.context.spHttpClient.post(urlPost, SPHttpClient.configurations.v1, { body: body });

      // 2. Atualiza a Notícia (MERGE)
      const urlUpdateNoticia = `${this.props.context.pageContext.web.absoluteUrl}/_api/web/lists/getbytitle('NoticiasGrunner')/items(${noticiaId})`;
      await this.props.context.spHttpClient.post(urlUpdateNoticia, SPHttpClient.configurations.v1, {
        headers: {
          'X-HTTP-Method': 'MERGE',
          'IF-MATCH': '*'
        },
        body: JSON.stringify({
          TotalComentarios: novoTotalComentarios
        })
      });

      // 3. Atualiza a tela e limpa o modal
      this.setState({ novoComentario: "" });
      this.buscarComentarios(noticiaId);
      this.buscarEngajamento();

    } catch (e) {
      console.error("Erro ao enviar comentário:", e);
    }
  }

  private getLikesCount = (noticiaId: number) => {
    return this.state.todasCurtidas.filter(c => c.NoticiaID === noticiaId.toString()).length;
  }

  private getCommentsCount = (noticiaId: number) => {
    return this.state.todosComentarios.filter(c => c.NoticiaID === noticiaId.toString()).length;
  }

  private userAlreadyLiked = (noticiaId: number) => {
    const userEmail = this.props.context.pageContext.user.email;
    return this.state.todasCurtidas.some(c => c.NoticiaID === noticiaId.toString() && c.UsuarioEmail === userEmail);
  }


  private noticiaTemConteudo = (noticia: any): boolean => {
    const conteudo = (noticia?.ConteudoNoticia || '').toString().trim();
    if (!conteudo) return false;
    const cached = this.conteudoNoticiasCache.get(noticia);
    if (cached && cached.html === conteudo) return cached.temConteudo;

    // O template é inerte: apenas a cópia é analisada, sem carregar mídias ou alterar o HTML editorial.
    const template = document.createElement('template');
    template.innerHTML = conteudo;
    template.content.querySelectorAll('script, style, noscript, template, [hidden]').forEach(element => element.remove());
    const texto = (template.content.textContent || '').replace(/[\s\u00ad\u200b-\u200d\u2060\ufeff]/g, '');
    const midias = template.content.querySelectorAll(
      'img, picture source, video, video source, audio, audio source, iframe, object, embed, svg'
    );
    const temMidia = Array.prototype.some.call(midias, (element: Element) => {
      if (element.localName === 'svg') return !!element.querySelector('path[d], circle, rect, line, polygon, polyline, ellipse, image, use');
      return ['src', 'srcset', 'data'].some(attribute => !!element.getAttribute(attribute)?.trim());
    });
    const temConteudo = texto.length > 0 || temMidia;
    this.conteudoNoticiasCache.set(noticia, { html: conteudo, temConteudo });
    return temConteudo;
  }

  private noticiaPodeExpandir = (noticia: any): boolean => {
    const video = getNewsVideo(noticia?.VideoURL);
    return this.noticiaTemConteudo(noticia) || (!!video.url && !video.isMp4);
  }

  private getNoticiaActionLabel = (noticia: any): string => {
    if (this.noticiaPodeExpandir(noticia)) {
      return this.state.expandedNoticiaId === noticia.ID ? '✕ Fechar Matéria' : 'Ler Matéria ➔';
    }
    return getNewsVideo(noticia?.VideoURL).isMp4 ? 'Assistir Vídeo' : 'Abrir Link ➔';
  }

  private handleReadMore = (noticia: any, event: React.MouseEvent<HTMLElement>): void => {
    if (!noticia) return;

    if (this.noticiaPodeExpandir(noticia)) {
      this.setState((prevState) => ({
        expandedNoticiaId: prevState.expandedNoticiaId === noticia.ID ? null : noticia.ID
      }));
      return;
    }

    if (getNewsVideo(noticia.VideoURL).isMp4) {
      this.abrirModalVideo(noticia, event);
      return;
    }

    if (noticia?.LinkNoticia) {
      window.open(noticia.LinkNoticia, '_blank');
    }
  }

  private getImagemNoticia = (noticia: any): string => {
    if (noticia.Attachments && noticia.AttachmentFiles) {
      const imagem = noticia.AttachmentFiles.find((file: { ServerRelativeUrl: string }) =>
        /\.(avif|bmp|gif|ico|jpe?g|png|svg|webp)(?:$|[?#])/i.test(file.ServerRelativeUrl));
      if (imagem) return imagem.ServerRelativeUrl;
    }
    return getHyperlinkUrl(noticia.ImagemURL);
  }

  private renderNewsCover = (noticia: any, mode: 'banner' | 'card' | 'expanded'): React.ReactNode => {
    const image = this.getImagemNoticia(noticia);
    const video = getNewsVideo(noticia.VideoURL);
    const isCard = mode === 'card';
    const isBanner = mode === 'banner';
    const staticBanner = isBanner && this.state.expandedNoticiaId === noticia.ID && this.noticiaPodeExpandir(noticia);
    return (
      <div
        className={`${isCard ? styles.smallNewsImg : styles.heroImage} ${styles.newsMedia}`}
        style={{ backgroundImage: image ? `url(${JSON.stringify(image)})` : undefined, cursor: image ? 'pointer' : 'default' }}
        onClick={image ? (event) => this.abrirModalImagem(image, event) : undefined}
      >
        {video.isMp4 && (isBanner || !image) && (
          <NewsVideoCover
            key={`${noticia.ID}-${video.url}`}
            url={video.url}
            banner={isBanner}
            paused={!!this.state.videoModal || (mode !== 'expanded' && this.state.expandedNoticiaId !== null)}
            hasCover={!!image}
            playerRef={isBanner ? this.bannerVideoRef : undefined}
            muted={isBanner ? this.state.isBannerMuted : true}
            onMutedChange={isBanner ? this.handleBannerMutedChange : undefined}
            playbackLocked={this.isNewsPlaybackLocked}
            hideVideo={staticBanner}
          />
        )}
        {video.isMp4 && staticBanner && !image && (
          <NewsVideoCover
            key={`${noticia.ID}-${video.url}-expanded-preview`}
            url={video.url}
            banner={false}
            paused={!!this.state.videoModal}
            hasCover={false}
            playbackLocked={this.isNewsPlaybackLocked}
          />
        )}
        {isCard && this.renderNewsPlayButton(noticia)}
      </div>
    );
  }

  private renderNewsPlayButton = (noticia: any, expanded = false): React.ReactNode => {
    if (!getNewsVideo(noticia.VideoURL).isMp4) return null;
    if (expanded && (this.state.expandedNoticiaId !== noticia.ID || !this.noticiaPodeExpandir(noticia))) return null;
    return (
      <button
        type="button"
        className={styles.newsPlayButton}
        style={expanded ? { zIndex: 3 } : undefined}
        aria-label={`Assistir vídeo: ${noticia.Title}`}
        title="Assistir vídeo"
        aria-haspopup="dialog"
        onClick={event => this.abrirModalVideo(noticia, event)}
      >
        <svg width="24" height="24" viewBox="0 0 24 24" aria-hidden="true" focusable="false">
          <path d="M8 5v14l11-7z" fill="currentColor" />
        </svg>
      </button>
    );
  }

  private renderBannerVideoControls = (noticia: any): React.ReactNode => {
    if (!getNewsVideo(noticia.VideoURL).isMp4) return null;
    const audioLabel = this.state.isBannerMuted ? 'Ativar áudio' : 'Desativar áudio';
    return (
      <div className={styles.bannerVideoControls} role="group" aria-label="Controles do vídeo do banner">
        <button
          type="button"
          className={styles.bannerVideoControlButton}
          onClick={this.toggleBannerAudio}
          title={audioLabel}
          aria-label="Áudio do vídeo do banner"
          aria-pressed={!this.state.isBannerMuted}
        >
          <NewsVideoIcon icon={this.state.isBannerMuted ? 'muted' : 'volume'} />
        </button>
        <button
          type="button"
          className={styles.bannerVideoControlButton}
          onClick={event => this.abrirModalVideo(noticia, event)}
          title="Ampliar vídeo"
          aria-label={`Ampliar vídeo: ${noticia.Title}`}
          aria-haspopup="dialog"
        >
          <NewsVideoIcon icon="maximize" />
        </button>
      </div>
    );
  }

  private renderExpandedMainNews = (noticia: any): React.ReactNode => {
    if (!noticia || this.state.expandedNoticiaId !== noticia.ID || !this.noticiaPodeExpandir(noticia)) {
      return null;
    }

    const video = getNewsVideo(noticia.VideoURL);
    return (
      <div className={styles.expandedArticleWrapper}>

        {video.url && !video.isMp4 && (
          <NewsArticleVideo
            key={`${noticia.ID}-${video.url}`}
            video={video}
            image={this.getImagemNoticia(noticia)}
            playerRef={this.articleVideoRef}
            suspended={!!this.state.videoModal}
            playbackLocked={this.isNewsPlaybackLocked}
          />
        )}

        {/* Texto original da matéria */}
        {this.noticiaTemConteudo(noticia) && <div dangerouslySetInnerHTML={{ __html: noticia.ConteudoNoticia }} />}

        {noticia.LinkNoticia && (
          <div style={{ marginTop: '35px', display: 'flex', justifyContent: 'flex-start' }}>
            <button
              className={styles.btnPrimary}
              onClick={() => window.open(noticia.LinkNoticia, '_blank')}
            >
              Abrir Link Original ➔
            </button>
          </div>
        )}
      </div>
    );
  }

  private renderExpandedSubNewsCard = (noticia: any): React.ReactNode => {
    if (!noticia || this.state.expandedNoticiaId !== noticia.ID || !this.noticiaPodeExpandir(noticia)) {
      return null;
    }

    return (
      <div style={{ width: '100%', display: 'flex', flexDirection: 'column' }}>
        <div className={styles.heroBanner} style={{ marginBottom: 0, borderRadius: '20px 20px 0 0' }}>
          {this.renderNewsCover(noticia, 'expanded')}
          {this.renderNewsPlayButton(noticia, true)}
          <div className={styles.heroOverlay}>

            {/* AVISO DE RASCUNHO EXCLUSIVO DO MARKETING */}
            {noticia.StatusNoticia === 'Rascunho' && (
              <span
                className={styles.draftBadge}
                title="Rascunho (Invisível para a empresa)"
              >
                👁️
              </span>
            )}

            <h2 className={styles.heroTitle}>{noticia.Title}</h2>

            <div className={styles.interactions}>

              {/* BOTÃO CURTIDA SOLTO (GHOST BUTTON) */}
              <button
                className={styles.actionIconBtn}
                onClick={(e) => { e.stopPropagation(); this.handleLike(noticia.ID); }}
                title={this.getTextQuemCurtiu(noticia.ID)}
              >
                {this.userAlreadyLiked(noticia.ID) ? '❤️' : '🤍'}
                <span>{this.getLikesCount(noticia.ID)}</span>
              </button>

              {/* BOTÃO COMENTÁRIO SOLTO (GHOST BUTTON) */}
              <button
                className={styles.actionIconBtn}
                onClick={(e) => { e.stopPropagation(); this.openCommentModal(noticia.ID); }}
                title="Ver Comentários"
              >
                💬 <span>{this.getCommentsCount(noticia.ID)}</span>
              </button>

              {this.state.isMarketingUser && (
                <button
                  className={styles.actionBtnLight}
                  onClick={(e) => {
                    e.stopPropagation();
                    this.imprimirCartaz(noticia);
                  }}
                >
                  🖨️ Print
                </button>
              )}

              <button
                className={styles.readMoreBtn}
                style={{ backgroundColor: '#DC2626', boxShadow: '0 4px 14px rgba(220, 38, 38, 0.3)' }}
                onClick={event => this.handleReadMore(noticia, event)}
              >
                ✕ Fechar Matéria
              </button>
            </div>
          </div>
        </div>

        {this.renderExpandedMainNews(noticia)}
      </div>
    );
  }

  public render(): React.ReactElement<IHomeGrunnerProps> {
    const nomeUsuario = this.props.userDisplayName?.split(' ')[0] || 'Colaborador';
    const noticiaDestaque = this.state.noticiasReais[0];
    const outrasNoticias = this.getOutrasNoticias();

    const userEmail = this.props.context.pageContext.user.email;
    const dataAtual = new Date().toLocaleDateString('pt-BR', { weekday: 'long', day: 'numeric', month: 'long' });

    const celebracoesFiltradas = this.state.aniversariantesReais
      .filter(c => this.state.filtroCelebracao === 'todos' || c.Tipo === this.state.filtroCelebracao);

    return (
      <div className={styles.container}>
        {this.shouldHideSharePointChrome() && (
          <style>{`
            [data-automation-id="page-bottom-actions"], [data-automation-id="page-bottom-bar"], #sp-page-footer, [data-automation-id="socialBar"], .CommentsWrapper, [id*="Page_CommentsWrapper"], [id^="Page_CommentsWrapper"], [data-sp-feature-tag="Comments"], #sp-appBar, [data-automation-id="sp-appBar"], div[class^="appBar_"], div[class*="sp-appBar"] { display: none !important; visibility: hidden !important; height: 0 !important; min-height: 0 !important; max-height: 0 !important; margin: 0 !important; padding: 0 !important; overflow: hidden !important; opacity: 0 !important; pointer-events: none !important; }
            
            /* HACK DE APP LAYOUT: MATA A ROLAGEM DUPLA DA PÁGINA NATIVA */
            body, html, div[data-automation-id="contentScrollRegion"] { 
                overflow: hidden !important; 
            }
            
            #workbenchPageContent, #spPageCanvasContent, .SPCanvas-canvas, .CanvasZone, .CanvasSection, .ControlZone, div[data-automation-id="CanvasZone"] > div { 
                margin: 0 !important; 
                padding: 0 !important; 
                max-width: 100% !important; 
                width: 100% !important; 
            }
          `}</style>
        )}

        <div className={styles.mobileHeaderBar}>
          <button className={styles.hamburgerBtn} onClick={() => this.setState({ isMobileMenuOpen: true })}>☰ Menu Grunner</button>
        </div>

        {this.state.isMobileMenuOpen && (
          <div className={styles.mobileOverlayBackdrop} onClick={() => this.setState({ isMobileMenuOpen: false })} />
        )}

        <aside className={`${styles.sidebar} ${this.state.isMobileMenuOpen ? styles.open : ''} ${this.state.isSidebarCollapsed ? styles.collapsed : ''}`}>
          <button className={styles.closeMenuBtn} onClick={() => this.setState({ isMobileMenuOpen: false })}>✕</button>
          <div className={styles.logoArea}>
            <img src={logoGrunner} alt="Logo Semente" className={styles.logoSemente} />
            <h2>Intranet Grunner</h2>

            {/* NOVO: Botão de encolher a sidebar */}
            <button
              className={styles.collapseToggleBtn}
              onClick={() => this.setState({ isSidebarCollapsed: !this.state.isSidebarCollapsed })}
              title={this.state.isSidebarCollapsed ? "Expandir menu" : "Recolher menu"}
            >
              {this.state.isSidebarCollapsed ? '»' : '«'}
            </button>
          </div>

          <div className={styles.navGroup}>
            <h3>Navegação</h3>
            <a href="#" className={styles.active}>🏠 <span>Painel Inicial</span></a>
            <a href="https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SitePages/centraldeatalhos.aspx?env=Embedded">🖥️ <span>Central de Atalhos</span></a>
          </div>

          <div className={styles.navGroup}>
            <h3>Serviços e Chamados</h3>

            <div className={styles.accordionGroup}>
              <button
                className={`${styles.accordionToggle} ${this.state.isTiMenuOpen ? styles.open : ''}`}
                onClick={() => this.setState({ isTiMenuOpen: !this.state.isTiMenuOpen })}
              >
                <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>💻 <span className={styles.textToHide}>Tecnologia (TI)</span></div>
                <span className={styles.chevron}>▼</span>
              </button>

              {this.state.isTiMenuOpen && (
                <div className={styles.accordionContent}>
                  <a href="https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SitePages/GerenciamentoDeAtivos.aspx?env=Embedded" target="_blank" rel="noopener noreferrer">🖥️ <span>Gestão de Ativos</span></a>
                  <a href="#" onClick={(e) => this.abrirModalFormulario("https://forms.clickup.com/9007063382/f/8cdtrap-43393/OCRETZOXI4CU88XQA5", "➕ Abrir Novo Chamado", e)}>➕ <span>Abrir Novo Chamado</span></a>
                  <a href="#" onClick={(e) => { e.preventDefault(); window.dispatchEvent(new CustomEvent('abrirMeusChamadosGrunner', { detail: 'TI' })); }}>🎫 <span>Meus Chamados</span></a>
                </div>
              )}
            </div>

            <a href="#" onClick={(e) => this.abrirModalFormulario("https://grunnerteccombr.sharepoint.com/sites/Marketing/_layouts/15/listforms.aspx?cid=MTQ1MjlmMzEtNjk2Ni00MTI2LWJhNzItMzE1MTc0NDU2YTE4&nav=MGIwZDdiNzMtODQwNi00MDhiLTk5ZDEtNGE5NWNlYzljNDg3&env=Embedded", "📢 Solicitação - Marketing", e)}>📢 <span>Marketing</span></a>
            <a href="#" onClick={(e) => this.abrirModalFormulario("https://grunnerteccombr.sharepoint.com/sites/GPS/_layouts/15/listforms.aspx?cid=ZWFlMDE1MWUtOTFlMS00MmJiLWFiNzEtOWM0NGVkZTVkMTdh&nav=ZGJmNmMxZGMtNjU5Zi00ZTUxLThjMTctZmFhODY5YTQ3NjBi&env=Embedded", "🚗 Solicitação - Frotas", e)}>🚗 <span>Frotas</span></a>
            <a href="#" onClick={(e) => this.abrirModalFormulario("https://grunnerteccombr.sharepoint.com/:l:/s/Facilities/JADJeN1a-IAVRIrzsns79wBEAS_s9zB21POwKXunqjUuK5Y?nav=MDk0ODE1N2QtZWE0Ny00ZDhjLWFhYjItMGVlNmIwMWIzNTY4", "🛠️ Solicitação - Facilities", e)}>🛠️ <span>Facilities</span></a>
          </div>

          <div className={styles.navGroup}>
            <h3>Institucional</h3>
            <a href="https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SitePages/Historia.aspx?env=Embedded" target="_blank" rel="noopener noreferrer">🏛️ <span>Nossa História</span></a>
            <a href="https://grunnertec.com.br/assets/PDFs/codigoconduta.pdf" target="_blank" rel="noopener noreferrer">⚖️ <span>Código de Conduta</span></a>
            <a href="https://grunner.canaldeouvidoria.com.br/" target="_blank" rel="noopener noreferrer">🗣️ <span>Canal de Ética</span></a>

            {this.state.isQualidadeUser ? (
              <div className={styles.accordionGroup}>
                <button
                  className={`${styles.accordionToggle} ${this.state.isMenuProcedimentosOpen ? styles.open : ''}`}
                  onClick={() => this.setState({ isMenuProcedimentosOpen: !this.state.isMenuProcedimentosOpen })}
                >
                  <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>📖 <span className={styles.textToHide}>Procedimentos</span></div>
                  <span className={styles.chevron}>▼</span>
                </button>

                {this.state.isMenuProcedimentosOpen && (
                  <div className={styles.accordionContent}>
                    <a href="https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SitePages/Pol%C3%ADticas-da-Empresa.aspx?env=Embedded">📖 <span>Todos os Documentos</span></a>
                    <a href="https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SitePages/Pol%C3%ADticas-da-Empresa.aspx?env=Embedded">⚙️ <span>Gestão da Qualidade</span></a>
                  </div>
                )}
              </div>
            ) : (
              <a href="https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/SitePages/Pol%C3%ADticas-da-Empresa.aspx?env=Embedded" target="_blank" rel="noopener noreferrer">📖 <span>Procedimentos</span></a>
            )}
          </div>
        </aside>

        <div className={styles.contentArea} ref={this.contentAreaRef}>
          <SeasonalHeader
            className={styles.header}
            client={this.props.context.spHttpClient}
            webUrl={this.props.context.pageContext.web.absoluteUrl}
            isServedFromLocalhost={this.props.context.isServedFromLocalhost === true}
            avatarDecorationTarget={this.avatarDecorationRef}
            greetingTarget={this.seasonalGreetingRef}
          >
            <div className={styles.headerLeft}>
              <span className={styles.avatarFrame}>
                <span className={styles.avatarPicture}>
                  <HeaderProfileAvatar photoUrl={`${this.props.context.pageContext.web.absoluteUrl}/_layouts/15/userphoto.aspx?size=L&accountname=${encodeURIComponent(userEmail)}`} />
                  <span ref={this.avatarDecorationRef} className={styles.avatarDecoration} />
                </span>
              </span>
              <div className={styles.headerText}>
                <h1>Olá, {nomeUsuario}!</h1>
                <p>Bem-vindo à Intranet Grunner • O seu ecossistema agro e tecnológico</p>
                <span className={styles.dateStack}>
                  <span className={styles.dateBadge}>📅 {dataAtual.charAt(0).toUpperCase() + dataAtual.slice(1)}</span>
                  <span ref={this.seasonalGreetingRef} className={styles.seasonalGreetingSlot} />
                </span>
              </div>
            </div>

            <div className={styles.headerRight}>
              <img src={logoCompleta} className={styles.logoCentral} alt="Grunner" />
            </div>

            {/* === SISTEMA DE NOTIFICAÇÃO NO CANTO SUPERIOR DIREITO === */}
            <div style={{ position: 'absolute', top: '25px', right: '45px', zIndex: 50 }}>
              <div
                style={{ cursor: 'pointer', position: 'relative', display: 'flex', alignItems: 'center', opacity: 0.7, transition: '0.2s', color: 'white' }}
                onMouseOver={(e) => e.currentTarget.style.opacity = '1'}
                onMouseOut={(e) => e.currentTarget.style.opacity = '0.7'}
                onClick={() => this.setState({ isNotificacaoOpen: !this.state.isNotificacaoOpen })}
                title="Mensagens de TI"
              >
                {/* ÍCONE SVG (IDÊNTICO AO SEU PRINT) */}
                <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round">
                  <path d="M4 7.00005L10.2 11.65C11.2667 12.45 12.7333 12.45 13.8 11.65L20 7" />
                  <rect x="3" y="5" width="18" height="14" rx="2" />
                </svg>

                {/* BOLINHA VERMELHA DE NOTIFICAÇÃO (SÓ APARECE SE TIVER MENSAGEM) */}
                {this.state.unreadTicketsCount > 0 && (
                  <span className={styles.unreadBadge} style={{ position: 'absolute', top: '-6px', right: '-8px' }}>
                    {this.state.unreadTicketsCount}
                  </span>
                )}
              </div>

              {this.state.isNotificacaoOpen && (
                <div style={{ position: 'absolute', top: '35px', right: '0', background: 'white', borderRadius: '12px', boxShadow: '0 10px 25px rgba(0,0,0,0.2)', width: '280px', padding: '15px', zIndex: 100, border: '1px solid #E5E7EB', color: '#171E0D' }}>
                  <h4 style={{ margin: '0 0 10px 0', fontSize: '15px', borderBottom: '1px solid #E5E7EB', paddingBottom: '10px' }}>Mensagens de TI</h4>

                  {this.state.unreadTicketsCount > 0 ? (
                    <p style={{ fontSize: '13px', color: '#DC2626', margin: '0 0 15px 0', fontWeight: 'bold' }}>Você tem {this.state.unreadTicketsCount} nova(s) resposta(s)!</p>
                  ) : (
                    <p style={{ fontSize: '13px', color: '#6B7280', margin: '0 0 15px 0' }}>Tudo limpo! Nenhuma mensagem nova por aqui.</p>
                  )}

                  <button
                    onClick={() => this.abrirModalMeusChamados()}
                    style={{ width: '100%', background: '#F8FAFC', border: '1px solid #D1D5DB', padding: '10px', borderRadius: '8px', cursor: 'pointer', fontWeight: 'bold', color: '#2E5C31', transition: '0.2s' }}
                    onMouseOver={(e) => e.currentTarget.style.background = '#E5E7EB'}
                    onMouseOut={(e) => e.currentTarget.style.background = '#F8FAFC'}
                  >
                    🎫 Abrir Meus Chamados
                  </button>
                </div>
              )}
            </div>
          </SeasonalHeader>

          <main className={styles.grid}>
            <section className={styles.newsSection} ref={this.newsSectionRef}>
              {noticiaDestaque && (
                <div
                  className={styles.heroBanner}
                  data-noticia-id={noticiaDestaque.ID}
                  style={this.state.expandedNoticiaId === noticiaDestaque.ID && this.noticiaPodeExpandir(noticiaDestaque) ? { marginBottom: 0, borderRadius: '20px 20px 0 0' } : {}}
                >
                  {this.renderNewsCover(noticiaDestaque, 'banner')}
                  {this.renderBannerVideoControls(noticiaDestaque)}
                  {this.renderNewsPlayButton(noticiaDestaque, true)}
                  <div className={styles.heroOverlay}>

                    {/* AVISO DE RASCUNHO */}
                    {noticiaDestaque.StatusNoticia === 'Rascunho' && (
                      <span
                        className={styles.draftBadge}
                        title="Rascunho (Apenas o Marketing consegue ver. Mude o status para 'Publicado' no SharePoint para liberar para a empresa)."
                      >
                        👁️
                      </span>
                    )}

                    <h2 className={styles.heroTitle}>{noticiaDestaque.Title}</h2>

                    <div className={styles.interactions}>

                      {/* BOTÃO CURTIDA (GHOST BUTTON) NO BANNER PRINCIPAL */}
                      <button
                        className={styles.actionIconBtn}
                        onClick={(e) => { e.stopPropagation(); this.handleLike(noticiaDestaque.ID); }}
                        title={this.getTextQuemCurtiu(noticiaDestaque.ID)}
                      >
                        {this.userAlreadyLiked(noticiaDestaque.ID) ? '❤️' : '🤍'}
                        <span>{this.getLikesCount(noticiaDestaque.ID)}</span>
                      </button>

                      {/* BOTÃO COMENTÁRIO (GHOST BUTTON) NO BANNER PRINCIPAL */}
                      <button
                        className={styles.actionIconBtn}
                        onClick={(e) => { e.stopPropagation(); this.openCommentModal(noticiaDestaque.ID); }}
                        title="Ver Comentários"
                      >
                        💬 <span>{this.getCommentsCount(noticiaDestaque.ID)}</span>
                      </button>

                      {this.state.isMarketingUser && this.state.expandedNoticiaId === noticiaDestaque.ID && this.noticiaPodeExpandir(noticiaDestaque) && (
                        <button
                          className={styles.actionBtnLight}
                          onClick={(e) => {
                            e.stopPropagation();
                            this.imprimirCartaz(noticiaDestaque);
                          }}
                        >
                          🖨️ Print
                        </button>
                      )}

                      <button
                        className={styles.readMoreBtn}
                        onClick={event => this.handleReadMore(noticiaDestaque, event)}
                        aria-haspopup={!this.noticiaPodeExpandir(noticiaDestaque) && getNewsVideo(noticiaDestaque.VideoURL).isMp4 ? 'dialog' : undefined}
                      >
                        {this.getNoticiaActionLabel(noticiaDestaque)}
                      </button>
                    </div>
                  </div>
                </div>
              )}

              {this.renderExpandedMainNews(noticiaDestaque)}

              <div className={styles.subNewsGrid}>
                {outrasNoticias.map((noticia) => {
                  const isExpanded = this.state.expandedNoticiaId === noticia.ID && this.noticiaPodeExpandir(noticia);

                  return (
                    <div key={noticia.ID} data-noticia-id={noticia.ID} style={isExpanded ? { gridColumn: '1 / -1' } : undefined}>
                      {isExpanded ? (
                        this.renderExpandedSubNewsCard(noticia)
                      ) : (
                        <div className={styles.cardNewsSmall} style={{ display: 'flex', flexDirection: 'column', height: '100%' }}>
                          {this.renderNewsCover(noticia, 'card')}
                          <div className={styles.smallNewsContent} style={{ display: 'flex', flexDirection: 'column', flexGrow: 1, padding: '24px' }}>

                            {noticia.StatusNoticia === 'Rascunho' && (
                              <span
                                className={styles.draftBadge}
                                title="Rascunho (Invisível para a empresa)"
                                style={{ alignSelf: 'flex-start', marginBottom: '10px' }}
                              >
                                👁️
                              </span>
                            )}

                            <h3
                              style={{ margin: '0 0 10px 0', cursor: 'pointer', lineHeight: 1.4 }}
                              onClick={event => this.handleReadMore(noticia, event)}
                            >
                              {noticia.Title}
                            </h3>

                            {noticia.Resumo && (
                              <p style={{
                                margin: '0 0 15px 0',
                                fontSize: '13px',
                                color: '#6B7280',
                                lineHeight: 1.5,
                                display: '-webkit-box',
                                WebkitLineClamp: 3,
                                WebkitBoxOrient: 'vertical',
                                overflow: 'hidden'
                              }}>
                                {noticia.Resumo}
                              </p>
                            )}

                            <div className={styles.smallInteractions} style={{ display: 'flex', gap: '15px', marginTop: 'auto', paddingTop: '15px', borderTop: '1px solid #F3F4F6', fontSize: '14px', marginBottom: '15px' }}>
                              <span
                                style={{ cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                                onClick={(e) => { e.stopPropagation(); this.handleLike(noticia.ID); }}
                                title={this.getTextQuemCurtiu(noticia.ID)}
                              >
                                {this.userAlreadyLiked(noticia.ID) ? '❤️' : '🤍'} <small>{this.getLikesCount(noticia.ID)}</small>
                              </span>

                              <span
                                style={{ cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}
                                onClick={(e) => { e.stopPropagation(); this.openCommentModal(noticia.ID); }}
                              >
                                💬 <small>{this.getCommentsCount(noticia.ID)}</small>
                              </span>
                            </div>

                            <div>
                              <button
                                onClick={event => this.handleReadMore(noticia, event)}
                                aria-haspopup={!this.noticiaPodeExpandir(noticia) && getNewsVideo(noticia.VideoURL).isMp4 ? 'dialog' : undefined}
                                style={{ width: '100%', backgroundColor: '#2E5C31', color: 'white', border: 'none', padding: '12px', borderRadius: '8px', fontWeight: 'bold', fontSize: '14px', cursor: 'pointer' }}
                              >
                                {this.getNoticiaActionLabel(noticia)}
                              </button>
                            </div>

                          </div>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>

              {this.state.noticiasReais.length >= this.state.limiteNoticias && (
                <div style={{ display: 'flex', justifyContent: 'center', marginTop: '30px', width: '100%' }}>
                  <button className={styles.btnSecondaryOutline} onClick={this.carregarMaisNoticias} style={{ maxWidth: '300px' }}>
                    Carregar mais notícias ↓
                  </button>
                </div>
              )}

            </section>

            <aside className={styles.widgetsSection}>
              <div className={styles.card}>
                <h2>Datas importantes</h2>
                <div className={styles.eventList}>
                  {this.state.eventosReais.length > 0 ? this.state.eventosReais.map((evento, i) => {
                    const urlImagem = evento.ImagemTema ? (evento.ImagemTema.Url || evento.ImagemTema) : null;
                    const estiloDoQuadrado = urlImagem
                      ? {
                        backgroundImage: `linear-gradient(rgba(255, 255, 255, 0.40), rgba(255, 255, 255, 0.40)), url('${urlImagem}')`,
                        backgroundSize: 'cover',
                        backgroundPosition: 'center'
                      }
                      : {};

                    return (
                      <div key={i} className={styles.eventItem}>
                        <div className={styles.eventDate} style={estiloDoQuadrado}>
                          <span className={styles.eventDay}>{evento.Dia}</span>
                          <span className={styles.eventMonth}>{evento.Mes}</span>
                        </div>
                        <div className={styles.eventInfo}>
                          <div className={styles.eventTitle}>{evento.Title}</div>
                          <div className={styles.eventLocal}>📍 {evento.Local}</div>
                        </div>
                      </div>
                    );
                  }) : <p>Nenhum evento agendado.</p>}
                </div>
              </div>

              <div className={`${styles.card} ${styles.celebrationsCard}`}>
                <div className={styles.celebrationsHeader}>
                  <div className={styles.celebrationsHeading}>
                    <h2 className={styles.celebrationsTitle}>🎉 Celebrações</h2>
                    <p className={styles.celebrationsSubtitle}>Aniversários e tempo de casa</p>
                  </div>

                  <div className={styles.celebrationsFilters}>
                    {(['todos', 'nascimento', 'empresa'] as const).map(f => {
                      const ativo = this.state.filtroCelebracao === f;

                      return (
                        <button
                          key={f}
                          type="button"
                          onClick={() => this.setState({ filtroCelebracao: f })}
                          title={f === 'todos' ? 'Todos' : f === 'nascimento' ? 'Aniversários' : 'Tempo de empresa'}
                          className={`${styles.celebrationFilterBtn} ${ativo ? styles.celebrationFilterBtnActive : ''}`}
                        >
                          {f === 'todos' ? 'Todos' : f === 'nascimento' ? 'Aniv.' : 'Emp.'}
                        </button>
                      );
                    })}
                  </div>
                </div>

                <div className={styles.celebrationsList}>
                  {this.state.loadingCelebracoes ? (
                    <div className={styles.celebrationEmpty}>
                      Carregando celebrações...
                    </div>
                  ) : celebracoesFiltradas.length > 0 ? (
                    celebracoesFiltradas.map((niver, i) => {
                      const isHoje = niver.DiasFaltantes === 0;
                      const isEmpresa = niver.Tipo === 'empresa';

                      const badgeClass = isEmpresa
                        ? styles.celebrationBadgeEmpresa
                        : isHoje
                          ? styles.celebrationBadgeToday
                          : styles.celebrationBadgeBirthday;

                      const badgeText = isEmpresa
                        ? (niver.Anos === 0 ? 'Novo' : `${niver.Anos} ano${niver.Anos > 1 ? 's' : ''}`)
                        : (isHoje ? 'Hoje' : 'Aniv.');

                      const iniciais = String(niver.Title || '?')
                        .split(' ')
                        .filter(Boolean)
                        .slice(0, 2)
                        .map(parte => parte.charAt(0))
                        .join('')
                        .toUpperCase();

                      return (
                        <div
                          key={`${niver.Email || niver.Title}-${niver.Tipo}-${i}`}
                          className={`${styles.celebrationItem} ${isHoje ? styles.celebrationItemToday : ''}`}
                        >
                          {niver.Email ? (
                            <img
                              src={`${this.props.context.pageContext.web.absoluteUrl}/_layouts/15/userphoto.aspx?size=S&accountname=${niver.Email}`}
                              alt={niver.Title}
                              className={styles.celebrationAvatar}
                            />
                          ) : (
                            <div className={styles.celebrationAvatarPlaceholder}>
                              {iniciais}
                            </div>
                          )}

                          <div className={styles.celebrationInfo}>
                            <div className={styles.celebrationName}>{niver.Title}</div>
                            <div className={styles.celebrationDetail}>
                              <span>{niver.Setor || 'Grunner'}</span>
                              <span className={styles.celebrationDetailDot}>•</span>
                              <span>{`Dia ${niver.Dia}/${niver.Mes}`}</span>
                            </div>
                          </div>

                          <div className={`${styles.celebrationBadge} ${badgeClass}`}>
                            {badgeText}
                          </div>
                        </div>
                      );
                    })
                  ) : (
                    <div className={styles.celebrationEmpty}>
                      Nenhuma celebração para este filtro.
                    </div>
                  )}
                </div>
              </div>
            </aside>
          </main>
        </div>

        {/* MODAL DE COMENTÁRIOS DE NOTÍCIAS */}
        {this.state.isModalOpen && (
          <div className={styles.modalOverlay}>
            <div className={styles.modalContent}>
              <header className={styles.modalHeader}>
                <h3>Comentários da Publicação</h3>
                <button className={styles.closeBtn} onClick={() => this.setState({ isModalOpen: false })}>✕</button>
              </header>
              <div className={styles.commentsList}>
                {this.state.loadingComentarios ? (
                  <p className={styles.loadingText}>Carregando conversas...</p>
                ) : this.state.comentariosDaNoticia.length > 0 ? (
                  this.state.comentariosDaNoticia.map((item, idx) => (
                    <div key={idx} className={styles.commentBubble}>
                      <strong>{item.Autor}</strong>
                      <p>{item.Comentario}</p>
                    </div>
                  ))
                ) : (
                  <p className={styles.noComments}>Ninguém comentou ainda. Seja o primeiro a puxar assunto!</p>
                )}
              </div>
              <div className={styles.newCommentArea}>
                <textarea
                  placeholder="Escreva algo para a equipe..."
                  value={this.state.novoComentario}
                  onChange={(e) => this.setState({ novoComentario: e.target.value })}
                  style={{ width: '100%', minHeight: '80px', padding: '10px', borderRadius: '8px', border: '1px solid #d1d5db' }}
                />
                <div style={{ display: 'flex', gap: '10px', marginTop: '8px', marginBottom: '12px' }}>
                  {['👍', '❤️', '👏', '🚀', '🎉', '💡', '😂', '👀'].map(emoji => (
                    <span
                      key={emoji}
                      style={{ cursor: 'pointer', fontSize: '20px', transition: 'transform 0.2s' }}
                      onClick={() => this.setState({ novoComentario: this.state.novoComentario + emoji })}
                      onMouseOver={(e) => e.currentTarget.style.transform = 'scale(1.2)'}
                      onMouseOut={(e) => e.currentTarget.style.transform = 'scale(1)'}
                      title={`Adicionar ${emoji}`}
                    >
                      {emoji}
                    </span>
                  ))}
                </div>
                <button className={styles.sendBtn} onClick={this.enviarComentario}>Enviar Comentário</button>
              </div>
            </div>
          </div>
        )}

        {/* MODAL UNIVERSAL DE FORMULÁRIOS EXTERNOS */}
        {this.state.isIframeModalOpen && (
          <div className={styles.modalOverlay}>
            <div className={styles.modalContent} style={{ width: '900px', height: '85vh', maxWidth: '95%', display: 'flex', flexDirection: 'column' }}>
              <header className={styles.modalHeader}>
                <h3>{this.state.iframeTitle}</h3>
                <button className={styles.closeBtn} onClick={() => this.setState({ isIframeModalOpen: false })}>✕</button>
              </header>
              <iframe
                src={this.state.iframeUrl}
                style={{ flex: 1, width: '100%', border: 'none', background: '#F8FAFC' }}
                title={this.state.iframeTitle}
              />
            </div>
          </div>
        )}

        {this.state.videoModal && (
          <NewsVideoModal
            key={this.state.videoModal.url}
            video={this.state.videoModal}
            onClose={this.fecharModalVideo}
          />
        )}

        {/* MODAL DE IMAGEM (LIGHTBOX) */}
        {this.state.isImageModalOpen && (
          <div className={styles.modalOverlay} onClick={this.fecharModalImagem}>
            <div className={styles.imageModalContent} onClick={(e) => e.stopPropagation()}>
              <button className={styles.closeImageBtn} onClick={this.fecharModalImagem}>✕</button>
              <img src={this.state.currentImageUrl} alt="Imagem Ampliada" className={styles.expandedImage} />
            </div>
          </div>
        )}

        {/* MODAL DE MEUS CHAMADOS (TI) */}
        {this.state.isMeusChamadosModalOpen && (
          <div className={styles.modalOverlay}>
            <div className={styles.modalContent} style={{ width: '800px', backgroundColor: '#F8FAFC' }}>
              <header className={styles.modalHeader} style={{ backgroundColor: 'white' }}>
                <div>
                  <h3 style={{ marginBottom: '5px' }}>🎫 Meus Chamados de TI</h3>
                  <p style={{ margin: 0, fontSize: '13px', color: '#6B7280' }}>Acompanhe o status e interaja com a equipe de suporte.</p>
                </div>
                <button className={styles.closeBtn} onClick={() => this.setState({ isMeusChamadosModalOpen: false })}>✕</button>
              </header>

              <div className={styles.commentsList} style={{ padding: '20px' }}>
                {this.state.loadingChamados ? (
                  <div className={styles.loadingState}><div className={styles.spinner}></div><p>Buscando seus chamados...</p></div>
                ) : this.state.meusChamados.length > 0 ? (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '15px' }}>
                    {this.state.meusChamados.map((ticket, index) => {
                      const isExpanded = this.state.expandedTicketIndex === index;
                      const isEncerrado = ticket.status.toLowerCase().includes('encerrado') || ticket.status.toLowerCase().includes('conclu');
                      const isEscondido = localStorage.getItem(`grunner_escondido_${ticket.id}`) === "true";

                      if (isEscondido && isEncerrado) return null;

                      return (
                        <div key={ticket.id} className={styles.ticketCard}>
                          <div className={styles.ticketHeader}>
                            <h4>{ticket.nome}</h4>
                            <span className={styles.ticketStatus} style={{ backgroundColor: ticket.statusColor || '#6B7280' }}>
                              {ticket.status}
                            </span>
                          </div>

                          <div className={styles.ticketBody}>
                            <p>
                              <strong>ID do Chamado:</strong>{' '}
                              <a href={ticket.url} target="_blank" rel="noopener noreferrer" style={{ color: '#2E5C31', textDecoration: 'none', fontWeight: 'bold' }}>
                                {ticket.id} ➔
                              </a>
                            </p>
                            <p>
                              <strong>Abertura:</strong>{' '}
                              {(() => {
                                const d = ticket.dataCriacao;
                                if (!d || d === '0') return 'Data indisponível';

                                const dStr = String(d).trim();
                                let objData;

                                // 1. Verifica se é apenas um número (timestamp em milissegundos)
                                if (/^\d+$/.test(dStr)) {
                                  objData = new Date(Number(dStr));
                                }
                                // 2. Verifica se a API mandou no formato brasileiro com barras (ex: "25/01/2025" ou "25/01/2025 14:30")
                                else if (/^\d{2}\/\d{2}\/\d{4}/.test(dStr)) {
                                  const [dataPart, horaPart] = dStr.split(' ');
                                  const [dia, mes, ano] = dataPart.split('/');

                                  if (horaPart) {
                                    const [hora, minuto] = horaPart.split(':');
                                    objData = new Date(Number(ano), Number(mes) - 1, Number(dia), Number(hora), Number(minuto));
                                  } else {
                                    objData = new Date(Number(ano), Number(mes) - 1, Number(dia));
                                  }
                                }
                                // 3. Caso seja formato ISO padrão de banco de dados (ex: "2024-09-21 12:00:00")
                                else {
                                  // O .replace garante que alguns navegadores chatos (como o Safari) consigam ler
                                  objData = new Date(dStr.replace(' ', 'T'));
                                }

                                // Valida se a conversão deu certo
                                return isNaN(objData.getTime())
                                  ? 'Data inválida'
                                  : `${objData.toLocaleDateString('pt-BR')} às ${objData.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}`;
                              })()}
                            </p>
                          </div>

                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginTop: '15px' }}>
                            <button className={styles.btnToggleDetails} onClick={() => this.toggleDetalhesChamado(index, ticket.id)}>
                              {isExpanded ? 'Ocultar Detalhes ▲' : 'Ver Detalhes e Conversa ▼'}
                            </button>

                            {isEncerrado && (
                              <button className={styles.btnDismiss} onClick={() => this.dispensarChamado(ticket.id)}>
                                🗑️ Ocultar
                              </button>
                            )}
                          </div>

                          {isExpanded && (
                            <div style={{ marginTop: '20px', animation: 'fadeInDown 0.3s ease-out' }}>
                              <div className={styles.ticketDetailsBox}>
                                <h5>Descrição do Problema:</h5>
                                <p>{ticket.descricao || 'Nenhuma descrição fornecida.'}</p>
                              </div>

                              {this.state.loadingHistorico ? (
                                <p style={{ textAlign: 'center', color: '#6B7280', fontSize: '13px', margin: '20px 0' }}>Carregando histórico...</p>
                              ) : (
                                <div className={styles.ticketReplyArea}>
                                  <h5>Histórico de Conversa</h5>

                                  <div style={{ maxHeight: '250px', overflowY: 'auto', marginBottom: '15px', paddingRight: '10px', display: 'flex', flexDirection: 'column', gap: '10px' }}>
                                    {this.state.comentariosDoChamado.length > 0 ? (
                                      this.state.comentariosDoChamado.map((comentario: any, idx: number) => {
                                        const isMe = comentario.emailAutor?.toLowerCase() === this.props.context.pageContext.user.email.toLowerCase();
                                        return (
                                          <div key={idx} style={{ alignSelf: isMe ? 'flex-end' : 'flex-start', backgroundColor: isMe ? '#E8F5E9' : '#F1F5F9', padding: '10px 15px', borderRadius: '12px', maxWidth: '85%', borderBottomRightRadius: isMe ? '2px' : '12px', borderBottomLeftRadius: !isMe ? '2px' : '12px' }}>
                                            <strong style={{ display: 'block', fontSize: '12px', color: isMe ? '#2E5C31' : '#475569', marginBottom: '4px' }}>
                                              {isMe ? 'Você' : comentario.nomeAutor} <span style={{ fontWeight: 'normal', opacity: 0.7, fontSize: '10px', marginLeft: '5px' }}>{new Date(parseInt(comentario.data)).toLocaleString('pt-BR')}</span>
                                            </strong>
                                            <span style={{ fontSize: '13px', color: '#334155', whiteSpace: 'pre-wrap' }}>{comentario.texto}</span>
                                          </div>
                                        );
                                      })
                                    ) : (
                                      <p style={{ fontSize: '13px', color: '#9CA3AF', textAlign: 'center', fontStyle: 'italic' }}>Nenhuma mensagem trocada ainda.</p>
                                    )}
                                  </div>

                                  {!isEncerrado && (
                                    <div style={{ display: 'flex', gap: '10px' }}>
                                      <textarea
                                        className={styles.ticketTextarea}
                                        placeholder="Escreva uma nova mensagem para a equipe de TI..."
                                        value={this.state.novoComentarioChamado}
                                        onChange={(e) => this.setState({ novoComentarioChamado: e.target.value })}
                                      />
                                      <button
                                        className={styles.btnReply}
                                        onClick={() => this.enviarComentarioChamado(ticket.id)}
                                        disabled={this.state.enviandoComentarioChamado || !this.state.novoComentarioChamado.trim()}
                                        style={{ alignSelf: 'flex-end' }}
                                      >
                                        {this.state.enviandoComentarioChamado ? 'Enviando...' : 'Enviar'}
                                      </button>
                                    </div>
                                  )}
                                </div>
                              )}
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                ) : (
                  <div className={styles.emptyState}>
                    <div style={{ fontSize: '40px', marginBottom: '10px' }}>🎉</div>
                    <p>Você não tem nenhum chamado aberto no momento.</p>
                  </div>
                )}
              </div>
            </div>
          </div>
        )}

      </div>
    );
  }
}
