import { Version } from '@microsoft/sp-core-library';
import Wrapper from './Wrapper';
import { type IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart, WebPartContext } from '@microsoft/sp-webpart-base';
import { SPHttpClient, SPHttpClientResponse, MSGraphClientV3 } from '@microsoft/sp-http';
import { escape } from '@microsoft/sp-lodash-subset';
import { SPComponentLoader } from '@microsoft/sp-loader';
import UpcomingEventsTemplate from './UpcomingEvents';
import { BannerTemplate } from './BannerTemplate';
import MediaGalleryTemplate from './MediaGalleryTemplate';
import AnnouncementOffer from './AnnouncementOffer';
import QuickLinks from './QuickLinks';
import Birthday from './Birthday';
import SocialMedia from './SocialMedia';
import NewsCentre from './NewsCentre';

export interface IWpHomePageWebPartProps {
  description: string;
}

interface ISharePointImage {
  serverRelativeUrl?: string;
  serverUrl?: string;
  fileName?: string;
  [key: string]: unknown;
}

interface IBannerItem {
  Id: number;
  Title: string;
  Description: string;
  Status: string;
  SortOrder: number;
  Image: string | ISharePointImage | undefined;
}

// interface IMediaGalleryItem {
//   Id: number;
//   Title: string;
//   GalleryTitle?: string;
//   Status: string;
//   SortOrder: number;
//   FileLeafRef: string;
//   FileRef: string;
//   SourceSiteUrl?: string;
// }

interface IMediaGallerySite {
  Title: string;
  SortOrder: number;
}

interface IMediaGalleryFolder {
  Name: string;
  ServerRelativeUrl: string;
  SourceSiteUrl: string;
  LatestImageUrl: string;
  Images: string[];
  TimeLastModified: string;
}

// Interface used for both Outlook My Events and SharePoint Organizational Events
export interface IEventItem {
  Id: number;
  Title: string;
  EventDate: string;
  StartTime: string;
  EndTime: string;
  Location: string;
  Status: string;
  Link?: string;
  TeamsUrl?: string;
}

interface IOutlookEvent {
  id?: string;
  subject?: string;
  start?: {
    dateTime?: string;
    timeZone?: string;
  };
  end?: {
    dateTime?: string;
    timeZone?: string;
  };
  location?: {
    displayName?: string;
  };
  onlineMeeting?: {
    joinUrl?: string;
  };
}

interface IAnnouncement {
  Id: number;
  Title: string;
  ShortDescription: string;
  Icon: string;
  Created: string;
  StartDate: string;
  EndDate: string;
}

interface IOffer {
  Id: number;
  Title: string;
  Description: string;
  Created: string;
}

export interface IQuickLinksList {
  Id: number;
  Title: string;
  Icon: string;
  URL: { Url: string };
  Status: string;
  SortOrder: number;
}

export interface IBirthdayList {
  Id: number;
  Title: string;
  EmployeePhoto?: string | ISharePointImage | undefined;
  BirthDate: string;
  Status: string;
}

interface INewsItem {
  Id: number;
  Title: string;
  ShortDescription?: string;
  Category?: string;
  MainContent?: string;
  PublishedDate?: string;
  Status?: string;
}

interface INewJoiner {
  Id: number;
  Title: string;
  EmployeePhoto?: string | ISharePointImage | undefined;
  Department?: string;
  JoiningDate: string;
  Status: string;
}

interface ISharePointCollectionResponse<T> {
  value: T[];
  '@odata.nextLink'?: string;
}
interface IUpcomingEvent {
  Id: number;
  Title: string;
  EventDate: string;
  StartTime: string;
  EndTime: string;
  Location: string;
  Status: string;
  Link: string;
}
export default class WpHomePageWebPart extends BaseClientSideWebPart<IWpHomePageWebPartProps> {

  private newsCentreItems: INewsItem[] = [];
  private newsCentreCategories: string[] = [];
  private mediaGalleryFolders: IMediaGalleryFolder[] = [];
  // Organizational Events (SharePoint) and My Events (Outlook)
  private events: IEventItem[] = [];
  private myEvents: IEventItem[] = [];
  private organizationalEventDates: string[] = [];
  private myEventDates: string[] = [];
  private organizationalEventTitles: { [key: string]: string } = {};
  private myEventTitles: { [key: string]: string } = {};
  private socialMediaObserver: MutationObserver | null = null;
  private currentUserId: number | null = null;
  private quickLinksCache: IQuickLinksList[] = [];
  private favouritesCache: { Id: number; LinkId: number }[] = [];

  private get webRelativeUrl(): string {
  return this.context.pageContext.web.serverRelativeUrl.replace(/\/$/, '');
}

  // ==================== WAIT FOR LIBRARIES (loaded by extension) ====================

private waitForLibraries(timeout: number = 20000): Promise<void> {
    return new Promise<void>((resolve) => {
      const start = Date.now();
      const check = (): void => {
        const w = window as any;
         if (
        (w.soharJQuery &&
          w.soharJQuery.fn &&
          w.soharJQuery.fn.datepicker &&
          w.Swiper &&
          w.bootstrap) ||
        Date.now() - start > timeout
      ) {
        resolve();
        return;
      }
        setTimeout(check, 50);
      };
      check();
    });
  }



  // ==================== HOME JS (moved from home.js) ====================

  // ---------- BANNER ----------
  private initBannerSwiper(): void {
    const Swiper = (window as any).Swiper;
    if (!Swiper) { console.warn('Swiper is not available.'); return; }

    new Swiper(".banner-swiper", {
      loop: true,
      pagination: { el: ".swiper-pagination", clickable: true },
      navigation: { nextEl: ".banner-slide-next", prevEl: ".banner-slide-prev" },
      speed: 1000,autoplay: {delay: 3000,disableOnInteraction: false},
     
    });
  }

  // ---------- ANNOUNCEMENT / OFFERS TABS ----------
  private initAnnouncementOfferTabs(): void {
    const $ = (window as any).jQuery;
    if (!$) { console.warn('jQuery is not available.'); return; }

    $('.panel-title-tab').on('click', function (this: HTMLElement) {
      const targetId = $(this).data('tab-ao');

      // Update active tab
      $('.panel-title-tab').removeClass('panel-title-tab-active');
      $(this).addClass('panel-title-tab-active');

      // Hide all panels and fade in selected panel
      $('.ao-tab-view').stop(true, true).hide();
      $('#' + targetId).stop(true, true).fadeIn(200);
    });
  }

  // ---------- SOCIAL MEDIA ----------
  private initSocialMediaSwipers(): void {
    const $ = (window as any).jQuery;
    const Swiper = (window as any).Swiper;
    if (!$ || !Swiper) { console.warn('jQuery or Swiper is not available.'); return; }
 
    const socialSwipers: { [key: string]: any } = {};
    document.querySelectorAll('.social-swiper').forEach(function (el) {
      const panel = el.closest('[id^="social-panel-"]');
      const swiper = new Swiper(el, {
        slidesPerView: 'auto',
        spaceBetween: 12,
        freeMode: { enabled: true, momentum: true },
        grabCursor: true,
        mousewheel: { forceToAxis: true },
        navigation: {
          prevEl: panel ? panel.querySelector('.social-swiper-prev') : null,
          nextEl: panel ? panel.querySelector('.social-swiper-next') : null,
        },
      });
      if (panel) socialSwipers[panel.id] = swiper;
    });
 
    $('.sm-tab').on('click', function (this: HTMLElement) {
      const targetId = $(this).data('tab-social-id');
 
      // Update active tab
      $('.sm-tab').removeClass('sm-tab-active');
      $(this).addClass('sm-tab-active');
 
      // Hide all panels and fade in selected panel
      $('.social-media-view').stop(true, true).hide();
      $('#' + targetId).stop(true, true).fadeIn(200);
    });
  }

  // ---------- MEDIA GALLERY ----------
   // ---------- MEDIA GALLERY ----------
 private initMediaGallery(): void {

  const $ = (window as any).soharJQuery || (window as any).jQuery;
  const Swiper = (window as any).soharSwiper || (window as any).Swiper;

  if (!$ || !Swiper) {
    console.warn('jQuery or Swiper is not available.');
    return;
  }

  const galleryElement = this.domElement.querySelector(
    '.gallery-swiper'
  ) as HTMLElement;

  if (!galleryElement) {
    console.warn('Gallery Swiper element not found.');
    return;
  }

  // Main gallery Swiper
  const gallerySwiper = new Swiper(galleryElement, {
    slidesPerView: 1,
    spaceBetween: 12,
    loop: false,
    speed: 500,
    observer: true,
    observeParents: true,

    pagination: {
      el: '.gallery-swiper-pagination',
      clickable: true
    },

    navigation: {
      nextEl: '.gallery-slide-next',
      prevEl: '.gallery-slide-prev'
    },

    breakpoints: {
      400: { slidesPerView: 2, spaceBetween: 12 },
      576: { slidesPerView: 2, spaceBetween: 14 },
      768: { slidesPerView: 3, spaceBetween: 16 },
      992: { slidesPerView: 4, spaceBetween: 16 }
    }
  });

  if (document.readyState === 'complete') {
    setTimeout(() => gallerySwiper.update(), 300);
  } else {
    window.addEventListener('load', () => gallerySwiper.update());
  }

  // Bootstrap
  const bootstrap = (window as any).bootstrap;

  if (!bootstrap) {
    console.warn('Bootstrap is not available.');
    return;
  }

  const modalElement = this.domElement.querySelector(
    '#galleryModal'
  ) as HTMLElement;

  if (!modalElement) {
    console.warn('Gallery modal not found.');
    return;
  }

  const modal = bootstrap.Modal.getOrCreateInstance(modalElement);

  let swiperGalleryModal: any = null;

  // Selected folder images will always start from first slide
  let gallery_slider_index = 0;

  // Modal Swiper initialization
  const initGalleryModalSwiper = (): void => {

    if (swiperGalleryModal) {
      swiperGalleryModal.destroy(true, true);
      swiperGalleryModal = null;
    }

    swiperGalleryModal = new Swiper(
      this.domElement.querySelector('.gallery-modal-swiper'),
      {
        spaceBetween: 10,
        slidesPerView: 1,
        autoplay: false,
        speed: 1400,
        autoHeight: true,
        initialSlide: gallery_slider_index,

        observer: true,
        observeParents: true,

        navigation: {
          nextEl: '.gallery-swiper-modal-next',
          prevEl: '.gallery-swiper-modal-prev'
        }
      }
    );

    $('.gallery-modal-content').css('opacity', 1);
  };

  // Folder click event
  const galleryWrapper = this.domElement.querySelector(
    '.gallery-swiper .swiper-wrapper'
  );

  if (galleryWrapper) {

   galleryWrapper.addEventListener('click', (event: Event) => {

  const target = event.target as HTMLElement;

  const galleryItem = target.closest(
    '.gallery-item[data-folder-index]'
  ) as HTMLElement;

  if (!galleryItem) {
    return;
  }

  event.preventDefault();

  const folderIndex = Number(
    galleryItem.getAttribute('data-folder-index')
  );

  const selectedFolder = this.mediaGalleryFolders[folderIndex];

  if (!selectedFolder) {
    console.warn('Selected folder not found.');
    return;
  }

  const images = selectedFolder.Images || [];

  if (images.length === 0) {
    console.warn('No images found in selected folder.');
    return;
  }

  let modalSlidesHtml = '';


 images.forEach((imageUrl: string) => {

  modalSlidesHtml += `
    <div class="swiper-slide gallery-swiper-slide">
      <img
        src="${this.newsCentreEscapeHtml(imageUrl)}"
        alt="${this.newsCentreEscapeHtml(selectedFolder.Name)}"
      />
    </div>
  `;



});

  const modalWrapper = this.domElement.querySelector(
    '#galleryModal .gallery-modal-swiper .swiper-wrapper'
  );

  if (!modalWrapper) {
    console.warn('Modal Swiper wrapper not found.');
    return;
  }

  modalWrapper.innerHTML = modalSlidesHtml;

  gallery_slider_index = 0;

  $('.gallery-modal-content').css('opacity', 0);

  modal.show();

});

  // Initialize Swiper after modal transition
  modalElement.addEventListener('shown.bs.modal', () => {
    initGalleryModalSwiper();
  });

  // Destroy modal Swiper after closing
  modalElement.addEventListener('hidden.bs.modal', () => {

    if (swiperGalleryModal) {
      swiperGalleryModal.destroy(true, true);
      swiperGalleryModal = null;
    }

  });

}}
  // ==================== SOCIAL MEDIA TUTORIAL LINKS ====================

private hideSocialMediaTutorialLinks(root: HTMLElement | ShadowRoot): void {
  root.querySelectorAll<HTMLElement>('a.tutorial_link').forEach((link) => {
    link.style.setProperty('display', 'none', 'important');
  });
 
  root.querySelectorAll<HTMLElement>('*').forEach((element) => {
    if (element.shadowRoot) {
      this.hideSocialMediaTutorialLinks(element.shadowRoot);
    }
  });
}

private setupSocialMediaTutorialLinkObserver(): void {
  // Disconnect any existing observer
  this.socialMediaObserver?.disconnect();
 
  // Find the Social Media section only
  const socialMediaContainer = this.domElement.querySelector(
    '.social-media-container'
  ) as HTMLElement;
 
  if (!socialMediaContainer) {
    console.warn('Social Media container not found.');
    return;
  }
 
  // Hide existing tutorial links
  this.hideSocialMediaTutorialLinks(socialMediaContainer);
 
  let debounceTimer: number | undefined;
 
  // Observe changes only within the Social Media section
  this.socialMediaObserver = new MutationObserver(() => {
    // Clear the previous timer
    if (debounceTimer !== undefined) {
      window.clearTimeout(debounceTimer);
    }
 
    // Run after DOM changes have settled
    debounceTimer = window.setTimeout(() => {
      this.hideSocialMediaTutorialLinks(socialMediaContainer);
    }, 200);
  });
 
  this.socialMediaObserver.observe(socialMediaContainer, {
    childList: true,
    subtree: true
  });
}

private async _getSiteOffsetMinutes(webUrl: string): Promise<number> {
  try {
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(
      `${webUrl}/_api/web/RegionalSettings/TimeZone`,
      SPHttpClient.configurations.v1
    );

    if (!response.ok) {
      throw new Error(
        `Timezone request failed: ${response.status} ${response.statusText}`
      );
    }

    const json = await response.json();
    const bias = json?.Information?.Bias;

    if (typeof bias !== 'number' || isNaN(bias) || !isFinite(bias)) {
      throw new Error('Timezone Bias is missing or invalid.');
    }

    return -bias;
  } catch (error) {
    console.error('Error loading SharePoint timezone. Using fallback offset:', error);

    // Existing code comment identifies Abu Dhabi/Muscat as UTC+4.
    return 240;
  }
}
 
private async _getActiveDateFilter(webUrl: string): Promise<string> {
  const offsetMin = await this._getSiteOffsetMinutes(webUrl);
 
  // The viewer's own calendar date, e.g. "2026-10-16"
  const userTimeZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  const parts = new Date().toLocaleDateString('en-CA', { timeZone: userTimeZone }).split('-');
 
  // That date at 00:00, shifted by the site offset to match how SharePoint stored dates
  const threshold = new Date(
    Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2])) - offsetMin * 60000
  ).toISOString();
 
  return `StartDate le datetime'${threshold}' and EndDate ge datetime'${threshold}'`;
}

  // ==================== RENDER ====================

  public async render(): Promise<void> {
    const workbenchContent = document.getElementById('workbenchPageContent');
    if (workbenchContent) {
      workbenchContent.style.maxWidth = 'none';
    }

  

    const baseUrl = this.context.pageContext.web.absoluteUrl;
    const resourceUrl = `${baseUrl}/SiteAssets/resources`;
    const newsarrowIconUrl = `${baseUrl}/SiteAssets/resources/images/icons/arrow-right-short.svg`;
    const arrowIconUrl = `${baseUrl}/SiteAssets/resources/images/icons/arrow-right-short.svg`;

    const newsApiUrl = `${baseUrl}/_api/web/lists/getbytitle('News')/items?$select=Id,Title,ShortDescription,Category,MainContent,PublishedDate,Status&$filter=Status eq 'Active'&$orderby=PublishedDate desc&$top=500`;

    const OfferApiUrl = `${baseUrl}/_api/web/lists/GetByTitle('Offers')/items?$select=Id,Title,Description,Created,Status&$filter=Status eq 'Active'&$orderby=Created desc&$top=3`;
    const NewJoinersApiUrl = `${baseUrl}/_api/web/lists/GetByTitle('New_Joiners')/items?$select=Id,Title,EmployeePhoto,Department,JoiningDate,Status&$filter=Status eq 'Active'&$orderby=JoiningDate desc&$top=50`;

    /*
     * 1. Render the page layout immediately (before any API call),
     *    so every section is visible straight away.
     */
    this.domElement.innerHTML = Wrapper.wrapperHtml;
    const quickLinksHtml = QuickLinks.allElementsHtml
  .replace(
    /__KEY_LINK_ICON_URL__/g,
    `${baseUrl}/SiteAssets/resources/images/icons/section-titles/link.png`
  )
  .replace(
    /__KEY_FAVOURITE_ICON_URL__/g,
    `${baseUrl}/SiteAssets/resources/images/icons/section-titles/favourite.svg`
  );

    this.domElement.querySelector('#quick-links-container')!.innerHTML = quickLinksHtml;
    this.domElement.querySelector('#banner-container')!.innerHTML = BannerTemplate.bannerHtml;
    this.domElement.querySelector('#announcement-offer-container')!.innerHTML = AnnouncementOffer.allElementsHtml.replace(/__RESOURCE_URL__/g, resourceUrl);
    this.domElement.querySelector('#news-container')!.innerHTML = NewsCentre.allElementsHtml.replace(/__RESOURCE_URL__/, resourceUrl);
    this.domElement.querySelector('#upcoming-events-container')!.innerHTML = UpcomingEventsTemplate.allElementsHtml;
    this.domElement.querySelector('#social-media-container')!.innerHTML = SocialMedia.allElementsHtml.replace(/__RESOURCE_URL__/, resourceUrl);
    this.domElement.querySelector('#birthday-container')!.innerHTML = Birthday.allElementsHtml.replace(/__RESOURCE_URL__/, resourceUrl);
    this.domElement.querySelector('#media-gallery-container')!.innerHTML = MediaGalleryTemplate.allElementsHtml.replace(/__RESOURCE_URL__/g, resourceUrl);

    // 2. Static links
          const mediaGalleryViewAll = this.domElement.querySelector('#media-gallery-view-all') as HTMLAnchorElement;
        
    if (mediaGalleryViewAll) {
      mediaGalleryViewAll.href = `${baseUrl}/SitePages/Media-Gallery.aspx?env=WebViewList`;
  }

    const birthdayViewAll = this.domElement.querySelector('.birthday-view-all') as HTMLAnchorElement;
    if (birthdayViewAll) {
      birthdayViewAll.href = `${baseUrl}/SitePages/Upcoming-Birthdys.aspx?env=WebViewList`;
    }

    const birthdayArrow = this.domElement.querySelector('.birthday-view-all-arrow') as HTMLImageElement;
    if (birthdayArrow) {
      birthdayArrow.src = `${baseUrl}/SiteAssets/resources/images/icons/arrow-right-short.svg`;
    }


    this.newsCentreSetupViewAll(newsarrowIconUrl);
    this.setupViewAllLink(arrowIconUrl);
    this.newsCentreSetupDocumentPreview();

    // Get the date filter after the layout is rendered.
    const filter = `Status eq 'Active' and ${
      await this._getActiveDateFilter(baseUrl)
    }`;

    // Announcement API
    const AnnouncementApiUrl =
      `${baseUrl}/_api/web/lists/GetByTitle('Announcements')/items`
      + `?$select=Id,Title,ShortDescription,Created,Status,StartDate,EndDate`
      + `&$filter=(${filter}) and Status eq 'Active'`
      + `&$orderby=StartDate desc,Created desc`
      + `&$top=3`;

        /*
     * 3. Load every section in parallel.
     *    Each section initialises its own Swiper / tabs as soon as
     *    its own data is ready, so the banner no longer waits for
     *    the other web part sections.
     */
    const libsReady = this.waitForLibraries();
    const today = new Date();

    await Promise.all([

      // Banner (first priority) + Announcement / Offers tabs
      Promise.all([this._getBannerItems(), libsReady]).then(() => {
        this.initBannerSwiper();
        this.initAnnouncementOfferTabs();
      }),

      // Announcements and Offers
      this._renderAnnouncementsAsync(AnnouncementApiUrl),
      this._renderOffersAsync(OfferApiUrl),
      this._renderNewJoinersAsync(NewJoinersApiUrl),

      // Media Gallery
      Promise.all([this._getMediaGalleryItems(), libsReady]).then(() => {
        this.initMediaGallery();
      }),

      // Quick Links
      this.initializeQuickLinks(),

      // Birthdays
      this.renderBirthdays(),

      // // Social Media
      // Promise.all([this.initializeSocialMedia(), libsReady]).then(() => {
      //   this.initSocialMediaSwipers();
      // }),
      // Social Media — load SociableKit widgets only AFTER our libraries are ready,
      // so their own jQuery cannot interfere with jQuery UI, the calendar or the gallery
      libsReady
        .then(() => this.initializeSocialMedia())
        .then(() => this.initSocialMediaSwipers()),

      // News Centre
      this._renderNewsAsync(newsApiUrl).then(() => {
        this.newsCentreAttachTabEvents();
      }),

      // Upcoming Events
      Promise.all([
        this.loadEvents(today.getFullYear(), today.getMonth(), today.getDate()),
        this.loadMyEvents(today.getFullYear(), today.getMonth(), today.getDate()),
        this.loadOrganizationalEventDates(today.getFullYear(), today.getMonth()),
        this.loadMyEventDates(today.getFullYear(), today.getMonth()),
        libsReady
      ]).then(() => {
        this.renderUpcomingEvents();
        this.initializeUpcomingEvents();
        this.initializeCalendar();

      })
    ]);
  }
  

  // ==================== NEWS CENTRE ====================

  private newsCentreSetupViewAll(arrowIconUrl: string): void {
    const baseUrl = this.context.pageContext.web.absoluteUrl;

    // Find View All link by ID (fallback: older template placeholder)
    let viewAllLink = this.domElement.querySelector('#news-view-all') as HTMLAnchorElement | null;
    if (!viewAllLink) {
      viewAllLink = this.domElement.querySelector('a[href="__KEY_URL_VIEW_ALL__"]') as HTMLAnchorElement | null;
    }

    if (viewAllLink) {
      viewAllLink.href = `${baseUrl}/SitePages/News-List.aspx?env=WebViewList`;
    } else {
      console.warn('News View All link not found.');
    }

    // Find arrow image by ID (fallback: older template placeholder)
    let arrowImage = this.domElement.querySelector('#news-view-all-arrow') as HTMLImageElement | null;
    if (!arrowImage) {
      arrowImage = this.domElement.querySelector('img[src="__KEY_URL_ARROW__"]') as HTMLImageElement | null;
    }

    if (arrowImage) {
      arrowImage.src = arrowIconUrl;
    } else {
      console.warn('News View All arrow image not found.');
    }
  }

  private async _renderNewsAsync(apiUrl: string): Promise<void> {
    try {
      const [data, choices] = await Promise.all([
        this._getNewsData(apiUrl),
        this._getNewsCategories()
      ]);

      this.newsCentreItems = data;

      // Fallback: if the choices call failed, build categories from the items
      let categories: string[] = choices;
      if (!categories.length) {
        categories = data
          .map((item) => (item.Category || '').trim())
          .filter((c, i, arr) => c !== '' && arr.indexOf(c) === i);
      }
      this.newsCentreCategories = categories;

      this.newsCentreBuildTabsAndPanels();

      ['All'].concat(this.newsCentreCategories).forEach((name) => {
        this.newsCentreRenderCategory(name);
      });
    } catch (error) {
      console.error('Error rendering News:', error);
    }
  }

  private newsCentreRenderCategory(category: string): void {

    // 1. Determine the panel
    const tab = Array.prototype.slice
      .call(this.domElement.querySelectorAll('#news-tabs .tab-title-pill'))
      .filter((t: Element) => t.getAttribute('data-news-category') === category)[0] as Element | undefined;

    const panelId = tab ? tab.getAttribute('data-tab-news-id') : null;
    const panel = panelId ? this.domElement.querySelector(`#${panelId}`) as HTMLElement | null : null;

    // 2. Check whether panel exists
    if (!panel) {
      console.error(`News panel not found for category: ${category}`);
      return;
    }

    // 3. Find news container
    const container = panel.querySelector('.panel-card-news') as HTMLElement | null;
    if (!container) {
      console.error(`News container not found for category: ${category}`);
      return;
    }

    // 4. Filter news items
    let items: INewsItem[];
    if (category === 'All') {
      items = this.newsCentreItems;
    } else {
      items = this.newsCentreItems.filter((item) => this.newsCentreNormalizeValue(item.Category) === this.newsCentreNormalizeValue(category));
    }

    // 5. Build HTML
    let allElementsHtml: string = '';
    const newsIconImg = `${this.context.pageContext.web.absoluteUrl}/SiteAssets/resources/images/DefaultImages/news-icon.png`;

    items.forEach((item) => {
      const createddate = this.newsCentreFormatDate(item.PublishedDate);
      const detailsUrl = `${this.context.pageContext.web.absoluteUrl}/SitePages/NewsDetails.aspx?NewsDetailID=${item.Id}&env=WebViewList`;
      const descriptionHtml = this.newsCentreSanitizeRichText(item.MainContent || '');
      let singleElementHtml = NewsCentre.singleElementHtml;
      singleElementHtml = singleElementHtml.replace(/__KEY_URL_IMGICON__/g, newsIconImg);
      singleElementHtml = singleElementHtml.replace(/__KEY_DATA_TITLE__/g, this.newsCentreEscapeHtml(item.Title || ''));
      singleElementHtml = singleElementHtml.replace(/__KEY_DATA_DESCRIPTION__/g, ()=> descriptionHtml);
      singleElementHtml = singleElementHtml.replace(/__KEY_DATA_CATEGORY__/g, this.newsCentreEscapeHtml(item.Category || ''));
      singleElementHtml = singleElementHtml.replace(/__KEY_DATA_DATE__/g, createddate);
      singleElementHtml = singleElementHtml.replace(/__KEY_URL_LINK__/g, detailsUrl);
      singleElementHtml = singleElementHtml.replace(/__KEY_URL_ARROW__/g, this.newsCentreGetArrowImageUrl());

      allElementsHtml += singleElementHtml;
    });

    // 6. No data
    if (!items.length) {
      allElementsHtml = NewsCentre.noElementHtml;
    }

    // 7. Insert HTML
    container.innerHTML = allElementsHtml;
  }


    private async _getNewsCategories(): Promise<string[]> {
    const baseUrl = this.context.pageContext.web.absoluteUrl;
    const url = `${baseUrl}/_api/web/lists/getbytitle('News')/fields/getbyinternalnameortitle('Category')?$select=Choices`;

    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(url, SPHttpClient.configurations.v1, { headers: { 'Accept': 'application/json;odata=nometadata' } });

      if (!response.ok) {
        throw new Error(`News categories failed: ${response.status} ${response.statusText}`);
      }

      const data = await response.json();
      return data.Choices || [];
    } catch (error) {
      console.error('Error loading News categories:', error);
      return [];
    }
  }

  private newsCentreBuildTabsAndPanels(): void {
    const list = this.domElement.querySelector('#news-tabs .news-tabs-list');
    if (!list) {
      console.warn('News tabs list not found.');
      return;
    }

    const names: string[] = ['All'].concat(this.newsCentreCategories);
    let tabsHtml = '';
    let panelsHtml = '';

    names.forEach((name, index) => {
      const panelId = `news-panel-${index}`;
      const safeName = this.newsCentreEscapeHtml(name);

      tabsHtml += NewsCentre.tabItemHtml
        .replace(/__KEY_PANEL_ID__/g, panelId)
        .replace(/__KEY_CATEGORY__/g, safeName)
        .replace(/__KEY_LABEL__/g, safeName)
        .replace(/__KEY_ACTIVE__/g, index === 0 ? 'tab-title-pill-active' : '');

      panelsHtml += NewsCentre.panelHtml
        .replace(/__KEY_PANEL_ID__/g, panelId)
        .replace(/__KEY_PANEL_STYLE__/g, index === 0 ? 'style="display: block;"' : '');
    });

    list.innerHTML = tabsHtml;
    list.insertAdjacentHTML('afterend', panelsHtml);
  }

  private async _getNewsData(apiUrl: string): Promise<INewsItem[]> {
    try {
      const response: SPHttpClientResponse = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1, { headers: { 'Accept': 'application/json;odata=nometadata' } });

      if (!response.ok) {
        throw new Error(`News API failed: ${response.status} ${response.statusText}`);
      }

      const data = await response.json();
      return data.value || [];
    } catch (error) {
      console.error('Error loading News list:', error);
      throw error;
    }
  }

  private newsCentreGetArrowImageUrl(): string {
    const webUrl = this.context.pageContext.web.absoluteUrl;
    return `${webUrl}/SiteAssets/resources/images/icons/arrow-right-short.svg`;
  }

    private newsCentreAttachTabEvents(): void {
    const tabs = this.domElement.querySelectorAll('#news-tabs .tab-title-pill');
    const panels = this.domElement.querySelectorAll('#news-tabs .news-panel-tab-view');

    if (!tabs.length) {
      console.warn('News tabs not found.');
      return;
    }

    tabs.forEach((tab) => {
      tab.addEventListener('click', () => {
        const targetId = tab.getAttribute('data-tab-news-id');
        if (!targetId) {
          return;
        }

        tabs.forEach((otherTab) => { otherTab.classList.remove('tab-title-pill-active'); });
        tab.classList.add('tab-title-pill-active');

        panels.forEach((panel) => { (panel as HTMLElement).style.display = 'none'; });

        const targetPanel = this.domElement.querySelector(`#${targetId}`) as HTMLElement | null;
        if (targetPanel) {
          targetPanel.style.display = 'block';
        } else {
          console.warn(`News panel not found: ${targetId}`);
          return;
        }

        const category = tab.getAttribute('data-news-category') || '';
        if (category) {
          this.newsCentreRenderCategory(category);
        }
      });
    });

    // Default state: first tab (All) active, only its panel visible
    tabs.forEach((tab) => { tab.classList.remove('tab-title-pill-active'); });
    tabs[0].classList.add('tab-title-pill-active');

    panels.forEach((panel) => { (panel as HTMLElement).style.display = 'none'; });
    if (panels[0]) {
      (panels[0] as HTMLElement).style.display = 'block';
    }
  }

  private newsCentreFormatDate(value?: string): string {
    if (!value) {
      return '';
    }

    const date = new Date(value);
    if (isNaN(date.getTime())) {
      return '';
    }

    return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  }

  private newsCentreNormalizeValue(value?: string): string {
    return (value || '').trim().toLowerCase();
  }

private newsCentreEscapeHtml(value: any): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}

    // Injects the modal and handles clicks on links inside the description
private newsCentreSetupDocumentPreview(): void {
  const newsContainer = this.domElement.querySelector('#news-container') as HTMLElement | null;
  if (!newsContainer) { return; }
 
  // 1. Inject the modal from your template
  this.domElement.insertAdjacentHTML('beforeend', NewsCentre.documentPreviewModalHtml);
 
  const modalEl = this.domElement.querySelector('#newsDocumentPreviewModal') as HTMLElement;
  const frame = this.domElement.querySelector('#newsDocumentPreviewFrame') as HTMLIFrameElement;
  const titleEl = this.domElement.querySelector('#newsDocumentPreviewTitle') as HTMLElement;
 
  // 2. Clear the iframe when the modal closes
  modalEl.addEventListener('hidden.bs.modal', () => { frame.src = 'about:blank'; });
 
  // 3. One delegated click handler (cards are re-rendered on every tab click)
  newsContainer.addEventListener('click', (e: Event) => {
    const anchor = (e.target as HTMLElement).closest('.news-description a') as HTMLAnchorElement | null;
    if (!anchor || !anchor.getAttribute('href')) { return; }
 
    e.preventDefault();
    e.stopPropagation();
 
    const fileUrl = this.newsCentreGetFileUrl(anchor.getAttribute('href') || '');
    const bootstrap = (window as any).bootstrap;
 
    if (!bootstrap || !bootstrap.Modal) {
      window.open(fileUrl, '_blank');   // fallback if Bootstrap isn't loaded
      return;
    }
 
    titleEl.textContent = anchor.textContent || 'Document Preview';
    frame.src = this.newsCentreGetPreviewUrl(fileUrl);
    bootstrap.Modal.getOrCreateInstance(modalEl).show();
  });
}
 
// Library view links (AllItems.aspx?...&id=/path/file.pdf) keep the real path in "id"
private newsCentreGetFileUrl(href: string): string {
  const url = new URL(href, window.location.origin);
  const filePath = url.searchParams.get('id');
  return filePath ? window.location.origin + encodeURI(filePath) : url.href;
}
 
// Office files need the embed view to render inside an iframe
private newsCentreGetPreviewUrl(fileUrl: string): string {
  const ext = (fileUrl.split('?')[0].split('.').pop() || '').toLowerCase();
  if (['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx'].indexOf(ext) > -1) {
    return fileUrl + (fileUrl.indexOf('?') > -1 ? '&' : '?') + 'action=embedview';
  }
  return ext === 'pdf' ? fileUrl + '?web=1' : fileUrl;
}
 
 
 
private newsCentreSanitizeRichText(html: string): string {
  if (!html) {
    return '';
  }
 
  const doc: Document = new DOMParser().parseFromString(html, 'text/html');
 
  // Remove elements that should never be rendered.
  doc.querySelectorAll(
    'script, style, iframe, object, embed, form, input, button'
  ).forEach((element: Element) => {
    element.remove();
  });
 
  // Allowed HTML elements for the rich-text description.
const allowedTags: string[] = [
  'BR', 'SPAN', 'B', 'STRONG', 'I', 'EM', 'U', 'A'
];
 
  // Attributes allowed on the remaining elements.
  const allowedAttributes: string[] = ['href', 'target', 'title', 'class'];
 
  const elements = Array.prototype.slice.call(
    doc.body.querySelectorAll('*')
  ) as Element[];
 
  elements.forEach((element: Element) => {
    // Replace unsupported elements with their child content.
    if (allowedTags.indexOf(element.tagName) === -1) {
      const parent = element.parentNode;
 
      if (parent) {
        while (element.firstChild) {
          parent.insertBefore(element.firstChild, element);
        }
        parent.removeChild(element);
      }
      return;
    }
 
    // Remove event handlers, inline styles and all unapproved attributes.
    const attributes = Array.prototype.slice.call(element.attributes) as Attr[];
 
    attributes.forEach((attribute: Attr) => {
      const name = attribute.name.toLowerCase();
 
      if (name.indexOf('on') === 0 || allowedAttributes.indexOf(name) === -1) {
        element.removeAttribute(attribute.name);
      }
    });
 
    // Validate hyperlinks.
    if (element.tagName === 'A') {
      const anchor = element as HTMLAnchorElement;
      const href = anchor.getAttribute('href');
 
      // Links open in the preview modal, not a new tab.
      anchor.removeAttribute('target');
 
      // Stop SharePoint's page navigation from intercepting the link.
      anchor.setAttribute('data-interception', 'off');
 
      if (href) {
        try {
          const url = new URL(href, this.context.pageContext.web.absoluteUrl);
 
          // Only allow HTTP and HTTPS links.
          if (url.protocol !== 'https:' && url.protocol !== 'http:') {
            anchor.removeAttribute('href');
          } else {
            anchor.setAttribute('href', url.href);
          }
        } catch {
          anchor.removeAttribute('href');
        }
      }
    }
  });
 
  return doc.body.innerHTML;
}
 

  // ==================== LOAD EVENTS ====================

 private formatTime(startTime: string, endTime: string): string {
  const start = this.parseSharePointTime(startTime);
  const end = this.parseSharePointTime(endTime);

  if (!start && !end) {
    return '';
  }

  if (!end) {
    return start;
  }

  return `${start} – ${end}`;
}
private async loadEvents(
  year: number,
  month: number,
  day: number
): Promise<void> {

  const siteUrl = this.context.pageContext.web.absoluteUrl;

  const startDate = new Date(year, month, day, 0, 0, 0);
  const endDate = new Date(year, month, day + 1, 0, 0, 0);

  const url =
    `${siteUrl}/_api/web/lists/getbytitle('Upcoming Events')/items` +
    `?$select=Id,Title,EventDate,StartTime,EndTime,Location,Status,Link` +
    `&$filter=EventDate ge datetime'${startDate.toISOString()}' and EventDate lt datetime'${endDate.toISOString()}'` +
    `&$orderby=EventDate asc&$top=500`;

  try {
    const allItems: IUpcomingEvent[] = [];
    let nextUrl: string | undefined = url;

    while (nextUrl) {
      const response: SPHttpClientResponse =
        await this.context.spHttpClient.get(
          nextUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: 'application/json;odata=nometadata'
            }
          }
        );

      if (!response.ok) {
        throw new Error(
          `Events request failed: ${response.status} ${response.statusText}`
        );
      }

      const data: ISharePointCollectionResponse<IUpcomingEvent> =
        await response.json();

      const items: IUpcomingEvent[] = data.value || [];
      allItems.push(...items);

      nextUrl = data['@odata.nextLink'];
    }

    // Detect browser timezone automatically
    const userTimeZone: string =
      Intl.DateTimeFormat().resolvedOptions().timeZone;

    this.events = allItems.map((event: IUpcomingEvent) => ({
      ...event,

      StartTime: this.convertEventTimeToUserLocal(
        event.EventDate,
        event.StartTime,
        userTimeZone
      ),

      EndTime: this.convertEventTimeToUserLocal(
        event.EventDate,
        event.EndTime,
        userTimeZone
      )
    }));

  } catch (error) {
    console.error('Error loading organizational events:', error);
    this.events = [];
  }
}

private convertEventTimeToUserLocal(
  eventDate: Date | string,
  timeValue: string,
  userTimeZone: string
): string {
  if (!timeValue) {
    return '';
  }
 
  const match = String(timeValue).trim().match(
    /^(\d{1,2})(?::(\d{1,2}))?\s*(AM|PM)$/i
  );
 
  if (!match) {
    return timeValue;
  }
 
  let hours = Number(match[1]);
  const minutes = Number(match[2] || 0);
  const period = match[3].toUpperCase();
 
  if (hours < 1 || hours > 12 || minutes > 59) {
    return timeValue;
  }
 
  if (period === 'PM' && hours !== 12) {
    hours += 12;
  } else if (period === 'AM' && hours === 12) {
    hours = 0;
  }
 
  const date = eventDate instanceof Date
    ? new Date(eventDate.getTime())
    : new Date(eventDate);
 
  if (isNaN(date.getTime())) {
    return '';
  }
 
  date.setHours(hours, minutes, 0, 0);
 
  return date.toLocaleTimeString('en-US', {
    timeZone: userTimeZone,
    hour: '2-digit',
    minute: '2-digit',
    hour12: true
  });
}
 

private async loadOrganizationalEventDates(
  year: number,
  month: number
): Promise<void> {

  const siteUrl = this.context.pageContext.web.absoluteUrl;

  const startDate = new Date(year, month, 1, 0, 0, 0);
  const endDate = new Date(year, month + 1, 1, 0, 0, 0);

  const url =
    `${siteUrl}/_api/web/lists/getbytitle('Upcoming Events')/items` +
    `?$select=EventDate,Status,Title` +
    `&$filter=EventDate ge datetime'${startDate.toISOString()}' and EventDate lt datetime'${endDate.toISOString()}' and Status eq 'Active'` +
    `&$top=500`;

  try {
    const allItems: IUpcomingEvent[] = [];
    let nextUrl: string | undefined = url;

    // Fetch all pages
    while (nextUrl) {
      const response: SPHttpClientResponse =
        await this.context.spHttpClient.get(
          nextUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: 'application/json;odata=nometadata'
            }
          }
        );

      if (!response.ok) {
        throw new Error(
          `Event dates request failed: ${response.status} ${response.statusText}`
        );
      }

      const data: ISharePointCollectionResponse<IUpcomingEvent> =
        await response.json();

      const items: IUpcomingEvent[] = data.value || [];
      allItems.push(...items);

      nextUrl = data['@odata.nextLink'];
    }

    this.organizationalEventDates = [];
    this.organizationalEventTitles = {};

    allItems.forEach((item: IUpcomingEvent) => {

      const dateKey = this.getDateKey(item.EventDate);

      if (!dateKey) {
        return;
      }

      if (this.organizationalEventDates.indexOf(dateKey) === -1) {
        this.organizationalEventDates.push(dateKey);
      }

      const title = item.Title || '';

      if (title) {
        if (this.organizationalEventTitles[dateKey]) {
          this.organizationalEventTitles[dateKey] += `, ${title}`;
        } else {
          this.organizationalEventTitles[dateKey] = title;
        }
      }
    });

  } catch (error) {
    console.error('Error loading organizational event dates:', error);
    this.organizationalEventDates = [];
    this.organizationalEventTitles = {};
  }
}

private async loadMyEventDates(
  year: number,
  month: number
): Promise<void> {
  try {
    const client: MSGraphClientV3 =
      await this.context.msGraphClientFactory.getClient('3');

    const startDate = new Date(year, month, 1, 0, 0, 0);
    const endDate = new Date(year, month + 1, 1, 0, 0, 0);

    let response: ISharePointCollectionResponse<IOutlookEvent> =
      await client
        .api('/me/calendar/calendarView')
        .header('Prefer', 'outlook.timezone="UTC"')
        .query({
          startDateTime: startDate.toISOString(),
          endDateTime: endDate.toISOString()
        })
        .select('start,subject')
        .orderby('start/dateTime')
        .get();

    const allEvents: IOutlookEvent[] = [];

    // Fetch all pages
    while (response) {
      allEvents.push(...(response.value || []));

      const nextLink: string | undefined =
        response['@odata.nextLink'];

      if (!nextLink) {
        break
      }

      response = await client
        .api(nextLink)
        .header('Prefer', 'outlook.timezone="UTC"')
        .get();
    }

    this.myEventDates = [];
    this.myEventTitles = {};

    allEvents.forEach((event: IOutlookEvent) => {
      if (!event.start?.dateTime) {
        return;
      }

      const dateKey = this.getOutlookDateKey(event.start.dateTime);

      if (!dateKey) {
        return;
      }

      if (this.myEventDates.indexOf(dateKey) === -1) {
        this.myEventDates.push(dateKey);
      }

      const title = event.subject || '';

      if (title) {
        this.myEventTitles[dateKey] = this.myEventTitles[dateKey]
          ? `${this.myEventTitles[dateKey]}, ${title}`
          : title;
      }
    });

  } catch (error) {
    console.error('Error loading Outlook event dates:', error);
    this.myEventDates = [];
    this.myEventTitles = {};
  }
}

  private getDateKey(dateValue: string): string {
    const date = new Date(dateValue);
    if (isNaN(date.getTime())) {
      return '';
    }
    return date.getFullYear() + '-' + date.getMonth() + '-' + date.getDate();
  }

  // ==================== LOAD MY EVENTS ====================

private async loadMyEvents(
  year: number,
  month: number,
  day: number
): Promise<void> {
  try {
    const client: MSGraphClientV3 =
      await this.context.msGraphClientFactory.getClient('3');

    const startDate = new Date(year, month, day, 0, 0, 0);
    const endDate = new Date(year, month, day + 1, 0, 0, 0);

    let response: ISharePointCollectionResponse<IOutlookEvent> =
      await client
        .api('/me/calendar/calendarView')
        .header('Prefer', 'outlook.timezone="UTC"')
        .query({
          startDateTime: startDate.toISOString(),
          endDateTime: endDate.toISOString()
        })
        .select('id,subject,start,end,location,onlineMeeting')
        .orderby('start/dateTime')
        .get();

    const allEvents: IOutlookEvent[] = [];

    // Fetch all pages from Microsoft Graph
    while (response) {
      allEvents.push(...(response.value || []));

      const nextLink: string | undefined =
        response['@odata.nextLink'];

      if (!nextLink) {
        break;
      }

      response = await client
        .api(nextLink)
        .header('Prefer', 'outlook.timezone="UTC"')
        .get();
    }

    const normalizeUtc = (value?: string): string => {
      if (!value) {
        return '';
      }

      return /(?:Z|[+-]\d{2}:\d{2})$/i.test(value)
        ? value
        : `${value}Z`;
    };

    this.myEvents = allEvents.map(
      (event: IOutlookEvent, index: number): IEventItem => {
        const startDateTime = normalizeUtc(event.start?.dateTime);
        const endDateTime = normalizeUtc(event.end?.dateTime);

        return {
          Id: index + 1,
          Title: event.subject || '',
          EventDate: startDateTime,
          StartTime: startDateTime,
          EndTime: endDateTime,
          Location: event.location?.displayName || '',
          Status: 'Active',
          TeamsUrl: event.onlineMeeting?.joinUrl || ''
        };
      }
    );

  } catch (error) {
    console.error('Error loading Outlook Calendar events:', error);
    this.myEvents = [];
  }
}
 
private getOutlookDate(value: string): Date | null {
  if (!value) {
    return null;
  }
 
  const hasTimeZone = /(?:Z|[+-]\d{2}:\d{2})$/i.test(value);
  const date = new Date(hasTimeZone ? value : `${value}Z`);
 
  return isNaN(date.getTime()) ? null : date;
}
 
private getOutlookDateKey(value: string): string {
  const date = this.getOutlookDate(value);
 
  if (!date) {
    return '';
  }
 
  return `${date.getFullYear()}-${date.getMonth()}-${date.getDate()}`;
}
 
private formatOutlookDate(
  eventDate: string
): { month: string; day: string } {
  const date = this.getOutlookDate(eventDate);
 
  if (!date) {
    return { month: '', day: '' };
  }
 
  return {
    month: date.toLocaleString('en-US', {
      month: 'short'
    }).toUpperCase(),
    day: date.getDate().toString()
  };
}
 
private formatOutlookTime(timeValue: string): string {
  const date = this.getOutlookDate(timeValue);
 
  if (!date) {
    return '';
  }
 
  return date.toLocaleTimeString('en-US', {
    hour: '2-digit',
    minute: '2-digit',
    hour12: true
  });
}
 

  // ==================== RENDER UPCOMING EVENTS ====================

  private renderUpcomingEvents(): void {
    const baseUrl = this.context.pageContext.web.absoluteUrl;
    const rightArrow = `${baseUrl}/SiteAssets/resources/images/icons/right-arrow.png`;
    const arrowRightShort = `${baseUrl}/SiteAssets/resources/images/icons/arrow-right-short.svg`;
    const UpcomingListingPage=`${this.context.pageContext.web.absoluteUrl}/SitePages/Upcoming-Events.aspx?env=WebViewList`;

    const myEvents = this.getMyEvents();
    const organizationalEvents = this.getOrganizationalEvents();

    let html = UpcomingEventsTemplate.allElementsHtml;

    const resourceUrl = `${baseUrl}/SiteAssets/resources`;

    html = html.replace(/__RESOURCE_URL__/g, resourceUrl);
    html = html.replace(/__KEY_ARROW_RIGHT_SHORT__/g, arrowRightShort);
    html=html.replace(/__KEY_URL_UPCOMING__/g,UpcomingListingPage);

    const myEventsHtml = this.renderEventElements(myEvents, rightArrow, true);
    const organizationalEventsHtml = this.renderEventElements(organizationalEvents, rightArrow, false);

    html = html.replace('id="events-list-my">', `id="events-list-my">${myEventsHtml}`);
    html = html.replace('id="events-list-org">', `id="events-list-org">${organizationalEventsHtml}`);

    this.domElement.querySelector('#upcoming-events-container')!.innerHTML = html;
  }

  private getMyEvents(): IEventItem[] {
    return this.myEvents;
  }

  private getOrganizationalEvents(): IEventItem[] {
    return this.events.filter((event: IEventItem) => event.Status === 'Active');
  }

  private renderEventElements(
  events: IEventItem[],
  rightArrow: string,
  isMyEvent: boolean
): string {
  if (!events.length) {
    return UpcomingEventsTemplate.noRecord;
  }
 
  return events.map((event: IEventItem) => {
 
    // Outlook and Organizational Events use separate formatters
    const date = isMyEvent
      ? this.formatOutlookDate(event.EventDate)
      : this.formatDate(event.EventDate);
 
    const time = isMyEvent
      ? `${this.formatOutlookTime(event.StartTime)} – ${this.formatOutlookTime(event.EndTime)}`
      : this.formatTime(event.StartTime, event.EndTime);
 
    let html = UpcomingEventsTemplate.singleElementHtml;
 
    html = html.replace('__KEY_EVENT_MONTH__', escape(date.month));
    html = html.replace('__KEY_EVENT_DAY__', escape(date.day));
    html = html.replace('__KEY_EVENT_TITLE__', escape(event.Title || ''));
    html = html.replace('__KEY_EVENT_TIME__', escape(time));
    html = html.replace('__KEY_EVENT_LOCATION__', escape(event.Location || ''));
 
    let arrowHtml = '';
 
    if (isMyEvent) {
      const teamsUrl = event.TeamsUrl || 'https://teams.microsoft.com/';
 
      arrowHtml = `<a href="${escape(teamsUrl)}" target="_self" data-interception="off" rel="noopener noreferrer"><img src="${rightArrow}" /></a>`;
    } else if (event.Link) {
      arrowHtml = `<a href="${escape(event.Link)}" target="_self" data-interception="off" rel="noopener noreferrer"><img src="${rightArrow}" /></a>`;
    }
 
    html = html.replace('__KEY_EVENT_ARROW__', arrowHtml);
 
    return html;
  }).join('');
}

  private formatDate(eventDate: string): { month: string; day: string } {
    const date = new Date(eventDate);
    if (isNaN(date.getTime())) {
      return { month: '', day: '' };
    }

    return {
      month: date.toLocaleString('en-US', { month: 'short' }).toUpperCase(),
      day: date.getDate().toString()
    };
  }




private parseSharePointTime(timeValue: string): string {
 
  if (!timeValue) {
    return '';
  }
 
  const value = String(timeValue).trim();
 
  // Already formatted time (Organizational Events).
  const formattedMatch = value.match(
    /^(\d{1,2})(?::(\d{1,2}))?\s*(AM|PM)$/i
  );
 
  if (formattedMatch) {
    const hours = Number(formattedMatch[1]);
    const minutes = Number(formattedMatch[2] || 0);
 
    if (hours < 1 || hours > 12 || minutes > 59) {
      return value;
    }
 
    const formattedHours = hours < 10 ? '0' + hours : String(hours);
    const formattedMinutes = minutes < 10 ? '0' + minutes : String(minutes);
 
    return `${formattedHours}:${formattedMinutes} ${formattedMatch[3].toUpperCase()}`;
  }
 
  // Outlook ISO datetime.
  const utcValue =
    /(?:Z|[+-]\d{2}:\d{2})$/i.test(value)
      ? value
      : `${value}Z`;
 
  const date = new Date(utcValue);
 
  if (isNaN(date.getTime())) {
    return value;
  }
 
  // Display in the browser user's local timezone.
  return date.toLocaleTimeString('en-US', {
    hour: '2-digit',
    minute: '2-digit',
    hour12: true
  });
}
 
  // ==================== INITIALIZE EVENT TABS ====================

  private initializeUpcomingEvents(): void {
    const tabs = this.domElement.querySelectorAll('.events-tabs-list .etab');
    const panels = this.domElement.querySelectorAll('.event-calendar-view');

    tabs.forEach((tab: Element) => {
      tab.addEventListener('click', () => {
        const targetId = tab.getAttribute('data-tab-event-id');

        tabs.forEach((item: Element) => { item.classList.remove('etab-active'); });
        panels.forEach((panel: Element) => { (panel as HTMLElement).style.display = 'none'; });
        tab.classList.add('etab-active');

        if (targetId) {
          const selectedPanel = this.domElement.querySelector(`#${targetId}`);
          if (selectedPanel) {
            (selectedPanel as HTMLElement).style.display = 'block';
          }
        }
      });
    });
  }

  // ==================== INITIALIZE CALENDAR ====================

  private initializeCalendar(): void {
    // const $ = (window as Window & { jQuery?: any }).jQuery;
    const $ = (window as Window & { soharJQuery?: any }).soharJQuery;

    if (!$ || !$.fn || !$.fn.datepicker) {
      console.warn('jQuery UI Datepicker is not available.');
      return;
    }

    // MY EVENTS CALENDAR
    $('#events-calendar-my').datepicker({
      dateFormat: 'dd M yy',

      beforeShowDay: (date: Date): [boolean, string, string] => {
        const dateKey = this.getDateKey(date.toISOString());
        const hasEvent = this.myEventDates.indexOf(dateKey) !== -1;
        return hasEvent ? [true, 'has-event', this.myEventTitles[dateKey] || 'Special Event'] : [true, '', ''];
      },

      onSelect: async (dateText: string): Promise<void> => {
        const selectedDate = this.parseCalendarDate(dateText);
        if (!selectedDate) {
          return;
        }

        await this.loadMyEvents(selectedDate.getFullYear(), selectedDate.getMonth(), selectedDate.getDate());

        const rightArrow = `${this.context.pageContext.web.absoluteUrl}/SiteAssets/resources/images/icons/right-arrow.png`;
        const myEventsList = this.domElement.querySelector('#events-list-my');
        if (myEventsList) {
          myEventsList.innerHTML = this.renderEventElements(this.getMyEvents(), rightArrow, true);
        }
      },

      onChangeMonthYear: async (year: number, month: number): Promise<void> => {
        await this.loadMyEventDates(year, month - 1);
        $('#events-calendar-my').datepicker('refresh');
      }
    });

    $('#events-calendar-my').find('.ui-datepicker-current-day').removeClass('ui-datepicker-current-day').find('.ui-state-active').removeClass('ui-state-active');

    // ORGANIZATIONAL EVENTS CALENDAR
    $('#events-calendar-org').datepicker({
      dateFormat: 'dd M yy',

      beforeShowDay: (date: Date): [boolean, string, string] => {
        const dateKey = this.getDateKey(date.toISOString());
        const hasEvent = this.organizationalEventDates.indexOf(dateKey) !== -1;
        return hasEvent ? [true, 'has-event', this.organizationalEventTitles[dateKey] || 'Special Event'] : [true, '', ''];
      },

      onSelect: async (dateText: string): Promise<void> => {
        const selectedDate = this.parseCalendarDate(dateText);
        if (!selectedDate) {
          return;
        }

        await this.loadEvents(selectedDate.getFullYear(), selectedDate.getMonth(), selectedDate.getDate());

        const rightArrow = `${this.context.pageContext.web.absoluteUrl}/SiteAssets/resources/images/icons/right-arrow.png`;
        const organizationalEventsList = this.domElement.querySelector('#events-list-org');
        if (organizationalEventsList) {
          organizationalEventsList.innerHTML = this.renderEventElements(this.getOrganizationalEvents(), rightArrow, false);
        }
      },

      onChangeMonthYear: async (year: number, month: number): Promise<void> => {
        await this.loadOrganizationalEventDates(year, month - 1);
        $('#events-calendar-org').datepicker('refresh');
      }
    });

    $('#events-calendar-org').find('.ui-datepicker-current-day').removeClass('ui-datepicker-current-day').find('.ui-state-active').removeClass('ui-state-active');
  }
  private parseCalendarDate(dateText: string): Date | null {
    const parts = dateText.split(' ');
    if (parts.length !== 3) {
      return null;
    }

    const day = parseInt(parts[0], 10);
    const year = parseInt(parts[2], 10);
    const months: string[] = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
    const month = months.indexOf(parts[1]);

    if (isNaN(day) || isNaN(year) || month === -1) {
      return null;
    }

    return new Date(year, month, day);
  }

  // ==================== BANNER ====================

  private async _getBannerItems(): Promise<void> {
  try {
    const siteUrl = this.context.pageContext.web.absoluteUrl;

    const url = `${siteUrl}/_api/web/lists/getbytitle('Banner')/items?$select=Id,Title,Description,Status,SortOrder,Image,Created&$filter=Status eq 'Active'&$orderby=SortOrder asc,Created desc&$top=500`;

    const allItems: IBannerItem[] = [];
    let nextUrl: string | undefined = url;

    while (nextUrl) {
    const response: SPHttpClientResponse =
      await this.context.spHttpClient.get(
        nextUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );

      if (!response.ok) {
        throw new Error(`Banner list request failed: ${response.status}`);
      }

      const data: ISharePointCollectionResponse<IBannerItem> =
       await response.json();
      const items: IBannerItem[] = data.value || [];
      allItems.push(...items);

      nextUrl = data['@odata.nextLink'];
    }

    const bannerItems: IBannerItem[] = allItems
      .filter((item: IBannerItem) => item.Status === 'Active')
      .sort(
        (a: IBannerItem, b: IBannerItem) =>
          a.SortOrder - b.SortOrder
      );

    this._renderBanner(bannerItems);

  } catch (error) {
    console.error('Error loading Banner list:', error);

    const divBanner = this.domElement.querySelector('#divBanner');
    if (divBanner !== null) {
      divBanner.innerHTML = BannerTemplate.noRecord;
    }
  }
}
  private _renderBanner(bannerItems: IBannerItem[]): void {
    let allElementsHtml: string = '';

    bannerItems.forEach((item: IBannerItem) => {
      let imageData: any = {};
      if (item.Image) {
        imageData = typeof item.Image === 'string' ? JSON.parse(item.Image) : item.Image;
      }

     const defaultImageUrl = `${this.webRelativeUrl}/SiteAssets/resources/images/bannerDefault/banner-1.png`;
      const imageUrl = imageData?.serverRelativeUrl || defaultImageUrl;

    const singleElementHtml = BannerTemplate.singleElementHtml
  .replace('__KEY_BANNER_IMAGE__', imageUrl)
  .replace(
    /__KEY_BANNER_TITLE__/g,
    () => this.newsCentreEscapeHtml(item.Title)
  )
  .replace(
    '__KEY_BANNER_DESCRIPTION__',
    () => this.newsCentreEscapeHtml(item.Description)
  );
      allElementsHtml += singleElementHtml;
    });

    if (allElementsHtml === '') {
      allElementsHtml = BannerTemplate.noRecord;
    }

    const divBanner = this.domElement.querySelector('#divBanner');
    if (divBanner !== null) {
      divBanner.innerHTML = allElementsHtml;
    }
  }

  // ==================== MEDIA GALLERY ====================

private async _getMediaGallerySites(): Promise<IMediaGallerySite[]> {
  const webUrl = this.context.pageContext.web.absoluteUrl;

  const configUrl =
    `${webUrl}/_api/web/lists/getbytitle('MediaGallerySites')/items` +
    `?$select=Title,SortOrder,Status` +
    `&$filter=Status eq 'Active'` +
    `&$orderby=SortOrder asc` +
    `&$top=500`;

  const allSites: IMediaGallerySite[] = [];
  let nextUrl: string | undefined = configUrl;

  while (nextUrl) {
    const response: SPHttpClientResponse =
      await this.context.spHttpClient.get(
        nextUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );

    if (!response.ok) {
      throw new Error(
        `MediaGallerySites request failed: ${response.status}`
      );
    }

    const data: ISharePointCollectionResponse<IMediaGallerySite> =
      await response.json();

    const sites: IMediaGallerySite[] = data.value || [];
    allSites.push(...sites);

    nextUrl = data['@odata.nextLink'];
  }

  return allSites;
}



private async _getMediaGalleryItems(): Promise<void> {
  const allFolders: IMediaGalleryFolder[] = [];

  try {
   const activeSites = await this._getMediaGallerySites();

activeSites.sort(
  (a, b) => Number(a.SortOrder) - Number(b.SortOrder)
);


    const webUrl = this.context.pageContext.web.absoluteUrl;

   for (const site of activeSites) {

   const siteFolderStartIndex = allFolders.length;

  try {
    const sourceSiteUrl =
      new URL(site.Title, webUrl).href.replace(/\/$/, '');

        // 1. Get actual Media_Gallery library root
        const libraryApiUrl =
          `${sourceSiteUrl}/_api/web/lists/getbytitle('Media_Gallery')` +
          `?$select=RootFolder/ServerRelativeUrl&$expand=RootFolder`;

        const libraryResponse = await this.context.spHttpClient.get(
          libraryApiUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: 'application/json;odata=nometadata'
            }
          }
        );

        if (!libraryResponse.ok) {
          throw new Error(
            `Library request failed: ${libraryResponse.status}`
          );
        }

        const libraryData = await libraryResponse.json();
        const libraryRoot = libraryData.RootFolder.ServerRelativeUrl;
        const escapedRoot = libraryRoot.replace(/'/g, "''");

        // 2. Get folders from the library
      const foldersApiUrl =
        `${sourceSiteUrl}/_api/web/GetFolderByServerRelativeUrl('${escapedRoot}')/Folders` +
        `?$select=Name,ServerRelativeUrl,TimeLastModified,ListItemAllFields/Status` +
        `&$expand=ListItemAllFields` +
        `&$orderby=TimeLastModified desc&$top=500`;

        const foldersResponse = await this.context.spHttpClient.get(
          foldersApiUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: 'application/json;odata=nometadata'
            }
          }
        );

        if (!foldersResponse.ok) {
          throw new Error(
            `Folders request failed: ${foldersResponse.status}`
          );
        }

       const foldersData = await foldersResponse.json();

        const folders = (foldersData.value || []).filter(
            (folder: any) =>
              folder.Name !== 'Forms' &&
              folder.ListItemAllFields?.Status === 'Active'
          );
                // 3. Get all images from each folder
        for (const folder of folders) {
          if (folder.Name === 'Forms') {
            continue;
          }

          const escapedFolder =
            folder.ServerRelativeUrl.replace(/'/g, "''");

          const filesApiUrl =
          `${sourceSiteUrl}/_api/web/GetFolderByServerRelativeUrl('${escapedFolder}')/Files` +
          `?$select=Name,ServerRelativeUrl,TimeCreated` +
          `&$orderby=TimeCreated desc&$top=500`;

          const filesResponse = await this.context.spHttpClient.get(
            filesApiUrl,
            SPHttpClient.configurations.v1,
            {
              headers: {
                Accept: 'application/json;odata=nometadata'
              }
            }
          );

          if (!filesResponse.ok) {
            console.error(
              `Files request failed for ${folder.Name}:`,
              filesResponse.status
            );
            continue;
          }

          const filesData = await filesResponse.json();

          const imageFiles = (filesData.value || []).filter(
            (file: any) =>
              /\.(jpg|jpeg|png|gif|webp|jfif|bmp)$/i.test(file.Name)
          );

          if (imageFiles.length === 0) {
            continue;
          }

          // 4. Store all image URLs (latest image first)
          const imageUrls: string[] = imageFiles.map(
            (file: any) =>
              new URL(file.ServerRelativeUrl, sourceSiteUrl).href
          );

          // 5. Store folder details
        allFolders.push({
      Name: folder.Name,
      ServerRelativeUrl: folder.ServerRelativeUrl,
      SourceSiteUrl: sourceSiteUrl,
      LatestImageUrl: imageUrls[0],
      Images: imageUrls,
      TimeLastModified: folder.TimeLastModified
    });
        }
        const siteFolders = allFolders
  .slice(siteFolderStartIndex)
  .sort(
    (a, b) =>
      new Date(b.TimeLastModified).getTime() -
      new Date(a.TimeLastModified).getTime()
  )
  .slice(0, 6);

allFolders.splice(
  siteFolderStartIndex,
  allFolders.length - siteFolderStartIndex,
  ...siteFolders
);
      } catch (siteError) {
        console.error(
          `Media Gallery error in ${site.Title}:`,
          siteError
        );
      }
    }

   // Store folders for modal click handling
this.mediaGalleryFolders = allFolders;

// Render folders from all active sites
this._renderMediaGallery(allFolders);

  } catch (error) {
    console.error('Error loading Media Gallery:', error);
  }
}


private _renderMediaGallery(
  galleryFolders: IMediaGalleryFolder[]
): void {

  this.mediaGalleryFolders = galleryFolders;

  let allElementsHtml = '';

  galleryFolders.forEach(
    (folder: IMediaGalleryFolder, index: number) => {

      let singleElementHtml = MediaGalleryTemplate.singleElementHtml;

      singleElementHtml = singleElementHtml
  .replace(
    /__KEY_FOLDER_INDEX__/g,
    String(index)
  )
  .replace(
    /__KEY_GALLERY_IMAGE__/g,
    this.newsCentreEscapeHtml(folder.LatestImageUrl)
  )
  .replace(
    /__KEY_GALLERY_TITLE__/g,
    () => this.newsCentreEscapeHtml(folder.Name)
  );

allElementsHtml += singleElementHtml;

    }
  );

  if (!allElementsHtml) {
    allElementsHtml = MediaGalleryTemplate.noRecord;
  }

  const galleryWrapper = this.domElement.querySelector(
    '.gallery-swiper .swiper-wrapper'
  );

  if (galleryWrapper) {
    galleryWrapper.innerHTML = allElementsHtml;

    const galleryElement = this.domElement.querySelector(
      '.gallery-swiper'
    ) as HTMLElement & { swiper?: any };

    if (galleryElement && galleryElement.swiper) {
      galleryElement.swiper.update();
    }
  }
}
  // ==================== ANNOUNCEMENT / OFFERS ====================

  private setupViewAllLink(arrowIconUrl: string): void {
  const baseUrl = this.context.pageContext.web.absoluteUrl;
 
  const arrowImage = this.domElement.querySelector('#ao-view-all-arrow') as HTMLImageElement;
  if (!arrowImage) {
    console.error('arrow image element not found');
    return;
  }
 
  // Set arrow image
  arrowImage.src = arrowIconUrl;
 
  const viewAllLink = this.domElement.querySelector('#ao-view-all') as HTMLAnchorElement;
  if (!viewAllLink) {
    console.error('View All elements not found');
    return;
  }
 
  // Set default URL
  viewAllLink.href = `${baseUrl}/SitePages/OfferAnnouncement.aspx?category=Announcements&env=WebViewList`;
 
  // Change URL (and visibility) when tab changes
  const tabs = this.domElement.querySelectorAll('[data-tab-ao]');
  tabs.forEach((tab) => {
    tab.addEventListener('click', () => {
      const selectedTab = tab.getAttribute('data-tab-ao');
 
      if (selectedTab === 'new-joiners') {
        // No "View All" page for new joiners
        viewAllLink.style.setProperty('display', 'none', 'important');
        return;
      }
 
      // Any other tab: make sure the link is visible again
      viewAllLink.style.removeProperty('display');
 
      if (selectedTab === 'announcement') {
        viewAllLink.href = `${baseUrl}/SitePages/OfferAnnouncement.aspx?category=Announcements&env=WebViewList`;
      } else if (selectedTab === 'offers') {
        viewAllLink.href = `${baseUrl}/SitePages/OfferAnnouncement.aspx?category=Offers&env=WebViewList`;
      }
    });
  });
}

private async _renderAnnouncementsAsync(apiUrl: string): Promise<void> {
    try {
      const baseUrl = this.context.pageContext.web.absoluteUrl;
      
      const imageUrl: string = `${baseUrl}/SiteAssets/resources/images/DefaultImages/announcement-icon.png`;
      const data: IAnnouncement[] = await this._getAnnouncementsData(apiUrl);
 
      let allElementsHtml: string = "";
 
      if (!data || data.length === 0) {
        this.domElement.querySelector('#announcement-container')!.innerHTML = AnnouncementOffer.noElementHtml;
        return;
      }
 
      data.forEach((item) => {
        // const imageData = typeof item.Icon === 'string' ? JSON.parse(item.Icon) : item.Icon;
 
        // // SharePoint stores the real location of the image here
        // if (imageData?.serverRelativeUrl) {
        //   const serverUrl = imageData.serverUrl || new URL(this.context.pageContext.web.absoluteUrl).origin;
        //   imageUrl = `${serverUrl}${imageData.serverRelativeUrl}`;
        // }
 
        const startdate = this.formatDates(item.StartDate);
        const description=this._getPlainText(item.ShortDescription);
        const detailsurl=`${baseUrl}/SitePages/AnnouncementDetails.aspx?AnnoDetailID=${item.Id}&env=WebViewList`
        const singleElementHtml = AnnouncementOffer.singleElementHtml
          .replace(/__KEY__ANNOUNCEMENTOFFER__LINK__/g,  detailsurl)
          .replace("__KEY__ANNOUNCEMENTOFFER__ICON__", imageUrl)
          .replace("__KEY__ANNOUNCEMENTOFFER__TITLE__",() => this.newsCentreEscapeHtml(item.Title))
          .replace("__KEY__ANNOUNCEMENTOFFER__DESCRIPTION__",() => this.newsCentreEscapeHtml(description))
          .replace("__KEY__ANNOUNCEMENTOFFER__DATE__", startdate);
 
        allElementsHtml += singleElementHtml;
      });
 
      this.domElement.querySelector("#announcement-container")!.innerHTML = allElementsHtml;
    } catch (error) {
      console.error('Error rendering QuickList:', error);
    }
  }
 
   private async _renderOffersAsync(apiUrl: string): Promise<void> {
    try {
      const imageUrl = `${this.context.pageContext.web.absoluteUrl}/SiteAssets/resources/images/DefaultImages/offer-icon.png`;
      const data: IOffer[] = await this._getOffersData(apiUrl);
      let allElementsHtml: string = "";
 
      if (!data || data.length === 0) {
        this.domElement.querySelector('#offer-container')!.innerHTML = AnnouncementOffer.noElementHtml;
        return;
      }
 
      data.forEach((item) => {
        const baseUrl = this.context.pageContext.web.absoluteUrl;
        const createddate = this.formatDates(item.Created);
        const description=this._getPlainText(item.Description);
        const detailsurl=`${baseUrl}/SitePages/OfferDetails.aspx?OfferDetailID=${item.Id}&env=WebViewList`
        const singleElementHtml = AnnouncementOffer.singleElementHtml
          .replace(/__KEY__ANNOUNCEMENTOFFER__LINK__/g,  detailsurl)
          .replace("__KEY__ANNOUNCEMENTOFFER__ICON__", imageUrl)
          .replace("__KEY__ANNOUNCEMENTOFFER__TITLE__",() => this.newsCentreEscapeHtml(item.Title))
          .replace("__KEY__ANNOUNCEMENTOFFER__DESCRIPTION__",() => this.newsCentreEscapeHtml(description))
          .replace("__KEY__ANNOUNCEMENTOFFER__DATE__", createddate);
 
        allElementsHtml += singleElementHtml;
      });
 
      this.domElement.querySelector("#offer-container")!.innerHTML = allElementsHtml;
    } catch (error) {
      console.error('Error rendering QuickList:', error);
    }
  }
 
 

  private async _getAnnouncementsData(apiUrl: string): Promise<IAnnouncement[]> {
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);

    if (response.ok) {
      const data = await response.json();
      return data.value;
    }

    console.error(`Request failed with status ${response.status}: ${response.statusText}`);
    throw new Error(`Request failed with status ${response.status}: ${response.statusText}`);
  }

  private async _getOffersData(apiUrl: string): Promise<IOffer[]> {
    const response: SPHttpClientResponse = await this.context.spHttpClient.get(apiUrl, SPHttpClient.configurations.v1);

    if (response.ok) {
      const data = await response.json();
      return data.value;
    }

    console.error(`Request failed with status ${response.status}: ${response.statusText}`);
    throw new Error(`Request failed with status ${response.status}: ${response.statusText}`);
  }
  // How many days a new joiner stays visible, counting from the joining date

private readonly NEW_JOINER_VISIBLE_DAYS: number = 14;
 
private async _getNewJoinersData(apiUrl: string): Promise<INewJoiner[]> {

  const response: SPHttpClientResponse = await this.context.spHttpClient.get(

    apiUrl,

    SPHttpClient.configurations.v1,

    { headers: { Accept: 'application/json;odata=nometadata' } }

  );
 
  if (!response.ok) {

    throw new Error(`New Joiners request failed: ${response.status} ${response.statusText}`);

  }
 
  const data = await response.json();

  return data.value || [];

}
 
// Keeps only people whose joining date is today or within the last 14 days

private getVisibleNewJoiners(items: INewJoiner[]): INewJoiner[] {

  const today = new Date();

  today.setHours(0, 0, 0, 0);

  const msPerDay = 1000 * 60 * 60 * 24;
 
  return items.filter((item) => {

    if (!item.JoiningDate) {

      return false;

    }

    const joiningDate = new Date(item.JoiningDate);

    if (isNaN(joiningDate.getTime())) {

      return false;

    }

    joiningDate.setHours(0, 0, 0, 0);
 
    const daysSinceJoining = Math.round((today.getTime() - joiningDate.getTime()) / msPerDay);

    return daysSinceJoining >= 0 && daysSinceJoining < this.NEW_JOINER_VISIBLE_DAYS;

  });

}
 
private async _renderNewJoinersAsync(apiUrl: string): Promise<void> {

  const container = this.domElement.querySelector('#new-joiners-container');

  if (!container) {

    return;

  }
 
  try {

    const baseUrl = this.context.pageContext.web.absoluteUrl;

    const defaultPhoto = `${baseUrl}/SiteAssets/resources/images/DefaultImages/user-default.png`;
 
    const data = await this._getNewJoinersData(apiUrl);

    const visibleJoiners = this.getVisibleNewJoiners(data);
 
    if (!visibleJoiners.length) {

      container.innerHTML = AnnouncementOffer.noNewJoinerHtml;

      return;

    }
 
    let html = '';

    visibleJoiners.forEach((item) => {

      const joiningDate = new Date(item.JoiningDate);

      const month = joiningDate.toLocaleString('en-US', { month: 'short' }).toUpperCase();

      const day = joiningDate.getDate().toString();

      const photo = this.getBirthdayImageUrl(item.EmployeePhoto) || defaultPhoto;
 
      html += AnnouncementOffer.singleNewJoinerHtml

        .replace(/__KEY__NEWJOINER__IMAGE__/g, photo)

        .replace(/__KEY__NEWJOINER__NAME__/g, this.newsCentreEscapeHtml(item.Title || ''))

        .replace(/__KEY__NEWJOINER__DESCRIPTION__/g, this.newsCentreEscapeHtml(item.Department || ''))

        .replace(/__KEY__NEWJOINER__MONTH__/g, month)

        .replace(/__KEY__NEWJOINER__DAY__/g, day);

    });
 
    container.innerHTML = html;

  } catch (error) {

    console.error('Error rendering New Joiners:', error);

    container.innerHTML = AnnouncementOffer.noNewJoinerHtml;

  }

}
 

  // Converts the SharePoint Created date into: Sep 21, 2026
  private formatDates(dateValue: string): string {
    if (!dateValue) {
      return '';
    }

    const date = new Date(dateValue);
    if (isNaN(date.getTime())) {
      return dateValue;
    }

    return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  }

  // ==================== QUICK LINKS ====================

  private async initializeQuickLinks(): Promise<void> {
    try {
      const [quickLinks] = await Promise.all([
        this.getQuickLinks(this.context),
        this.loadFavourites(this.context)
      ]);

      this.quickLinksCache = quickLinks;
      const favouriteIds = this.getFavouriteIds();

      this.renderQuickLinks(this.context, this.domElement, quickLinks, favouriteIds);
      this.renderFavouriteOptions(this.domElement, quickLinks, favouriteIds);
      this.setupTabs(this.domElement);
      this.setupAddFavouriteButton(this.context, this.domElement);
      this.setupFavouriteModal(this.context, this.domElement);
      this.updateFavouriteTabVisibility(this.domElement, favouriteIds);
    } catch (error) {
      console.error('Error initializing Quick Links:', error);
      const container = this.domElement.querySelector('.quick-links-grid');
      if (container) {
        container.innerHTML = `<div class="p-3">Unable to load Quick Links.</div>`;
      }
    }
  }


private async getQuickLinks(
  context: WebPartContext
): Promise<IQuickLinksList[]> {

  const webUrl = context.pageContext.web.absoluteUrl;

  const apiUrl =
    `${webUrl}` +
    `/_api/web/lists/GetByTitle('Quick_Links')/items` +
    `?$select=Id,Title,Icon,URL,Status,SortOrder,Created` +
    `&$orderby=SortOrder asc,Created desc` +
    `&$top=500`;

  const allItems: IQuickLinksList[] = [];
  let nextUrl: string | undefined = apiUrl;

  try {
    while (nextUrl) {
      const response: SPHttpClientResponse =
        await context.spHttpClient.get(
          nextUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: 'application/json;odata=nometadata'
            }
          }
        );

      if (!response.ok) {
        throw new Error(
          `Quick Links request failed: ${response.status}`
        );
      }

      const data: ISharePointCollectionResponse<IQuickLinksList> =
        await response.json();

      const items: IQuickLinksList[] = data.value || [];
      allItems.push(...items);

      nextUrl = data['@odata.nextLink'];
    }

    return allItems;

  } catch (error) {
    console.error('Error loading Quick Links:', error);
    return [];
  }
}
  private async getCurrentUser(
    context: WebPartContext
  ): Promise<any> {

    const webUrl =
      context.pageContext.web.absoluteUrl;


    const response =
      await context.spHttpClient.get(
        `${webUrl}/_api/web/currentuser`,
        SPHttpClient.configurations.v1
      );


    if (!response.ok) {

      throw new Error(
        `Unable to get current user: ${response.status}`
      );

    }


    return await response.json();

  }
  private async getCurrentUserId(context: WebPartContext): Promise<number> {
    if (this.currentUserId !== null) {
      return this.currentUserId;
    }
    const user = await this.getCurrentUser(context);
    this.currentUserId = user.Id;
    return user.Id;
  }

  // Fetches from the server once and fills the cache
  private async loadFavourites(context: WebPartContext): Promise<void> {
    try {
      const webUrl = context.pageContext.web.absoluteUrl;
      const userId = await this.getCurrentUserId(context);

      const response = await context.spHttpClient.get(
        `${webUrl}/_api/web/lists/GetByTitle('Quick_Link_Favourites')/items` +
        `?$select=Id,Quick_x0020_LinkId&$filter=UserId eq ${userId}`,
        SPHttpClient.configurations.v1
      );

      if (!response.ok) {
        console.error('Unable to get user favourites:', response.status);
        this.favouritesCache = [];
        return;
      }

      const data = await response.json();
      this.favouritesCache = data.value.map(
        (item: { Id: number; Quick_x0020_LinkId: number }) => ({
          Id: item.Id,
          LinkId: Number(item.Quick_x0020_LinkId)
        })
      );
    } catch (error) {
      console.error('Error loading user favourites:', error);
      this.favouritesCache = [];
    }
  }

  private getFavouriteIds(): number[] {
    return this.favouritesCache.map((f) => f.LinkId);
  }


  private getQuickLinkImageUrl(
    item: IQuickLinksList
  ): string {

    if (!item.Icon) {
      return '';
    }

    try {

      const imgData =
        typeof item.Icon === 'string'
          ? JSON.parse(item.Icon)
          : item.Icon;

      return imgData.serverRelativeUrl || '';

    } catch (error) {

      console.error(
        'Error parsing Quick Link Icon:',
        error
      );

      return '';

    }

  }


private renderQuickLinks(
  context: WebPartContext,
  domElement: HTMLElement,
  items: IQuickLinksList[],
  favouriteIds: number[]
): void {
  const container = domElement.querySelector('.quick-links-grid');
 
  if (!container) {
    console.error('Quick Links container not found.');
    return;
  }
 
  const baseUrl = context.pageContext.web.absoluteUrl;
 
  let allElementsHtml = '';
  const activeItems = items.filter((item) => item.Status === 'Active');
 
  activeItems.forEach((item) => {
    const rawImageUrl = this.getQuickLinkImageUrl(item);
    const rawLinkUrl = item.URL?.Url || '';
 
    // Validate URLs
    const validateUrl = (value: string): string => {
      if (!value) {
        return '';
      }
 
      try {
        const url = new URL(value, baseUrl);
 
        if (url.protocol !== 'https:' && url.protocol !== 'http:') {
          return '';
        }
 
        return url.href;
      } catch {
        return '';
      }
    };
 
    const imageUrl = validateUrl(rawImageUrl);
    const linkUrl = validateUrl(rawLinkUrl);
 
    const isFavourite = favouriteIds.indexOf(item.Id) !== -1;
    const favouriteAttribute = isFavourite
      ? 'data-tab-cat="ql-favourite"'
      : '';
 
    const singleElementHtml = QuickLinks.singleElementHtml
      .replace(
        /__KEY_URL_IMGICON__/,
        () => this.newsCentreEscapeHtml(imageUrl)
      )
      .replace(
        /__KEY_DATA_TITLE__/g,
        () => this.newsCentreEscapeHtml(item.Title)
      )
      .replace(
        /__KEY_URL_LINK__/,
        () => this.newsCentreEscapeHtml(linkUrl || '#')
      )
      .replace(
        /__KEY_DATA_FAVOURITE__/,
        favouriteAttribute
      );
 
    allElementsHtml += singleElementHtml;
  });
 
  container.innerHTML = allElementsHtml;
}

  private renderFavouriteOptions(domElement: HTMLElement, items: IQuickLinksList[], favouriteIds: number[]): void {
    const container = domElement.querySelector('.favourite-options');
    if (!container) {
      console.error('Favourite options container not found.');
      return;
    }

    const activeItems = items.filter((item) => item.Status === 'Active');
    let optionsHtml = '';

    activeItems.forEach((item) => {
      const isFavourite = favouriteIds.indexOf(item.Id) !== -1;
      optionsHtml += `
        <label class="favourite-option">
          <input type="checkbox" value="${item.Id}" ${isFavourite ? 'checked' : ''}>
          <span>${this.newsCentreEscapeHtml(item.Title)}</span>
        </label>
      `;
    });

    container.innerHTML = optionsHtml;
  }
  private async createFavourite(
    context: WebPartContext,
    userId: number,
    quickLinkId: number
  ): Promise<number> {
    const webUrl = context.pageContext.web.absoluteUrl;

    const response = await context.spHttpClient.post(
      `${webUrl}/_api/web/lists/GetByTitle('Quick_Link_Favourites')/items`,
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata'
        },
        body: JSON.stringify({
          UserId: userId,
          Quick_x0020_LinkId: quickLinkId
        })
      }
    );

    if (!response.ok) {
      throw new Error(`Failed to add favourite: ${response.status}`);
    }

    const created = await response.json();
    return created.Id;
  }

  private setupTabs(domElement: HTMLElement): void {
    const tabs = domElement.querySelectorAll('[data-filter-ql]');

    tabs.forEach((tab) => {
      tab.addEventListener('click', () => {
        const selectedTab = (tab as HTMLElement).getAttribute('data-filter-ql');
        const allLinks = domElement.querySelectorAll('.quick-links-grid .quick-link-box');

        tabs.forEach((item) => { item.classList.remove('panel-title-filter-active'); });
        tab.classList.add('panel-title-filter-active');

        allLinks.forEach((link) => {
          const favouriteCategory = link.getAttribute('data-tab-cat');

          if (selectedTab === 'favourites') {
            (link as HTMLElement).style.display = favouriteCategory === 'ql-favourite' ? '' : 'none';
          } else {
            (link as HTMLElement).style.display = '';
          }
        });
      });
    });
  }

  private updateFavouriteTabVisibility(
    domElement: HTMLElement,
    favouriteIds: number[]
  ): void {
  
    const favouriteTab = domElement.querySelector(
      '[data-filter-ql="favourites"]'
    ) as HTMLElement;
  
    if (!favouriteTab) {
      return;
    }
  
    const hasFavourites = favouriteIds.length > 0;
  
    if (hasFavourites) {
      favouriteTab.classList.remove('d-none');
      favouriteTab.style.removeProperty('display');
      favouriteTab.classList.add('d-flex');
    } else {
      favouriteTab.classList.remove('d-flex');
      favouriteTab.classList.add('d-none');
      favouriteTab.style.setProperty('display', 'none', 'important');
    }
  }

  private setupAddFavouriteButton(context: WebPartContext, domElement: HTMLElement): void {
    const button = domElement.querySelector('#btnAddFavourites');
    if (!button) {
      console.error('Add Favourites button not found.');
      return;
    }

    button.addEventListener('click', async () => {
      await this.addFavourites(context, domElement);
    });
  }

  private setupFavouriteModal(context: WebPartContext, domElement: HTMLElement): void {
    const modal = domElement.querySelector('#addFavouriteModal');
    if (!modal) {
      console.error('Favourite modal not found.');
      return;
    }

    modal.addEventListener('show.bs.modal', async () => {
      const favouriteIds = await this.getFavouriteIds();
      const checkboxes = domElement.querySelectorAll('.favourite-options input[type="checkbox"]');

      checkboxes.forEach((checkbox) => {
        const input = checkbox as HTMLInputElement;
        const quickLinkId = Number(input.value);
        input.checked = favouriteIds.indexOf(quickLinkId) !== -1;
      });
    });
  }

  private async addFavourites(
    context: WebPartContext,
    domElement: HTMLElement
  ): Promise<void> {

    // 1. Read selection
    const selectedIds: number[] = [];
    domElement
      .querySelectorAll('.favourite-options input[type="checkbox"]')
      .forEach((checkbox) => {
        const input = checkbox as HTMLInputElement;
        if (input.checked) {
          selectedIds.push(Number(input.value));
        }
      });

    // 2. Close modal immediately
    const modal = domElement.querySelector('#addFavouriteModal') as HTMLElement;
    if (modal) {
      const bootstrap = (window as any).bootstrap;
      if (bootstrap?.Modal) {
        bootstrap.Modal.getOrCreateInstance(modal).hide();
      } else {
        modal.classList.remove('show');
        modal.style.display = 'none';
        modal.setAttribute('aria-hidden', 'true');
        document.body.classList.remove('modal-open');
        document.querySelectorAll('.modal-backdrop').forEach((b) => b.remove());
      }
    }

    // 3. Work out what changed using the cache (no network)
    const toDelete = this.favouritesCache.filter(
      (f) => selectedIds.indexOf(f.LinkId) === -1
    );
    const existingLinkIds = this.favouritesCache.map((f) => f.LinkId);
    const toAdd = selectedIds.filter(
      (id) => existingLinkIds.indexOf(id) === -1
    );

    if (toDelete.length === 0 && toAdd.length === 0) {
      return;
    }

    // 4. Update the UI right away (optimistic)
    const activeTabValue = (
      domElement.querySelector('.panel-title-filter-active') as HTMLElement
    )?.getAttribute('data-filter-ql');

    this.refreshFavouritesUI(domElement, selectedIds, activeTabValue);

    // 5. Sync with SharePoint in parallel
    try {
      const userId = await this.getCurrentUserId(context);

      const deletePromises = toDelete.map((f) =>
        this.deleteFavourite(context, f.Id)
      );

      const addPromises = toAdd.map(async (linkId) => ({
        Id: await this.createFavourite(context, userId, linkId),
        LinkId: linkId
      }));

      const [, created] = await Promise.all([
        Promise.all(deletePromises),
        Promise.all(addPromises)
      ]);

      // 6. Update cache with the new server IDs
      const deletedIds = toDelete.map((f) => f.Id);
      this.favouritesCache = this.favouritesCache
        .filter((f) => deletedIds.indexOf(f.Id) === -1)
        .concat(created);

    } catch (error) {
      console.error('Error updating favourites:', error);

      // Roll back to the real server state
      await this.loadFavourites(context);
      this.refreshFavouritesUI(
        domElement,
        this.getFavouriteIds(),
        activeTabValue
      );
    }
  }

  private refreshFavouritesUI(
    domElement: HTMLElement,
    favouriteIds: number[],
    activeTabValue?: string | null
  ): void {
    this.renderQuickLinks(this.context, domElement, this.quickLinksCache, favouriteIds);
    this.renderFavouriteOptions(domElement, this.quickLinksCache, favouriteIds);
    this.updateFavouriteTabVisibility(domElement, favouriteIds);

    if (favouriteIds.length === 0) {
      (domElement.querySelector('[data-filter-ql="quick-links"]') as HTMLElement)?.click();
    } else if (activeTabValue) {
      (domElement.querySelector(`[data-filter-ql="${activeTabValue}"]`) as HTMLElement)?.click();
    }
  }

  private async deleteFavourite(context: WebPartContext, favouriteId: number): Promise<void> {
    const webUrl = context.pageContext.web.absoluteUrl;

    const response = await context.spHttpClient.post(`${webUrl}/_api/web/lists/GetByTitle('Quick_Link_Favourites')/items(${favouriteId})`, SPHttpClient.configurations.v1, {
      headers: { 'Accept': 'application/json;odata=nometadata', 'X-HTTP-Method': 'DELETE', 'IF-MATCH': '*' }
    });

    if (!response.ok) {
      const errorText = await response.text();
      console.error('Failed to delete favourite:', favouriteId, response.status, errorText);
      throw new Error(`Failed to delete favourite: ${response.status}`);
    }
  }

  // ==================== BIRTHDAYS ====================

private async getBirthdays(
  context: WebPartContext
): Promise<IBirthdayList[]> {

  const webUrl = context.pageContext.web.absoluteUrl;
  const endpoint =
    `${webUrl}/_api/web/lists/getbytitle('Birthday')/items` +
    `?$select=Id,Title,EmployeePhoto,BirthDate,Status&$top=500`;

  const allItems: IBirthdayList[] = [];
  let nextUrl: string | undefined = endpoint;

  try {
    while (nextUrl) {
      const response: SPHttpClientResponse =
        await context.spHttpClient.get(
          nextUrl,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: 'application/json;odata=nometadata'
            }
          }
        );

      if (!response.ok) {
        throw new Error(
          `Failed to get birthday data: ${response.status} ${response.statusText}`
        );
      }

      const data: ISharePointCollectionResponse<IBirthdayList> =
        await response.json();

      const items: IBirthdayList[] = data.value || [];
      allItems.push(...items);

      nextUrl = data['@odata.nextLink'];
    }

    return allItems;

  } catch (error) {
    console.error('Error getting birthday data:', error);
    return [];
  }
}

  private getBirthdayImageUrl(photo: any): string {
    if (!photo) {
      return '';
    }

    try {
      if (typeof photo === 'string') {
        photo = JSON.parse(photo);
      }
      return photo.serverRelativeUrl || '';
    } catch (error) {
      console.error('Error parsing employee photo:', error);
      return '';
    }
  }

  private getUpcomingBirthdays(birthdays: IBirthdayList[]): IBirthdayList[] {
    const today = new Date();
    today.setHours(0, 0, 0, 0);

    const upcoming = birthdays
      .filter((item) => item.Status === 'Active')
      .map((item) => {
        const birthDate = new Date(item.BirthDate);
        const birthday = new Date(today.getFullYear(), birthDate.getMonth(), birthDate.getDate());

        if (birthday < today) {
          birthday.setFullYear(today.getFullYear() + 1);
        }

        const difference = Math.floor((birthday.getTime() - today.getTime()) / (1000 * 60 * 60 * 24));
        return { item, difference };
      })
      .filter((item) => item.difference < 7)
      .sort((a, b) => a.difference - b.difference);

    return upcoming.map((item) => item.item);
  }

  private async renderBirthdays(): Promise<void> {
    const birthdays = await this.getBirthdays(this.context);
    const upcomingBirthdays = this.getUpcomingBirthdays(birthdays);

    const container = this.domElement.querySelector('.panel-card-birthdays');
    if (!container) {
      console.error('Birthday container not found.');
      return;
    }

        let html = '';
 
    upcomingBirthdays.forEach((item) => {

      const birthDate = new Date(item.BirthDate);

      const month = birthDate.toLocaleString('en-US', { month: 'short' }).toUpperCase();

      const day = birthDate.getDate().toString();

      const imageUrl = this.getBirthdayImageUrl(item.EmployeePhoto);
 
      html += Birthday.singleElementHtml

        .replace(/__KEY_URL_IMG__/g, imageUrl)

        .replace(/__KEY_TITLE__/g,() => this.newsCentreEscapeHtml(item.Title))

        .replace(/__KEY_MONTH__/g, month)

        .replace(/__KEY_DAY__/g, day);

    });
 
    container.innerHTML = html || Birthday.noElementHtml;
 
  }

  // HR API - Birthdays
  // private async getHRBirthdays(): Promise<any[]> {
  //   const apiUrl = 'HR_API_URL_WILL_BE_PROVIDED';
  //   // API implementation will be added once HR provides endpoint and authentication details.
  //   return [];
  // }

  // ==================== SOCIAL MEDIA ====================

  private async initializeSocialMedia(): Promise<void> {

    // Instagram
    const instagramContainer = this.domElement.querySelector('#social-instagram') as HTMLElement;
    if (instagramContainer) {
      instagramContainer.innerHTML = `<div class="sk-instagram-feed" data-embed-id="25716225"></div>`;
      const script = document.createElement('script');
      script.src = 'https://widgets.sociablekit.com/instagram-feed/widget.js';
      script.defer = true;
      instagramContainer.appendChild(script);
    }

    // X (Twitter)
    const twitterContainer = this.domElement.querySelector('#social-twitter') as HTMLElement;
    if (twitterContainer) {
      twitterContainer.innerHTML = `<div class="sk-ww-twitter-feed" data-embed-id="25716230"></div>`;
      const script = document.createElement('script');
      script.src = 'https://widgets.sociablekit.com/twitter-feed/widget.js';
      script.defer = true;
      twitterContainer.appendChild(script);
    }

    // LinkedIn
    const linkedinContainer = this.domElement.querySelector('#social-linkedin') as HTMLElement;
    if (linkedinContainer) {
      linkedinContainer.innerHTML = `<div class="sk-ww-linkedin-page-post" data-embed-id="25716233"></div>`;
      const script = document.createElement('script');
      script.src = 'https://widgets.sociablekit.com/linkedin-page-posts/widget.js';
      script.defer = true;
      linkedinContainer.appendChild(script);
    }

    // Facebook
    const facebookContainer = this.domElement.querySelector('#social-facebook') as HTMLElement;
    if (facebookContainer) {
      facebookContainer.innerHTML = `<div class="sk-ww-facebook-page-posts" data-embed-id="25716238"></div>`;
      const script = document.createElement('script');
      script.src = 'https://widgets.sociablekit.com/facebook-page-posts/widget.js';
      script.defer = true;
      facebookContainer.appendChild(script);
    }

    // YouTube
    const youtubeContainer = this.domElement.querySelector('#social-youtube') as HTMLElement;
    if (youtubeContainer) {
      youtubeContainer.innerHTML = `<div class="sk-ww-youtube-channel-videos" data-embed-id="25716248"></div>`;
      const script = document.createElement('script');
      script.src = 'https://widgets.sociablekit.com/youtube-channel-videos/widget.js';
      script.defer = true;
      youtubeContainer.appendChild(script);
    }

    this.setupSocialMediaTutorialLinkObserver();
  }
    private _getPlainText(html: string): string {
    if (!html) {
      return "";
    }
    const doc: Document = new DOMParser().parseFromString(html, "text/html");
    return (doc.body.textContent || "")
      .replace(/\u200B/g, "")
      .replace(/\s+/g, " ")
      .trim();
  }
  // ==================== INITIALIZE WEB PART ====================

  protected async onInit(): Promise<void> {
    await this._loadCSS();
    return super.onInit();
  }
  private async _loadCSS(): Promise<void> {

    const baseUrl: string =
      this.context.pageContext.web.absoluteUrl;

    SPComponentLoader.loadCss(
      `${baseUrl}/SiteAssets/resources/css/list.css`
    );
  }
  // ==================== PROPERTY PANE ====================

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: 'Home Page' },
          groups: [
            {
              groupName: 'Configuration',
              groupFields: [
                PropertyPaneTextField('description', { label: 'Description' })
              ]
            }
          ]
        }
      ]
    };
  }

  // ==================== DATA VERSION ====================

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}