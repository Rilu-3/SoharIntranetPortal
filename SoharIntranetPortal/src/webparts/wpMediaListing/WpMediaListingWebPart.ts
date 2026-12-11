import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPComponentLoader } from '@microsoft/sp-loader';
import {
  SPHttpClient,
  SPHttpClientResponse
} from '@microsoft/sp-http';
import { escape } from '@microsoft/sp-lodash-subset';

import * as strings from 'WpMediaListingWebPartStrings';

import wpMediaListing, {
  IMediaFolderCardView
} from './mediaListingHtml';

export interface IWpMediaListingWebPartProps {
  description: string;
}

export interface IMediaGallerySite {
  Title: string;
  SortOrder: number;
  Status: string;
}

export interface IMediaFolder {
  Name: string;
  ServerRelativeUrl: string;
  SiteUrl: string;
  Modified: string;
  ThumbnailUrl?: string;
  Status?: string;
}


export interface IMediaImage {
  Name: string;
  ServerRelativeUrl: string;
  TimeCreated: string;
}
export default class WpMediaListingWebPart
  extends BaseClientSideWebPart<IWpMediaListingWebPartProps> {

  private _mediaFolders: IMediaFolder[] = [];
  private _selectedYear: string = 'All';
  private _selectedMonth: string = 'All';
  private _gallerySwiper: any = null;
  private _isModalOpening: boolean = false;

  // ---------------------------------------
  // RENDER
  // ---------------------------------------

 
public async render(): Promise<void> {

  const webUrl: string =
    this.context.pageContext.web.absoluteUrl;

  const resourceUrl: string =
    `${webUrl}/SiteAssets/resources`;

  const homeUrl: string =
    `${webUrl}/SitePages/Home.aspx?env=WebViewList`;

  this.domElement.innerHTML =
    wpMediaListing.wrapperHtml(
      resourceUrl,
      homeUrl,
      wpMediaListing.loadingHtml
    );

  this._bindGalleryModal();
  this._bindFilterEvents();



  // ADDED: show cached cards instantly (if any)
  const cachedFolders: IMediaFolder[] | null =
    this._loadFromCache();

  const hasCache: boolean =
    !!cachedFolders && cachedFolders.length > 0;

  if (hasCache) {
    this._mediaFolders = cachedFolders as IMediaFolder[];
    this._populateFilterOptions();
    this._renderFolderCards();
  }





  try {

    // STEP 1: Get active sites
    const activeSites: IMediaGallerySite[] =
      await this._getMediaGallerySites();


    // STEP 2: Collect folders from all active sites (PARALLEL)
    const siteResults: IMediaFolder[][] = await Promise.all(
      activeSites.map(async (site: IMediaGallerySite) => {

        const siteFolders: IMediaFolder[] = [];

        try {

          const siteUrl: URL = new URL(
            site.Title,
            this.context.pageContext.web.absoluteUrl
          );

          const sourceSiteUrl: string =
            `${siteUrl.origin}${siteUrl.pathname.replace(/\/$/, '')}`;


          // STEP 3: Get folders
          const folders: IMediaFolder[] =
            await this._getMediaFolders(sourceSiteUrl);


          // STEP 4: Get latest image from each folder (PARALLEL)
          const folderResults: (IMediaFolder | null)[] = await Promise.all(
            folders.map(async (folder: IMediaFolder) => {

              try {

                if (folder.Name.toLowerCase() === 'forms') {
                  return null;
                }

                const latestImage: IMediaImage | null =
                  await this._getLatestImage(
                    sourceSiteUrl,
                    folder.ServerRelativeUrl
                  );

      
                if (!latestImage) {
                  return null;
                }

                return {
  Name: folder.Name,
  ServerRelativeUrl: folder.ServerRelativeUrl,
  SiteUrl: sourceSiteUrl,
  Modified: folder.Modified,
  ThumbnailUrl: new URL(
    latestImage.ServerRelativeUrl,
    sourceSiteUrl
  ).toString()
} as IMediaFolder;

              } catch (folderError) {

                console.error(
                  'Error loading folder:',
                  folder.Name,
                  folderError
                );

                return null;
              }
            })
          );

          folderResults.forEach((f: IMediaFolder | null) => {
            if (f) {
              siteFolders.push(f);
            }
          });

        } catch (siteError) {

          console.error(
            'Error loading site:',
            site.Title,
            siteError
          );

        }

        return siteFolders;
      })
    );

    // Promise.all keeps the original site order (SortOrder)
    const allFolders: IMediaFolder[] =
      ([] as IMediaFolder[]).concat(...siteResults);
    
    // STEP 5: Store folders
    this._mediaFolders = allFolders;


    // ADDED: save fresh data for the next visit
    this._saveToCache(allFolders);

    this._populateFilterOptions();

    // STEP 6: Display folder cards
    this._renderFolderCards();

  } catch (error) {

    console.error(
      'Error loading Media Gallery:',
      error
    );

    // ADDED: keep cached cards on screen if they were already shown
    if (!hasCache) {
      this._setContent(
        wpMediaListing.noRecordHtml
      );
    }
  }
}


  // ---------------------------------------
  // GET ACTIVE SITES
  // ---------------------------------------

  private async _getMediaGallerySites():
    Promise<IMediaGallerySite[]> {

    const webUrl: string =
      this.context.pageContext.web.absoluteUrl;

    const configUrl: string =
      `${webUrl}/_api/web/lists/getbytitle('MediaGallerySites')/items` +
      `?$select=Title,SortOrder,Status` +
      `&$filter=Status eq 'Active'` +
      `&$orderby=SortOrder asc` +
      `&$top=500`;

    const response: SPHttpClientResponse =
      await this.context.spHttpClient.get(
        configUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );

    if (!response.ok) {
      throw new Error(
        `Active sites request failed: ${response.status}`
      );
    }

    const data = await response.json();

    return (data.value || []) as IMediaGallerySite[];
  }

  // ---------------------------------------
  // GET FOLDERS FROM MEDIA_GALLERY LIBRARY
  // ---------------------------------------

private async _getMediaFolders(
  siteUrl: string
): Promise<IMediaFolder[]> {

  const apiUrl =
  `${siteUrl}/_api/web/lists/getbytitle('Media_Gallery')/RootFolder/Folders` +
  `?$select=Name,ServerRelativeUrl,TimeLastModified,ListItemAllFields/Status` +
  `&$expand=ListItemAllFields` +
  `&$orderby=TimeLastModified desc` +
  `&$top=500`;

  const response: SPHttpClientResponse =
    await this.context.spHttpClient.get(
      apiUrl,
      SPHttpClient.configurations.v1,
      {
        headers: {
          'Accept': 'application/json;odata=nometadata'
        }
      }
    );

  if (!response.ok) {
    throw new Error(
      `Folder fetch failed: ${response.status} ${response.statusText}`
    );
  }

  const data = await response.json();

 const folders: IMediaFolder[] =
  (data.value || []).map((folder: any) => ({
    Name: folder.Name,
    ServerRelativeUrl: folder.ServerRelativeUrl,
    SiteUrl: siteUrl,
    Modified: folder.TimeLastModified,
    Status: folder.ListItemAllFields?.Status
  }));

return folders.filter((folder: IMediaFolder) =>
  folder.Name.toLowerCase() !== 'forms' &&
  folder.Status === 'Active'
);
}
  // ---------------------------------------
  // GET IMAGES FROM SELECTED FOLDER
  // ---------------------------------------

  private async _getFolderImages(
    siteUrl: string,
    folderUrl: string
  ): Promise<IMediaImage[]> {

    const safeFolderUrl: string =
      folderUrl.replace(/'/g, "''");

    const apiUrl =
      `${siteUrl}/_api/web/GetFolderByServerRelativeUrl('${safeFolderUrl}')/Files` +
    `?$select=Name,ServerRelativeUrl,TimeCreated` +
    `&$orderby=TimeCreated desc` +
    `&$top=500`;

    const response: SPHttpClientResponse =
      await this.context.spHttpClient.get(
        apiUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );

    if (!response.ok) {
      throw new Error(
        `Image fetch failed: ${response.status} ${response.statusText}`
      );
    }

    const data = await response.json();

    const files: IMediaImage[] =
      (data.value || []) as IMediaImage[];

    // Keep image files only
    return files
  .filter((file: IMediaImage) =>
    /\.(jpg|jpeg|png|gif|bmp|webp|jfif|svg)$/i.test(file.Name)
  )
  .sort((a: IMediaImage, b: IMediaImage) =>
    new Date(b.TimeCreated).getTime() -
    new Date(a.TimeCreated).getTime()
  );
   
  }


private _populateFilterOptions(): void {

  // ---------------------------------------
  // YEAR FILTER
  // ---------------------------------------

  const years: string[] = [];

  this._mediaFolders.forEach((folder: IMediaFolder) => {

   if (!folder.Modified) {
  return;
}

   const date = new Date(folder.Modified);

    if (isNaN(date.getTime())) {
      return;
    }

    const year = date.getUTCFullYear().toString();

    if (years.indexOf(year) === -1) {
      years.push(year);
    }
  });

  // Latest year first
  years.sort((a: string, b: string) =>
    Number(b) - Number(a)
  );

  const yearDropdown =
    this.domElement.querySelector(
      '#dropdownMenuYear + .dropdown-menu'
    );

  if (yearDropdown) {

    let yearHtml =
      wpMediaListing.yearItemHtml('All');

    years.forEach((year: string) => {
      yearHtml += wpMediaListing.yearItemHtml(year);
    });

    yearDropdown.innerHTML = yearHtml;
  }


  // ---------------------------------------
  // MONTH FILTER
  // ---------------------------------------

  const monthNames: string[] = [
    'January',
    'February',
    'March',
    'April',
    'May',
    'June',
    'July',
    'August',
    'September',
    'October',
    'November',
    'December'
  ];

  const monthDropdown =
    this.domElement.querySelector(
      '#dropdownMenuMonth + .dropdown-menu'
    );

  if (monthDropdown) {

    let monthHtml =
      wpMediaListing.monthItemHtml('All');

    monthNames.forEach((month: string) => {
      monthHtml += wpMediaListing.monthItemHtml(month);
    });

    monthDropdown.innerHTML = monthHtml;
  }

}

  // ---------------------------------------
  // RENDER FOLDER CARDS
  // ---------------------------------------

private _renderFolderCards(): void {

  const container: HTMLElement | null =
    this.domElement.querySelector('#IdMediaList');

  if (!container) {
    console.error('IdMediaList container not found');
    return;
  }

  // Filter folders based on selected Year and Month
  const filteredFolders = this._mediaFolders
    .map((folder: IMediaFolder, index: number) => ({
      folder: folder,
      originalIndex: index
    }))
    .filter((item) => {

if (!item.folder.Modified) {
  return false;
}

const date = new Date(item.folder.Modified);
      if (isNaN(date.getTime())) {
        return false;
      }

      const folderYear = date.getFullYear().toString();

      const folderMonth = date.toLocaleString('en-US', {
        month: 'long'
      });

      const yearMatch =
        this._selectedYear === 'All' ||
        folderYear === this._selectedYear;

      const monthMatch =
        this._selectedMonth === 'All' ||
        folderMonth === this._selectedMonth;

      return yearMatch && monthMatch;
    });

  if (filteredFolders.length === 0) {
    container.innerHTML = wpMediaListing.noRecordHtml;
    return;
  }

  let html: string = '';

  filteredFolders.forEach((item) => {

    const card: IMediaFolderCardView = {
      title: escape(item.folder.Name),
      caption: '',
      imageUrl: escape(item.folder.ThumbnailUrl || ''),
      folderUrl: escape(item.folder.ServerRelativeUrl),
      index: item.originalIndex
    };

    html += wpMediaListing.folderCardHtml(card);
  });

  container.innerHTML = html;
}

  // ---------------------------------------
  // FOLDER CLICK AND MODAL
  // ---------------------------------------

private _bindGalleryModal(): void {

  const mediaList: HTMLElement | null =
    this.domElement.querySelector('#IdMediaList');

  if (!mediaList) {
    return;
  }

  mediaList.addEventListener(
    'click',
    async (event: MouseEvent) => {

      const target = event.target as HTMLElement;

      const folderTrigger: HTMLElement | null =
        target.closest(
          '.gallery-folder-trigger'
        ) as HTMLElement;

      if (!folderTrigger) {
        return;
      }

      event.preventDefault();

      if (this._isModalOpening) {
        return;
      }

      const folderIndex: number =
        Number(
          folderTrigger.getAttribute(
            'data-folder-index'
          )
        );

      const selectedFolder: IMediaFolder =
        this._mediaFolders[folderIndex];

      if (!selectedFolder) {
        console.error('Selected folder not found');
        return;
      }

      this._isModalOpening = true;

      try {

        // Fetch images only from clicked folder
        const images: IMediaImage[] =
          await this._getFolderImages(
            selectedFolder.SiteUrl,
            selectedFolder.ServerRelativeUrl
          );

     

        if (images.length === 0) {
          return;
        }

        const modalElement: HTMLElement | null =
          this.domElement.querySelector(
            '#galleryModal'
          );

        if (!modalElement) {
          console.error('Gallery modal not found');
          return;
        }

        const swiperElement: HTMLElement | null =
          modalElement.querySelector(
            '.gallery-modal-swiper'
          );

        const swiperWrapper: HTMLElement | null =
          modalElement.querySelector(
            '.gallery-modal-swiper .swiper-wrapper'
          );

        const bootstrap: any =
          (window as any).bootstrap;

        const Swiper: any =
          (window as any).Swiper;

        if (
          !swiperElement ||
          !swiperWrapper ||
          !bootstrap ||
          !bootstrap.Modal ||
          !Swiper
        ) {
          console.error(
            'Bootstrap or Swiper is not loaded'
          );
          return;
        }

        // Destroy previous Swiper instance
        if (this._gallerySwiper) {
          this._gallerySwiper.destroy(true, true);
          this._gallerySwiper = null;
        }

        // Clear previous slides
        swiperWrapper.innerHTML = '';

        // Add selected folder images using MediaGalleryTemplate
        let slidesHtml: string = '';

        images.forEach((item: IMediaImage) => {

        slidesHtml += wpMediaListing.modalImageHtml
           .replace(
  /__KEY_GALLERY_IMAGE__/g,
  escape(
    new URL(
      item.ServerRelativeUrl,
      selectedFolder.SiteUrl
    ).toString()
  )
)
            .replace(
              /__KEY_GALLERY_TITLE__/g,
              escape(item.Name)
            );

        });

        swiperWrapper.innerHTML = slidesHtml;

        // Show modal
        const modalInstance =
          bootstrap.Modal.getOrCreateInstance(
            modalElement
          );

        modalElement.addEventListener(
          'shown.bs.modal',
          () => {

            this._gallerySwiper =
              new Swiper(swiperElement, {

                spaceBetween: 10,
                slidesPerView: 1,
                autoplay: false,
                speed: 1400,
                autoHeight: true,
                initialSlide: 0,

                navigation: {
                  nextEl: modalElement.querySelector(
                    '.gallery-swiper-modal-next'
                  ),
                  prevEl: modalElement.querySelector(
                    '.gallery-swiper-modal-prev'
                  )
                }
              });

            this._gallerySwiper.update();
            this._gallerySwiper.slideTo(0, 0);

          },
          { once: true }
        );

        modalElement.addEventListener(
          'hidden.bs.modal',
          () => {

            if (this._gallerySwiper) {
              this._gallerySwiper.destroy(true, true);
              this._gallerySwiper = null;
            }

            folderTrigger.focus();
          },
          { once: true }
        );

        modalInstance.show();

      } catch (error) {

        console.error(
          'Error opening selected folder:',
          error
        );

      } finally {
        this._isModalOpening = false;
      }
    }
  );
}

private _bindFilterEvents(): void {

  this.domElement.addEventListener('click', (event: MouseEvent) => {

    const target = event.target as HTMLElement;

    // ---------------------------------------
    // YEAR FILTER CLICK
    // ---------------------------------------

    const yearItem = target.closest('[data-year]') as HTMLElement;

    if (yearItem) {

      event.preventDefault();

      this._selectedYear =
        yearItem.getAttribute('data-year') || 'All';

      const yearLabel =
        this.domElement.querySelector('#dropdownMenuYear p');

      if (yearLabel) {
        yearLabel.textContent = this._selectedYear;
      }

      // Refresh folder cards based on selected year
      this._renderFolderCards();

      return;
    }

    // ---------------------------------------
    // MONTH FILTER CLICK
    // ---------------------------------------

    const monthItem = target.closest('[data-month]') as HTMLElement;

    if (monthItem) {

      event.preventDefault();

      this._selectedMonth =
        monthItem.getAttribute('data-month') || 'All';

      const monthLabel =
        this.domElement.querySelector('#dropdownMenuMonth p');

      if (monthLabel) {
        monthLabel.textContent = this._selectedMonth;
      }

      // Refresh folder cards based on selected month
      this._renderFolderCards();

      return;
    }

  });
}


  // ---------------------------------------
  // UPDATE LISTING CONTENT
  // ---------------------------------------

  private _setContent(html: string): void {

    const container: Element | null =
      this.domElement.querySelector(
        '#IdMediaList'
      );

    if (container) {
      container.innerHTML = html;
    }
  }


    // ---------------------------------------
  // GET LATEST IMAGE ONLY (FOR THUMBNAIL)
  // ---------------------------------------

  private async _getLatestImage(
    siteUrl: string,
    folderUrl: string
  ): Promise<IMediaImage | null> {

    const safeFolderUrl: string =
      folderUrl.replace(/'/g, "''");

    const apiUrl =
      `${siteUrl}/_api/web/GetFolderByServerRelativeUrl('${safeFolderUrl}')/Files` +
      `?$select=Name,ServerRelativeUrl,TimeCreated` +
      `&$orderby=TimeCreated desc` +
      `&$top=500`;

    const response: SPHttpClientResponse =
      await this.context.spHttpClient.get(
        apiUrl,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'Accept': 'application/json;odata=nometadata'
          }
        }
      );

    if (!response.ok) {
      throw new Error(
        `Latest image fetch failed: ${response.status} ${response.statusText}`
      );
    }

    const data = await response.json();

    const images: IMediaImage[] =
      ((data.value || []) as IMediaImage[]).filter(
        (file: IMediaImage) =>
          /\.(jpg|jpeg|png|gif|bmp|webp|jfif|svg)$/i.test(file.Name)
      );

    return images.length > 0 ? images[0] : null;
  }

  // ---------------------------------------
  // SAVE CACHE
  // ---------------------------------------

  private _saveToCache(folders: IMediaFolder[]): void {
    try {
      sessionStorage.setItem(
        this._cacheKey,
        JSON.stringify(folders)
      );
    } catch (e) {
      // Storage full or blocked: ignore, the cache is optional
    }
  }


private get _cacheKey(): string {
return `MediaGalleryFolders_${this.context.pageContext.web.id}_v2`;}

private _loadFromCache(): IMediaFolder[] | null {
  try {
    const raw: string | null =
      sessionStorage.getItem(this._cacheKey);

    return raw ? (JSON.parse(raw) as IMediaFolder[]) : null;

  } catch (e) {
    return null;
  }
}
  // ---------------------------------------
  // INITIALIZATION
  // ---------------------------------------

  public async onInit(): Promise<void> {

    await this._loadCSS();

    await this._getEnvironmentMessage();
  }

  // ---------------------------------------
  // LOAD CSS AND SCRIPTS
  // ---------------------------------------

  private async _loadCSS(): Promise<void> {

    const baseUrl: string =
      this.context.pageContext.web.absoluteUrl;

    SPComponentLoader.loadCss(
      `${baseUrl}/SiteAssets/resources/css/list.css`
    );

    SPComponentLoader.loadCss(
      `${baseUrl}/SiteAssets/resources/css/swiper-bundle.min.css`
    );
    SPComponentLoader.loadCss(
      `${baseUrl}/SiteAssets/resources/css/home.css`
    );

    await SPComponentLoader.loadScript(
      `${baseUrl}/SiteAssets/resources/js/bootstrap.bundle.min.js`
    );

    await SPComponentLoader.loadScript(
      `${baseUrl}/SiteAssets/resources/js/swiper-bundle.min.js`
    );
  }

  // ---------------------------------------
  // ENVIRONMENT MESSAGE
  // ---------------------------------------

  private _getEnvironmentMessage(): Promise<string> {

    if (!!this.context.sdks.microsoftTeams) {

      return this.context.sdks.microsoftTeams.teamsJs.app
        .getContext()
        .then(context => {

          let environmentMessage: string = '';

          switch (context.app.host.name) {

            case 'Office':
              environmentMessage =
                this.context.isServedFromLocalhost
                  ? strings.AppLocalEnvironmentOffice
                  : strings.AppOfficeEnvironment;
              break;

            case 'Outlook':
              environmentMessage =
                this.context.isServedFromLocalhost
                  ? strings.AppLocalEnvironmentOutlook
                  : strings.AppOutlookEnvironment;
              break;

            case 'Teams':
            case 'TeamsModern':
              environmentMessage =
                this.context.isServedFromLocalhost
                  ? strings.AppLocalEnvironmentTeams
                  : strings.AppTeamsTabEnvironment;
              break;

            default:
              environmentMessage =
                strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(
      this.context.isServedFromLocalhost
        ? strings.AppLocalEnvironmentSharePoint
        : strings.AppSharePointEnvironment
    );
  }

  // ---------------------------------------
  // DATA VERSION
  // ---------------------------------------

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  // ---------------------------------------
  // PROPERTY PANE
  // ---------------------------------------

  protected getPropertyPaneConfiguration():
    IPropertyPaneConfiguration {

    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField(
                  'description',
                  {
                    label: strings.DescriptionFieldLabel
                  }
                )
              ]
            }
          ]
        }
      ]
    };
  }
}