export default class Header {
 
constructor(
  private siteUrl: string,
  private userName: string,
  private designation: string,
  private profilePhoto: string,
  private departmentItems: any[],
  private controlledDocumentItems: any[],
  private documentCenterItems: any[],
  private listingPageItems: any[],
  private isAdmin: boolean,
  private lmePrice: string,
) { }
 
 private _escapeHtml(value: string): string {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

  public render(): string {
 
    return `
      <!-- Widget start here -->
 
      <nav class="navbar navbar-expand-lg navbar-light fixed-top sa-header py-0 flex-column">
 
        <div class="w-100 float-start sa-header-top py-2">
 
          <div class="container container-sa px-3 px-lg-4 d-flex align-items-center gap-3">
 
            <!-- Logo -->
 
            <a
              class="navbar-brand"
              href="${this.siteUrl}/SitePages/Home.aspx?env=WebViewList"
              target="_self"
              data-interception="off">
 
              <img class="logo-desktop"
                src="${this.siteUrl}/SiteAssets/resources/images/logo.png"
                alt="Logo" />
 
              <img class="logo-mob"
                src="${this.siteUrl}/SiteAssets/resources/images/logo-mob.png"
                alt="Logo" />
 
            </a>
 
            <!-- Global Search -->
 
            <div class="header-search position-relative mx-lg-auto d-none d-lg-block">
 
              <input type="text" class="form-control"
                id="inputGlobalSearchBox"
                placeholder="Search..." />
 
              <button class="search-icon-btn"
                type="button" aria-label="Search">
                <i class="bi bi-search"></i>
              </button>
 
            </div>
 
            <!-- User Information -->
 
            <div class="ms-lg-0 ms-auto nav-user-info d-flex align-items-center justify-content-between justify-content-lg-start gap-3 gap-lg-4">
 
              <!-- LME Price -->
              <div class="lme-price" role="group" aria-label="LME Price">
                <div class="lme-price-row">
                  <span class="lme-price-label">LME Price</span>
                  <span class="lme-price-value">
                    <span class="lme-price-cash">CASH - </span><span id="lmePriceValue">${this.lmePrice || '--'}</span>
                  </span>
                </div>
                <span class="lme-price-unit">Prices in US$ per tonne</span>
              </div>
 
              <div class="btn btn-secondary d-flex align-items-center p-0 bg-transparent border-0 gap-2">
 
                <div class="nav-avatar-wrapper d-flex align-items-center gap-2">
 
                  <img class="nav-avatar"
                    src="${this.profilePhoto}" alt="Profile" />
 
                  <div class="max-w-200 d-flex flex-column text-start d-none d-sm-flex">
 
                    <p class="text-sm xxl-text-base font-bold text-color-title lh-base text-truncate">
                      ${this.userName}
                    </p>
 
                    <p class="text-xs font-normal text-color-desc lh-sm text-truncate">
                      ${this.designation}
                    </p>
 
                  </div>
 
                </div>
 
              </div>
 
            </div>
 
            <!-- Mobile Menu Toggle -->
 
            <button class="navbar-toggler"
              type="button"
              data-bs-toggle="collapse"
              data-bs-target="#navbarSupportedContent"
              aria-controls="navbarSupportedContent"
              aria-expanded="false"
              aria-label="Toggle navigation">
 
              <span class="navbar-toggler-icon"></span>
 
            </button>
 
          </div>
 
        </div>
 
        <!-- Navigation Menu -->
 
        <div class="w-100 float-start sa-header-bottom">
 
          <div class="collapse navbar-collapse gap-lg-2"
            id="navbarSupportedContent">
 
            <div class="container container-sa px-3 px-lg-4 d-flex gap-3 py-lg-2">
 
              <ul class="navbar-nav my-2 my-lg-0 navbar-nav-scroll gap-lg-3"
                style="--bs-scroll-height: 400px;">
 
                <!-- Home -->
 
                <li class="nav-item d-lg-flex">
 
                  <a class="nav-link active-nav-link d-flex align-items-center gap-2"
                    aria-current="page"
                    href="${this.siteUrl}/SitePages/Home.aspx?env=WebViewList"
                    target="_self" data-interception="off">
 
                    <img class="nav-menu-icon"
                      src="${this.siteUrl}/SiteAssets/resources/images/icons/home.png"
                      alt="" />
 
                    <span>Home</span>
 
                  </a>
 
                </li>
 
                <!-- Document Center -->
 
                <li class="nav-item d-lg-flex dropdown">
 
                  <a data-bs-auto-close="outside"
                    class="nav-link dropdown-toggle d-flex align-items-center gap-2"
                    href="#"
                    id="navbarScrollingDropdown"
                    role="button"
                    data-bs-toggle="dropdown"
                    aria-expanded="false">
 
                    <img class="nav-menu-icon"
                      src="${this.siteUrl}/SiteAssets/resources/images/icons/folder.png"
                      alt="" />
 
                    <span>Document Center</span>
 
                    <img class="dropdown-arrow-nav"
                      src="${this.siteUrl}/SiteAssets/resources/images/icons/dropdown-arrow.png"
                      alt="" />
 
                  </a>
 
                  <div class="dropdown-menu"
                    aria-labelledby="navbarScrollingDropdown">
 
                    <ul class="custom-scroll-view dept-dropdown">
 
                      <!-- Dynamic Document Center Menu Items -->
 
                      ${this.documentCenterItems.map((item: any) => {
 
                        const title = item.Title;
                        const normalizedTitle = title?.trim().toLowerCase();
                        const iconUrl = item.IconUrl || '';
 
                        // Controlled Documents submenu
 
                        if (normalizedTitle === 'controlled documents') {
 
                          return `
                            <li class="dept-submenu">
 
                              <a
                                class="dropdown-item text-sm d-flex justify-content-between align-items-center dept-submenu-toggle gap-2"
                                href="#"
                                role="button"
                                aria-expanded="false">
 
                                <div class="d-flex align-items-center gap-2 flex-grow-1 overflow-hidden min-w-0">
 
                                  <img class="sub-menu-icon sub-menu-icon-default"
                                    src="${iconUrl}" alt="" />
 
                                  <div class="doc-centre-title">${this._escapeHtml(title)}</div>
 
                                </div>
                                   <img class="submenu-arrow"
                                  src="${this.siteUrl}/SiteAssets/resources/images/icons/dropdown-arrow-neutral.png"
                                  alt="" />                              </a>
 
                              <div class="dept-submenu-list">
 
                                <input type="text"
                                  class="form-control search-dept-dropdown"
                                  placeholder="Search documents..." />
 
                                <ul>
                                  ${this.controlledDocumentItems.map((document: any) => `<li><a class="dropdown-item text-sm" href="${document.Link?.Url || '#'}" target="_self" data-interception="off"><span>${this._escapeHtml(document.Title)}</span></a></li>`).join('')}
                                </ul>
 
                              </div>
 
                            </li>
                          `;
                        }
                        // Departments submenu
 
                        if (normalizedTitle === 'departments') {
 
                          return `
                            <li class="dept-submenu">
 
                              <a
                                class="dropdown-item text-sm d-flex justify-content-between align-items-center dept-submenu-toggle gap-2"
                                href="#"
                                role="button"
                                aria-expanded="false">
 
                                <div class="d-flex align-items-center gap-2 flex-grow-1 overflow-hidden min-w-0">
 
                                  <img class="sub-menu-icon sub-menu-icon-default"
                                    src="${iconUrl}" alt="" />
 
                                  <div class="doc-centre-title">${this._escapeHtml(title)}</div>
 
                                </div>
 
                                  <img class="submenu-arrow"
                                  src="${this.siteUrl}/SiteAssets/resources/images/icons/dropdown-arrow-neutral.png"
                                  alt="" />                              
                                  </a>
 
                              <div class="dept-submenu-list">
 
                                <input type="text"
                                  class="form-control search-dept-dropdown"
                                  placeholder="Search departments..." />
 
                                <ul>
                                  ${this.departmentItems.map((department: any) => `<li><a class="dropdown-item text-sm" href="${department.Link?.Url || '#'}" target="_self" data-interception="off"><span>${this._escapeHtml(department.Title)}</span></a></li>`).join('')}
                                </ul>
 
                              </div>
 
                            </li>
                          `;
                        }
 
                        // Shared Workspace direct navigation
     if (normalizedTitle === 'shared workspace') {
 
                          return `
                            <li class="dept-submenu">
 
                              <a
                                class="dropdown-item text-sm d-flex justify-content-between align-items-center dept-submenu-toggle gap-2"
                                href="${item.Link?.Url || '#'}"
                                role="button">
 
                                <div class="d-flex align-items-center gap-2 flex-grow-1 overflow-hidden min-w-0">
 
                                  <img class="sub-menu-icon sub-menu-icon-default"
                                    src="${iconUrl}" alt="" />
 
                                  <div class="doc-centre-title">${this._escapeHtml(title)}</div>
 
                                </div>
 
                              </a>
 
                            </li>
                          `;
                        }
                      }).join('')}
 
                    </ul>
 
                  </div>
 
                </li>
 
<!-- Listing Page -->
 
<li class="nav-item d-lg-flex dropdown">
 
  <a data-bs-auto-close="outside"
    class="nav-link dropdown-toggle d-flex align-items-center gap-2"
    href="#"
    role="button"
    data-bs-toggle="dropdown"
    aria-expanded="false">
 
    <img class="nav-menu-icon"
      src="${this.siteUrl}/SiteAssets/resources/images/icons/list.png"
      alt="" />
 
   <span>Listing page</span>
 
<img
  class="dropdown-arrow-nav"
  src="${this.siteUrl}/SiteAssets/resources/images/icons/dropdown-arrow.png"
  alt=""
/>
 
</a>
 
<div class="dropdown-menu" aria-labelledby="navbarScrollingDropdown">
  <ul class="custom-scroll-view dept-dropdown">
 
    ${this.listingPageItems.map((item: any) => `
    <li class="dept-submenu">
    <a class="dropdown-item text-sm d-flex justify-content-between align-items-center dept-submenu-toggle gap-2"
    href="${item.Link?.Url || '#'}"
    target="_self"
    data-interception="off">
 
        <div class="d-flex align-items-center gap-2 flex-grow-1 overflow-hidden min-w-0">
    <img class="sub-menu-icon sub-menu-icon-default" src="${item.IconUrl || ''}" alt="" />
    <div class="doc-centre-title">${this._escapeHtml(item.Title)}</div>
    </div>
 
    </a>
    </li>
    `).join('')}
 
  </ul>
</div>
</li>
<!-- Admin Section  Starts Here-->
${this.isAdmin ? `
  <li class="nav-item d-lg-flex">
    <a
      class="nav-link d-flex align-items-center gap-2"
      href="${this.siteUrl}/SitePages/Admin.aspx?env=WebViewList"
      target="_self"
      data-interception="off">
      <span>Admin</span>
    </a>
  </li>
` : ''}
              </ul>
 
            </div>
 
          </div>
 
        </div>
 
      </nav>
    `;
  }
}