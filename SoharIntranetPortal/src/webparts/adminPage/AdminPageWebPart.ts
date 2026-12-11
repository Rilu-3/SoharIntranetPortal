import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { SPHttpClient } from '@microsoft/sp-http';
import { SPComponentLoader } from '@microsoft/sp-loader';
 
import adminPageHtml, {
  IAdminListView
} from './adminPageHtml';
 
interface IAdminPageItem {
  Title: string;
  Url: { Url: string; Description?: string } | null;
  SortOrder: number;
  Status: string;
}
 
interface IAdminPageResponse {
  value: IAdminPageItem[];
}
 
export default class AdminPageWebPart
  extends BaseClientSideWebPart<Record<string, never>> {
 
  public async onInit(): Promise<void> {
    const baseUrl: string = this.context.pageContext.web.absoluteUrl;
    SPComponentLoader.loadCss(`${baseUrl}/SiteAssets/resources/css/list.css`);
  }
 
  public async render(): Promise<void> {
    this.domElement.innerHTML = adminPageHtml.wrapperHtml(
      adminPageHtml.loadingHtml
    );
 
    try {
      const lists = await this.getAdminPageItems();
 
      const content = lists.length
        ? lists
            .map(list => this.toListView(list))
            .map(item => adminPageHtml.singleListHtml(item))
            .join('')
        : adminPageHtml.noRecordHtml;
 
      this.domElement.innerHTML = adminPageHtml.wrapperHtml(content);
 
    } catch (error) {
      console.error('Error loading SharePoint lists:', error);
 
      this.domElement.innerHTML = adminPageHtml.wrapperHtml(
        adminPageHtml.errorHtml
      );
    } finally {
     
      const listCss = document.querySelector('link[href*="list.css"]');
      if (listCss) {
        document.head.appendChild(listCss);
      }
    }
  }
 
private async getAdminPageItems(): Promise<IAdminPageItem[]> {
  const webUrl = this.context.pageContext.web.absoluteUrl;
 
  const endpoint =
    `${webUrl}/_api/web/lists/getbytitle('AdminPage')/items` +
    `?$select=Title,Url,SortOrder,Status` +
    `&$filter=Status eq 'Active'` +
    `&$orderby=SortOrder asc,Title asc` +
    `&$top=500`;
 
  const response = await this.context.spHttpClient.get(
    endpoint,
    SPHttpClient.configurations.v1,
    {
      headers: {
        Accept: 'application/json;odata=nometadata'
      }
    }
  );
 
  if (!response.ok) {
    throw new Error(`SharePoint API error: ${response.status}`);
  }
 
  const data: IAdminPageResponse = await response.json();
  return data.value;
}
 
private toListView(item: IAdminPageItem): IAdminListView {
  return {
    title: item.Title,
    url: item.Url ? item.Url.Url : ''
  };
}
 
  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}