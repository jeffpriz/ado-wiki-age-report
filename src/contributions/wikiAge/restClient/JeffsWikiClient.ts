import { RestClientBase } from "./RestClientBase";
import { IVssRestClientOptions } from "./Context";
import {GitVersionDescriptor, VersionControlRecursionType} from "azure-devops-extension-api/Git";
import {deserializeVssJsonObject} from "./Util/Serialization";

export interface IGetWikiPageBatchRequest {
    continuationToken?:string,
    top:number
}


export interface WikiPagesBatchResult {
    path:string;
    id:number;
}

export interface WikiPagesBatch {
    pages:WikiPagesBatchResult[];
    continuationToken:string|null;
}

export interface WikiPageVJSP {
    path:string;
    order:number;
    isParentPage:boolean;
    gitItemPath: string;
    subPages: any[];
    url: string;
    remoteUrl: string;
    id: number;
    content: string;
}

export class WikiPageBatchClient extends RestClientBase {
    constructor(options: IVssRestClientOptions) {
        super(options);
    }
    public static readonly RESOURCE_AREA_ID = "bf7d82a0-8aa5-4613-94ef-6172a5ea01f3";

    /**
     * Uploads an attachment on a comment on a wiki page.
     * 
     * @param content - Content to upload
     * @param project - Project ID or project name
     * @param wikiIdentifier - Wiki ID or wiki name.
     * @param pageId - Wiki page ID.
     */
    public async GetPagesBatch(        
        project: string,
        wikiIdentifier: string,
        continuationToken?: string,
        versionDescriptor?: GitVersionDescriptor
        ): Promise<WikiPagesBatch> {

        let req:IGetWikiPageBatchRequest = {continuationToken:continuationToken,top:100};
        const response = await this.beginRequest<Response>({
            apiVersion: "5.2-preview.1",
            method: "POST",
            routeTemplate: "{project}/_apis/wiki/wikis/{wikiIdentifier}/pagesbatch",
            routeValues: {
                project: project,
                wikiIdentifier: wikiIdentifier
            },
            queryParams: {versionDescriptor: versionDescriptor},
            body: req,
            returnRawResponse: true
        });
        const pages = deserializeVssJsonObject<WikiPagesBatchResult[]>(await response.text());
        if(!pages) {
            throw new Error("Invalid wiki pages response");
        }
        return {
            pages: pages,
            continuationToken: response.headers.get("x-ms-continuationtoken")
        };
    }

    public async getPageByPath(
        project: string,
        wikiIdentifier: string,
        path: string,
        versionDescriptor: GitVersionDescriptor
        ): Promise<WikiPageVJSP> {
        return this.beginRequest<WikiPageVJSP>({
            apiVersion: "5.2-preview.1",
            httpResponseType: "application/json",
            routeTemplate: "{project}/_apis/wiki/wikis/{wikiIdentifier}/pages",
            routeValues: {project: project, wikiIdentifier: wikiIdentifier},
            queryParams: {path: path, versionDescriptor: versionDescriptor, includeContent: true}
        });
    }


    public async getPageById(
        project: string,
        wikiIdentifier: string,
        id: number,
        recursionLevel?: VersionControlRecursionType,
        includeContent?: boolean
        ): Promise<WikiPageVJSP> {

        const queryValues: any = {
            recursionLevel: recursionLevel,
            includeContent: includeContent
        };

        return this.beginRequest<WikiPageVJSP>({
            apiVersion: "5.2-preview.1",
            httpResponseType: "application/json",
            routeTemplate: "{project}/_apis/wiki/wikis/{wikiIdentifier}/pages/{id}",
            routeValues: {
                project: project,
                wikiIdentifier: wikiIdentifier,
                id: id
            },
            queryParams: queryValues
        });
    }
}