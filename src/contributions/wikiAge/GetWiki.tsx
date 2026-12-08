import {WikiPageBatchClient, WikiPagesBatchResult, WikiPageVJSP} from './restClient/JeffsWikiClient';
import {GitVersionDescriptor, VersionControlRecursionType} from "azure-devops-extension-api/Git";
import { mapRequests, retryRequest } from "./Requests";


export async function GetPageDetails(wClient:WikiPageBatchClient, projectID:string, wikiID:string, pageList:WikiPagesBatchResult[], version?:GitVersionDescriptor):Promise<WikiPageVJSP[]>
{
    try {
        return await mapRequests(pageList, currentPage => retryRequest(() => version
            ? wClient.getPageByPath(projectID,wikiID,currentPage.path,version)
            : wClient.getPageById(projectID,wikiID,currentPage.id,VersionControlRecursionType.None,true)));
    }
    catch(ex) {
        throw new Error("Error while retrieving page details: " + (ex instanceof Error ? ex.message : String(ex)));
    }
}


export async function GetWikiPages(wClient:WikiPageBatchClient, projectID:string, wikiID:string, version?:GitVersionDescriptor):Promise<WikiPagesBatchResult[]>
{
    let pagesList:WikiPagesBatchResult[] = [];
    let continuationToken:string|undefined;
    let seenTokens:string[] = [];
    do {
        let batch = await wClient.GetPagesBatch(projectID,wikiID,continuationToken,version);
        pagesList = pagesList.concat(batch.pages);
        continuationToken = batch.continuationToken || undefined;
        if(continuationToken) {
            if(seenTokens.indexOf(continuationToken) !== -1) {
                throw new Error("Repeated wiki pages continuation token");
            }
            seenTokens.push(continuationToken);
        }
    } while(continuationToken);
    return pagesList;
}
