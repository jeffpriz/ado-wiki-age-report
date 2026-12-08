import { GitRestClient, GitItem, GitVersionDescriptor, VersionControlRecursionType  } from "azure-devops-extension-api/Git";
import { mapRequests, retryRequest } from "./Requests";

export async function GetPageGitDetails(gClient:GitRestClient, repoID:string, projectID:string, pagePath:string, version?:GitVersionDescriptor):Promise<GitItem>
{

    try {
        return await retryRequest(() => gClient.getItem(repoID,pagePath,projectID,undefined,VersionControlRecursionType.None,true,true,false,version,false,false));
    }
    catch(ex) {
        const detail = ex instanceof Error ? ex.name + ": " + ex.message : String(ex);
        throw new Error("Failed to get Git details for " + pagePath + " -- " + detail);
    }
}

export async function GetAllPageGitDetails(gClient:GitRestClient, repoID:string, projectID:string, pageList:string[], version?:GitVersionDescriptor):Promise<GitItem[]>
{
    return mapRequests(pageList, p => GetPageGitDetails(gClient,repoID,projectID,p,version));
}