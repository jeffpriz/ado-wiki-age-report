import * as React from "react";

import * as SDK from "azure-devops-extension-sdk";
import * as API from "azure-devops-extension-api";
import { CommonServiceIds, IProjectPageService,IGlobalMessagesService, getClient, IProjectInfo } from "azure-devops-extension-api";

import { GitRestClient, GitItem, GitVersionDescriptor } from "azure-devops-extension-api/Git";
import { WorkRestClient,BacklogConfiguration,BacklogLevelConfiguration, TeamFieldValues } from "azure-devops-extension-api/Work";
import { CoreRestClient, WebApiTeam } from "azure-devops-extension-api/Core";
import { WorkItemTypeReference } from "azure-devops-extension-api/WorkItemTracking/WorkItemTracking";
import { WorkItemTrackingRestClient, WorkItem } from "azure-devops-extension-api/WorkItemTracking";
import { ArrayItemProvider } from "azure-devops-ui/Utilities/Provider";

import { Page } from "azure-devops-ui/Page";
import { Table, ColumnSorting, SortOrder } from "azure-devops-ui/Table";
import { Header, TitleSize } from "azure-devops-ui/Header";
import { Spinner, SpinnerSize } from "azure-devops-ui/Spinner";
import { Card } from "azure-devops-ui/Card";

import {Dropdown} from "azure-devops-ui/Dropdown";
import { DropdownSelection } from "azure-devops-ui/Utilities/DropdownSelection";
import { IListBoxItem} from "azure-devops-ui/ListBox";
import { ZeroData } from "azure-devops-ui/ZeroData";
import { ListSelection } from "azure-devops-ui/List";

import {WikiRestClient, WikiV2, WikiType} from "azure-devops-extension-api/Wiki";
import * as GetWiki from "./GetWiki"
import { showRootComponent } from "../../common";
import {WikiPageBatchClient, WikiPagesBatchResult,WikiPageVJSP} from './restClient/JeffsWikiClient';

import * as GetGit from "./GitOps";
import * as TimeCalc from "./Time";
import * as GetProject from "./GetProjectInfo";
import { ObservableValue } from "azure-devops-ui/Core/Observable";
import {PageTableItem, IStatusIndicatorData, getStatusIndicatorData, CreateWorkItemButtonClick} from "./tableDataItems"
import { GetAvailableWorkItemTypes } from "./WorkItemFunctions";
import { Status, Statuses, StatusSize } from "azure-devops-ui/Status";

import {        
    ITableColumn,
    SimpleTableCell,
    ColumnMore,
    ColumnSelect,
} from "azure-devops-ui/Table";
import { Link } from "azure-devops-ui/Link";
import { Button } from "azure-devops-ui/Button";
import { ButtonGroup } from "azure-devops-ui/ButtonGroup";
import { toggleFullScreen } from "azure-devops-ui/HeaderCommandBar";


interface IWikiAgeState {
    projectID:string;
    projectName:string;
    projectWikiID:string;
    projectWikiName:string;
    projectWikiRepoID:string;
    wikis:WikiV2[];
    wikiSelection:DropdownSelection;
    pageTableRows:PageTableItem[];
    sortColumn:string;
    sortOrder:SortOrder;
    doneLoading:boolean;
    daysThreshold:number;
    emptyWiki:boolean;
    loadError:boolean;
    renderOwners:boolean;    
    teamListItems:Array<IListBoxItem<{}>>;
    workItemTypes:string[];
    workItemType:string|undefined;
    workItemTypeSelection:DropdownSelection;
    workItemTypesLoadError:boolean;
    defaultDateSelection:DropdownSelection;
    defaultTeamSelection:DropdownSelection;
    selectedAreaPath:string;
    selectedIterationPath:string;
}



export class WikiAgeContent extends React.Component<{}, IWikiAgeState> {
    private dateSelectionChoices = [                
        { text: "Updated in 30 Days", id: "30" },        
        { text: "Updated in 60 Days", id: "60" },        
        { text: "Updated in 90 Days", id: "90" },        
        { text: "Updated in 120 Days", id: "120" },
        { text: "Updated in 180 Days", id: "180" },        
        { text: "Updated in last 1 Year", id: "365" },        
        { text: "Updated in last 2 Years", id: "730" }
        
    ];


    public PageRef:WikiAgeContent;
    
    private wikiPageColumns:ITableColumn<PageTableItem>[]  = [
        {
            id: "statusCol",        
            readonly: true,
            renderCell: this.renderStatus,
            width: new ObservableValue(-9),
        },
        {        
            id: "workItemType",
            name: "Work Item",
            readonly: true,
            renderCell: this.RenderWorkItemButton,
            width: new ObservableValue(-30)
        },
        {
            id: "pagePath",
            name: "Page Path",
            readonly: true,
            renderCell: this.RenderIDLink,
            width: new ObservableValue(-100),
        },
        {
            id: "daysOld",
            name: "Days Since Update",
            readonly: true,
            renderCell: this.RenderDaysCount,
            width: new ObservableValue(-25),
        },    
        {
            id: "updateTimestamp",
            name: "Updated On",
            readonly: true,
            renderCell: this.RenderTimestamp,
            width: new ObservableValue(-45),
        },
        {
            id: "updatedBy",
            name: "Updated By",
            readonly: true,
            renderCell: this.RenderName,
            width: new ObservableValue(-35),
        },
    ]
    
    private wikiPageColumnsWitOwner : ITableColumn<PageTableItem>[] = [        
        {
            id: "statusCol",        
            readonly: true,
            renderCell: this.renderStatus,
            width: new ObservableValue(-9),
        },
     
        {        
            id: "workItemType",
            name: "Work Item",
            readonly: true,
            renderCell: this.RenderWorkItemButton,
            width: new ObservableValue(-30)
        },
        {
            id: "pagePath",
            name: "Page Path",
            readonly: true,
            renderCell: this.RenderIDLink,
            width: new ObservableValue(-100),
        },
        {
            id: "daysOld",
            name: "Days Since Update",
            readonly: true,
            renderCell: this.RenderDaysCount,
            width: new ObservableValue(-25),
        },    
        {
            id: "updateTimestamp",
            name: "Updated On",
            readonly: true,
            renderCell: this.RenderTimestamp,
            width: new ObservableValue(-45),
        },
        {
            id: "updatedBy",
            name: "Updated By",
            readonly: true,
            renderCell: this.RenderName,
            width: new ObservableValue(-30),
        },
        {
            id: "pageOwner",
            name: "Page Owner",
            readonly: true,
            renderCell: this.RenderOwner,
            width: new ObservableValue(-30),
        },
    ]    

    

    constructor(props:{}) {
        super(props);
        
        let initState:IWikiAgeState = this.initEmptyState();
        this.state = initState;
        this.PageRef = this;

    }

    public initEmptyState():IWikiAgeState
    {
        let defaultDateSelection = new DropdownSelection();
        defaultDateSelection.select(2);
    
        let initState:IWikiAgeState = {projectID:"", projectName:"", projectWikiID:"", projectWikiName:"", projectWikiRepoID:"", wikis:[], wikiSelection:new DropdownSelection(), pageTableRows:[],sortColumn:"updateTimestamp",sortOrder:SortOrder.ascending,doneLoading:false,daysThreshold:90, emptyWiki:true, loadError:false, renderOwners:false, teamListItems:[], workItemTypes:[], workItemType:undefined, workItemTypeSelection:new DropdownSelection(), workItemTypesLoadError:false, defaultDateSelection:defaultDateSelection, defaultTeamSelection:new DropdownSelection(), selectedAreaPath:"", selectedIterationPath:""};
        return initState;
    }

        //After the Component has successfully loaded and is ready for processing, begin the initialization
    public async componentDidMount() {        
        await SDK.init();
        await SDK.ready();
        SDK.getConfiguration()
        SDK.getExtensionContext()
        const projectService = await SDK.getService<IProjectPageService>(CommonServiceIds.ProjectPageService);
        const project = await projectService.getProject();

        let newState:IWikiAgeState = this.initEmptyState();
        
        if(project) {
            newState.projectID = project.id;
            newState.projectName = project.name;
            
            try {
                let coreC:CoreRestClient = await this.GetCoreAPIClient();
                let workC:WorkRestClient = await this.GetWorkAPIClient();
                let teamList:WebApiTeam[] = await GetProject.getTeamsList(coreC,project);
                let requirementType:WorkItemTypeReference|undefined;
                if(teamList.length > 0)
                {
                    let backlogConfig:BacklogConfiguration = await GetProject.GetTeamBacklogConfig(workC,teamList[0].id,project);
                    requirementType = this.GetRequirementWorkItemTypeForTeam(backlogConfig);
                }
                try {
                    let witClient = await this.GetWorkWITClient();
                    let projectTypes = await witClient.getWorkItemTypes(project.id);
                    newState.workItemTypes = GetAvailableWorkItemTypes(requirementType && requirementType.name, projectTypes);
                    if(newState.workItemTypes.length > 0) {
                        newState.workItemType = newState.workItemTypes[0];
                        newState.workItemTypeSelection.select(0);
                    }
                } catch(ex) {
                    newState.workItemTypesLoadError = true;
                    this.toastError("Could not load work item types: " + (ex instanceof Error ? ex.message : String(ex)));
                }
                let listItems:Array<IListBoxItem<{}>> =this.GetTeamListItemsFromTeamList(teamList);
                newState.teamListItems = listItems;
                
                
                
                let teamIndexDefault:number = this.GetDefaultTeamIndex(listItems, project.name);
                
                let teamDefault:DropdownSelection = this.state.defaultTeamSelection;                
                teamDefault.select(teamIndexDefault);
                newState.defaultTeamSelection = teamDefault;
                if(listItems.length > 0) {
                    let teamSetting:TeamFieldValues = await GetProject.GetTeamFieldValues(workC,project.id,newState.teamListItems[teamIndexDefault].id);
                    newState.selectedAreaPath = teamSetting.defaultValue;
                    newState.selectedIterationPath = await GetProject.GetTeamIterationPath(workC,project.id,project.name,newState.teamListItems[teamIndexDefault].id);
                }
                let wclient = await this.GetWikiAPIClient();
                newState.wikis = await wclient.getAllWikis(project.id);
                let defaultIndex = newState.wikis.findIndex(w => w.type === WikiType.ProjectWiki);
                if(defaultIndex < 0 && newState.wikis.length > 0) {
                    defaultIndex = 0;
                }
                if(defaultIndex >= 0) {
                    newState.wikiSelection.select(defaultIndex);
                    this.setState(newState, () => this.DoWork(newState.wikis[defaultIndex]));
                } else {
                    newState.doneLoading = true;
                    this.setState(newState);
                }
            }
            catch(ex)
            {
                if(ex instanceof Error){
                    this.toastError(ex.message);
                    console.log(ex.message);
                }
                this.setState({doneLoading:true, loadError:true});
            }
        }
        else {
            this.toastError("Did not retrieve the project info");
        }
    }

    private GetTeamListItemsFromTeamList(teamList:WebApiTeam[]):Array<IListBoxItem<{}>>
    {
        let listItems:Array<IListBoxItem<{}>> = [];
        teamList.forEach((thisTeam) => {
            let t:IListBoxItem = {id:thisTeam.id, text:thisTeam.name};
            listItems.push(t);            
        });
        return listItems;
    }

    private GetRequirementWorkItemTypeForTeam(teamBacklogConfig:BacklogConfiguration):WorkItemTypeReference|undefined
    {
        let backlogTypeItem:WorkItemTypeReference|undefined = undefined;

        teamBacklogConfig.requirementBacklog.workItemTypes.forEach(thisReqType =>{

            if(thisReqType.name.toUpperCase() == "USER STORY" || thisReqType.name.toUpperCase() == "PRODUCT BACKLOG ITEM" || thisReqType.name.toUpperCase() == "REQUIREMENT")
            {
                backlogTypeItem = thisReqType;
            }
        });

        return backlogTypeItem;
    }

    private SelectWiki = (event: React.SyntheticEvent<HTMLElement>, item: IListBoxItem<{}>) => {
        let wiki = this.state.wikis.filter(w => w.id === item.id)[0];
        if(wiki && wiki.id !== this.state.projectWikiID) {
            this.setState({doneLoading:false, pageTableRows:[], emptyWiki:true, loadError:false, renderOwners:false}, () => this.DoWork(wiki));
        }
    };

    private async DoWork(w:WikiV2){
        let s:IWikiAgeState = this.state;

        try {
            let bclient = await this.GetBatchWikiAPIClient();            
            if(w)
            {   
                let version = w.type === WikiType.CodeWiki && w.versions && w.versions.length > 0 ? w.versions[0] : undefined;
                if(w.type === WikiType.CodeWiki && !version) {
                    throw new Error("The selected code wiki has no published version.");
                }
                
                try {
                    let renderOwners = false;
                    let pgList = await GetWiki.GetWikiPages(bclient,s.projectID,w.id,version);
                    
                    let tblRow:PageTableItem[] = this.CollectPageRows(pgList,s.projectID,s.selectedAreaPath,s.selectedIterationPath);

                    
                    let pageDetail:WikiPageVJSP[] = await GetWiki.GetPageDetails(bclient,s.projectID,w.id,pgList,version);
                    await this.MergePageDetails(tblRow, pageDetail);
                    tblRow.forEach(r => {
                        if(r.pageOwner.trim().length > 0)
                        {
                            renderOwners = true;
                        }                        
                    });
                    try {
                        if(tblRow.length > 0) {
                            let gitDetails:GitItem[] = await this.GetGitDetailsForPages(tblRow, w.repositoryId, s.projectID, version);
                            await this.MergeGitDetails(tblRow,gitDetails);
                        }
                    }
                    catch(ex)
                    {
                        this.toastError("git failed");
                    }

                    this.SetTableRowWorkItemType(tblRow,this.state.workItemType);
                    this.SetTableRowsDaysThreshold(tblRow, s.daysThreshold);
                    this.setState(state => ({pageTableRows:this.sortRows(tblRow, state.sortColumn, state.sortOrder), emptyWiki:tblRow.length === 0, renderOwners:renderOwners}));
                }
                catch(ex)
                {
                    this.toastError("Error loading wiki pages: " + ex);
                    this.setState({loadError:true});
                }

                this.setState({doneLoading:true, projectWikiID:w.id, projectWikiName:w.name, projectWikiRepoID:w.repositoryId});
            }
        }
        catch(ex)
        {
            this.toastError("Error loading wiki: " + ex);
            this.setState({doneLoading:true, loadError:true, projectWikiID:w.id, projectWikiName:w.name, projectWikiRepoID:w.repositoryId});
        }

    }

    private async GetGitDetailsForPages(tableRows:PageTableItem[], projectWikiRepoID:string, projectID:string, version?:GitVersionDescriptor):Promise<GitItem[]>
    {

        let pagePaths:string[] = [];


        tableRows.forEach(t => {
            pagePaths.push(t.fileName);
        });        

        return new Promise<GitItem[]>(async (resolve,reject) => {  
            
            try{
                let gClient:GitRestClient = await this.GetGitAPIClient();
                let gitResults:GitItem[] = await GetGit.GetAllPageGitDetails(gClient,projectWikiRepoID, projectID,pagePaths,version);
                resolve(gitResults);
            }
            catch(ex)
            {
                this.toastError(JSON.stringify(ex));
                reject(ex);
            }

        });
        
        
    }

    
    private SetTableRowWorkItemType(tableRows:PageTableItem[], wiType:string|undefined)
    {

        let ndx:number = 0;

        if(tableRows.length > 0)
        {
            do {
                tableRows[ndx].workItemType = wiType;
                ndx++;
            } while(ndx < tableRows.length)
        }
    }

    private async MergePageDetails(tableRows:PageTableItem[], pageDetails:WikiPageVJSP[])
    {

        let ndx:number = 0;

        if(tableRows.length > 0)
        {
            do {
                let detail:WikiPageVJSP|undefined = pageDetails[ndx];

                if(detail != undefined)
                {                    
                    tableRows[ndx].fileName = detail.gitItemPath;
                    tableRows[ndx].pageURL = detail.remoteUrl;                    
                    tableRows[ndx].pageOwner = this.FindOwnerTextInPage(detail.content || "");
                    tableRows[ndx].index = ndx;                    
                }    
                ndx++;
            } while(ndx < tableRows.length)
        }
    }

    private FindOwnerTextInPage(pageContent:string):string
    {
        let result:string = "";
        let ownerREx = /Owner:/gi;

        let pos = pageContent.search(ownerREx)
        if(pos == -1)
        {
            result ="" //no owner found
        }
        else
        {
           
           let contentLines:string[] = this.splitLines(pageContent);           
           let ownerFound:boolean = false;
           let ndx =0;
           if(contentLines.length >0)
           {
                do{
                    let ownerPos = contentLines[ndx].indexOf("Owner:");
                    if(ownerPos > -1)
                    {                     
                        result = contentLines[ndx].substring(ownerPos +6);                        
                        ownerFound = true;
                    }

                    ndx++;
                } while (!ownerFound && ndx < contentLines.length);
            }
        }
        

        return result.trim();
    }

    private splitLines(pageContent:string):string[]
    {
        let stringResult:string[] = [];

        stringResult = pageContent.split(/\r\n|\r|\n/);

        return stringResult
    }


    private SetTableRowsDaysThreshold(tableRows:PageTableItem[], threshold:number)
    {
        let ndx:number = 0;

        if(tableRows.length > 0)
        {
            do {
                tableRows[ndx].daysThreshold = threshold;
                ndx++;
            } while(ndx < tableRows.length)
        }
    }


    private async MergeGitDetails(tableRows:PageTableItem[], gitDetails:GitItem[])
    {
        let ndx:number = 0;

        let currentDate = new Date();
        if(tableRows.length > 0)
        {
            do {
                let detail:GitItem|undefined = this.GetGitItemFromList(gitDetails,tableRows[ndx].fileName);

                if(detail != undefined)
                {
                    
                    tableRows[ndx].updateTimestamp = detail.latestProcessedChange.committer.date.toLocaleDateString('en-us', { weekday:"long", year:"numeric", month:"long", day:"numeric"}) 
                    tableRows[ndx].updatedBy = detail.latestProcessedChange.committer.name;
                    tableRows[ndx].updateDateMili = detail.latestProcessedChange.committer.date.valueOf();
                    let timeDiffMili:number = currentDate.valueOf() - detail.latestProcessedChange.committer.date.valueOf();
                    let TimeDiffDuration:TimeCalc.IDuration = TimeCalc.getMillisecondsToTime(timeDiffMili);
                    tableRows[ndx].daysOld = TimeDiffDuration.days;

                }    
                ndx++;
            } while(ndx < tableRows.length)
        }
    }


    private GetGitItemFromList(allGitDetails:GitItem[], pathToFind:string):GitItem|undefined
    {
        let ndx:number = 0;
        let found:boolean = false;
        let result:GitItem|undefined = undefined;

        do{
            if(allGitDetails[ndx].path == pathToFind)
            {
                result = allGitDetails[ndx];
                found = true;
            }
            ndx++;
        } while (ndx < allGitDetails.length && !found)
        
        if(result == undefined)
        {
            this.toastError("Could not retrieve git info for path:" + pathToFind.toString());
        }

        return result;
    }
        
    private GetPageDetailFromList(allPages:WikiPageVJSP[], idToFind:number):WikiPageVJSP|undefined
    {
        let ndx:number = 0;
        let found:boolean = false;
        let result:WikiPageVJSP|undefined = undefined;
        do{
            if(allPages[ndx].id == idToFind)
            {
                result = allPages[ndx];
                found = true;
            }
            ndx++;
        } while (ndx < allPages.length && !found)
        
        if(result == undefined)
        {
            this.toastError("Could not retrieve details for Page ID:" + idToFind.toString());
        }

        return result;
    }


    ///Toast Error
    private async toastError(toastText:string)
    {
        const globalMessagesSvc = await SDK.getService<IGlobalMessagesService>(CommonServiceIds.GlobalMessagesService);
        globalMessagesSvc.addToast({        
            duration: 3000,
            message: toastText        
        });
        //this.setState({isToastVisible:true, isToastFadingOut:false, exception:toastText})
    }


    private async GetGitAPIClient():Promise<GitRestClient>
    {
        return new Promise<GitRestClient>(async (resolve,reject) => {
            try {
                let c:GitRestClient = API.getClient(GitRestClient ,);
                resolve(c);
            }
            catch(ex)
            {
                this.toastError("Error while attempting to get Git Client");
                reject(ex); 
            }
        });
    }

    private async GetWikiAPIClient():Promise<WikiRestClient>
    {
        return new Promise<WikiRestClient>(async (resolve,reject) => {
            try {
                let c:WikiRestClient = API.getClient(WikiRestClient);
                resolve(c);
            }
            catch(ex)
            {
                this.toastError("Error while attempting to get Wiki Client");
                reject(ex); 
            }
        });
    }

    private async GetBatchWikiAPIClient():Promise<WikiPageBatchClient>
    {
        return new Promise<WikiPageBatchClient>(async (resolve,reject) => {
            try {
                let c:WikiPageBatchClient = API.getClient(WikiPageBatchClient, {});
                resolve(c);
            }
            catch(ex)
            {
                this.toastError("Error while attempting to get Wiki Batch Client");
                reject(ex); 
            }
        });
    }

    private async GetCoreAPIClient():Promise<CoreRestClient>
    {
        return new Promise<CoreRestClient>(async (resolve,reject) => {
            try {
                let c:CoreRestClient = API.getClient(CoreRestClient, {});
                resolve(c);
            }
            catch(ex)
            {
                this.toastError("Error while attempting to get Wiki Batch Client");
                reject(ex); 
            }
        });
    }

    private async GetWorkAPIClient():Promise<WorkRestClient>
    {
        return new Promise<WorkRestClient>(async (resolve,reject) => {
            try {
                let c:WorkRestClient = API.getClient(WorkRestClient, {});
                resolve(c);
            }
            catch(ex)
            {
                this.toastError("Error while attempting to get Wiki Batch Client");
                reject(ex); 
            }
        });
    }

    public async GetWorkWITClient():Promise<WorkItemTrackingRestClient>
    {
        return new Promise<WorkItemTrackingRestClient>(async (resolve,reject) => {
            try {
                let c:WorkItemTrackingRestClient = API.getClient(WorkItemTrackingRestClient, {});
                resolve(c);
            }
            catch(ex)
            {
                this.toastError("Error while attempting to get Wiki Batch Client");
                reject(ex); 
            }
        });
    }


    
    private  selectTeam = (event: React.SyntheticEvent<HTMLElement>, item: IListBoxItem<{}>) =>{


        this.DoTeamSelect(item.id);

    }

    private SelectWorkItemType = (event: React.SyntheticEvent<HTMLElement>, item: IListBoxItem<{}>) => {
        const workItemType = this.state.workItemTypes.find(type => type === item.id);
        if(workItemType) {
            const pageTableRows = this.state.pageTableRows.map(row =>
                row.hasWorkItemCreated ? row : {...row, workItemType:workItemType}
            );
            this.setState({workItemType:workItemType, pageTableRows:pageTableRows});
        }
    };

    public GetSelectedWorkItemType():string|undefined {
        return this.state.workItemType;
    }

    public ShowWorkItemError(message:string):void {
        this.toastError(message);
    }

    private async DoTeamSelect(teamId:string)
    {
        let projectId:string = this.state.projectID;
        let workClient:WorkRestClient = await this.GetWorkAPIClient();
        let teamSetting:TeamFieldValues = await GetProject.GetTeamFieldValues(workClient,projectId,teamId);
        let path = teamSetting.defaultValue;
        let pageTableRows:PageTableItem[] =this.state.pageTableRows;
        let iterationPath:string = await GetProject.GetTeamIterationPath(workClient,projectId,this.state.projectName,teamId);
        pageTableRows.forEach(row => {row.areaPath = path; row.iterationPath = iterationPath;});

        this.setState({pageTableRows:pageTableRows, selectedAreaPath:path, selectedIterationPath:iterationPath});

    }

    //Day drop down select
    private SelectDays = (event: React.SyntheticEvent<HTMLElement>, item: IListBoxItem<{}>) => {

        let d:number = Number.parseInt(item.id);

        this.DoDateSelect(d);
    };

    private DoDateSelect(daysNumber:number)
    {
        let currentState:IWikiAgeState = this.state;
        currentState.daysThreshold = daysNumber;
        this.SetTableRowsDaysThreshold(currentState.pageTableRows, daysNumber);

        this.setState(currentState);

    }


    //////////////////////////////Table Render Items/////////////////////////////////////////


    private CollectPageRows(pageList:WikiPagesBatchResult[], projectId:string, areaPath:string, iterationPath:string):PageTableItem[]
    {
        let result:PageTableItem[] = [];
        pageList.forEach(thisPage => {
    
            let newPage:PageTableItem = {projectId:projectId, pageID:thisPage.id == null ? "" : thisPage.id.toString(), pagePath:thisPage.path, fileName:thisPage.path, gitItemPath:"", pageURL:"", updateTimestamp: "", updatedBy:"", daysOld:-1, updateDateMili:-1, daysThreshold:90, pageOwner:"", workItemType:undefined, hasWorkItemCreated:false, index:0, pageRef:this, areaPath:areaPath, iterationPath:iterationPath, workItemNumber:"", workItemURL:""};
            
            result.push(newPage);
        });
        return result;
    }
    
    private RenderIDLink(
    rowIndex: number,
    columnIndex: number,
    tableColumn: ITableColumn<PageTableItem>,
    tableItem: PageTableItem
    ): JSX.Element
    {
    const { pagePath,  pageURL} = tableItem;
    return (
    
        <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
            <Link subtle={false} className="linkText"  excludeTabStop href={pageURL} target="_blank" tooltipProps={{ text: pagePath }}>
                {pagePath}
            </Link>
        </SimpleTableCell>
    );
    }
    private renderStatus(
        rowIndex: number,
        columnIndex: number,
        tableColumn: ITableColumn<PageTableItem>,
        tableItem: PageTableItem
        ): JSX.Element
        {
        const { daysOld, daysThreshold} = tableItem;
        return (
        
            <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
            <Status
                {...getStatusIndicatorData(daysOld, daysThreshold).statusProps}
                className="icon-large-margin"
                size={StatusSize.m}
            />
            </SimpleTableCell>
    
        );
    }
    
    
    private RenderDaysCount(
        rowIndex: number,
        columnIndex: number,
        tableColumn: ITableColumn<PageTableItem>,
        tableItem: PageTableItem
        ): JSX.Element
        {
        const { daysOld} = tableItem;
        return (
        
            <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden cell-row-center">
                <span className="days-column">{daysOld}</span>
            </SimpleTableCell>
        );
    }
    private RenderTimestamp(
        rowIndex: number,
        columnIndex: number,
        tableColumn: ITableColumn<PageTableItem>,
        tableItem: PageTableItem
        ): JSX.Element
        {
        const { updateTimestamp} = tableItem;
        return (
        
            <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                <span className="tableText">{updateTimestamp}</span>
            </SimpleTableCell>
        );
    }
    
    private RenderName(
        rowIndex: number,
        columnIndex: number,
        tableColumn: ITableColumn<PageTableItem>,
        tableItem: PageTableItem
        ): JSX.Element
        {
        const { updatedBy} = tableItem;
        return (
        
            <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                <span className="tableText">{updatedBy}</span>
            </SimpleTableCell>
        );
    }
    
    private RenderOwner(
        rowIndex: number,
        columnIndex: number,
        tableColumn: ITableColumn<PageTableItem>,
        tableItem: PageTableItem
        ): JSX.Element
        {
        const { pageOwner} = tableItem;
        return (
        
            <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                <span className="tableText">{pageOwner}</span>
            </SimpleTableCell>
        );
    }
    
    private RenderWorkItemButton(
        rowIndex: number,
        columnIndex: number,
        tableColumn: ITableColumn<PageTableItem>,
        tableItem: PageTableItem        
        ): JSX.Element
        {
        const {pagePath, daysOld, daysThreshold, pageOwner, updatedBy, workItemType,hasWorkItemCreated, index} = tableItem;
        
        if(workItemType)
        {
            let workItemTypetext:string =  workItemType;

            if(workItemTypetext.toUpperCase() == "PRODUCT BACKLOG ITEM")
            {
                workItemTypetext = "PBI";
            }

                     
            let btnText:string = "Create " + workItemTypetext;
            if( (daysOld >= daysThreshold)) 
            {                
                if(!hasWorkItemCreated)
                {                    
                    return (                    
                        <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                            <Button text={btnText} id={rowIndex.toString()} subtle={false} primary={true} onClick={() => {CreateWorkItemButtonClick(tableItem, rowIndex)} }></Button>
                        </SimpleTableCell>
                    );
                }
                else{
                    if(tableItem.workItemNumber == "" || tableItem.workItemURL == "")
                    {
                    return (                        
                        <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                            <Spinner label="Loading ..." size={SpinnerSize.xSmall} />
                        </SimpleTableCell>
                        );
                    }
                    else 
                    {
                        
                        return (
                        <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                            <Link subtle={false} className="linkText"  excludeTabStop href={tableItem.workItemURL} target="_blank" tooltipProps={{ text: tableItem.workItemURL }}>
                                {workItemTypetext}: {tableItem.workItemNumber}
                            </Link>
                        </SimpleTableCell>
                        );
                    }
                }
            }
            else
            {
                return (
                    <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                        
                    </SimpleTableCell>
                    );
            }
        }
        else{
    
            return (
            <SimpleTableCell columnIndex={columnIndex} tableColumn={tableColumn} key={"col-" + columnIndex} contentClassName="fontWeightSemiBold font-weight-semibold fontSizeM font-size-m scroll-hidden">
                
            </SimpleTableCell>
            );
        }
    }
    
    private sortRows(rows:PageTableItem[], column:string, order:SortOrder):PageTableItem[] {
        return [...rows].sort((a, b) => {
            let comparison = column === "pagePath" ? a.pagePath.localeCompare(b.pagePath) :
                column === "daysOld" ? a.daysOld - b.daysOld : a.updateDateMili - b.updateDateMili;
            return order === SortOrder.descending ? -comparison : comparison;
        });
    }

    private onSort = (columnIndex:number, order:SortOrder) => {
        const column = this.wikiPageColumns[columnIndex].id;
        this.setState(state => ({
            sortColumn:column,
            sortOrder:order,
            pageTableRows:this.sortRows(state.pageTableRows, column, order)
        }));
    };

    private sorting = new ColumnSorting<PageTableItem>(this.onSort);
    
    

    
    private getStatusIndicatorData(daysOld: number, threshhold:number): IStatusIndicatorData {
        
        
        const indicatorData: IStatusIndicatorData = {
            label: "Success",
            statusProps: { ...Statuses.Success, ariaLabel: "Success" },
        };
    
        if(daysOld >= threshhold )
        {            
            indicatorData.statusProps = { ...Statuses.Failed, ariaLabel: "Failed" };
            indicatorData.label = "Failed";
        }
        else if (daysOld > threshhold - 7)
        {
            indicatorData.statusProps = { ...Statuses.Warning, ariaLabel: "Warning" };
            indicatorData.label = "Warning";
        }
        return indicatorData;
    }
    
    






    public ResetRowState(rowIndex:number,data:PageTableItem)
    {

        this.setState(state => {
            const index = state.pageTableRows.findIndex(row =>
                row.projectId === data.projectId && (data.pageID ? row.pageID === data.pageID : row.pagePath === data.pagePath));
            if(index < 0) return null;
            const rows = [...state.pageTableRows];
            rows[index] = {...rows[index], hasWorkItemCreated:data.hasWorkItemCreated, workItemType:data.workItemType,
                workItemNumber:data.workItemNumber, workItemURL:data.workItemURL};
            return {pageTableRows:rows};
        });
    }




    private selection = new ListSelection({ selectOnFocus: false, multiSelect: true });

    //////////////////////////// End Table Render Items////////////////////////////////////////////


    private GetShowTeamBoxStyles(teamList:Array<IListBoxItem<{}>>):string
    {
        let suffix:string = "";
        if(teamList.length <= 1)
        {
            suffix = "-hidden";
        }
        return suffix;
    }

    private GetDefaultTeamIndex(teamList:Array<IListBoxItem<{}>>, projectName:string):number
    {
        let result:number = 0;
        let ndx:number = 0;        
        teamList.forEach(thisItem =>{
            
            if(thisItem.text)
            {                
                if(thisItem.text.indexOf(projectName) <= 1)
                {
                    result=ndx;
                }
            }
            ndx++;
        });        
        return result;
    }


    public render(): JSX.Element {

        let projectNameTitle:string = "Project: " + this.state.projectName;
        let wikiName = this.state.projectWikiName;
        let doneLoading:boolean = this.state.doneLoading;
        let renderOwners = this.state.renderOwners;
        let failedFindingWikiPages:boolean = this.state.emptyWiki;
        let tableColumns = [];
        let defaultDateSelection = this.state.defaultDateSelection;
        let teamList:Array<IListBoxItem<{}>> = this.state.teamListItems;
        let tableItemsNoIcons = new ArrayItemProvider<PageTableItem>(
            this.state.pageTableRows.map((item: PageTableItem) => {
                const newItem = Object.assign({}, item);
                //newItem.name = { text: newItem.name.text };
                return newItem;
            })
        );        
        let teamDefault:DropdownSelection = this.state.defaultTeamSelection;
        

        let classSuffix:string = this.GetShowTeamBoxStyles(teamList);
        let teamSelectPromptClass:string ="teamSelectPrompt" + classSuffix;
        let teamDropDownClass:string ="teamDropDown" + classSuffix;
        let wikiSelector = this.state.wikis.length > 0 ?
            <div style={{display:"flex", alignItems:"center", padding:"8px"}}>
                <Header title="Wiki: " titleSize={TitleSize.Small} />
                <Dropdown items={this.state.wikis.map(w => ({id:w.id, text:w.name}))} placeholder="Select a Wiki" ariaLabel="Select a Wiki" onSelect={this.SelectWiki} selection={this.state.wikiSelection} />
            </div> : null;

        if(doneLoading)
        {
            if(failedFindingWikiPages)
            {
                return (<Page className="sample-hub flex-grow">
                        
                <Card className="selectionCard flex-row" >     
                <Header title="Wiki Age Report" titleSize={TitleSize.Large} />
                </Card>
                {wikiSelector}
                <ZeroData
                    primaryText={this.state.loadError ? "Unable to load the wiki report" : this.state.wikis.length === 0 ? "No wikis found in this project" : "No Wiki Pages found in the selected Wiki"}
                    secondaryText={
                        <span>
                           This report is designed to give you information about the wiki Pages in your project's wiki.  It will give you data when we are able to successfully find pages in this project's Wiki.
                        </span>
                    }
                    imageAltText="WikiAge"
                    imagePath={"./wikiAgeIcon.png"}
                    />
                
                </Page>
                );
            }
            else 
            {
                if(renderOwners)
                {
                    tableColumns = this.wikiPageColumnsWitOwner;
                }
                else
                {
                    tableColumns = this.wikiPageColumns;
                }
                tableColumns = tableColumns.map(column =>
                    ["pagePath", "daysOld", "updateTimestamp"].includes(column.id) ?
                        {...column, sortProps:{sortOrder:column.id === this.state.sortColumn ? this.state.sortOrder : undefined}} : column);
                return (
                    
                    <Page className="sample-hub flex-grow">
                        
                        <Card className="selectionCard flex-row" >     
                        <table style={{ textAlign:"left", minWidth:"650px", minHeight:""}}>
                            <tr>
                                <td style={{ minWidth:"200px"}}>
                                <Header title="Wiki Age Report" titleSize={TitleSize.Large} />
                                </td>
                                <td>
                                    <table>
                                        <tr>
                                            <td ><Header title="Age To Be Considered Old: " className="selectPrompt" titleSize={TitleSize.Small} /></td>
                                            <td><Dropdown items={this.dateSelectionChoices} placeholder="Select How old is old" ariaLabel="Basic" className="daysDropDown" onSelect={this.SelectDays} selection={defaultDateSelection} /> </td>
                                            <td>
                                                &nbsp;
                                            </td>
                                            <td>
                                                <Header title="Team To Add Work Items To: " className={teamSelectPromptClass} titleSize={TitleSize.Small} />
                                            </td>
                                            <td>
                                                <Dropdown items={teamList} placeholder="Select a Team" ariaLabel="Basic" className={teamDropDownClass} onSelect={this.selectTeam} selection={teamDefault} /> 
                                            </td>
                                        </tr>
                                    </table>
                                    
                                </td>
                                <td>

                                </td>
                            </tr>
                        </table>
                        </Card>
                        {wikiSelector}
                        <div style={{display:"flex", alignItems:"center", padding:"8px"}}>
                            <Header title="Work Item Type: " titleSize={TitleSize.Small} />
                            {this.state.workItemTypes.length > 0 ?
                                <Dropdown items={this.state.workItemTypes.map(type => ({id:type, text:type}))} ariaLabel="Work item type" onSelect={this.SelectWorkItemType} selection={this.state.workItemTypeSelection} /> :
                                <span>{this.state.workItemTypesLoadError ? "Unable to load work item types." : "No supported work item types are available."}</span>}
                        </div>
                        <Table
                            ariaLabel="Wiki Page Table"
                            columns={tableColumns}
                            behaviors={[this.sorting]}
                            itemProvider={tableItemsNoIcons}
                            role="table"
                            className="wiTable"
                            containerClassName="v-scroll-auto">

                        </Table>
                    </Page>
                );
            }
        }
        else {
            return(                      
                <Page className="sample-hub flex-grow">
                    <Header title="Wiki Age Report" titleSize={TitleSize.Large} />
                    <Header title={projectNameTitle} titleSize={TitleSize.Medium} />        
                    <Card className="flex-grow flex-center bolt-table-card" contentProps={{ contentPadding: true }}>       
                            <div className="flex-cell">
                                <div>
                                    <Spinner label="Loading ..." size={SpinnerSize.large} />
                                </div>
                            </div>          
                    </Card>
                </Page>
            );
        }
    }

}
showRootComponent(<WikiAgeContent />);