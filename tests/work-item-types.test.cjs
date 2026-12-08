const assert = require("node:assert/strict");
const fs = require("node:fs");
const Module = require("node:module");
const test = require("node:test");
const ts = require("typescript");

const loadTypeScript = (module, filename) => {
    const source = fs.readFileSync(filename, "utf8");
    const output = ts.transpileModule(source, {
        fileName: filename,
        compilerOptions: { module: ts.ModuleKind.CommonJS, jsx: ts.JsxEmit.React, target: ts.ScriptTarget.ES2017, experimentalDecorators: true }
    }).outputText;
    module._compile(output, filename);
};
require.extensions[".ts"] = loadTypeScript;
require.extensions[".tsx"] = loadTypeScript;

class MockUI {
    select() {}
}
const sdk = {
    init: async () => {}, ready: async () => {},
    getConfiguration: () => ({}), getExtensionContext: () => ({}),
    getService: async () => ({ getProject: async () => ({ id: "project", name: "Project" }) })
};
const originalLoad = Module._load;
Module._load = function(request, parent, isMain) {
    if (request.startsWith("azure-devops-ui/")) {
        return new Proxy({ Statuses: { Success: {}, Warning: {}, Failed: {} }, StatusSize: {}, SpinnerSize: {}, TitleSize: {}, SortOrder: { ascending: 0, descending: 1 } }, {
            get: (target, key) => key in target ? target[key] : MockUI
        });
    }
    if (request === "azure-devops-extension-sdk") return sdk;
    if (request === "whatwg-fetch") return {};
    if (request === "../../common") return { showRootComponent() {} };
    return originalLoad.call(this, request, parent, isMain);
};

const WI = require("../src/contributions/wikiAge/WorkItemFunctions.tsx");
const { CreateWorkItemButtonClick } = require("../src/contributions/wikiAge/tableDataItems.tsx");
const { WikiAgeContent } = require("../src/contributions/wikiAge/wikiAge.tsx");
Module._load = originalLoad;

const type = (name, isDisabled = false) => ({ name, isDisabled });

test("available types preserve requirement default and exclude disabled or unsupported types", () => {
    assert.deepEqual(WI.GetAvailableWorkItemTypes("User Story", [
        type("Task"), type("Bug"), type("Issue"), type("User Story")
    ]), ["User Story", "Issue", "Task"]);
    assert.deepEqual(WI.GetAvailableWorkItemTypes(undefined, [
        type("task"), type("Issue", true)
    ]), ["task"]);
    assert.deepEqual(WI.GetAvailableWorkItemTypes("Requirement", [
        type("Requirement", true), type("Issue"), type("Task")
    ]), ["Issue", "Task"]);
    assert.deepEqual(WI.GetAvailableWorkItemTypes(undefined, [type("Bug")]), []);
});

test("creation sends acceptance criteria only for requirement types", async () => {
    for (const name of ["User Story", "Product Backlog Item", "Requirement", "Issue", "Task", "issue"]) {
        let request;
        const client = { createWorkItem: async (...args) => { request = args; return { id: 1 }; } };
        await WI.CreateWorkItem(client, "project", name, "title", "description", "criteria", "area", "iteration");
        const [patch, project, workItemType] = request;
        assert.equal(project, "project");
        assert.equal(workItemType, name);
        assert.equal(patch.find(op => op.path === "/fields/System.Description").value, "description");
        assert.equal(patch.find(op => op.path === "/fields/System.AreaPath").value, "area");
        assert.equal(patch.find(op => op.path === "/fields/System.IterationPath").value, "iteration");
        const criteria = patch.find(op => op.path === "/fields/Microsoft.VSTS.Common.AcceptanceCriteria");
        if (["issue", "task"].includes(name.toLowerCase())) assert.equal(criteria, undefined);
        else assert.equal(criteria.value, "criteria");
    }
});

function createReport() {
    const report = new WikiAgeContent({});
    report.setState = update => {
        const changes = typeof update === "function" ? update(report.state) : update;
        if (changes) report.state = { ...report.state, ...changes };
    };
    report.state.workItemTypes = ["User Story", "Issue", "Task"];
    report.state.workItemType = "User Story";
    return report;
}

function row(report) {
    return {
        projectId: "project", pagePath: "/page", pageURL: "https://example.test/page",
        updatedBy: "author", updateTimestamp: "today", pageOwner: "", fileName: "/page",
        areaPath: "area", iterationPath: "", workItemType: "User Story",
        daysOld: 120, daysThreshold: 90,
        hasWorkItemCreated: false, workItemNumber: "", workItemURL: "", pageRef: report
    };
}

test("project discovery defaults to Issue without a requirement type", async () => {
    const report = createReport();
    report.GetCoreAPIClient = async () => ({ getTeams: async () => [] });
    report.GetWorkAPIClient = async () => ({});
    report.GetWorkWITClient = async () => ({ getWorkItemTypes: async () => [type("Task"), type("Issue")] });
    report.GetWikiAPIClient = async () => ({ getAllWikis: async () => [] });
    await report.componentDidMount();
    assert.deepEqual(report.state.workItemTypes, ["Issue", "Task"]);
    assert.equal(report.state.workItemType, "Issue");
});

test("project discovery failures are visible and do not prevent loading the report", async () => {
    const report = createReport();
    let message;
    report.toastError = text => { message = text; };
    report.GetCoreAPIClient = async () => ({ getTeams: async () => [] });
    report.GetWorkAPIClient = async () => ({});
    report.GetWorkWITClient = async () => ({ getWorkItemTypes: async () => { throw new Error("forbidden"); } });
    report.GetWikiAPIClient = async () => ({ getAllWikis: async () => [] });
    await report.componentDidMount();
    assert.match(message, /forbidden/);
    assert.equal(report.state.workItemTypesLoadError, true);
    assert.equal(report.state.doneLoading, true);
    assert.deepEqual(report.state.workItemTypes, []);
});

test("selection applies to uncreated rows and retains the type of an in-flight creation", async () => {
    const report = createReport();
    const first = row(report);
    const second = row(report);
    report.state.pageTableRows = [first, second];
    let finish;
    report.GetWorkWITClient = async () => ({
        createWorkItem: () => new Promise(resolve => { finish = resolve; })
    });
    const creation = CreateWorkItemButtonClick(first, 0);
    await Promise.resolve();
    report.SelectWorkItemType({}, { id: "Task" });
    assert.equal(report.state.pageTableRows[0].workItemType, "User Story");
    assert.equal(report.state.pageTableRows[1].workItemType, "Task");
    finish({ id: 42, _links: { html: { href: "https://example.test/42" } } });
    await creation;
    assert.equal(report.state.pageTableRows[0].workItemType, "User Story");
    assert.equal(report.state.pageTableRows[0].workItemNumber, "42");
    report.SelectWorkItemType({}, { id: "Issue" });
    assert.equal(report.state.pageTableRows[0].workItemType, "User Story");
    assert.equal(report.state.pageTableRows[1].workItemType, "Issue");
    const cell = report.RenderWorkItemButton(0, 0, {}, report.state.pageTableRows[0]);
    assert.deepEqual(cell.props.children.props.children, ["User Story", ": ", "42"]);
});

test("creation failure is visible and permits retry with the current selection", async () => {
    const report = createReport();
    const first = row(report);
    report.state.pageTableRows = [first];
    let reject;
    let message;
    report.ShowWorkItemError = text => { message = text; };
    report.GetWorkWITClient = async () => ({
        createWorkItem: () => new Promise((resolve, fail) => { reject = fail; })
    });
    const creation = CreateWorkItemButtonClick(first, 0);
    await Promise.resolve();
    report.SelectWorkItemType({}, { id: "Issue" });
    reject(new Error("not permitted"));
    await creation;
    assert.match(message, /not permitted/);
    assert.equal(report.state.pageTableRows[0].hasWorkItemCreated, false);
    assert.equal(report.state.pageTableRows[0].workItemType, "Issue");
    assert.equal(report.state.pageTableRows[0].workItemURL, "");
});

test("report sorts each requested column in both directions and exposes sort indicators", () => {
    const report = createReport();
    const rows = [
        { pagePath: "/Z", daysOld: 2, updateDateMili: 100 },
        { pagePath: "/A", daysOld: 10, updateDateMili: 300 },
        { pagePath: "/M", daysOld: 1, updateDateMili: 200 }
    ];
    assert.equal(report.state.sortColumn, "updateTimestamp");
    assert.deepEqual(report.sortRows(rows, report.state.sortColumn, report.state.sortOrder).map(r => r.pagePath), ["/Z", "/M", "/A"]);
    assert.deepEqual(rows.map(r => r.pagePath), ["/Z", "/A", "/M"]);
    report.state.pageTableRows = rows;
    for (const [column, ascending, descending] of [
        [2, ["/A", "/M", "/Z"], ["/Z", "/M", "/A"]],
        [3, ["/M", "/Z", "/A"], ["/A", "/Z", "/M"]],
        [4, ["/Z", "/M", "/A"], ["/A", "/M", "/Z"]]
    ]) {
        report.onSort(column, 0);
        assert.deepEqual(report.state.pageTableRows.map(r => r.pagePath), ascending);
        report.onSort(column, 1);
        assert.deepEqual(report.state.pageTableRows.map(r => r.pagePath), descending);
    }

    const findTable = element => {
        if (!element || typeof element !== "object") return undefined;
        if (element.props && element.props.ariaLabel === "Wiki Page Table") return element;
        return require("react").Children.toArray(element.props && element.props.children).map(findTable).find(Boolean);
    };
    report.state.doneLoading = true;
    report.state.emptyWiki = false;
    for (const renderOwners of [false, true]) {
        report.state.renderOwners = renderOwners;
        const table = findTable(report.render());
        assert.ok(table.props.behaviors.length);
        assert.deepEqual(table.props.columns.filter(c => c.sortProps).map(c => [c.id, c.sortProps.sortOrder]), [
            ["pagePath", undefined], ["daysOld", undefined], ["updateTimestamp", 1]
        ]);
    }
});

test("sorting during work item creation updates the correct page", async () => {
    const report = createReport();
    const first = { ...row(report), pageID: "1", pagePath: "/Z", updateDateMili: 1 };
    const second = { ...row(report), pageID: "2", pagePath: "/A", updateDateMili: 2 };
    report.state.pageTableRows = [first, second];
    let finish;
    report.GetWorkWITClient = async () => ({
        createWorkItem: () => new Promise(resolve => { finish = resolve; })
    });
    const creation = CreateWorkItemButtonClick(first, 0);
    await Promise.resolve();
    report.onSort(2, 0);
    finish({ id: 42, _links: { html: { href: "https://example.test/42" } } });
    await creation;
    assert.deepEqual(report.state.pageTableRows.map(r => [r.pageID, r.workItemNumber]), [["2", ""], ["1", "42"]]);
});

test("selected sort order is applied when another wiki is loaded", async () => {
    const report = createReport();
    const GetWiki = require("../src/contributions/wikiAge/GetWiki.tsx");
    const originalPages = GetWiki.GetWikiPages;
    const originalDetails = GetWiki.GetPageDetails;
    GetWiki.GetWikiPages = async () => [];
    GetWiki.GetPageDetails = async () => [];
    report.GetBatchWikiAPIClient = async () => ({});
    report.CollectPageRows = () => [
        { pagePath: "/A", daysOld: 1, pageOwner: "" }, { pagePath: "/Z", daysOld: 10, pageOwner: "" }
    ];
    report.MergePageDetails = async () => {};
    report.GetGitDetailsForPages = async () => [];
    report.MergeGitDetails = async () => {};
    report.state.sortColumn = "daysOld";
    report.state.sortOrder = 1;
    try {
        await report.DoWork({ id: "wiki", repositoryId: "repo" });
        assert.deepEqual(report.state.pageTableRows.map(r => r.pagePath), ["/Z", "/A"]);
    } finally {
        GetWiki.GetWikiPages = originalPages;
        GetWiki.GetPageDetails = originalDetails;
    }
});

test("Git failure shows a load error instead of rows with unknown ages", async () => {
    const report = createReport();
    const GetWiki = require("../src/contributions/wikiAge/GetWiki.tsx");
    const originalPages = GetWiki.GetWikiPages;
    const originalDetails = GetWiki.GetPageDetails;
    GetWiki.GetWikiPages = async () => [];
    GetWiki.GetPageDetails = async () => [];
    report.GetBatchWikiAPIClient = async () => ({});
    report.CollectPageRows = () => [{ pagePath: "/page", pageOwner: "", daysOld: -1 }];
    report.MergePageDetails = async () => {};
    report.GetGitDetailsForPages = async () => { throw new Error("Failed to get Git details for /page -- offline"); };
    let message;
    report.toastError = text => { message = text; };
    try {
        await report.DoWork({ id: "wiki", repositoryId: "repo" });
        assert.match(message, /Failed to get Git details for \/page -- offline/);
        assert.equal(report.state.loadError, true);
        assert.equal(report.state.doneLoading, true);
        assert.equal(report.state.emptyWiki, true);
        assert.deepEqual(report.state.pageTableRows, []);
    } finally {
        GetWiki.GetWikiPages = originalPages;
        GetWiki.GetPageDetails = originalDetails;
    }
});

test("late work item failure does not replace a different page after sorting", async () => {
    const report = createReport();
    const first = { ...row(report), pageID: "1", pagePath: "/Z" };
    const second = { ...row(report), pageID: "2", pagePath: "/A" };
    report.state.pageTableRows = [first, second];
    let reject;
    report.ShowWorkItemError = () => {};
    report.GetWorkWITClient = async () => ({
        createWorkItem: () => new Promise((resolve, fail) => { reject = fail; })
    });
    const creation = CreateWorkItemButtonClick(first, 0);
    await Promise.resolve();
    report.onSort(2, 0);
    report.SelectWorkItemType({}, { id: "Issue" });
    reject(new Error("not permitted"));
    await creation;
    assert.deepEqual(report.state.pageTableRows.map(r => [r.pageID, r.workItemType, r.hasWorkItemCreated]), [
        ["2", "Issue", false], ["1", "Issue", false]
    ]);
});
