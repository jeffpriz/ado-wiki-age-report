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
        return new Proxy({ Statuses: { Success: {}, Warning: {}, Failed: {} }, StatusSize: {}, SpinnerSize: {}, TitleSize: {} }, {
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
    report.setState = update => { report.state = { ...report.state, ...update }; };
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
