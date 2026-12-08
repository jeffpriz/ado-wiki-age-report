const assert = require("node:assert/strict");
const fs = require("node:fs");
const test = require("node:test");
const ts = require("typescript");

require.extensions[".tsx"] = (module, filename) => {
    const source = fs.readFileSync(filename, "utf8");
    const result = ts.transpileModule(source, {
        compilerOptions: { module: ts.ModuleKind.CommonJS, jsx: ts.JsxEmit.React }
    });
    module._compile(result.outputText, filename);
};

const { GetTeamIterationPath } = require("../src/contributions/wikiAge/GetProjectInfo.tsx");
const { CreateWorkItem } = require("../src/contributions/wikiAge/WorkItemFunctions.tsx");

test("team backlog paths become project-qualified work item iteration paths", async () => {
    for (const [relative, expected] of [
        ["\\Release\\Sprint 1", "My Project\\Release\\Sprint 1"],
        ["\\My Project\\Sprint", "My Project\\My Project\\Sprint"],
        ["Release\\Sprint 1", "My Project\\Release\\Sprint 1"],
        ["", "My Project"]
    ]) {
        let context;
        const workClient = {
            getTeamSettings: async value => {
                context = value;
                return { backlogIteration: { path: relative } };
            }
        };
        const iterationPath = await GetTeamIterationPath(workClient, "project-id", "My Project", "team-id");
        assert.deepEqual(context, { projectId: "project-id", teamId: "team-id", project: "", team: "" });

        let patch;
        const witClient = { createWorkItem: async value => { patch = value; return {}; } };
        await CreateWorkItem(witClient, "project-id", "User Story", "title", "description", "criteria", "My Project", iterationPath);
        assert.equal(patch.find(op => op.path === "/fields/System.IterationPath").value, expected);
    }
});

test("missing backlog iteration preserves the existing unspecified-path behavior", async () => {
    const client = { getTeamSettings: async () => ({}) };
    assert.equal(await GetTeamIterationPath(client, "project-id", "My Project", "team-id"), "");
});
