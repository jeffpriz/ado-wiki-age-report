const assert = require("node:assert/strict");
const fs = require("node:fs");
const Module = require("node:module");
const test = require("node:test");
const ts = require("typescript");

const loadTypeScript = (module, filename) => {
    const source = fs.readFileSync(filename, "utf8");
    const output = ts.transpileModule(source, {
        fileName: filename,
        compilerOptions: { module: ts.ModuleKind.CommonJS, jsx: ts.JsxEmit.React, target: ts.ScriptTarget.ES2017 }
    }).outputText;
    module._compile(output, filename);
};
require.extensions[".ts"] = loadTypeScript;
require.extensions[".tsx"] = loadTypeScript;

const originalLoad = Module._load;
Module._load = function(request, parent, isMain) {
    if (request === "whatwg-fetch") return {};
    return originalLoad.call(this, request, parent, isMain);
};
const { GetAllPageGitDetails, GetPageGitDetails } = require("../src/contributions/wikiAge/GitOps.tsx");
const { GetPageDetails } = require("../src/contributions/wikiAge/GetWiki.tsx");
Module._load = originalLoad;

test("large wiki Git requests are bounded, ordered and use the published version", async () => {
    const paths = Array.from({ length: 250 }, (_, i) => `/page-${i}.md`);
    const version = { version: "published", versionType: 0 };
    let active = 0;
    let maximum = 0;
    const client = {
        getItem: async (...args) => {
            assert.equal(args[0], "repo");
            assert.equal(args[2], "project");
            assert.equal(args[8], version);
            maximum = Math.max(maximum, ++active);
            await new Promise(resolve => setImmediate(resolve));
            active--;
            return { path: args[1] };
        }
    };
    const result = await GetAllPageGitDetails(client, "repo", "project", paths, version);
    assert.ok(maximum > 1 && maximum <= 8);
    assert.deepEqual(result.map(item => item.path), paths);
    assert.deepEqual(await GetAllPageGitDetails(client, "repo", "project", [], version), []);
});

test("wiki page detail requests are bounded, ordered and use ID or published path", async () => {
    const pages = Array.from({ length: 250 }, (_, id) => ({ id, path: `/page-${id}` }));
    const version = { version: "published", versionType: 0 };
    for (const published of [false, true]) {
        let active = 0;
        let maximum = 0;
        const request = async value => {
            maximum = Math.max(maximum, ++active);
            await new Promise(resolve => setImmediate(resolve));
            active--;
            return value;
        };
        const client = {
            getPageByPath: (project, wiki, path, descriptor) => {
                assert.equal(descriptor, version);
                return request(path);
            },
            getPageById: (project, wiki, id, recursion, includeContent) => {
                assert.equal(includeContent, true);
                return request(id);
            }
        };
        const result = await GetPageDetails(client, "project", "wiki", pages, published ? version : undefined);
        assert.ok(maximum > 1 && maximum <= 8);
        assert.deepEqual(result, pages.map(page => published ? page.path : page.id));
    }
});

test("transient Git and page failures retry with bounded exponential delays", async () => {
    const originalTimeout = global.setTimeout;
    const delays = [];
    global.setTimeout = (callback, delay) => { delays.push(delay); queueMicrotask(callback); };
    try {
        for (const failure of [{ name: "NetworkException" }, { status: 429 }, { status: 503 }]) {
            let calls = 0;
            const client = { getItem: async () => {
                if (++calls < 3) throw failure;
                return { path: "/page" };
            } };
            assert.equal((await GetPageGitDetails(client, "repo", "project", "/page")).path, "/page");
            assert.equal(calls, 3);
        }
        let pageCalls = 0;
        const pages = await GetPageDetails({ getPageById: async () => {
            if (++pageCalls === 1) throw { name: "NetworkException" };
            return { id: 1 };
        } }, "project", "wiki", [{ id: 1, path: "/page" }]);
        assert.equal(pages[0].id, 1);
        assert.deepEqual(delays, [250, 500, 250, 500, 250, 500, 250]);
    } finally {
        global.setTimeout = originalTimeout;
    }
});

test("permanent and exhausted Git failures report the path and stop further work", async () => {
    const originalTimeout = global.setTimeout;
    global.setTimeout = callback => { queueMicrotask(callback); };
    try {
        let attempts = 0;
        await assert.rejects(GetPageGitDetails({ getItem: async () => {
            attempts++;
            throw Object.assign(new Error("not permitted"), { status: 403 });
        } }, "repo", "project", "/denied"), /\/denied.*not permitted/);
        assert.equal(attempts, 1);
        attempts = 0;
        await assert.rejects(GetPageGitDetails({ getItem: async () => {
            attempts++;
            throw Object.assign(new Error("offline"), { name: "NetworkException" });
        } }, "repo", "project", "/offline"), /\/offline.*NetworkException.*offline/);
        assert.equal(attempts, 3);

        const started = [];
        await assert.rejects(GetAllPageGitDetails({ getItem: async (repo, path) => {
            started.push(path);
            if (path === "/0") throw Object.assign(new Error("denied"), { status: 403 });
            await new Promise(resolve => setImmediate(resolve));
            return { path };
        } }, "repo", "project", Array.from({ length: 100 }, (_, i) => `/${i}`)), /\/0.*denied/);
        await new Promise(resolve => setImmediate(resolve));
        assert.ok(started.length <= 8);
    } finally {
        global.setTimeout = originalTimeout;
    }
});
