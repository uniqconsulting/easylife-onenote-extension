const test = require("node:test");
const assert = require("node:assert/strict");
const { refreshOneNoteTab } = require("../dist/src/services/teamsTab");
const {
  removeNotebookSections,
  sectionNamesToRemove,
} = require("../dist/src/services/notebookSectionCopier");

test("refreshOneNoteTab patches the existing Notes tab configuration", async () => {
  const originalFetch = global.fetch;
  const requests = [];
  global.fetch = async (url, init = {}) => {
    requests.push({ url: String(url), init });
    if (String(url).endsWith("/primaryChannel?$select=id")) {
      return new Response(JSON.stringify({ id: "channel-1" }), { status: 200 });
    }
    if (String(url).endsWith("/tabs?$expand=teamsApp")) {
      return new Response(
        JSON.stringify({
          value: [
            {
              id: "tab-1",
              displayName: "Notes",
              teamsApp: {
                id: "0d820ecd-def2-4297-adad-78056cde7c78",
                displayName: "OneNote",
              },
            },
          ],
        }),
        { status: 200 }
      );
    }
    return new Response(JSON.stringify({ displayName: "Notes" }), { status: 200 });
  };

  try {
    const result = await refreshOneNoteTab({
      groupId: "group-1",
      displayName: "Notes",
      oneNote: {
        notebookId: "1-notebook-item",
        notebookName: "Notes",
        siteUrl: "https://contoso.sharepoint.com/sites/group-1",
        pathUrl: "https://contoso.sharepoint.com/sites/group-1/SiteAssets/Notes",
        fileId: "notebook-item",
      },
      token: "token",
    });

    assert.deepEqual(result, { refreshed: ["Notes"], errors: [] });
    const patch = requests.find((request) => request.init.method === "PATCH");
    assert.ok(patch);
    const body = JSON.parse(patch.init.body);
    assert.equal(body.displayName, "Notes");
    assert.match(body.configuration.contentUrl, /notebookSource=Pick/);
    assert.match(body.configuration.contentUrl, /1-notebook-item/);
  } finally {
    global.fetch = originalFetch;
  }
});

test("removeNotebookSections deletes only matching OneNote sections", async () => {
  const originalFetch = global.fetch;
  const deleted = [];
  global.fetch = async (url, init = {}) => {
    if (init.method === "DELETE") {
      deleted.push(String(url));
      return new Response(null, { status: 204 });
    }
    return new Response(
      JSON.stringify({
        value: [
          { id: "general", name: "General.one" },
          { id: "vorlage", name: "Vorlage.one" },
          { id: "other", name: "Readme.txt" },
        ],
      }),
      { status: 200 }
    );
  };

  try {
    const removed = await removeNotebookSections("drive-1", "folder-1", ["general"], "token");
    assert.deepEqual(removed, ["General.one"]);
    assert.deepEqual(deleted, [
      "https://graph.microsoft.com/v1.0/drives/drive-1/items/general",
    ]);
  } finally {
    global.fetch = originalFetch;
  }
});

test("default copy removes an old source-named duplicate after the verified copy", () => {
  assert.deepEqual(
    sectionNamesToRemove([], [
      { from: "status meeting", to: "meeting notes", usesDefault: true },
    ]),
    ["status meeting"]
  );
});

test("duplicate cleanup never removes a section used as an intended target", () => {
  assert.deepEqual(
    sectionNamesToRemove([], [
      { from: "status meeting", to: "meeting notes", usesDefault: true },
      { from: "documentation", to: "status meeting", usesDefault: false },
    ]),
    []
  );
});
