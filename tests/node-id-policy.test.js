"use strict";

var assert = require("assert");
var crypto = require("crypto");
var fs = require("fs");
var path = require("path");
var vm = require("vm");
var NodeIdPolicy = require("../SheetRenderer/scripts/app/txt2json.js");

function testItemIdPrefix() {
    assert.deepStrictEqual(NodeIdPolicy.parseItemIdPrefix("[#] foo"), {
        auto: true,
        id: void 0,
        text: "foo"
    });
    assert.deepStrictEqual(NodeIdPolicy.parseItemIdPrefix("[#foo-id] foo"), {
        auto: false,
        id: "foo-id",
        text: "foo"
    });
    assert.deepStrictEqual(NodeIdPolicy.parseItemIdPrefix("[#]"), {
        auto: true,
        id: void 0,
        text: void 0
    });
    assert.strictEqual(NodeIdPolicy.parseItemIdPrefix("foo"), null);
}

function testGeneratedIdLine() {
    assert.strictEqual(
        NodeIdPolicy.buildItemLineWithGeneratedId("- foo", "{uid}"),
        "- [#{uid}] foo"
    );
    assert.strictEqual(
        NodeIdPolicy.buildItemLineWithGeneratedId("  * [#] foo", "abc123"),
        "  * [#abc123] foo"
    );
    assert.strictEqual(
        NodeIdPolicy.buildItemLineWithGeneratedId("+ [#old-id] foo", "new-id"),
        "+ [#new-id] foo"
    );
    assert.strictEqual(
        NodeIdPolicy.buildItemLineWithGeneratedId("foo", "abc123"),
        null
    );
}

function testIdentifiedItemRetention() {
    assert.strictEqual(NodeIdPolicy.shouldKeepIdentifiedItemWhenChildrenDisappear({
        kind: "UL",
        id: "foo-id"
    }), true);
    assert.strictEqual(NodeIdPolicy.shouldKeepIdentifiedItemWhenChildrenDisappear({
        kind: "UL"
    }), false);
    assert.strictEqual(NodeIdPolicy.shouldKeepIdentifiedItemWhenChildrenDisappear({
        kind: "H",
        id: "sheet-id"
    }), false);
}

function testSyncRequiresStableSourceIds() {
    var scriptDirectory = path.join(__dirname, "../SheetRenderer/scripts");
    var entryPath = "C:\\project\\index.txt";
    var childPath = "C:\\project\\source\\child.txt";
    var outputPath = "C:\\project\\index.json";
    var files = new Map([
        ["C:\\project\\conf.yml", "$rootDirectory: .\n"],
        [childPath, "- [#child] Child item\n"]
    ]);
    var writes = [];
    function write(filePath, content) {
        writes.push(filePath);
        files.set(path.win32.normalize(filePath), content);
    }
    var context = vm.createContext({
        Path: {
            GetFileNameWithoutExtension: function (filePath) { return path.win32.parse(filePath).name; }
        },
        FileSystem: {
            BuildPath: function (directory, name) { return path.win32.join(directory || "", name || ""); },
            GetParentFolderName: path.win32.dirname,
            GetAbsolutePathName: path.win32.normalize,
            FileExists: function (filePath) { return files.has(path.win32.normalize(filePath)); }
        },
        File: {
            ReadAllText: function (filePath) {
                assert(files.has(path.win32.normalize(filePath)), "Missing fixture file " + filePath);
                return files.get(path.win32.normalize(filePath));
            },
            WriteAllText: write,
            WriteAllTextAtomically: write
        },
        Hash: {
            sha256: function (value) { return crypto.createHash("sha256").update(value).digest("hex"); }
        },
        FileLogger: { Info: function () {} },
        Notifier: { Error: function (title, message) { assert.fail(message); } }
    });
    ["lib/lodash.min.js", "lib/js-yaml.min.js", "app/utilities.js", "app/constants.js",
        "app/CLCommon.js", "app/varsinclude.js", "app/placeholder.js", "app/preprocess.js",
        "app/readconf.js", "app/txt2json.js"].forEach(function (script) {
        vm.runInContext(fs.readFileSync(path.join(scriptDirectory, script), "utf8"), context, { filename: script });
    });

    function assertSyncRejects(source, target, fileName, lineNum) {
        files.set(entryPath, source);
        assert.strictEqual(writes.length, 0);
        var message = context.parseForSync(entryPath);
        assert(message.includes(target + "に ID が付与されていません。"), message);
        assert(message.includes(fileName + "\n行:\t" + lineNum), message);
        assert.deepStrictEqual(writes, []);
    }

    assertSyncRejects("# Sheet\n- [#item] Item\n", "シート見出し", "index.txt", 1);
    assertSyncRejects("# [#sheet] Sheet\n- Item\n", "項目", "index.txt", 2);
    assertSyncRejects("# [#sheet] Sheet\n- [#] Item\n", "項目", "index.txt", 2);
    assertSyncRejects("# [#sheet] Sheet\n<<[child.txt](name: 'child')\n", "引数付き include", "index.txt", 2);
    files.set(childPath, "- Child item\n");
    assertSyncRejects("# [#sheet] Sheet\n<<[child.txt] [#call](name: 'child')\n", "項目", "child.txt", 1);

    files.set(entryPath, "# Sheet\n- Group\n  - Item\n<<[child.txt](name: 'child')\n");
    context.parse(entryPath);
    assert(writes.includes(entryPath));
    assert(writes.includes(childPath));
    assert(writes.includes(outputPath));
    var generated = JSON.parse(files.get(outputPath));

    writes.length = 0;
    files.delete(outputPath);
    assert.strictEqual(context.parseForSync(entryPath), undefined);
    assert(!writes.includes(entryPath));
    assert(!writes.includes(childPath));
    assert.deepStrictEqual(JSON.parse(files.get(outputPath)), generated);
}

testItemIdPrefix();
testGeneratedIdLine();
testIdentifiedItemRetention();
testSyncRequiresStableSourceIds();

console.log("node ID policy tests passed");
