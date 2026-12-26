/** 只保护目录扩展与下载交付，不测试DOM布局或正文措辞。 */
import test from "node:test";
import assert from "node:assert/strict";
import { readFile, stat } from "node:fs/promises";
import { validateManifest, businessCatalog, packOrderedFiles, resourcePaths } from "../assets/js/catalog.mjs";
import { localPackPrompt, buildSkillMarkdown, buildPackMarkdown } from "../assets/js/knowledge-pack.mjs";

const root = new URL("../", import.meta.url);
const manifest = validateManifest(JSON.parse(await readFile(new URL("manifest.json", root), "utf8")));
const load = path => readFile(new URL(path, root), "utf8");

test("新增清单项直接进入技能目录与合集，无需修改分身或页面", async () => {
  const extra = { id: "new-skill", title: "新增技能", path: "core/new-skill.md", group: "新分类" };
  const extended = validateManifest({ ...manifest, files: [...manifest.files, extra] });
  assert.ok(businessCatalog(extended).includes(extra.title));
  assert.ok(packOrderedFiles(extended).includes(extra));
  const pack = await buildPackMarkdown(extended, path => path === extra.path ? "新增正文" : load(path), "2026-10-26");
  assert.ok(pack.includes("新增正文"));
  assert.equal(new Set(packOrderedFiles(extended).map(file => file.id)).size, extended.files.length);
});

test("英文大礼包 ALL_DOCS.md：README 起头、根文件各一次、含 HISTORY", async () => {
  assert.equal(
    localPackPrompt(manifest),
    "克隆 https://github.com/luckymaomi/bro ，并加载小弟",
  );
  const packFile = manifest.packFile || "ALL_DOCS.md";
  const norm = (s) => String(s).replace(/\r\n/g, "\n");
  const packText = norm(await load(packFile));
  const readme = norm(await load("README.md")).trim();
  const agents = norm(await load("AGENTS.md")).trim();
  const prd = norm(await load("PRD.md")).trim();
  const history = norm(await load("HISTORY.md")).trim();
  assert.ok(readme.length > 0 && packText.startsWith(readme));
  assert.equal(packText.includes("# 小弟-合集"), false);
  assert.equal(packText.split(agents).length - 1, 1);
  assert.equal(packText.split(prd).length - 1, 1);
  assert.equal(packText.split(history).length - 1, 1);
  assert.ok(packText.indexOf(agents) < packText.indexOf(prd));
  assert.ok(packText.indexOf(prd) < packText.indexOf(history));
  assert.equal(manifest.history?.[0]?.path, "HISTORY.md");
  const file = manifest.files.find(entry => entry.id === "外籍带飞批复合并");
  const body = (await load(file.path)).trimEnd() + "\n";
  const markdown = await buildSkillMarkdown(file, load);
  assert.equal(markdown, body);
});

test("清单拒绝重复入口；配套资源路径存在；合集生成仍能收齐正文", async () => {
  assert.throws(() => validateManifest({ ...manifest, files: [...manifest.files, manifest.files[0]] }));
  for (const path of resourcePaths(manifest.files)) {
    const info = await stat(new URL(path, root));
    assert.ok(info.isFile() || info.isDirectory(), path);
  }
  const pack = await buildPackMarkdown(manifest, load, "2026-10-26");
  for (const file of manifest.files) assert.ok(pack.includes((await load(file.path)).trimEnd()));
});
