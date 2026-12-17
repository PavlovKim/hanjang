# 한장 에디터 / 한장 뷰어 묶음 준비: python3 variant.py <editor|viewer> <묶을 extension 폴더> <vsixmanifest 출력>
# 뷰어는 같은 코드에 package.json 만 바꾼다 — 이름·명령/보기 앞머리(hanjangViewer)·새 문서·AI 빼기.
# 확장(extension.js)은 package.json 이름이 hanjang-viewer 이면 보기 전용으로 연다.
import json, os, shutil, sys
from xml.sax.saxutils import escape

kind, ext, manifest = sys.argv[1], sys.argv[2], sys.argv[3]
pj = os.path.join(ext, "package.json")
d = json.load(open(pj, encoding="utf-8"))

if kind == "viewer":
    d["name"] = "hanjang-viewer"
    d["displayName"] = "한장 뷰어 Hanjang Viewer — HWP·DOCX·XLSX·PPTX·PDF"
    d["description"] = ("HWP·HWPX(한글), DOCX, XLSX, PPTX, PDF, 옛 DOC·PPT, ODT·ODP·ODS, CSV, Markdown 을 VS Code 안에서 인터넷 없이 원래 모양대로 봅니다(보기 전용, 다크 모드 지원). "
                        "Offline read-only viewer for Hangul (HWP/HWPX), Word, Excel and PowerPoint files — also over Remote-SSH.")
    d["keywords"] = [k for k in d.get("keywords", []) if k != "document editor"] + ["document viewer", "viewer"]
    c = d["contributes"]
    DROP_CMD = {"hanjang.newDocument", "hanjang.aiMake", "hanjang.ai.setup", "hanjang.ai.pickModel", "hanjang.ai.disconnect", "hanjang.ai.refresh"}
    DROP_VIEW = {"hanjang.new", "hanjang.ai"}
    c["commands"] = [x for x in c["commands"] if x["command"] not in DROP_CMD]
    c.pop("keybindings", None)
    for where, items in list(c["menus"].items()):
        items = [x for x in items if x.get("command") not in DROP_CMD and not any(v in x.get("when", "") for v in ("view == hanjang.ai", "view == hanjang.new"))]
        if items: c["menus"][where] = items
        else: c["menus"].pop(where)
    # 「문서 열기」 단추는 에디터에선 새 문서 칸 위에 있다 → 뷰어는 최근 문서 칸 위에
    c["menus"].setdefault("view/title", []).insert(0, {"command": "hanjang.openFile", "when": "view == hanjang.recent", "group": "navigation@0"})
    c["views"] = {k: [v for v in vs if v["id"] not in DROP_VIEW] for k, vs in c["views"].items()}
    c["customEditors"][0]["displayName"] = "한장 뷰어"
    c["viewsContainers"]["activitybar"][0]["title"] = "한장 뷰어"
    for t in c.get("iconThemes", []):
        t["id"], t["label"] = "hanjang-viewer-icons", "한장 아이콘 (뷰어)"
    # 에디터와 같이 깔려도 부딪히지 않게 명령·보기·편집기 이름 앞머리를 바꾼다
    s = json.dumps(c, ensure_ascii=False).replace('"hanjang.', '"hanjangViewer.').replace("== hanjang.", "== hanjangViewer.").replace("'hanjang.", "'hanjangViewer.")
    s = s.replace('"hanjangViewer.editor"', '"hanjangViewer.viewer"').replace("hanjangViewer.editor", "hanjangViewer.viewer")
    s = s.replace('"id": "hanjang",', '"id": "hanjangViewer",').replace('"hanjang": [', '"hanjangViewer": [')
    d["contributes"] = json.loads(s)
    # 뷰어에 필요 없는 것: AI(확장 쪽·웹뷰 창·SDK) · 새 문서 틀
    for f in ["ai.js", "lib/anthropic.js", "media/lib/fxai.js", "media/licenses/anthropic-sdk-LICENSE.txt"]:
        p = os.path.join(ext, f)
        if os.path.exists(p): os.remove(p)
    shutil.rmtree(os.path.join(ext, "media", "templates"), ignore_errors=True)
    try: os.rmdir(os.path.join(ext, "lib"))
    except OSError: pass
    rd = os.path.join(ext, "README.viewer.md")
    if os.path.exists(rd): shutil.move(rd, os.path.join(ext, "README.md"))
else:
    rd = os.path.join(ext, "README.viewer.md")
    if os.path.exists(rd): os.remove(rd)

json.dump(d, open(pj, "w", encoding="utf-8"), ensure_ascii=False, indent=2)

tags = ",".join(d.get("keywords", []))
open(manifest, "w", encoding="utf-8").write(f'''<?xml version="1.0" encoding="utf-8"?>
<PackageManifest Version="2.0.0" xmlns="http://schemas.microsoft.com/developer/vsx-schema/2011">
  <Metadata>
    <Identity Language="en-US" Id="{d["name"]}" Version="{d["version"]}" Publisher="{d["publisher"]}" />
    <DisplayName>{escape(d["displayName"])}</DisplayName>
    <Description xml:space="preserve">{escape(d["description"])}</Description>
    <Tags>{escape(tags)}</Tags>
    <Categories>{escape(",".join(d.get("categories", [])))}</Categories>
    <Properties>
{f'      <Property Id="Microsoft.VisualStudio.Services.Branding.Color" Value="{d["galleryBanner"]["color"]}" />\n      <Property Id="Microsoft.VisualStudio.Services.Branding.Theme" Value="{d["galleryBanner"]["theme"]}" />\n' if d.get("galleryBanner") else ""}      <Property Id="Microsoft.VisualStudio.Code.Engine" Value="{d["engines"]["vscode"]}" />
      <Property Id="Microsoft.VisualStudio.Code.ExtensionKind" Value="workspace" />
      <Property Id="Microsoft.VisualStudio.Services.Links.Source" Value="{d["repository"]["url"]}" />
      <Property Id="Microsoft.VisualStudio.Services.Links.Getstarted" Value="{d["repository"]["url"]}" />
      <Property Id="Microsoft.VisualStudio.Services.Links.GitHub" Value="{d["repository"]["url"]}" />
      <Property Id="Microsoft.VisualStudio.Services.Links.Support" Value="{d["bugs"]["url"]}" />
      <Property Id="Microsoft.VisualStudio.Services.Links.Learn" Value="{d["homepage"]}" />{f'\n      <Property Id="Microsoft.VisualStudio.Code.SponsorLink" Value="{escape(d["sponsor"]["url"])}" />' if d.get("sponsor") else ""}
    </Properties>
    <License>extension/LICENSE.txt</License>{f'\n    <Icon>extension/{d["icon"]}</Icon>' if d.get("icon") else ""}
  </Metadata>
  <Installation><InstallationTarget Id="Microsoft.VisualStudio.Code"/></Installation>
  <Dependencies/>
  <Assets>
    <Asset Type="Microsoft.VisualStudio.Code.Manifest" Path="extension/package.json" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.Details" Path="extension/README.md" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.License" Path="extension/LICENSE.txt" Addressable="true" />
    <Asset Type="Microsoft.VisualStudio.Services.Content.Changelog" Path="extension/CHANGELOG.md" Addressable="true" />{f'\n    <Asset Type="Microsoft.VisualStudio.Services.Icons.Default" Path="extension/{d["icon"]}" Addressable="true" />' if d.get("icon") else ""}
  </Assets>
</PackageManifest>
''')
print(f"{kind}: {d['name']} {d['version']} 명령 {len(d['contributes']['commands'])}개")
