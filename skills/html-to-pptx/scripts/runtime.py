"""Select a local runtime. Never install software or mutate a host environment."""
from pathlib import Path
import os, sys, shutil, importlib.util, subprocess, json, hashlib, platform

HERE = Path(__file__).resolve().parent
RT = Path(os.getenv("HTML_PPTX_RUNTIME") or Path.home()/".cache/codex-runtimes/codex-primary-runtime/dependencies")
def executable(value, *candidates):
    for v in [value, *candidates]:
        if v and (s := shutil.which(str(v))):
            return str(Path(s).absolute())
    return None
def preferred_python():
    return executable(os.getenv("RUNTIME_PYTHON"),RT/"python/bin/python3",sys.executable)
def bootstrap():
    target=preferred_python()
    if os.path.realpath(sys.executable)!=os.path.realpath(target) and not os.getenv("HTML_PPTX_REEXEC"):
        env=os.environ.copy();env["HTML_PPTX_REEXEC"]="1"
        os.execve(target,[target,"-B",str(Path(sys.argv[0]).resolve()),*sys.argv[1:]],env)
    sys.dont_write_bytecode=True
    if not __debug__:raise SystemExit("Do not run with -O or PYTHONOPTIMIZE.")
def node():
    n=executable(os.getenv("RUNTIME_NODE"),RT/"node/bin/node","node")
    if not n:raise ValueError("Set RUNTIME_NODE to the installed Node executable.")
    return n
def modules():
    return Path(os.getenv("RUNTIME_NODE_MODULES") or RT/"node/node_modules").resolve()
def env():
    e=os.environ.copy()
    paths=[str(modules()),e.get("NODE_PATH","")]
    e.update(NODE_PATH=os.pathsep.join([p for p in paths if p]),PYTHONDONTWRITEBYTECODE="1",
             RUNTIME_NODE_MODULES=str(modules()),RUNTIME_PYTHON=sys.executable)
    return e
def browser_env():
    e=env()
    if e.get("PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH"):
        p=Path(e["PLAYWRIGHT_CHROMIUM_EXECUTABLE_PATH"])
        if not p.is_file():raise ValueError(f"Browser not found: {p}")
    return e
def resolve_tool(name):
    return executable(os.environ.get(name.upper()),Path(os.getenv('RUNTIME_BIN_DIR') or RT/"bin")/"override"/name,RT/"bin"/name,name)
def write_json(path,data):
    Path(path).write_text(json.dumps(data,ensure_ascii=False,indent=2,allow_nan=False)+"\n",encoding="utf-8")
def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8'))
def digest(inp):
    if isinstance(inp,bytes):return hashlib.sha256(inp).hexdigest()
    h=hashlib.sha256()
    with Path(inp).open("rb") as f:
        for b in iter(lambda:f.read(1<<20),b""):h.update(b)
    return h.hexdigest()
def folder(out):
    path=Path(out).expanduser().resolve()
    path.mkdir(mode=0o700,parents=True,exist_ok=False)
    return path
def child(path,rel):
    root=Path(path).resolve()
    target=(root/rel).resolve()
    if not target.is_relative_to(root) or target==root:raise ValueError(f"Outside root: {rel}")
    return target
def doctor():
    result={"python":sys.executable,"pythonVersion":platform.python_version(),
            "available":{m:bool(importlib.util.find_spec(m)) for m in ("lxml","openpyxl","PIL","xlsxwriter","numpy")},
            "utilities":{m:resolve_tool(m) for m in ("pdftoppm","pdfinfo","soffice","dotnet")}}
    try:
        result["node"]=node()
        result['nodePackages']=json.loads(subprocess.check_output([node(),str(HERE/'browser.cjs')],env=browser_env(),text=True))
    except Exception as ex:result['nodeError']=str(ex)
    result["powerpoint"]={"Mac app found":Path("/Applications/Microsoft PowerPoint.app").exists(),"actualRender":"requires user-authorized local desktop export"}
    print(json.dumps(result,ensure_ascii=False,indent=2))
    return 0 if all(result["available"].values()) and all(result.get("nodePackages",{}).get(k) for k in ("chromium","artifact","playwright")) else 1

