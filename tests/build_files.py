"""오피스 문서 에이전트 · 빌드 검증 하네스
브라우저 없이 quickjs로 내보내기 코드(docx/pptx/xlsx)를 실행해 실제 파일을 만든다.
"""
import json, os, sys, base64
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "tests" / "out"
OUT.mkdir(parents=True, exist_ok=True)

try:
    import quickjs
except ImportError:
    print("quickjs 없음")
    sys.exit(2)

SHIM = r"""
var globalThis = this;
var window = this;
var console = { log: function(){}, warn: function(){}, error: function(){} };
function URL(u){ this.href=u; var m=/^https?:\/\/([^\/?#]+)/i.exec(u); this.hostname=m?m[1].replace(/^www\./,'') : ''; }
function atob(s){ return s; }
function __unb64(str){
  var ch='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  var map={}; for (var i=0;i<ch.length;i++) map[ch[i]]=i;
  var out=[], buf=0, bits=0;
  for (var k=0;k<str.length;k++){ var c=str[k]; if(c==='=') break; var v=map[c]; if(v===undefined) continue;
    buf=(buf<<6)|v; bits+=6; if(bits>=8){ bits-=8; out.push((buf>>bits)&255); } }
  return new Uint8Array(out);
}
function TextDecoder(label){ this.decode = function(u8){
  var out='', i=0, n=u8.length;
  while(i<n){ var b=u8[i++];
    if(b<0x80) out+=String.fromCharCode(b);
    else if(b<0xE0) out+=String.fromCharCode(((b&31)<<6)|(u8[i++]&63));
    else if(b<0xF0) out+=String.fromCharCode(((b&15)<<12)|((u8[i++]&63)<<6)|(u8[i++]&63));
    else { var cp=((b&7)<<18)|((u8[i++]&63)<<12)|((u8[i++]&63)<<6)|(u8[i++]&63); cp-=0x10000; out+=String.fromCharCode(0xD800+(cp>>10),0xDC00+(cp&1023)); } }
  return out; }; }

function __b64(u8){
  var ch='ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  var out='', n=u8.length;
  for (var i=0;i<n;i+=3){
    var b0=u8[i], has1=i+1<n, b1=has1?u8[i+1]:0, has2=i+2<n, b2=has2?u8[i+2]:0;
    out += ch[b0>>2];
    out += ch[((b0&3)<<4)|(b1>>4)];
    out += has1?ch[((b1&15)<<2)|(b2>>6)]:'=';
    out += has2?ch[b2&63]:'=';
  }
  return out;
}
"""

LOAD = ["tokens.js", "ooxml.js", "charts.js", "model.js", "docx.js", "pptx.js", "xlsx.js", "selfcheck.js"]


def make_ctx():
    ctx = quickjs.Context()
    ctx.eval(SHIM)
    for f in LOAD:
        ctx.eval((ROOT / "assets" / f).read_text(encoding="utf-8"))
    return ctx


def build(ctx, model_json, kind):
    ctx.set("__modelJson", json.dumps(model_json, ensure_ascii=False))
    if kind == "docx":
        code = "__b64(OOXMLDocx.build(DocModel.normalize(JSON.parse(__modelJson), {type:'docx'})))"
    elif kind == "pptx":
        code = "__b64(OOXMLPptx.build(DocModel.normalize(JSON.parse(__modelJson), {type:'pptx'})))"
    else:
        code = "__b64(OOXMLXlsx.build(DocModel.normalize(JSON.parse(__modelJson), {type:'xlsx'})))"
    out = ctx.eval(code)
    return base64.b64decode(out)


def main():
    fixtures = json.loads((ROOT / "tests" / "fixtures.json").read_text(encoding="utf-8"))
    ctx = make_ctx()
    for name, spec in fixtures.items():
        kind = spec["type"]
        data = build(ctx, spec, kind)
        path = OUT / f"{name}.{kind}"
        path.write_bytes(data)
        print(f"{name}.{kind}: {len(data):,} bytes")
        ctx.set("__bytesB64", base64.b64encode(data).decode())
        res = ctx.eval("JSON.stringify(SelfCheck.run(JSON.parse(__modelJson), '%s', __unb64(__bytesB64)))" % kind)
        print("  selfcheck:", res[:400])


if __name__ == "__main__":
    main()
