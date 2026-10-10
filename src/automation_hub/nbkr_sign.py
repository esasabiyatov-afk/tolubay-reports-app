"""Цифровая подпись отчётов для Нацбанка — такая же, как ставит Excel («Добавить цифровую подпись»).

Формат снят с настоящего подписанного отчёта (R01…D09102026): подпись пакета OOXML (XML-DSig + XAdES),
RSA-SHA256, тип «Создал и утвердил данный документ», цель «Защита». Содержимое книги не меняется:
добавляются только _xmlsignatures/* и ссылки на них. Хеши объектов Excel считает exclusive c14n,
SignedProperties — inclusive c14n (проверено пересчётом на образце). Канонический вид пишем сами —
без lxml (его нет в серверной сборке).

Ключ — только на флешке (eToken/JaCarta) на ПК подписи: подписывает nbkr_sign.ps1 через Windows,
пароль флешки вводит человек в окне драйвера; приложение его не видит.
"""
from __future__ import annotations

import base64
import hashlib
import json
import re
import subprocess
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from xml.sax.saxutils import escape

DS = "http://www.w3.org/2000/09/xmldsig#"
XD = "http://uri.etsi.org/01903/v1.3.2#"
MDSSI = "http://schemas.openxmlformats.org/package/2006/digital-signature"
PKG_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
C14N = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315"
SHA256 = "http://www.w3.org/2001/04/xmlenc#sha256"
REL_TRANSFORM = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform"
ORIGIN_REL = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin"
SIGNATURE_REL = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature"
ORIGIN_CT = "application/vnd.openxmlformats-package.digital-signature-origin"
SIG_CT = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"
COMMITMENT = "Создал и утвердил данный документ"
PURPOSE = "Защита"
CERT_NAME = "BNK116001Rep1"
SCRIPT = Path(__file__).with_name("nbkr_sign.ps1")
# Части, которые Excel не подписывает (свойства документа и сам список типов)
UNSIGNED = {"[Content_Types].xml", "docProps/core.xml", "docProps/app.xml", "docProps/custom.xml"}
# Связи, которые Excel не включает в подпись
UNSIGNED_REL_TYPES = ("core-properties", "extended-properties", "custom-properties", "digital-signature", "thumbnail")


def _b64(data: bytes) -> str:
    return base64.b64encode(data).decode()


def _digest(data: bytes) -> str:
    return _b64(hashlib.sha256(data).digest())


def _attr(value: str) -> str:
    return escape(value, {'"': "&quot;", "\t": "&#x9;", "\n": "&#xA;", "\r": "&#xD;"})


def _text(value: str) -> str:
    return escape(value).replace("\r", "&#xD;")


def _rel_items(data: bytes) -> list[dict]:
    items = []
    for tag in re.findall(rb"<(?:\w+:)?Relationship\s[^>]*>", data):
        attrs = dict(re.findall(r'(\w+)\s*=\s*"([^"]*)"', tag.decode("utf-8")))
        items.append({k: v.replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
                      for k, v in attrs.items()})
    return items


def _rels_canonical(data: bytes, ids: list[str]) -> bytes:
    """RelationshipTransform + c14n (ECMA-376 ч.2): выбранные связи по Id, TargetMode по умолчанию Internal."""
    keep = sorted((r for r in _rel_items(data) if r.get("Id") in ids), key=lambda r: r["Id"])
    out = f'<Relationships xmlns="{PKG_RELS}">'
    for r in keep:
        out += (f'<Relationship Id="{_attr(r["Id"])}" Target="{_attr(r["Target"])}" '
                f'TargetMode="{_attr(r.get("TargetMode") or "Internal")}" Type="{_attr(r["Type"])}"></Relationship>')
    return (out + "</Relationships>").encode("utf-8")


def _content_types(data: bytes) -> tuple[dict, dict]:
    text = data.decode("utf-8-sig")
    defaults = {m[0].lower(): m[1] for m in re.findall(r'<Default\s+Extension="([^"]+)"\s+ContentType="([^"]+)"', text)}
    overrides = {m[0]: m[1] for m in re.findall(r'<Override\s+PartName="([^"]+)"\s+ContentType="([^"]+)"', text)}
    return defaults, overrides


def _content_type(part: str, defaults: dict, overrides: dict) -> str:
    return overrides.get("/" + part) or defaults.get(part.rsplit(".", 1)[-1].lower(), "")


def _rels_source(rels_part: str) -> str:
    folder, name = rels_part.rsplit("_rels/", 1)
    return folder + name[: -len(".rels")]


def is_signed(path: Path) -> bool:
    with zipfile.ZipFile(path) as z:
        return any(n.startswith("_xmlsignatures/") for n in z.namelist())


def _manifest(z: zipfile.ZipFile) -> str:
    defaults, overrides = _content_types(z.read("[Content_Types].xml"))
    refs = []
    for part in sorted(n for n in z.namelist() if not n.endswith("/")):
        if part in UNSIGNED or part.startswith("_xmlsignatures/"):
            continue
        data = z.read(part)
        ctype = _content_type(part, defaults, overrides)
        uri = f"/{part}?ContentType={ctype}"
        if part.endswith(".rels"):
            ids = [r["Id"] for r in _rel_items(data) if not any(t in r.get("Type", "") for t in UNSIGNED_REL_TYPES)]
            if not ids:
                continue
            transforms = "".join(f'<mdssi:RelationshipReference xmlns:mdssi="{MDSSI}" SourceId="{_attr(i)}"></mdssi:RelationshipReference>' for i in ids)
            refs.append(f'<Reference URI="{_attr(uri)}"><Transforms><Transform Algorithm="{REL_TRANSFORM}">{transforms}</Transform>'
                        f'<Transform Algorithm="{C14N}"></Transform></Transforms><DigestMethod Algorithm="{SHA256}"></DigestMethod>'
                        f'<DigestValue>{_digest(_rels_canonical(data, ids))}</DigestValue></Reference>')
        else:
            refs.append(f'<Reference URI="{_attr(uri)}"><DigestMethod Algorithm="{SHA256}"></DigestMethod>'
                        f'<DigestValue>{_digest(data)}</DigestValue></Reference>')
    return "<Manifest>" + "".join(refs) + "</Manifest>"


def _objects(z: zipfile.ZipFile, cert: dict, when: str) -> dict:
    """Три объекта подписи: (вид в файле, канонический вид для хеша)."""
    xmlns = f' xmlns="{DS}"'
    package = (f'<Object@NS@ Id="idPackageObject">{_manifest(z)}<SignatureProperties>'
               f'<SignatureProperty Id="idSignatureTime" Target="#idPackageSignature">'
               f'<mdssi:SignatureTime xmlns:mdssi="{MDSSI}"><mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format>'
               f'<mdssi:Value>{when}</mdssi:Value></mdssi:SignatureTime></SignatureProperty></SignatureProperties></Object>')
    office = (f'<Object@NS@ Id="idOfficeObject"><SignatureProperties><SignatureProperty Id="idOfficeV1Details" Target="#idPackageSignature">'
              f'<SignatureInfoV1 xmlns="http://schemas.microsoft.com/office/2006/digsig"><SetupID></SetupID><SignatureText></SignatureText>'
              f'<SignatureImage></SignatureImage><SignatureComments>{_text(PURPOSE)}</SignatureComments><WindowsVersion>10.0</WindowsVersion>'
              f'<OfficeVersion>16.0</OfficeVersion><ApplicationVersion>16.0</ApplicationVersion><Monitors>1</Monitors>'
              f'<HorizontalResolution>1920</HorizontalResolution><VerticalResolution>1080</VerticalResolution><ColorDepth>32</ColorDepth>'
              f'<SignatureProviderId>{{00000000-0000-0000-0000-000000000000}}</SignatureProviderId><SignatureProviderUrl></SignatureProviderUrl>'
              f'<SignatureProviderDetails>9</SignatureProviderDetails><SignatureType>1</SignatureType></SignatureInfoV1>'
              f'</SignatureProperty></SignatureProperties></Object>')
    signed_props = (f'<xd:SignedProperties@NS@ Id="idSignedProperties"><xd:SignedSignatureProperties><xd:SigningTime>{when}</xd:SigningTime>'
                    f'<xd:SigningCertificate><xd:Cert><xd:CertDigest><DigestMethod Algorithm="{SHA256}"></DigestMethod>'
                    f'<DigestValue>{_digest(base64.b64decode(cert["cert"]))}</DigestValue></xd:CertDigest><xd:IssuerSerial>'
                    f'<X509IssuerName>{_text(cert["issuer"])}</X509IssuerName><X509SerialNumber>{int(cert["serial"], 16)}</X509SerialNumber>'
                    f'</xd:IssuerSerial></xd:Cert></xd:SigningCertificate><xd:SignaturePolicyIdentifier><xd:SignaturePolicyImplied>'
                    f'</xd:SignaturePolicyImplied></xd:SignaturePolicyIdentifier></xd:SignedSignatureProperties><xd:SignedDataObjectProperties>'
                    f'<xd:CommitmentTypeIndication><xd:CommitmentTypeId><xd:Identifier>http://uri.etsi.org/01903/v1.2.2#ProofOfOrigin</xd:Identifier>'
                    f'<xd:Description>{_text(COMMITMENT)}</xd:Description></xd:CommitmentTypeId><xd:AllSignedDataObjects></xd:AllSignedDataObjects>'
                    f'<xd:CommitmentTypeQualifiers><xd:CommitmentTypeQualifier>{_text(PURPOSE)}</xd:CommitmentTypeQualifier>'
                    f'</xd:CommitmentTypeQualifiers></xd:CommitmentTypeIndication></xd:SignedDataObjectProperties></xd:SignedProperties>')
    chain = "".join(f"<xd:EncapsulatedX509Certificate>{c}</xd:EncapsulatedX509Certificate>" for c in cert.get("chain", []))
    unsigned = f"<xd:UnsignedProperties><xd:UnsignedSignatureProperties><xd:CertificateValues>{chain}</xd:CertificateValues></xd:UnsignedSignatureProperties></xd:UnsignedProperties>" if chain else ""
    xades = f'<Object><xd:QualifyingProperties xmlns:xd="{XD}" Target="#idPackageSignature">{signed_props.replace("@NS@", "")}{unsigned}</xd:QualifyingProperties></Object>'
    return {
        "package": (package.replace("@NS@", ""), package.replace("@NS@", xmlns)),
        "office": (office.replace("@NS@", ""), office.replace("@NS@", xmlns)),
        "signed_props": signed_props.replace("@NS@", f'{xmlns} xmlns:xd="{XD}"'),
        "xades": xades,
    }


def _signed_info(objects: dict, ns: str = "") -> str:
    def ref(kind: str, uri: str, canonical: str, transforms: str = "") -> str:
        return (f'<Reference Type="{kind}" URI="{uri}">{transforms}<DigestMethod Algorithm="{SHA256}"></DigestMethod>'
                f'<DigestValue>{_digest(canonical.encode("utf-8"))}</DigestValue></Reference>')
    return (f'<SignedInfo{ns}><CanonicalizationMethod Algorithm="{C14N}"></CanonicalizationMethod>'
            f'<SignatureMethod Algorithm="http://www.w3.org/2001/04/xmldsig-more#rsa-sha256"></SignatureMethod>'
            + ref(DS + "Object", "#idPackageObject", objects["package"][1])
            + ref(DS + "Object", "#idOfficeObject", objects["office"][1])
            + ref("http://uri.etsi.org/01903#SignedProperties", "#idSignedProperties", objects["signed_props"],
                  f'<Transforms><Transform Algorithm="{C14N}"></Transform></Transforms>')
            + "</SignedInfo>")


def prepare(path: Path, cert: dict, when: str | None = None) -> dict:
    """Всё для подписи одного файла; to_sign — байты, которые подписывает ключ флешки."""
    when = when or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    with zipfile.ZipFile(path) as z:
        objects = _objects(z, cert, when)
    return {"objects": objects, "signed_info": _signed_info(objects),
            "to_sign": _signed_info(objects, f' xmlns="{DS}"').encode("utf-8")}


def signature_xml(prepared: dict, signature: str, cert: dict) -> bytes:
    o = prepared["objects"]
    return ('<?xml version="1.0" encoding="UTF-8"?>'
            f'<Signature xmlns="{DS}" Id="idPackageSignature">{prepared["signed_info"]}<SignatureValue>{signature}</SignatureValue>'
            f'<KeyInfo><X509Data><X509Certificate>{cert["cert"]}</X509Certificate></X509Data></KeyInfo>'
            f'{o["package"][0]}{o["office"][0]}{o["xades"]}</Signature>').encode("utf-8")


def _add_signature_parts(content_types: bytes, root_rels: bytes) -> tuple[bytes, bytes]:
    ct = content_types.decode("utf-8-sig")
    if 'Extension="sigs"' not in ct:
        ct = ct.replace("</Types>", f'<Default Extension="sigs" ContentType="{ORIGIN_CT}"/></Types>')
    ct = ct.replace("</Types>", f'<Override PartName="/_xmlsignatures/sig1.xml" ContentType="{SIG_CT}"/></Types>')
    rels = root_rels.decode("utf-8-sig")
    used = {r["Id"] for r in _rel_items(root_rels)}
    rid = next(f"rId{i}" for i in range(1, 1000) if f"rId{i}" not in used)
    rels = rels.replace("</Relationships>", f'<Relationship Id="{rid}" Type="{ORIGIN_REL}" Target="_xmlsignatures/origin.sigs"/></Relationships>')
    return ct.encode("utf-8"), rels.encode("utf-8")


def write_signed(source: Path, target: Path, prepared: dict, signature: str, cert: dict) -> None:
    """Копия книги + подпись. Части книги переносятся байт в байт; пишем во временный файл и подменяем."""
    tmp = target.with_name(target.name + ".tmp")
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        content_types, root_rels = _add_signature_parts(src.read("[Content_Types].xml"), src.read("_rels/.rels"))
        for info in src.infolist():
            data = content_types if info.filename == "[Content_Types].xml" else root_rels if info.filename == "_rels/.rels" else src.read(info)
            dst.writestr(info.filename, data)
        dst.writestr("_xmlsignatures/origin.sigs", b"")
        dst.writestr("_xmlsignatures/sig1.xml", signature_xml(prepared, signature, cert))
        dst.writestr("_xmlsignatures/_rels/origin.sigs.rels",
                     f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="{PKG_RELS}">'
                     f'<Relationship Id="rId1" Type="{SIGNATURE_REL}" Target="sig1.xml"/></Relationships>'.encode("utf-8"))
    tmp.replace(target)


def _run_ps(work: Path, request: dict, pfx: str = "") -> dict:
    req, out = work / "nbkr-request.json", work / "nbkr-answer.json"
    req.write_text(json.dumps(request), encoding="utf-8")
    out.unlink(missing_ok=True)
    args = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(SCRIPT), "-Request", str(req), "-Answer", str(out)]
    if pfx:
        args += ["-Pfx", pfx]
    try:
        proc = subprocess.run(args, capture_output=True, text=True, timeout=600, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if not out.exists():
            raise RuntimeError((proc.stderr or proc.stdout or "подпись не выполнена").strip()[-500:])
        answer = json.loads(out.read_text(encoding="utf-8-sig"))
    finally:
        req.unlink(missing_ok=True)
        out.unlink(missing_ok=True)
    if answer.get("error"):
        raise RuntimeError(answer["error"])
    return answer


def has_signing_cert(work: Path, cert_name: str = CERT_NAME) -> bool:
    """Есть ли здесь сертификат флешки с ключом (как ищет подпись; пароль не нужен)."""
    try:
        _run_ps(work, {"mode": "cert", "name": cert_name})
        return True
    except Exception:  # noqa: BLE001 — нет сертификата/флешки
        return False


def sign_files(files: list[Path], out_dir: Path, work: Path, *, cert_name: str = CERT_NAME, pfx: str = "") -> list[dict]:
    """Подписать отчёты: копии с тем же именем в out_dir. Пароль флешки спрашивает драйвер — один раз на все файлы."""
    out_dir.mkdir(parents=True, exist_ok=True)
    results, todo = [], []
    for f in files:
        if is_signed(f):
            results.append({"file": f.name, "error": "уже подписан"})
        else:
            todo.append(f)
    if not todo:
        return results
    cert = _run_ps(work, {"mode": "cert", "name": cert_name}, pfx)
    prepared = [prepare(f, cert) for f in todo]
    answer = _run_ps(work, {"mode": "sign", "name": cert_name, "data": [_b64(p["to_sign"]) for p in prepared]}, pfx)
    for f, p, sig in zip(todo, prepared, answer["signatures"]):
        try:
            target = out_dir / f.name
            write_signed(f, target, p, sig, cert)
            results.append({"file": f.name, "ok": True, "path": str(target)})
        except Exception as exc:  # один файл не должен ронять остальные
            results.append({"file": f.name, "error": str(exc)})
    return results
