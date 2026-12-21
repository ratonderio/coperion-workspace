#!/usr/bin/env python3
"""Windchill document check-out / replace content / check-in over OData (DocMgmt v7).

Verified live on 2026-12-21 against a real document (see windchill/usage-in-ww-tools.md).
The steps ran as: status, checkout, upload (failed: primary already exists), delprimary,
upload, checkin keep, checkin final. `delprimary` ran as a tiny separate helper; it is folded
in here unchanged in behaviour but this combined file was not re-run end to end.

Credentials: read in-process from a netrc-format file (path in env WINDCHILL_NETRC) and never
printed. Windchill is only reachable from the company network, so run this on a company PC.

  python wc_doc_checkout_checkin.py status   <doc_oid>
  python wc_doc_checkout_checkin.py checkout <doc_oid>
  python wc_doc_checkout_checkin.py delprimary            # working copy only; needed to REPLACE a file
  python wc_doc_checkout_checkin.py upload   <local_file>
  python wc_doc_checkout_checkin.py checkin  keep|final "<note>"
  python wc_doc_checkout_checkin.py undo                  # UndoCheckOut: discard the working copy

State (the working copy OID, which differs from the checked-in OID) is kept in wc_state.json.
After `checkin keep` the server returns a NEW working copy OID; this script stores it.
"""
import base64
import http.cookiejar
import json
import mimetypes
import netrc
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
import uuid

HOST = "windchill.fcpm.biz"
ROOT = "https://%s/Windchill/servlet/odata" % HOST
DOC = ROOT + "/v7/DocMgmt"   # versions per domain are listed in windchill/odata.json
PTC = ROOT + "/v5/PTC"
NETRC = os.environ["WINDCHILL_NETRC"]
STATE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "wc_state.json")

_login, _acct, _pw = netrc.netrc(NETRC).authenticators(HOST)
AUTH = "Basic " + base64.b64encode(("%s:%s" % (_login, _pw)).encode()).decode()
del _login, _acct, _pw
opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(http.cookiejar.CookieJar()))


def call(method, url, body=None, headers=None, expect=(200, 201, 204), show=True):
    h = {"Authorization": AUTH, "Accept": "application/json"}
    if urllib.parse.urlsplit(url).hostname != HOST:
        del h["Authorization"]  # never send credentials to another host
    h.update(headers or {})
    try:
        resp = opener.open(urllib.request.Request(url, data=body, method=method, headers=h), timeout=120)
        status, raw = resp.status, resp.read()
    except urllib.error.HTTPError as e:
        status, raw = e.code, e.read()
    text = raw.decode("utf-8", "replace")
    if show:
        print("%s %s -> HTTP %s" % (method, url.split("?")[0], status))
    if status not in expect:
        print("UNEXPECTED STATUS. Body (first 2000 chars):\n" + text[:2000])
        sys.exit(2)
    return json.loads(text) if text.strip().startswith(("{", "[")) else text


def nonce():
    # CSRF token is bound to the HTTP session (cookie jar above); send it on every write.
    d = call("GET", PTC + "/GetCSRFToken()", show=False)
    return {d["NonceKey"]: d["NonceValue"]}


def post_json(url, payload):
    return call("POST", url, json.dumps(payload).encode(), dict({"Content-Type": "application/json"}, **nonce()))


def load_state():
    return json.load(open(STATE)) if os.path.exists(STATE) else {}


def save_state(s):
    json.dump(s, open(STATE, "w"), indent=1)


def doc_url(oid):
    return "%s/Documents('%s')" % (DOC, oid)


def main():
    cmd = sys.argv[1]
    if cmd == "status":
        sel = "Name,Number,Version,State,CheckoutState,CheckOutStatus,Latest,ModifiedBy"
        d = call("GET", doc_url(sys.argv[2]) + "?$select=" + sel, show=False)
        for k in ("ID", "Name", "Number", "Version", "CheckoutState", "Latest", "ModifiedBy"):
            print("  %-14s %s" % (k, d.get(k)))
        print("  %-14s %s" % ("State", (d.get("State") or {}).get("Display")))
    elif cmd == "checkout":
        d = post_json(doc_url(sys.argv[2]) + "/PTC.DocMgmt.CheckOut", {"CheckOutNote": "API check-out"})
        save_state({"master_id": sys.argv[2], "working_id": d["ID"]})
        print("Working copy OID:", d["ID"], "|", d.get("CheckoutState"), "|", d.get("Version"))
    elif cmd == "delprimary":
        wid = load_state()["working_id"]
        call("DELETE", doc_url(wid) + "/PrimaryContent", None, nonce(), expect=(200, 204))
        print("Primary content of working copy removed (the checked-in iteration is untouched).")
    elif cmd == "upload":
        wid, path = load_state()["working_id"], sys.argv[2]
        data, fname = open(path, "rb").read(), os.path.basename(path)
        mime = ("application/vnd.ms-excel.sheet.macroenabled.12" if fname.lower().endswith(".xlsm")
                else mimetypes.guess_type(fname)[0] or "application/octet-stream")
        # Stage 1: reserve a cache slot. Returns StreamIds, FileNames, MasterUrl, ReplicaUrl.
        s1 = post_json(doc_url(wid) + "/PTC.DocMgmt.UploadStage1Action", {"NoOfFiles": 1})["value"][0]
        sid, fn_slot = s1["StreamIds"][0], s1["FileNames"][0]
        # Stage 2: multipart POST of the bytes to ReplicaUrl. Part ORDER matters.
        b = "----wcboundary" + uuid.uuid4().hex
        def field(n, v):
            return ('--%s\r\nContent-Disposition: form-data; name="%s"\r\n\r\n%s\r\n' % (b, n, v)).encode()
        body = (field("Master_URL", s1["MasterUrl"])
                + field("CacheDescriptor_array", "%s:%s:%s;" % (sid, fn_slot, sid))
                + ('--%s\r\nContent-Disposition: form-data; name="%s"; filename="%s"\r\nContent-Type: %s\r\n\r\n'
                   % (b, sid, fname, mime)).encode() + data + ("\r\n--%s--\r\n" % b).encode())
        ci = call("POST", s1["ReplicaUrl"], body, {"Content-Type": "multipart/form-data; boundary=" + b})["contentInfos"][0]
        print("  uploaded %s bytes (local %d)" % (ci["fileSize"], len(data)))
        # Stage 3: attach it. Fails with 400 "Can not add more than one primary content" if one exists.
        post_json(doc_url(wid) + "/PTC.DocMgmt.UploadStage3Action", {"ContentInfo": [{
            "StreamId": ci["streamId"], "EncodedInfo": ci["encodedInfo"], "FileName": fname,
            "PrimaryContent": True, "MimeType": mime, "FileSize": ci["fileSize"]}]})
        print("  attached as primary content")
    elif cmd == "checkin":
        st, keep = load_state(), sys.argv[2] == "keep"
        d = post_json(doc_url(st["working_id"]) + "/PTC.DocMgmt.CheckIn", {
            "CheckInNote": sys.argv[3] if len(sys.argv) > 3 else "API check-in", "KeepCheckedOut": keep})
        print("Returned OID:", d["ID"], "|", d.get("CheckoutState"), "|", d.get("Version"))
        if keep:  # server issues a new working copy OID; use it for the next step
            st["working_id"] = d["ID"]
            save_state(st)
    elif cmd == "undo":
        d = post_json(doc_url(load_state()["working_id"]) + "/PTC.DocMgmt.UndoCheckOut", {})
        print("Undone:", d["ID"], "|", d.get("CheckoutState"), "|", d.get("Version"))
    else:
        sys.exit("unknown command")


if __name__ == "__main__":
    main()
