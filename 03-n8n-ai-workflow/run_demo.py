"""Run the demo locally against the stand-in services.

  python run_demo.py prepare workflow/inbox-triage.json demo-local.json
      Copies the workflow and points its Config node at the stand-in on 127.0.0.1:8787
      (and turns off Google sign-in on the Sheets node, since the stand-in needs none).

  python run_demo.py send sample_data/emails.json http://localhost:5678/webhook/inbox-triage
      Posts each sample email to the workflow's webhook, one at a time.

See README.md for the full sequence.
"""
import json, sys, time, urllib.request

STAND_IN = "http://127.0.0.1:8787"


def prepare(src, dst):
    wf = json.load(open(src))
    for n in wf["nodes"]:
        if n["name"] == "Config":
            for a in n["parameters"]["assignments"]["assignments"]:
                a["value"] = {"ai_base_url": STAND_IN, "sheets_base_url": STAND_IN, "sheet_id": "demo-sheet",
                              "slack_webhook_url": STAND_IN + "/slack/webhook"}.get(a["name"], a["value"])
        if n["name"] == "Append to Google Sheet":
            n["parameters"]["authentication"] = "none"
            n["parameters"].pop("nodeCredentialType", None)
    wf["name"] += " (local demo)"
    json.dump(wf, open(dst, "w"), indent=2, ensure_ascii=False)
    print("wrote", dst)


def send(emails_path, url):
    for e in json.load(open(emails_path)):
        req = urllib.request.Request(url, data=json.dumps(e).encode(), headers={"Content-Type": "application/json"})
        with urllib.request.urlopen(req, timeout=30) as r:
            print(e["id"], r.status, r.read().decode()[:80])
        time.sleep(1.5)


if __name__ == "__main__":
    {"prepare": prepare, "send": send}[sys.argv[1]](*sys.argv[2:])
