"""Remote-control security contract: this repo's redirect, replay and ticket behaviour.

This repo is a set of scripts the owner runs on their own machine. It starts no HTTP server, no
webhook intake and no WebSocket server, so none of the three controls has a surface to exercise;
each is exempted below with the reason, which the security ratchet reads. Contract:
docs/ratchets/safety/security-ratchet.md ("Safe remote control"); the checks: fleet_ratchets.security_contract.

The reasons stay true only while no listener exists. A change that adds one (a FastAPI or Flask
app, an `http.server` handler, a WebSocket server) replaces the matching exemption with a call to
the check, as `test_security_contract.py.template` shows.
"""

# security-contract-exempt: redirect: no request names a URL for this repo to fetch; its scripts fetch only the owner's own Notion links and fixed API hosts when the owner runs them, and no listener a third party can reach starts one
# security-contract-exempt: replay: the repo serves no webhook route; nothing receives a signed delivery
# security-contract-exempt: ticket: the repo serves no WebSocket; its only socket is the client connection to the owner's local Chrome debugging port, which issues no ticket
