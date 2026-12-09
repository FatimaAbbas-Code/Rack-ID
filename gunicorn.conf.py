# Picked up automatically by `gunicorn app:app` (run from the repo root).
# Importing a 70+ line factory invoice uploads dozens of photos to R2, which
# can take longer than gunicorn's default 30s worker timeout.
timeout = 180

# Image work leaves Python's memory fragmented, so a worker's RAM creeps up
# over a long session (e.g. the photographer uploading thousands of photos).
# Replace the worker with a fresh one every few hundred requests: it finishes
# the request it's on, exits, and a new one is up within a second or two (the
# photo page simply waits for it).
max_requests = 300
max_requests_jitter = 50
