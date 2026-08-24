# Hero PO Amendment Tracker — Online Version

This is the online version of the offline Flask portal.

## Recommended deployment: Render

1. Put this project in a GitHub repository.
2. In Render, create **New → Web Service** and connect the repository.
3. Build command:
   `pip install -r requirements.txt`
4. Start command:
   `gunicorn --workers 1 --threads 4 --timeout 3600 app:app`
5. Set `SECRET_KEY` to a long random value.
6. Deploy.

Render provides an HTTPS `onrender.com` URL. You can later attach a custom domain.

## Railway alternative

Railway can deploy the same Flask project from GitHub. The included Procfile uses Gunicorn.

## Important production note

The current app is a prototype and stores temporary uploads/output files on the server filesystem. Before using real company PO data in production, add authentication and a controlled storage/cleanup policy. Do not expose the portal publicly without access control.

The worker is intentionally configured as a single Gunicorn worker so in-process job progress remains consistent. For higher-volume multi-user production, move job state to Redis/database and use a background queue.
