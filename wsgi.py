import os
from flask import Flask, jsonify

app = Flask(__name__)


@app.route("/")
def index():
	return "Extraction PDF (WSGI) — application démarrée.", 200


@app.route("/health")
def health():
	return jsonify({"status": "ok"}), 200


# WSGI entrypoint
application = app

if __name__ == "__main__":
	port = int(os.environ.get("PORT", 8000))
	app.run(host="0.0.0.0", port=port)
