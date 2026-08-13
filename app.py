import os

from flask import Flask, render_template

import config
from api.convert import convert_bp
from api.merge import merge_bp
from api.replace import replace_bp
from api.split import split_bp

app = Flask(__name__)
app.config.from_object(config)

os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
os.makedirs(app.config["OUTPUT_FOLDER"], exist_ok=True)

app.register_blueprint(convert_bp)
app.register_blueprint(merge_bp)
app.register_blueprint(replace_bp)
app.register_blueprint(split_bp)


@app.route("/")
def index():
    return render_template("index.html")


if __name__ == "__main__":
    app.run(debug=True)