from flask import Flask
app = Flask(__name__)

@app.route('/')
def hello():
    return '<h1>Сервер работает!</h1><p>Если вы это видите, всё хорошо.</p>'

if __name__ == '__main__':
    app.run(debug=True, port=5000)
