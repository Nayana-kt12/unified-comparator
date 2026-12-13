import webbrowser

from werkzeug.serving import make_server

from web_app import app


HOST = "127.0.0.1"
PORT = 5000


def main():
    server = make_server(HOST, PORT, app, threaded=True)
    url = f"http://{HOST}:{PORT}/"

    if not webbrowser.open_new_tab(url):
        print(f"Could not open a browser automatically. Visit {url}")

    try:
        print(f"Attendance comparison is running at {url}")
        print("Press Ctrl+C to stop the server.")
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping attendance comparison.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
