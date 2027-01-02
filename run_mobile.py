# Pydroid 3-এ এই ফাইলটি খুলে Run চাপুন
import threading, webbrowser
import app

app.db().close()  # প্রথমবারেই টেবিল তৈরি

threading.Thread(target=app.bg_scheduler, daemon=True).start()
server = app.ThreadingHTTPServer(("127.0.0.1", 8510), app.H)
print("ব্রাউজারে খুলুন: http://127.0.0.1:8510")
threading.Timer(1.5, webbrowser.open, ["http://127.0.0.1:8510"]).start()
server.serve_forever()
