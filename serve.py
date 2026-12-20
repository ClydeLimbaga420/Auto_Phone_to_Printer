from waitress import serve

from app import app, get_lan_ip

if __name__ == "__main__":
    ip = get_lan_ip()
    print("\n iPRINT iCARE Phone-to-USB-Printer")
    print(f"On the same Wi-Fi, open this on your phone: http://{ip}:5000")
    print("Keep this window open while accepting print jobs. Ctrl+C stops the server.\n")
    serve(app, host="0.0.0.0", port=5000, threads=4)
