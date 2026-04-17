import qrcode

url = "http://192.168.1.134:5000/admin-login"   # 改成你的電腦IP
img = qrcode.make(url)
img.save("checkin_qrcode.png")

print("QR Code 已產生：checkin_qrcode.png")