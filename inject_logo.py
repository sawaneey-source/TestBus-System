import base64
import os

def inject():
    if not os.path.exists('logo.jpg'):
        print("logo.jpg not found")
        return
    
    with open('logo.jpg', 'rb') as f:
        img_data = base64.b64encode(f.read()).decode()
    
    with open('index.html', 'r', encoding='utf-8') as f:
        html = f.read()
    
    target = 'src="logo.jpg"'
    replacement = f'src="data:image/jpeg;base64,{img_data}"'
    
    if target in html:
        new_html = html.replace(target, replacement)
        with open('index.html', 'w', encoding='utf-8') as f:
            f.write(new_html)
        print("Successfully injected logo into index.html")
    else:
        print("Target 'src=\"logo.jpg\"' not found in index.html")

if __name__ == "__main__":
    inject()
