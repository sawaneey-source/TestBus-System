import base64
import os

def inject_all():
    if not os.path.exists('logo.jpg'):
        print("logo.jpg not found")
        return
    
    with open('logo.jpg', 'rb') as f:
        img_data = base64.b64encode(f.read()).decode()
    
    data_uri = f'data:image/jpeg;base64,{img_data}'

    # 1. Update ticket.html
    if os.path.exists('ticket.html'):
        with open('ticket.html', 'r', encoding='utf-8') as f:
            t_html = f.read()
        target = 'https://cdn-icons-png.flaticon.com/512/3063/3063822.png'
        if target in t_html:
            t_html = t_html.replace(target, data_uri)
            with open('ticket.html', 'w', encoding='utf-8') as f:
                f.write(t_html)
            print("Injected into ticket.html")

    # 2. Update manifest.html (Add logo before header text)
    if os.path.exists('manifest.html'):
        with open('manifest.html', 'r', encoding='utf-8') as f:
            m_html = f.read()
        target = '<div class="m-header" id="m-header">'
        replacement = f'<div class="m-header" id="m-header" style="display:flex; align-items:center; justify-content:center; gap:15px; padding:10px;"><img src="{data_uri}" style="height:40px; border-radius:5px;">'
        if target in m_html:
            m_html = m_html.replace(target, replacement)
            with open('manifest.html', 'w', encoding='utf-8') as f:
                f.write(m_html)
            print("Injected into manifest.html")

    # 3. Update manual_ticket.html (Logo box background)
    if os.path.exists('manual_ticket.html'):
        with open('manual_ticket.html', 'r', encoding='utf-8') as f:
            mn_html = f.read()
        target = "background-image: url('https://raw.githubusercontent.com/google/material-design-icons/master/png/maps/directions_bus/materialicons/24dp/2x/baseline_directions_bus_black_24dp.png');"
        replacement = f"background-image: url('{data_uri}');"
        if target in mn_html:
            mn_html = mn_html.replace(target, replacement)
            # Also update the title to Kitrungrueng
            mn_html = mn_html.replace('KJR TRANSPORT', 'กิจรุ่งเรืองทัวร์')
            with open('manual_ticket.html', 'w', encoding='utf-8') as f:
                f.write(mn_html)
            print("Injected into manual_ticket.html")

if __name__ == "__main__":
    inject_all()
