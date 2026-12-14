# Automated Email for Prayer Time
# Created By       : HARDZMY
# Created Date     : 21 October 2024
# Last Update      : 10 December 2026

# Import Libraries
import win32com.client                                      # Outlook Email
from datetime import datetime                               # Date & Time
import requests                                             # HTTP Requests
import random                                               # Random for Quote Selection

# Configurations
ZONE_CODE       = "SGR01"                                   # JAKIM Zone Code
ZONE_NAME       = "Hulu Langat"                             # Zone Name
TARGET_STATE    = "Selangor"                                # Target State
TARGET_ZONE     = "Hulu Langat"                             # Target Zone / Daerah
EMAIL_RECIPIENT = ""
LOG_FILE        = "log.txt"

# Islamic Quotes
ISLAMIC_QUOTES = [
    "Sesungguhnya solat itu mencegah dari perbuatan keji dan mungkar. (Surah Al-Ankabut: 45)",
    "Mintalah pertolongan (kepada Allah) dengan sabar dan solat. (Surah Al-Baqarah: 45)",
    "Jadikanlah sabar dan solat sebagai penolongmu. Sesungguhnya Allah bersama orang-orang yang sabar. (Surah Al-Baqarah: 153)",
    "Peliharalah kamu (kerjakanlah dengan tetap dan sempurna pada waktunya) segala sembahyang fardu, khasnya sembahyang Wusta (sembahyang Asar), dan berdirilah kerana Allah (dalam sembahyang kamu) dengan taat dan khusyuk. (Surah Al-Baqarah: 238)",
    "Dirikanlah solat, tunaikanlah zakat dan rukuklah bersama orang-orang yang rukuk. (Surah Al-Baqarah: 43)",
    "Dan dirikanlah solat serta tunaikanlah zakat. (Surah Al-Baqarah: 110)",
    "Sesungguhnya orang-orang yang beriman, hati mereka menjadi tenteram dengan mengingati Allah. Ingatlah, hanya dengan mengingati Allah hati menjadi tenteram. (Surah Ar-Ra'd: 28)",
    "Berdoalah kepada-Ku, nescaya Aku perkenankan bagi kamu. (Surah Ghafir: 60)",
    "Sesungguhnya rahmat Allah amat dekat kepada orang-orang yang berbuat baik. (Surah Al-A'raf: 56)",
    "Janganlah kamu berputus asa daripada rahmat Allah. (Surah Az-Zumar: 53)",
    "Sesungguhnya Allah tidak membebani seseorang melainkan sesuai dengan kesanggupannya. (Surah Al-Baqarah: 286)",
    "Allah tidak membebani seseorang melainkan apa yang terdaya olehnya. (Surah Al-Baqarah: 286)",
    "Sesungguhnya bersama kesulitan itu ada kemudahan. (Surah Al-Insyirah: 5)",
    "Sesungguhnya bersama kesulitan itu ada kemudahan. (Surah Al-Insyirah: 6)",
    "Maka apabila kamu telah selesai daripada sesuatu urusan, tetaplah bekerja keras untuk urusan yang lain. (Surah Al-Insyirah: 7)",
    "Dan hanya kepada Tuhanmu hendaklah kamu berharap. (Surah Al-Insyirah: 8)",
    "Maka ingatlah kepada-Ku, nescaya Aku akan mengingati kamu. Bersyukurlah kepada-Ku dan janganlah kamu mengingkari nikmat-Ku. (Surah Al-Baqarah: 152)",
    "Jika kamu bersyukur, nescaya Aku akan menambah nikmat kepadamu. (Surah Ibrahim: 7)",
    "Sesungguhnya Allah bersama orang-orang yang sabar. (Surah Al-Baqarah: 153)",
    "Dan bersabarlah, sesungguhnya Allah bersama orang-orang yang sabar. (Surah Al-Anfal: 46)",
    "Bertawakallah kepada Allah. Sesungguhnya Allah menyukai orang-orang yang bertawakal. (Surah Ali 'Imran: 159)",
    "Dan sesiapa yang bertawakal kepada Allah, maka Allah akan mencukupkannya. (Surah At-Talaq: 3)",
    "Barangsiapa bertakwa kepada Allah, nescaya Dia akan mengadakan baginya jalan keluar. (Surah At-Talaq: 2)",
    "Dan Dia memberinya rezeki dari arah yang tidak disangka-sangkanya. (Surah At-Talaq: 3)",
    "Sesiapa yang bertakwa kepada Allah, nescaya Allah menjadikan baginya kemudahan dalam urusannya. (Surah At-Talaq: 4)",
    "Dan sesiapa yang bertakwa kepada Allah, nescaya Allah menghapuskan kesalahan-kesalahannya dan membesarkan pahala baginya. (Surah At-Talaq: 5)",
    "Sesungguhnya Allah mencintai orang-orang yang bertaubat dan mencintai orang-orang yang menyucikan diri. (Surah Al-Baqarah: 222)",
    "Sesungguhnya Allah tidak mengampunkan dosa syirik, dan Dia mengampunkan dosa selain itu bagi sesiapa yang dikehendaki-Nya. (Surah An-Nisa': 48)",
    "Sesungguhnya Allah Maha Pengampun lagi Maha Penyayang. (Surah An-Nisa': 96)",
    "Janganlah kamu berputus asa daripada rahmat Allah. Sesungguhnya Allah mengampunkan segala dosa. (Surah Az-Zumar: 53)",
    "Dan bertaubatlah kamu semua kepada Allah, wahai orang-orang yang beriman, agar kamu berjaya. (Surah An-Nur: 31)",
    "Sesungguhnya Allah menyuruh berlaku adil dan berbuat kebajikan. (Surah An-Nahl: 90)",
    "Sesungguhnya Allah menyukai orang-orang yang berbuat baik. (Surah Al-Baqarah: 195)",
    "Dan berbuat baiklah, sesungguhnya Allah menyukai orang-orang yang berbuat baik. (Surah Al-Baqarah: 195)",
    "Janganlah kamu berbuat kerosakan di muka bumi setelah Allah memperbaikinya. (Surah Al-A'raf: 56)",
    "Sesungguhnya Allah tidak menyukai orang-orang yang melampaui batas. (Surah Al-Baqarah: 190)",
    "Dan janganlah kamu berjalan di muka bumi dengan sombong. (Surah Al-Isra': 37)",
    "Sesungguhnya Allah tidak menyukai setiap orang yang sombong lagi membanggakan diri. (Surah Luqman: 18)",
    "Dan sederhanakanlah dalam berjalanmu serta lunakkanlah suaramu. (Surah Luqman: 19)",
    "Berkatalah kepada manusia dengan kata-kata yang baik. (Surah Al-Baqarah: 83)",
    "Tolaklah kejahatan itu dengan cara yang lebih baik. (Surah Fussilat: 34)",
    "Dan hendaklah mereka memaafkan serta melupakan kesalahan orang lain. Tidakkah kamu suka Allah mengampunkan kamu? (Surah An-Nur: 22)",
    "Hendaklah kamu menjadi orang-orang yang pemaaf dan menyuruh mengerjakan yang makruf serta berpaling daripada orang-orang yang jahil. (Surah Al-A'raf: 199)",
    "Janganlah kebencian terhadap sesuatu kaum mendorong kamu berlaku tidak adil. Berlaku adillah, kerana ia lebih dekat kepada takwa. (Surah Al-Ma'idah: 8)",
    "Sesungguhnya Allah menyuruh kamu menyampaikan amanah kepada yang berhak menerimanya. (Surah An-Nisa': 58)",
    "Sesungguhnya Allah menyuruh kamu berlaku adil dalam menetapkan hukum. (Surah An-Nisa': 58)",
    "Dan tolong-menolonglah kamu dalam kebajikan dan takwa. (Surah Al-Ma'idah: 2)",
    "Dan janganlah kamu bertolong-tolongan pada melakukan dosa (maksiat) dan pencerobohan. (Surah Al-Ma'idah: 2)",
    "Wahai orang-orang yang beriman, bertakwalah kepada Allah dan hendaklah setiap diri memperhatikan apa yang telah diperbuatnya untuk hari esok. (Surah Al-Hashr: 18)",
    "Dan janganlah kamu lupa berbuat baik sesama kamu. (Surah Al-Baqarah: 237)",
    "Apa sahaja kebaikan yang kamu kerjakan, Allah mengetahuinya. (Surah Al-Baqarah: 197)",
    "Barangsiapa mengerjakan kebaikan walaupun sebesar zarah, nescaya dia akan melihatnya. (Surah Az-Zalzalah: 7)",
    "Barangsiapa mengerjakan kejahatan walaupun sebesar zarah, nescaya dia akan melihatnya. (Surah Az-Zalzalah: 8)",
    "Dan sesiapa yang berusaha bersungguh-sungguh kerana Kami, pasti Kami tunjukkan kepada mereka jalan-jalan Kami. (Surah Al-Ankabut: 69)",
    "Sesungguhnya Allah tidak akan mengubah keadaan sesuatu kaum sehingga mereka mengubah apa yang ada pada diri mereka sendiri. (Surah Ar-Ra'd: 11)",
    "Dan janganlah kamu merasa lemah dan janganlah kamu bersedih hati, padahal kamu adalah orang-orang yang paling tinggi darjatnya jika kamu orang yang beriman. (Surah Ali 'Imran: 139)",
    "Janganlah kamu bersedih, sesungguhnya Allah bersama kita. (Surah At-Taubah: 40)",
    "Dan Dia bersama kamu di mana sahaja kamu berada. (Surah Al-Hadid: 4)",
    "Dan Allah mengetahui apa yang kamu kerjakan. (Surah Al-Baqarah: 283)",
    "Sesungguhnya Allah Maha Mengetahui lagi Maha Bijaksana. (Surah An-Nisa': 17)",
    "Sesungguhnya Allah Maha Mendengar lagi Maha Mengetahui. (Surah Al-Baqarah: 256)",
    "Sesungguhnya Dia adalah Maha Penyantun, lagi Maha Pengampun. (Surah Fatir: 41)",
    "Allah adalah sebaik-baik penjaga dan Dia Maha Penyayang di antara para penyayang. (Surah Yusuf: 64)",
    "Cukuplah Allah bagi kami dan Dia adalah sebaik-baik pelindung. (Surah Ali 'Imran: 173)",
    "Dan barangsiapa yang menyerahkan dirinya kepada Allah sedang dia berbuat baik, maka sesungguhnya dia telah berpegang kepada simpulan tali yang kukuh. (Surah Luqman: 22)",
    "Katakanlah: Sesungguhnya sembahyangku dan ibadatku, hidupku dan matiku, hanyalah untuk Allah Tuhan yang memelihara dan mentadbirkan sekalian alam. (Surah Al-An'am: 162)",
    "Dan Aku tidak menciptakan jin dan manusia melainkan supaya mereka beribadah kepada-Ku. (Surah Adz-Dzariyat: 56)",
    "Maka dirikanlah solat kerana Tuhanmu dan berkorbanlah. (Surah Al-Kauthar: 2)",
    "Sesungguhnya berjayalah orang-orang yang beriman. (Surah Al-Mu'minun: 1)",
    "Iaitu mereka yang khusyuk dalam solatnya. (Surah Al-Mu'minun: 2)",
    "Dan mereka yang memelihara solatnya. (Surah Al-Mu'minun: 9)",
    "Sesungguhnya manusia diciptakan bersifat keluh-kesah lagi kikir. (Surah Al-Ma'arij: 19)",
    "Kecuali orang-orang yang mengerjakan solat. (Surah Al-Ma'arij: 22)",
    "Dan orang-orang yang menjaga solatnya. (Surah Al-Ma'arij: 34)",
    "Dan mintalah ampun kepada Tuhanmu, kemudian bertaubatlah kepada-Nya. (Surah Hud: 3)",
    "Mohonlah ampun kepada Tuhanmu, sesungguhnya Dia Maha Pengampun. (Surah Nuh: 10)",
    "Nescaya Dia akan menurunkan hujan yang lebat kepada kamu. (Surah Nuh: 11)",
    "Dan membanyakkan harta serta anak-anakmu, dan mengadakan kebun-kebun serta sungai-sungai untukmu. (Surah Nuh: 12)",
    "Sesungguhnya Allah tidak mensia-siakan pahala orang-orang yang berbuat baik. (Surah At-Taubah: 120)",
    "Sesungguhnya Allah tidak mensia-siakan pahala orang-orang yang beriman dan beramal soleh. (Surah Al-Kahfi: 30)",
    "Sesungguhnya orang-orang yang beriman dan beramal soleh, bagi mereka syurga Firdaus menjadi tempat tinggal. (Surah Al-Kahfi: 107)",
    "Dan orang-orang yang beriman serta beramal soleh, mereka itu penghuni syurga; mereka kekal di dalamnya. (Surah Al-Baqarah: 82)",
    "Berlumba-lumbalah kamu mendapatkan keampunan daripada Tuhanmu dan syurga yang luasnya seluas langit dan bumi. (Surah Ali 'Imran: 133)",
    "Dan bersegeralah kamu kepada keampunan daripada Tuhanmu. (Surah Ali 'Imran: 133)",
    "Allah tidak akan menyia-nyiakan iman kamu. Sesungguhnya Allah Maha Pengasih lagi Maha Penyayang kepada manusia. (Surah Al-Baqarah: 143)",
    "Sesungguhnya Allah bersama orang-orang yang bertakwa dan orang-orang yang berbuat kebaikan. (Surah An-Nahl: 128)",
    "Dan sesiapa yang taat kepada Allah dan Rasul-Nya, maka mereka akan bersama orang-orang yang Allah kurniakan nikmat. (Surah An-Nisa': 69)",
    "Barangsiapa taat kepada Allah dan Rasul, maka sesungguhnya dia telah memperoleh kemenangan yang besar. (Surah Al-Ahzab: 71)",
    "Dan sesiapa yang mentaati Allah dan Rasul-Nya, mereka itulah orang-orang yang mendapat kemenangan. (Surah An-Nur: 52)",
    "Wahai orang-orang yang beriman, ingatlah Allah dengan ingatan yang sebanyak-banyaknya. (Surah Al-Ahzab: 41)",
    "Dan bertasbihlah kepada-Nya pada waktu pagi dan petang. (Surah Al-Ahzab: 42)",
    "Dan ingatlah kepada Tuhanmu apabila kamu terlupa. (Surah Al-Kahfi: 24)",
    "Maka apabila kamu telah melaksanakan solat, ingatlah Allah dalam keadaan berdiri, duduk dan berbaring. (Surah An-Nisa': 103)",
    "Sesungguhnya solat itu adalah kewajipan yang ditentukan waktunya atas orang-orang yang beriman. (Surah An-Nisa': 103)",
    "Bacalah apa yang telah diwahyukan kepadamu daripada Kitab dan dirikanlah solat. (Surah Al-Ankabut: 45)",
    "Dan dirikanlah solat untuk mengingati-Ku. (Surah Taha: 14)",
    "Sesungguhnya Aku ini Allah, tiada Tuhan selain Aku, maka sembahlah Aku dan dirikanlah solat untuk mengingati-Ku. (Surah Taha: 14)",
    "Dan bersabarlah dalam menunggu ketetapan Tuhanmu, sesungguhnya kamu berada dalam pengawasan Kami. (Surah At-Tur: 48)",
    "Maka bersabarlah dengan kesabaran yang baik. (Surah Al-Ma'arij: 5)",
    "Sesungguhnya orang-orang yang bersabar akan disempurnakan pahala mereka tanpa batas. (Surah Az-Zumar: 10)",
    "Dan orang-orang yang menahan amarahnya serta memaafkan kesalahan orang lain, Allah menyukai orang-orang yang berbuat kebajikan. (Surah Ali 'Imran: 134)",
    "Janganlah kamu berdukacita terhadap apa yang terlepas daripada kamu dan jangan pula terlalu gembira dengan apa yang kamu peroleh. (Surah Al-Hadid: 23)",
    "Ketahuilah bahawa dengan mengingati Allah, hati menjadi tenteram. (Surah Ar-Ra'd: 28)",
    "Maka kepada Allah-lah kamu bertawakal jika kamu benar-benar orang yang beriman. (Surah Al-Ma'idah: 23)",
    "Dan hanya kepada Allah hendaklah orang-orang yang beriman bertawakal. (Surah Ibrahim: 11)",
    "Sesungguhnya Allah mencintai orang-orang yang bertaubat dan orang-orang yang menyucikan diri. (Surah Al-Baqarah: 222)",
    "Allah tidak akan menyia-nyiakan amal orang-orang yang berbuat baik. (Surah At-Taubah: 120)",
]

# Day Mappings
day_map = {
    "Monday"    : "Isnin",
    "Tuesday"   : "Selasa",
    "Wednesday" : "Rabu",
    "Thursday"  : "Khamis",
    "Friday"    : "Jumaat",
    "Saturday"  : "Sabtu",
    "Sunday"    : "Ahad"
}

# Month Mappings
month_map = {
    "Jan": "January", "Feb": "February", "Mar": "March",
    "Apr": "April", "May": "May", "Jun": "June",
    "Jul": "July", "Aug": "August", "Sep": "September",
    "Oct": "October", "Nov": "November", "Dec": "December",
    "Dis": "December"
}

# Islamic Month Mappings
hijri_month_map = {
    "01": "Muharram", "02": "Safar", "03": "Rabiulawal",
    "04": "Rabiulakhir", "05": "Jamadilawal", "06": "Jamadilakhir",
    "07": "Rejab", "08": "Syaaban", "09": "Ramadan",
    "10": "Syawal", "11": "Zulkaedah", "12": "Zulhijjah"
}

def write_log(log_line: str) -> None:
    with open(LOG_FILE, "a", encoding="utf-8") as log_file:
        log_file.write(log_line + "\n")

def fmt(t):
    h, m = t[:5].split(":")
    return f"{int(h)}:{m}"

def to_24hr(t):
    try:
        return datetime.strptime(t.strip(), "%I:%M %p").strftime("%H:%M:%S")
    except:
        return t

def format_dates(prayer):
    date_parts = prayer['date'].split("-")
    date_english = f"{int(date_parts[0])} {month_map[date_parts[1]]} {date_parts[2]}"
    hijri_parts = prayer['hijri'].split("-")
    hijri_malay = f"{int(hijri_parts[2])} {hijri_month_map[hijri_parts[1]]} {hijri_parts[0]}"
    return date_english, hijri_malay

# API 1: JAKIM e-Solat (Primary)
def get_jakim():
    try:
        url = f"https://www.e-solat.gov.my/index.php?r=esolatApi/takwimsolat&period=today&zone={ZONE_CODE}"
        headers = {"User-Agent": "Mozilla/5.0"}
        response = requests.get(url, headers=headers, timeout=10)
        data = response.json()
        if data['status'] == 'OK!':
            return data['prayerTime'][0], "JAKIM e-Solat"
    except:
        pass
    return None, None

# API 2: Aladhan (Backup - Secondary)
def get_aladhan():
    try:
        today = datetime.now()
        url = "http://api.aladhan.com/v1/timingsByCity"
        params = {
            "city": "Kuala Lumpur",
            "country": "Malaysia",
            "method": 3
        }
        response = requests.get(url, params=params, timeout=10)
        data = response.json()
        if data['code'] == 200:
            t = data['data']['timings']
            d = data['data']['date']
            prayer = {
                'date': today.strftime("%d-%b-%Y"),
                'hijri': f"{d['hijri']['year']}-{int(d['hijri']['month']['number']):02d}-{int(d['hijri']['day']):02d}",
                'day': today.strftime("%A"),
                'imsak': t['Imsak'] + ":00",
                'fajr': t['Fajr'] + ":00",
                'syuruk': t['Sunrise'] + ":00",
                'dhuha': t['Sunrise'] + ":00",
                'dhuhr': t['Dhuhr'] + ":00",
                'asr': t['Asr'] + ":00",
                'maghrib': t['Maghrib'] + ":00",
                'isha': t['Isha'] + ":00"
            }
            return prayer, "Aladhan API"
    except:
        pass
    return None, None

# API 3: Muslim Salat (Backup - Tertiary)
def get_muslimsalat():
    try:
        today = datetime.now()
        url = f"https://muslimsalat.com/kuala+lumpur/daily/{today.strftime('%Y-%m-%d')}/true.json"
        response = requests.get(url, timeout=10)
        data = response.json()
        if data:
            t = data['items'][0]
            prayer = {
                'date': today.strftime("%d-%b-%Y"),
                'hijri': f"{today.year}-01-01",
                'day': today.strftime("%A"),
                'imsak': to_24hr(t['fajr']),
                'fajr': to_24hr(t['fajr']),
                'syuruk': to_24hr(t['shurooq']),
                'dhuha': to_24hr(t['shurooq']),
                'dhuhr': to_24hr(t['dhuhr']),
                'asr': to_24hr(t['asr']),
                'maghrib': to_24hr(t['maghrib']),
                'isha': to_24hr(t['isha'])
            }
            return prayer, "Muslim Salat"
    except:
        pass
    return None, None

def get_prayer_times():
    prayer, source = get_jakim()
    if not prayer:
        prayer, source = get_aladhan()
    if not prayer:
        prayer, source = get_muslimsalat()
    return prayer, source

def build_email_body(prayer, quote: str, api_source: str = "Unknown") -> str:
    if prayer:
        date_english, hijri_malay = format_dates(prayer)

        prayer_rows = [
            ("🌙", "Imsak",   fmt(prayer['imsak'])),
            ("🌅", "Subuh",   fmt(prayer['fajr'])),
            ("☀️", "Syuruk",  fmt(prayer['syuruk'])),
            ("🌤️", "Dhuha",  fmt(prayer['dhuha'])),
            ("🕛", "Zohor",   fmt(prayer['dhuhr'])),
            ("🕓", "Asar",    fmt(prayer['asr'])),
            ("🌇", "Maghrib", fmt(prayer['maghrib'])),
            ("🌙", "Isyak",   fmt(prayer['isha'])),
        ]

        rows_html = ""
        for i, (icon, name, time) in enumerate(prayer_rows):
            bg = "#f9f9f9" if i % 2 == 0 else "#ffffff"
            rows_html += f"""
                <tr style="background-color: {bg};">
                    <td style="padding: 8px 16px; text-align: center; font-family: 'Segoe UI', sans-serif; font-size: 14px;">{icon}</td>
                    <td style="padding: 8px 16px; text-align: center; font-family: 'Segoe UI', sans-serif; font-size: 14px; font-weight: bold;">{name}</td>
                    <td style="padding: 8px 16px; text-align: center; font-family: 'Segoe UI', sans-serif; font-size: 14px;">{time}</td>
                </tr>
            """

        body = f"""
            <div style="text-align: center;">
                <h2 style="color: #2e7d32; font-family: 'Segoe UI', sans-serif;">🕌 Waktu Solat</h2>
                <p style="margin: 4px 0; font-family: 'Segoe UI', sans-serif;">📅 {date_english} | {hijri_malay}</p>
                <p style="margin: 4px 0; font-family: 'Segoe UI', sans-serif;">📆 {prayer['day']} ({day_map.get(prayer['day'], '')})</p>
                <p style="margin: 4px 0; font-family: 'Segoe UI', sans-serif;">📍 {TARGET_ZONE}, {TARGET_STATE}</p>
                <p style="margin: 4px 0; font-family: 'Segoe UI', sans-serif; color: #4f4e4e;">🔗 Sumber: {api_source}</p>
                <br>
                <table style="margin: 0 auto; border-collapse: collapse; min-width: 300px; font-family: 'Segoe UI', sans-serif; font-size: 14px;">
                    <thead>
                        <tr style="background-color: #2e7d32; color: white;">
                            <th style="padding: 10px 16px; text-align: center; font-family: 'Segoe UI', sans-serif; font-size: 14px;">🕌</th>
                            <th style="padding: 10px 16px; text-align: center; font-family: 'Segoe UI', sans-serif; font-size: 14px;">Solat</th>
                            <th style="padding: 10px 16px; text-align: center; font-family: 'Segoe UI', sans-serif; font-size: 14px;">Waktu</th>
                        </tr>
                    </thead>
                    <tbody>
                        {rows_html}
                    </tbody>
                </table>
                <br>
                <p style="color: #555; font-style: italic; max-width: 400px; margin: 0 auto; font-family: 'Segoe UI', sans-serif; font-size: 12px;">💬 {quote}</p>
            </div>
        """
    else:
        body = """
            <div style="text-align: center;">
                <h2 style="color: #2e7d32;">🕌 Waktu Solat</h2>
                <p><i>Prayer times unavailable. Please check manually.</i></p>
            </div>
        """

    return body

def send_email(body: str) -> None:
    outlook = win32com.client.Dispatch('outlook.application')
    mail    = outlook.CreateItem(0)

    mail.BCC      = EMAIL_RECIPIENT
    mail.Subject  = "Today Prayer Time"
    mail.HTMLBody = f"""
    <div style="font-family: 'Segoe UI', sans-serif; font-size: 13px;">
        {body}
    </div>
    """
    mail.Send()

# Main Execution
try:
    prayer, api_source = get_prayer_times()
    selected_quote = random.choice(ISLAMIC_QUOTES)
    email_body = build_email_body(prayer, selected_quote, api_source)
    send_email(email_body)

    now_str     = datetime.now().strftime("%d.%m.%y | %H:%M:%S")
    log_message = f"[SUCCESS] Date: {now_str} → Email sent successfully. Source: {api_source}"
    print(f"[SUCCESS] Process Completed - {now_str}")

except Exception as e:
    error_time  = datetime.now().strftime("%d.%m.%y | %H:%M:%S")
    log_message = f"[ERROR] Date: {error_time} → {str(e)}"
    print(f"[ERROR] {str(e)}")

finally:
    write_log(log_message)
