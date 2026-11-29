from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.button import Button
from kivy.uix.label import Label
from kivy.uix.scrollview import ScrollView
from kivy.uix.screenmanager import ScreenManager, Screen, FadeTransition
from kivy.core.window import Window
from kivy.graphics import Color, RoundedRectangle, Line
from kivy.clock import Clock

Window.size = (400, 780)
Window.clearcolor = (0.03, 0.06, 0.13, 1)

KEMERLER = [
    ("6-cı KYU • AĞ KƏMƏR (Başlanğıc)", (0.92, 0.94, 0.96, 1),
     "• Ukemi (Təhlükəsiz yıxılma): Mae, Ushiro, Yoko-ukemi\n• Shizentai (Təbii duruş) və Rei (Tatami etiketi)\n• Kumi-kata (Əsas yaxa-qol tutuşması)"),
    ("5-ci KYU • SARI KƏMƏR", (0.98, 0.80, 0.08, 1),
     "• Tachi-waza: O-soto-gari, De-ashi-harai, Hiza-guruma\n• Ne-waza: Kesa-gatame (Şərf tutuşu), Kuzure-kesa-gatame\n• İmtahan tələbi: Minimum 3 ay məşq təcrübəsi"),
    ("4-cü KYU • NARINCI KƏMƏR", (0.98, 0.45, 0.09, 1),
     "• Tachi-waza: Ippon-seoi-nage, O-uchi-gari, Ko-uchi-gari\n• Ne-waza: Yoko-shiho-gatame, Tate-shiho-gatame\n• Hərəkətdə fəndə giriş (Uchi-komi) texnikası"),
    ("3-cü KYU • YAŞIL KƏMƏR", (0.13, 0.77, 0.37, 1),
     "• Tachi-waza: Uchi-mata, Harai-goshi, Okuri-ashi-harai\n• Ne-waza: Kami-shiho-gatame, Gyaku-juji-jime\n• Kombinasiya (Renraku-waza) və əks-fəndlər"),
    ("2-ci KYU • GÖY KƏMƏR", (0.14, 0.55, 0.95, 1),
     "• Tachi-waza: Tomoe-nage, Tai-otoshi, Morote-seoi-nage\n• Ne-waza: Juji-gatame (Qol kilidi), Hadaka-jime\n• Randori (sərbəst güləş) taktiki tətbiqi"),
    ("1-ci KYU • QƏHVƏYİ KƏMƏR", (0.65, 0.38, 0.18, 1),
     "• Tachi-waza: Kata-guruma, Sumi-gaeshi, Ura-nage\n• Ne-waza: Sankaku-jime (Üçbucaq boğma), Ude-garami\n• Nage-no-Kata ilk 3 qrupunun rəsmi nümayişi"),
    ("1-ci DAN • QARA KƏMƏR (Usta)", (0.55, 0.65, 0.80, 1),
     "• Nage-no-Kata (15 əsas fəndin tam rəsmi nümayişi)\n• Bütün Gokyo-no-Waza (40 klassik fənd) üzrə imtahan\n• Hakimlik qaydaları və məşqçilik əsasları")
]

SUALLAR = [
    {"sual": "Rəqibi tam gücü və nəzarəti ilə kürəyi üstə tatamiyə yıxdıqda hakim hansı xalı verir?",
     "variantlar": ["Waza-ari", "Ippon", "Shido", "Osaekomi"], "duzgun": "Ippon"},
    {"sual": "Hakim döyüşü müvəqqəti dayandırmaq üçün hansı Yapon əmrini verir?",
     "variantlar": ["Hajime", "Sore-made", "Matte", "Toketa"], "duzgun": "Matte"},
    {"sual": "Parterdə rəqibin kürəyini tatamiyə sıxıb 20 saniyə saxladıqda nə qeydə alınır?",
     "variantlar": ["Waza-ari", "Ippon", "Hantei", "Hansoku-make"], "duzgun": "Ippon"},
    {"sual": "10 saniyədən 19 saniyəyə qədər Osaekomi (saxlama) zamanı hansı xal verilir?",
     "variantlar": ["Xal verilmir", "Waza-ari", "Ippon", "Shido"], "duzgun": "Waza-ari"},
    {"sual": "Yarışda 3-cü sarı vərəqə (Shido) alan idmançı hansı cəzanı alır?",
     "variantlar": ["Son xəbərdarlıq", "Rəqibə Waza-ari", "Hansoku-make (Diskvalifikasiya)", "Vaxt cəriməsi"], "duzgun": "Hansoku-make (Diskvalifikasiya)"},
    {"sual": "Əsas vaxt (4:00) bərabər bitdikdə görüş hansı rejimdə davam edir?",
     "variantlar": ["Hantei (Hakim qərarı)", "Golden Score (Qızıl xal)", "Püşkatma", "Yenidən 4 dəqiqə"], "duzgun": "Golden Score (Qızıl xal)"},
    {"sual": "Rəqibin ayağından əllə birbaşa tutmaq müasir IJF qaydalarına görə necə qiymətləndirilir?",
     "variantlar": ["İcazəlidir", "Shido (Cəza)", "Ippon", "Waza-ari"], "duzgun": "Shido (Cəza)"},
    {"sual": "Ayaq üstə icra olunan atma texnikalarının ümumi Yaponca adı nədir?",
     "variantlar": ["Ne-waza", "Katame-waza", "Tachi-waza", "Shime-waza"], "duzgun": "Tachi-waza"}
]

TERMINLER = [
    ("Rei", "Salamlama (Tatamiyə və rəqibə hörmət təzimi)"),
    ("Hajime", "Başlayın! (Görüşün başlama əmri)"),
    ("Matte", "Dayanın! (Görüşün müvəqqəti saxlanması)"),
    ("Sore-made", "Vaxt bitdi (Görüşün tam sona çatması)"),
    ("Osaekomi", "Saxlama başladı (Parterdə nəzarət sayğacı)"),
    ("Toketa", "Saxlama pozuldu (Rəqib tutuşmadan çıxdı)"),
    ("Ippon", "Tam qələbə (100 xal - görüş dərhal bitir)"),
    ("Waza-ari", "Yarım qələbə (İki Waza-ari = Ippon)"),
    ("Shido", "Yüngül cəza / Sarı vərəqə (3-cüsü məğlubiyyətdir)"),
    ("Hansoku-make", "Birbaşa diskvalifikasiya (Qırmızı vərəqə)"),
    ("Tachi-waza", "Ayaq üstə icra olunan atma texnikaları"),
    ("Ne-waza", "Yerdə (parter) icra olunan texnikalar"),
    ("Kumi-kata", "Cüdogidən düzgün tutuşma texnikası"),
    ("Ukemi", "Zədələnmədən təhlükəsiz yıxılma texnikası")
]


class RealistikKart(BoxLayout):
    def __init__(self, fon_reng=(0.07, 0.12, 0.22, 1), xett_reng=(0.22, 0.74, 0.97, 0.4), **kwargs):
        super().__init__(**kwargs)
        self.fon_reng = fon_reng
        self.xett_reng = xett_reng
        self.bind(pos=self.yenile, size=self.yenile)

    def yenile(self, *args):
        self.canvas.before.clear()
        with self.canvas.before:
            Color(*self.fon_reng)
            RoundedRectangle(pos=self.pos, size=self.size, radius=[16])
            Color(*self.xett_reng)
            Line(rounded_rectangle=(self.x, self.y, self.width, self.height, 16), width=1.2)


class RealistikDuyme(Button):
    def __init__(self, fon_reng=(0.08, 0.35, 0.65, 1), **kwargs):
        super().__init__(**kwargs)
        self.background_normal = ""
        self.background_color = (0, 0, 0, 0)
        self.fon_reng = fon_reng
        self.bold = True
        self.bind(pos=self.yenile, size=self.yenile)

    def yenile(self, *args):
        self.canvas.before.clear()
        with self.canvas.before:
            Color(*self.fon_reng)
            RoundedRectangle(pos=self.pos, size=self.size, radius=[14])


class BasSehife(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        ana = BoxLayout(orientation="vertical", padding=20, spacing=14)

        banner = RealistikKart(
            fon_reng=(0.06, 0.14, 0.28, 1),
            xett_reng=(0.22, 0.74, 0.97, 0.6),
            orientation="vertical",
            padding=16,
            size_hint=(1, 0.28)
        )
        banner.add_widget(Label(
            text="AZƏRBAYCAN CÜDO TƏLİM PORTALI",
            font_size="12sp",
            bold=True,
            color=(0.98, 0.75, 0.14, 1),
            size_hint=(1, 0.25)
        ))
        banner.add_widget(Label(
            text="JUDO INSTRUCTOR PRO",
            font_size="25sp",
            bold=True,
            color=(1, 1, 1, 1),
            size_hint=(1, 0.45)
        ))
        banner.add_widget(Label(
            text="Kəmər İmtahanı • Hakimlik Simulyatoru • Tatami Tablosu",
            font_size="13sp",
            color=(0.70, 0.80, 0.92, 1),
            size_hint=(1, 0.3)
        ))
        ana.add_widget(banner)

        menyular = [
            ("Kəmər İmtahanı Proqramı (6 Kyu - 1 Dan)", "kemerler", (0.07, 0.36, 0.68, 1)),
            ("Hakimlik & Qaydalar Test Oyunu (8 Sual)", "quiz", (0.10, 0.48, 0.80, 1)),
            ("Peşəkar Tatami Tablosu & Taymer (4:00)", "taymer", (0.85, 0.45, 0.06, 1)),
            ("Yaponca Cüdo Terminləri Lüğəti", "luget", (0.12, 0.22, 0.38, 1))
        ]

        for ad, ekran, reng in menyular:
            btn = RealistikDuyme(text=ad, font_size="16sp", fon_reng=reng, size_hint=(1, 0.14))
            btn.bind(on_press=lambda x, e=ekran: setattr(self.manager, "current", e))
            ana.add_widget(btn)

        ana.add_widget(Label(
            text="© 2026 Judo Instructor Mobile • Bütün hüquqlar qorunur",
            font_size="11sp",
            color=(0.45, 0.55, 0.68, 1),
            size_hint=(1, 0.06)
        ))
        self.add_widget(ana)


class KemerlerEkrani(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        ana = BoxLayout(orientation="vertical", padding=16, spacing=10)
        ana.add_widget(Label(
            text="KƏMƏR İMTAHANI PROQRAMI",
            font_size="19sp",
            bold=True,
            color=(0.22, 0.74, 0.97, 1),
            size_hint=(1, 0.08)
        ))

        scroll = ScrollView(size_hint=(1, 0.82))
        icerik = BoxLayout(orientation="vertical", spacing=12, size_hint_y=None, padding=[2, 4])
        icerik.bind(minimum_height=icerik.setter("height"))

        for kemer, reng, fendler in KEMERLER:
            kart = RealistikKart(
                fon_reng=(0.07, 0.12, 0.22, 1),
                xett_reng=reng,
                orientation="vertical",
                padding=14,
                spacing=6,
                size_hint_y=None,
                height=145
            )
            kart.add_widget(Label(
                text=kemer,
                font_size="15sp",
                bold=True,
                color=reng,
                halign="left",
                text_size=(330, None),
                size_hint=(1, 0.28)
            ))
            kart.add_widget(Label(
                text=fendler,
                font_size="13sp",
                color=(0.90, 0.94, 0.98, 1),
                halign="left",
                valign="top",
                text_size=(330, None),
                size_hint=(1, 0.72)
            ))
            icerik.add_widget(kart)

        scroll.add_widget(icerik)
        ana.add_widget(scroll)

        geri = RealistikDuyme(text="<- Ana Menyuya Qayıt", fon_reng=(0.18, 0.24, 0.35, 1), size_hint=(1, 0.09))
        geri.bind(on_press=lambda x: setattr(self.manager, "current", "bas"))
        ana.add_widget(geri)
        self.add_widget(ana)


class QuizEkrani(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.indeks = 0
        self.xal = 0

        ana = BoxLayout(orientation="vertical", padding=18, spacing=12)

        ust_panel = RealistikKart(fon_reng=(0.07, 0.13, 0.24, 1), orientation="horizontal", padding=12, size_hint=(1, 0.1))
        self.sual_say_lbl = Label(text="Sual: 1/8", font_size="15sp", bold=True, color=(0.22, 0.74, 0.97, 1))
        self.xal_lbl = Label(text="Xal: 0", font_size="15sp", bold=True, color=(0.98, 0.75, 0.14, 1))
        ust_panel.add_widget(self.sual_say_lbl)

        ust_panel.add_widget(self.xal_lbl)
        ana.add_widget(ust_panel)

        sual_kart = RealistikKart(fon_reng=(0.06, 0.11, 0.20, 1), padding=16, size_hint=(1, 0.28))
        self.sual_lbl = Label(text="", font_size="16sp", bold=True, halign="center", text_size=(330, None))
        sual_kart.add_widget(self.sual_lbl)
        ana.add_widget(sual_kart)

        self.netice_lbl = Label(text="Düzgün hakim qərarını seçin:", font_size="14sp", color=(0.75, 0.85, 0.95, 1),
                                size_hint=(1, 0.06))
        ana.add_widget(self.netice_lbl)

        self.duymeler = []
        for i in range(4):
            btn = RealistikDuyme(text="", font_size="15sp", fon_reng=(0.09, 0.28, 0.52, 1), size_hint=(1, 0.1))
            btn.bind(on_press=self.cavab_yoxla)
            self.duymeler.append(btn)
            ana.add_widget(btn)

        alt_panel = BoxLayout(orientation="horizontal", spacing=10, size_hint=(1, 0.09))
        yeniden = RealistikDuyme(text="Yenidən Başla", fon_reng=(0.80, 0.45, 0.08, 1))
        yeniden.bind(on_press=self.sifirla)
        geri = RealistikDuyme(text="<- Ana Menyu", fon_reng=(0.18, 0.24, 0.35, 1))
        geri.bind(on_press=lambda x: setattr(self.manager, "current", "bas"))
        alt_panel.add_widget(yeniden)
        alt_panel.add_widget(geri)
        ana.add_widget(alt_panel)

        self.add_widget(ana)
        self.suali_yukle()

    def suali_yukle(self):
        if self.indeks < len(SUALLAR):
            s = SUALLAR[self.indeks]
            self.sual_say_lbl.text = f"Sual: {self.indeks + 1}/{len(SUALLAR)}"
            self.sual_lbl.text = s["sual"]
            for i, var in enumerate(s["variantlar"]):
                self.duymeler[i].text = var
                self.duymeler[i].disabled = False
        else:
            self.sual_lbl.text = f"İmtahan Yekunlaşdı!\nYekun Nəticə: {self.xal} / {len(SUALLAR) * 10} xal"
            self.netice_lbl.text = "Yenidən sınamaq üçün 'Yenidən Başla' düyməsinə basın."
            for btn in self.duymeler:
                btn.disabled = True

    def cavab_yoxla(self, instance):
        if self.indeks < len(SUALLAR):
            duzgun = SUALLAR[self.indeks]["duzgun"]
            if instance.text == duzgun:
                self.xal += 10
                self.xal_lbl.text = f"Xal: {self.xal}"
                self.netice_lbl.text = "DÜZGÜN QƏRAR! (+10 xal)"
                self.netice_lbl.color = (0.2, 0.85, 0.4, 1)
            else:
                self.netice_lbl.text = f"SƏHV! Düzgün cavab: {duzgun}"
                self.netice_lbl.color = (0.95, 0.35, 0.35, 1)
            self.indeks += 1
            self.suali_yukle()

    def sifirla(self, instance):
        self.indeks = 0
        self.xal = 0
        self.xal_lbl.text = "Xal: 0"
        self.netice_lbl.text = "Düzgün hakim qərarını seçin:"
        self.netice_lbl.color = (0.75, 0.85, 0.95, 1)
        self.suali_yukle()


class TaymerEkrani(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.qalan_saniye = 240
        self.aktiv = False
        self.ag_xal = 0
        self.goy_xal = 0

        ana = BoxLayout(orientation="vertical", padding=18, spacing=12)
        ana.add_widget(
            Label(text="TATAMİ YARIŞ TABLOSU", font_size="19sp", bold=True, color=(0.22, 0.74, 0.97, 1),
                  size_hint=(1, 0.08)))

        vaxt_kart = RealistikKart(fon_reng=(0.05, 0.09, 0.18, 1), xett_reng=(0.98, 0.75, 0.14, 0.7),
                                  padding=12, size_hint=(1, 0.24))
        self.vaxt_lbl = Label(text="04:00", font_size="58sp", bold=True, color=(1, 1, 1, 1))
        vaxt_kart.add_widget(self.vaxt_lbl)
        ana.add_widget(vaxt_kart)

        xal_grid = GridLayout(cols=2, spacing=12, size_hint=(1, 0.26))
        ag_kart = RealistikKart(fon_reng=(0.92, 0.94, 0.96, 1), orientation="vertical", padding=10)
        ag_kart.add_widget(Label(text="AĞ (SHIRO)", font_size="14sp", bold=True, color=(0.05, 0.1, 0.2, 1)))
        self.ag_lbl = Label(text="0", font_size="34sp", bold=True, color=(0.05, 0.1, 0.2, 1))
        ag_btn = RealistikDuyme(text="+ Waza-ari", fon_reng=(0.15, 0.25, 0.40, 1), size_hint=(1, 0.45))
        ag_btn.bind(on_press=self.ag_artir)
        ag_kart.add_widget(self.ag_lbl)
        ag_kart.add_widget(ag_btn)

        goy_kart = RealistikKart(fon_reng=(0.08, 0.35, 0.75, 1), orientation="vertical", padding=10)
        goy_kart.add_widget(Label(text="GÖY (AO)", font_size="14sp", bold=True, color=(1, 1, 1, 1)))
        self.goy_lbl = Label(text="0", font_size="34sp", bold=True, color=(1, 1, 1, 1))
        goy_btn = RealistikDuyme(text="+ Waza-ari", fon_reng=(0.04, 0.15, 0.35, 1), size_hint=(1, 0.45))
        goy_btn.bind(on_press=self.goy_artir)
        goy_kart.add_widget(self.goy_lbl)
        goy_kart.add_widget(goy_btn)

        xal_grid.add_widget(ag_kart)
        xal_grid.add_widget(goy_kart)
        ana.add_widget(xal_grid)

        basla_btn = RealistikDuyme(text="HAJIME (Başla)", font_size="17sp", fon_reng=(0.10, 0.65, 0.32, 1),
                                   size_hint=(1, 0.11))
        basla_btn.bind(on_press=self.baslat)

        dayan_btn = RealistikDuyme(text="MATTE (Dayandır)", font_size="17sp", fon_reng=(0.85, 0.48, 0.06, 1),
                                   size_hint=(1, 0.11))
        dayan_btn.bind(on_press=self.dayandir)

        alt_panel = BoxLayout(orientation="horizontal", spacing=10, size_hint=(1, 0.1))
        sifirla_btn = RealistikDuyme(text="Tablonu Sıfırla", fon_reng=(0.70, 0.16, 0.18, 1))
        sifirla_btn.bind(on_press=self.sifirla)
        geri = RealistikDuyme(text="<- Ana Menyu", fon_reng=(0.18, 0.24, 0.35, 1))
        geri.bind(on_press=lambda x: setattr(self.manager, "current", "bas"))
        alt_panel.add_widget(sifirla_btn)
        alt_panel.add_widget(geri)

        ana.add_widget(basla_btn)
        ana.add_widget(dayan_btn)
        ana.add_widget(alt_panel)

        self.add_widget(ana)
        Clock.schedule_interval(self.yenile, 1)

    def ag_artir(self, instance):
        self.ag_xal += 1
        self.ag_lbl.text = str(self.ag_xal)

    def goy_artir(self, instance):
        self.goy_xal += 1
        self.goy_lbl.text = str(self.goy_xal)

    def baslat(self, instance):
        self.aktiv = True

    def dayandir(self, instance):
        self.aktiv = False

    def sifirla(self, instance):
        self.aktiv = False
        self.qalan_saniye = 240
        self.ag_xal = 0
        self.goy_xal = 0
        self.vaxt_lbl.text = "04:00"
        self.ag_lbl.text = "0"
        self.goy_lbl.text = "0"

    def yenile(self, dt):
        if self.aktiv and self.qalan_saniye > 0:
            self.qalan_saniye -= 1
            deq = self.qalan_saniye // 60
            san = self.qalan_saniye % 60
            self.vaxt_lbl.text = f"{deq:02d}:{san:02d}"
            if self.qalan_saniye == 0:
                self.vaxt_lbl.text = "SORE-MADE!"
                self.aktiv = False


class LugetEkrani(Screen):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        ana = BoxLayout(orientation="vertical", padding=16, spacing=10)
        ana.add_widget(Label(
            text="YAPONCA CÜDO TERMİNLƏRİ",
            font_size="19sp",
            bold=True,
            color=(0.22, 0.74, 0.97, 1),
            size_hint=(1, 0.08)
        ))

        scroll = ScrollView(size_hint=(1, 0.82))
        icerik = BoxLayout(orientation="vertical", spacing=12, size_hint_y=None, padding=[2, 4])
        icerik.bind(minimum_height=icerik.setter("height"))

        for soz, mena in TERMINLER:
            kart = RealistikKart(fon_reng=(0.07, 0.12, 0.22, 1), orientation="vertical", padding=12,
                                 size_hint_y=None, height=78)
            kart.add_widget(Label(text=soz, font_size="15sp", bold=True, color=(0.98, 0.75, 0.14, 1), halign="left",
                                  text_size=(330, None)))
            kart.add_widget(Label(text=mena, font_size="13sp", color=(0.90, 0.94, 0.98, 1), halign="left",
                                  text_size=(330, None)))
            icerik.add_widget(kart)

        scroll.add_widget(icerik)
        ana.add_widget(scroll)

        geri = RealistikDuyme(text="<- Ana Menyuya Qayıt", fon_reng=(0.18, 0.24, 0.35, 1), size_hint=(1, 0.09))
        geri.bind(on_press=lambda x: setattr(self.manager, "current", "bas"))
        ana.add_widget(geri)
        self.add_widget(ana)


class JudoInstructorApp(App):
    def build(self):
        sm = ScreenManager(transition=FadeTransition(duration=0.2))
        sm.add_widget(BasSehife(name="bas"))
        sm.add_widget(KemerlerEkrani(name="kemerler"))
        sm.add_widget(QuizEkrani(name="quiz"))
        sm.add_widget(TaymerEkrani(name="taymer"))
        sm.add_widget(LugetEkrani(name="luget"))
        return sm


if __name__ == "__main__":
    JudoInstructorApp().run()

