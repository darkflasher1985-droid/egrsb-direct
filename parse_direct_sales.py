#!/usr/bin/env python3
"""
Собирает единый каталог позиций из всех активных прямых продаж bankrot.gov.by:
- 18+ объявлений со структурированными лотами прямо в JSON API
- Прикреплённые файлы .xlsx, .xls, .docx и текстовые .pdf
- Пропускает сканы и битый OCR, честно вынося их на отдельный лист отчёта.
"""

import json
import os
import re
import datetime
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import xlrd
import docx
import pdfplumber
import pymupdf

TODAY = datetime.date.today()
CACHE_PATH = "/home/user/bankrot-app/data/cache.json"
MANIFEST_PATH = "/tmp/direct_all/manifest.json"
OUT_JSON = "/home/user/bankrot-app/data/direct_items.json"
OUT_XLSX = "/home/user/direct_sales_catalog.xlsx"

UNIT_SET = {
    "шт", "шт.", "ш", "компл", "компл.", "к-т", "ком", "кг", "кг.", "г", "гр",
    "т", "т.", "л", "л.", "м", "м.", "п.м", "п.м.", "м.п", "м.п.", "пог.м", "пог. м",
    "м2", "м²", "кв.м", "кв. м", "м3", "м³", "куб.м", "уп", "уп.", "упак", "упак.",
    "пар", "пара", "рул", "рул.", "рулон", "лист", "пач", "пач.", "пачка", "бан",
    "банка", "меш", "меш.", "кор", "кор.", "короб", "бухт", "бухта", "секц", "секция",
    "наб", "набор", "ед", "ед.", "изд", "флак", "туб", "туба", "ящ", "бутыл", "бут",
    "ведро", "подд", "поддон", "конт", "модуль", "канистр", "бал", "баллон", "пос",
    "мл", "см", "мм", "тыс.шт", "тыс. шт", "пал", "палл", "паллет", "шт/компл",
}

SKIP_NAME_PATTERNS = re.compile(
    r"^(итого|всего|итог\b|подпись|управляющ|директор|председател|утверждаю|"
    r"согласовано|наименование|название|n\s*п/п|№\s*п/п|п/п|примечание|"
    r"страница\s+\d|лист\s+\d|комиссия|члены комиссии|дата\s+составления|"
    r"м\.п\.|общая\s+стоимость|всего\s+наименований|оценочная\s+стоимость|"
    r"оборотные\s+активы|основные\s+средства\s+итого|стоимость\s+итого|"
    r"по\s+состоянию\s+на|ликвидационная\s+стоимость|руб\.|бел\.\s*руб|"
    r"с\s+учетом\s+ндс|без\s+ндс|снижение\s+на|единица\s+измерения|"
    r"(?:шт|компл|к-т|кг|гр?|т|л|м|м2|м3|м²|м³|уп|упак|пар|пара|рул|рулон|пог\.?\s*м|п\.?\s*м|лист|ед|пач)\.?\s*\d*$)",
    re.I,
)

INVOICE_ONLY_RE = re.compile(r"^\d[\d/\-]*\s+от\s+\d{2}\.\d{2}\.\d{2,4}\b", re.I)

API_CAT_MAP = {
    "Строительство и ремонт": "Стройматериалы и инструмент",
    "Оборудование": "Оборудование и станки",
    "Компьютеры и оргтехника": "Компьютеры, связь и электроника",
    "Телефоны и связь": "Компьютеры, связь и электроника",
    "Фото, видео, оптика": "Компьютеры, связь и электроника",
    "Одежда и товары": "Одежда, обувь и текстиль",
    "Животные и растения": "Сырьё, продукты и агро",
    "Книги и издания": "Посуда, хозтовары и инвентарь",
    "Дебиторская задолженность": "Ценные бумаги и права",
    "Недвижимость": "Недвижимость и участки",
}

# Categories ordered from most specific to generic
CATEGORY_RULES = [
    ("Транспорт и запчасти", re.compile(
        r"\b(автомобил|автомашин|автобус|микроавтобус|грузовик|грузов\w*\s+авт|"
        r"тягач|прицеп|полуприцеп|самосвал|фургон|трактор|комбайн|экскаватор|"
        r"погрузчик|бульдозер|автокран|манипулятор|мотоцикл|скутер|мопед|"
        r"квадроцикл|велосипед|прицеп-дача|катер|лодк|яхт|шевроле|chevrolet|"
        r"ваз|газ-|газель|маз\b|камаз|зил\b|уаз|урал|мтз|амкодор|volkswagen|vw\b|"
        r"mercedes|мерседес|bmw|бмв|audi|ауди|ford|форд|renault|рено|peugeot|пежо|"
        r"citroen|ситроен|opel|опель|toyota|тойота|nissan|ниссан|honda|хонда|"
        r"hyundai|хендай|kia|киа|skoda|шкода|volvo|вольво|scania|скания|daf\b|"
        r"man\s+tg|iveco|ивеко|fiat|фиат|mazda|мазда|mitsubishi|lada|лада|geely|"
        r"шина|шины|покрышк|колес|диск\s+колесн|аккумулятор\s+авт|автозапчаст|"
        r"ступиц|сошник|полуось|кардан|глушител|амортизатор|тормозн|фильтр\s+масл|"
        r"фильтр\s+топлив|фильтр\s+возд|стартер|генератор\s+авт|радиатор|фара|"
        r"бампер|крыло|дверь\s+лев|дверь\s+прав|зеркало\s+задн|сцеплени|подшипник|"
        r"сальник|ремкомплект|шрус|шаровая|сайлентблок|поршень|коленвал|форсунк|"
        r"втулка|прокладка\s+гбц|домкрат|автомойк|видеорегистратор|парктроник|"
        r"навигатор|чехол\s+авт|автокресл|трос\s+буксир|незамерзайк|тосол|антифриз|"
        r"моторное\s+масло|масло\s+моторн|трансмиссионн|синхрониз|кольцо\s+блок|"
        r"сеялк|косилк|борон|культиватор|плуг\b|опрыскивател|подборщик|шнек|вал\b|"
        r"клапан|рычаг|пружин|тяга\b|вкладыш|манжет|шестерн|звездочк|муфта\s+прив|"
        r"ремни?\s+прив|шкив|цапф|ступиц|лемех|культ|окучник|грабл\w*\s+сено|"
        r"насос\s+дозир|кран\s+гидр|цилиндр\s+гидр|гидроцилиндр|гидромотор|"
        r"гидрошланг|рвд\b|шланг\s+семя|семяпровод|агрегат\s+почв|horsch|claas|"
        r"john\s+deere|amazone|lemken|krone|kuhn|vaderstad|kverneland|new\s+holland)", re.I)),
    ("Недвижимость и участки", re.compile(
        r"\b(квартир|жилой\s+дом|дом\s+жилой|коттедж|здани|сооружени|помещени|"
        r"склад\s+кирп|склад\s+мет|гараж|земельн\w*\s+участ|участок\s+зем|"
        r"производственн\w*\s+баз|цех\s+|ангар|нежилое|офисн\w*\s+помещ|"
        r"торгов\w*\s+помещ|машиномест|бокс\s+гар|навес\s+мет|павильон|"
        r"блок-контейнер|бытовк|вагончик|дачн\w*\s+дом)", re.I)),
    ("Компьютеры, связь и электроника", re.compile(
        r"\b(компьютер|пэвм|системн\w*\s+блок|ноутбук|нетбук|ультрабук|планшет|"
        r"моноблок|мини\s*пк|mini\s*pc|сервер|монитор|принтер|мфу|сканер|плоттер|"
        r"ксерокс|копир|проектор|телефон|смартфон|iphone|айфон|samsung\s+galaxy|"
        r"xiaomi|redmi|huawei|nokia|рация|радиостанц|маршрутизатор|роутер|mikrotik|"
        r"коммутатор|свитч|switch|модем|точка\s+доступ|wifi|wi-fi|клавиатур|мыш[ьи]|"
        r"мышка|наушник|гарнитур|колонк|динамик|веб-камер|камера\s+видео|"
        r"видеокамер|видеорегистратор|видеонаблюден|домофон|сигнализаци|"
        r"фотоаппарат|объектив|квадрокоптер|ибп|ups\b|бесперебойник|сетевой\s+фильтр|"
        r"флешк|флеш-накоп|жесткий\s+диск|hdd|ssd|оперативн\w*\s+памят|видеокарт|"
        r"материнск\w*\s+плат|процессор|картридж|тонер|патч-корд|кабель\s+hdmi|"
        r"кабель\s+usb|телевизор|led-тел|smart\s+tv|dvd|плеер|аудиосистем|"
        r"акустическ|микрофон|усилитель\s+звук|пульт\s+управл|шредер|ламинатор|"
        r"брошюратор|детектор\s+валют|счетчик\s+банкнот|источник\s+питан|"
        r"блок\s+питания|адаптер|зарядн\w*\s+устройств|powerbank|повербанк|"
        r"калькулятор|терминал\s+сбора|штрих-код|сканер\s+штрих|номеронабират)", re.I)),
    ("Бытовая техника", re.compile(
        r"\b(холодильник|морозильник|морозильн\w*\s+лар|стиральн\w*\s+машин|"
        r"посудомоечн|сушильн\w*\s+машин|пылесос|утюг|отпаривател|микроволнов|"
        r"свч|духов\w*\s+шкаф|варочн\w*\s+панел|газов\w*\s+пов|плита\s+газов|"
        r"плита\s+электр|электроплит|вытяжк|воздухоочистител|чайник|термопот|"
        r"кофеварк|кофемашин|блендер|миксер|комбайн\s+кухон|мясорубк|тостер|"
        r"мультиварк|хлебопеч|соковыжималк|фритюрниц|гриль|фен\b|плойк|"
        r"обогревател|конвектор|тепловентилятор|радиатор\s+масл|кондиционер|"
        r"сплит|водонагревател|бойлер|кулер\s+для\s+воды|вентилятор\s+быт|"
        r"увлажнител|очистител\s+воздух|весы\s+напольн|весы\s+кухон|"
        r"швейн\w*\s+машин|электрогриль|электрочайник|электробритв|машинк\w*\s+для\s+стриж)", re.I)),
    ("Торговое и складское", re.compile(
        r"\b(pos-?систем|pos-?терминал|кассов\w*\s+аппарат|ккм|фискальн|"
        r"эквайринг|банковск\w*\s+терминал|торгов\w*\s+весы|весы\s+торг|"
        r"весы\s+электр|весы\s+платформ|витрин|прилавок|стеллаж|паллетн|"
        r"рохля|рокл|тележк\w*\s+гидр|штабелер|поддон|паллет|касса\b|"
        r"денежн\w*\s+ящик|манекен|вешал\w*\s+торг|экономпанел|ценникодержат|"
        r"этикет-пистолет|барн\w*\s+станц|линия\s+раздач|тепловой\s+стол|"
        r"мармит|салат-бар|пароконвектомат|тестомес|слайсер|печь\s+для\s+пицц|"
        r"льдогенератор|барный\s+холод|холодильн\w*\s+шкаф|холодильн\w*\s+витрин|"
        r"холодильн\w*\s+горк|ларь\s+мороз|кег\b|термосумк|термоконтейнер|"
        r"стойка\s+ресепшн|ресепшн|ресепшен|гардеробн\w*\s+номер|сейф|"
        r"металлическ\w*\s+шкаф|шкаф\s+архив|шкаф\s+оруж|термопринтер|"
        r"термопринтер|контрольно-кассов|кассовая\s+машин|"
        r"принтер\s+чеков|принтер\s+этикет|дезинфектор|рециркулятор)", re.I)),
    ("Оборудование и станки", re.compile(
        r"\b(станок|токарн|фрезерн|сверлильн|шлифовальн|заточн|гибочн|"
        r"раскройн|кромкооблиц|форматно-раскр|пилорам|деревообраб|"
        r"металлообраб|компрессор|генератор|электростанц|бензогенератор|"
        r"дизель-генер|сварочн|инвертор\s+свар|полуавтомат\s+свар|плазморез|"
        r"пресс\b|гильоти|насос|мотопомп|электродвигат|двигател|редуктор|"
        r"частотник|преобразовател\s+част|теплопушк|пушка\s+теплов|калорифер|"
        r"котел|котёл|горелк|чиллеp|чиллер|сушилк|автоклав|сепаратор|"
        r"смесител\s+промышл|бетономешалк|виброплит|вибротрамб|бензорез|"
        r"перфоратор\s+промышл|отбойный\s+молоток|лебедк|таль\b|тельфер|"
        r"кран-балк|домкрат|конвейер|транспортер|элеватор|дробилк|мельниц|"
        r"гранулятор|упаковщик|вакууматор|термоусадоч|паллетоупаков|"
        r"станци\w*\s+насос|установк\w*\s+|линия\s+производ|агрегат|"
        r"аппарат\s+высокого\s+давлен|мойк\w*\s+высок|керхер|karcher|"
        r"емкост|ёмкост|резервуар|цистерн|бак\s+нерж|бочк\w*\s+мет|"
        r"башня|мачта|трансформатор|щит\s+электр|шкаф\s+управл|"
        r"щит\s+вру|электрощит|стабилизатор\s+напр|выпрямител|электромагнит|"
        r"газоанализатор|манометр|тахометр|осциллограф|нивелир|теодолит|"
        r"мультиметр|оверлок|распошивал|гладильн\w*\s+пресс|вышив\w*\s+маш|"
        r"лазерн\w*\s+станок|плоттер\s+режущ|фольгирован|тигель|"
        r"термопрес|резак|печь\s+муфельн|печь\s+обжиг|барабан|центрифуг)", re.I)),
    ("Стройматериалы и инструмент", re.compile(
        r"\b(мембран|утеплител|минват|пенопласт|пеноплэкс|пенополистир|umatex|теплоизол|"
        r"гипсокартон|профиль\s+cd|профиль\s+ud|профиль\s+uw|профиль\s+cw|профиль\s+пс|профиль\s+пн|"
        r"профиль\s+п[пн]|направляющ|штукатурк|шпатлевк|шпаклевк|клей\s+плит|"
        r"клей\s+для|цемент|бетон|раствор\s+кладоч|смесь\s+сух|грунтовк|"
        r"краска|эмаль|лак\b|олифа|пропитк|антисептик|герметик|пена\s+монтаж|"
        r"силикон|жидкие\s+гвозди|плитк\w*\s+|керамогранит|ламинат|линолеум|"
        r"паркет|плинтус|порог|панель\s+пвх|панель\s+мдф|сайдинг|профнастил|"
        r"металлочерепиц|черепиц|ондулин|шифер|рубероид|гидроизоляц|"
        r"пароизоляц|ветрозащит|геотекстил|сетка\s+фасад|сетка\s+армир|"
        r"сетка\s+рабиц|сетка\s+свар|арматур|швеллер|уголок|труба\s+|"
        r"трубы\s+|фитинг|муфт|отвод|тройник|клапан|задвижк|кран\s+шаров|"
        r"фланец|трос\b|канат|лента\s+|скотч|малярн|дверь|двери|дверн\w*\s+пол|"
        r"дверн\w*\s+короб|наличник|окно\s+пвх|стеклопакет|подоконник|"
        r"отлив|водосток|желоб|кирпич|блок\s+газ|газосиликат|керамзит|"
        r"тротуарн|бордюр|щебень|песок|брус\b|доска|фанера|осб|osb|дсп|двп|мдф|"
        r"кабель|провод|гофр|кабель-канал|короб\s+пвх|розетк|выключател|"
        r"автомат\s+выкл|узо\b|дифавтомат|щиток|корпус\s+пл|бокс\s+мод|щит\s+распред|"
        r"шнур\b|вилка\s+|удлинител|клемм|контакт|штекер|соединител|заглушк|"
        r"светильник|прожектор|лампа|лампочк|светодиод|led\s+лент|патрон|"
        r"саморез|шуруп|гвозд|болт|гайк|шайб|анкер|дюбель|шпильк|хомут|"
        r"крепеж|уголок\s+креп|перфолент|дрель|шуруповерт|перфоратор|болгарк|"
        r"ушм\b|лобзик|пила\s+|циркулярк|рубанок|фрезер|шлифмаш|гравер|"
        r"термофен|строительн\w*\s+фен|краскопульт|пистолет\s+пен|пистолет\s+кле|"
        r"молоток|кувалд|топор|ножовк|стамеск|напильник|натфиль|заклепочн|рулетк|уровень|правило|"
        r"шпатель|кельм|валик|кисть|мастерк|отвертк|ключ\s+|ключи\s+|"
        r"плоскогубц|пассатиж|кусачк|бокорез|струбцин|тиски|наждач|круг\s+отрез|"
        r"диск\s+алмаз|бур\b|сверл|коронка|бита|электрод|проволока\s+свар|"
        r"стремянк|лестниц|леса\s+строит|вышка-тура|тачка\s+строит|"
        r"смесител|унитаз|раковин|умывал|ванна|душев|мойк\w*\s+кух|сифон|шланг\b|"
        r"полотенцесуш|бачок|инсталляц|счетчик\s+воды|счетчик\s+газ|"
        r"счетчик\s+электр|термостат|радиатор\s+отопл|замок|ручк\w*\s+двер|"
        r"петл\w*\s+двер|доводчик|фурнитур|плита\s+(?:пеноп|минерал|базальт|osb|фасад|утеп)|"
        r"вентил|решетк\w*\s+вент|воздуховод|диффузор|переходник\s+пласт|колено\s+пвх)", re.I)),
    ("Мебель и интерьер", re.compile(
        r"\b(стол\b|столы\b|столик|парта|стул\b|стулья|табурет|кресл|диван|"
        r"софа|кушетк|пуф|банкетк|кроват|матрас|шкаф\b|шкафы\b|тумб|комод|"
        r"сервант|буфет|полк\w*\s+|этажерк|вешалк|зеркал|картин|часы\s+наст|"
        r"жалюзи|шторы|гардин|карниз|ковер|ковёр|коврик|дорожк\w*\s+ковр|"
        r"светильник\s+наст|торшер|бра\b|люстр|ваза|фигурк|статуэтк|декор|"
        r"горшок\s+цвет|кашпо|кухонн\w*\s+гарнитур|стенка|прихож|спальн|"
        r"офисн\w*\s+перегородк|перегородк|доска\s+маркер|доска\s+магнит|"
        r"доска\s+пробк|флипчарт|стойка\s+одежд|скамь|лавочк|лавка)", re.I)),
    ("Одежда, обувь и текстиль", re.compile(
        r"\b(куртк|пальто|пуховик|ветровк|плащ|пиджак|брюки|джинс|шорты|"
        r"юбк|плать|рубашк|сорочк|футболк|майк|толстовк|свитер|джемпер|"
        r"кофт|кардиган|жилет|костюм|комбинезон|полукомбин|халат|фартук|"
        r"спецодежд|спецобув|ботинк|сапог|туфл|кроссовк|кеды|сандал|тапочк|"
        r"валенк|галош|шапк|кепк|бейсболк|перчатк|рукавиц|краги|шарф|носк|"
        r"колгот|белье\s+постел|пододеяльн|простын|наволочк|одеял|подушк|"
        r"плед|покрывал|полотенц|скатерт|салфетк|ткань|полотно|пряж|"
        r"рюкзак|сумк|чемодан|портфел|ремень|пояс|каска|очки\s+защит|"
        r"респиратор|наушник\w*\s+противош|наколенник|сигнальн)", re.I)),
    ("Посуда, хозтовары и инвентарь", re.compile(
        r"\b(кастрюл|сковород|сотейник|противень|форма\s+для|чайник\s+нерж|"
        r"тарелк|чашк|кружк|стакан|бокал|рюмк|графин|кувшин|блюд|миск|салатник|"
        r"ложка|вилка|нож\s+кух|половник|лопатк|венчик|терк|дуршлаг|сито|"
        r"доска\s+раздел|поднос|контейнер\s+пищ|термос|бутылк|банка\s+стекл|"
        r"крышк|ведро|таз\b|швабр|щетк|веник|совок|метл|грабли|лопат|тяпк|"
        r"вилы|лейк|шланг\s+полив|корзин|урна|мусорн\w*\s+бак|пакет|мешк|"
        r"губк|тряпк|мыло|порошок\s+стир|моющее|средство\s+чист|дезсредств|"
        r"туалетн\w*\s+бумаг|освежител|канцеляр|бумага\s+а4|папка|скоросшиват|"
        r"ручка\s+шар|маркер|блокнот|тетрад|степлер|дырокол|ножниц|линейк|"
        r"огнетушител|аптечк|фонар|игрушк|мяч\b|тренажер|гантел|штанга|"
        r"бильярд|теннис|лыж|санки|палатк|спальник|удочк|мангал|шампур|"
        r"зонт|книга|журнал|рамка\s+для|канистр|фляг|бидон|коляск|велотренаж)", re.I)),
    ("Сырьё, продукты и агро", re.compile(
        r"\b(мука|сахар|соль|крупа|рис\b|гречк|макарон|масло\s+раст|уксус|"
        r"соус|кетчуп|майонез|приправ|специ|чай\b|кофе|какао|шоколад|конфет|"
        r"печенье|снек|сок\b|напиток|вода\s+питев|пив[оа]|вин[оа]|молоко|сыр\b|"
        r"творог|сметан|йогурт|кефир|колбас|сосиск|мясо|рыб[аы]|яйц|хлеб|"
        r"дрожж|корм\s+|комбикорм|зерн|пшениц|ячмен|кукуруз|овес|семен|"
        r"удобрен|селитр|гербицид|пестицид|фунгицид|торф|грунт|субстрат|"
        r"щепа|пеллет|дров|уголь|топлив|солярк|бензин|дизтоплив|смазк|"
        r"металлолом|лом\s+ч|лом\s+цв|макулатур|стеклобой|отход|вторичн|"
        r"заготовк|сырь[её]|реактив|химикат|кислот|щелоч|спирт|растворител|"
        r"эфир|красител|пигмент|смола|воск|парафин|глицерин|азот|кислород)", re.I)),
    ("Ценные бумаги и права", re.compile(
        r"\b(акци[ияй]|доля\s+в\s+уставн|облигац|вексель|товарн\w*\s+знак|"
        r"торгов\w*\s+марк|патент|лицензи|домен|сайт\b|дебиторск|право\s+требов|"
        r"нематериальн|программн\w*\s+обесп|франшиз|сертификат|вещн\w*\s+прав)", re.I)),
]


def classify(name, fallback="Иное"):
    s = (name or "").strip()
    if not s:
        return fallback
    for cat, pat in CATEGORY_RULES:
        if pat.search(s):
            return cat
    return fallback


def parse_num(val):
    if val is None:
        return None
    if isinstance(val, (int, float)):
        if val != val:
            return None
        return float(val)
    s = str(val).replace("\xa0", " ").replace("\u2009", " ").replace(" ", "")
    s = s.replace("р.", "").replace("руб.", "").replace("руб", "").replace("BYN", "").replace("byn", "")
    s = s.replace("'", "").replace("`", "").strip()
    if not s or s in ("-", "—", "–", "н/д", "нет", "*"):
        return None
    # Handle comma decimal vs thousands separator
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) in (1, 2, 3, 4):
            s = parts[0] + "." + parts[1]
        elif len(parts) > 2:
            s = "".join(parts)
        else:
            s = s.replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return None
    try:
        v = float(m.group(0))
        if v < 0 or v > 1e10:
            return None
        return v
    except Exception:
        return None


def clean_str(v):
    if v is None:
        return ""
    s = str(v).replace("\xa0", " ").replace("\r", " ").replace("\n", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def is_junk_name(name):
    s = clean_str(name)
    if len(s) < 3:
        return True
    if SKIP_NAME_PATTERNS.match(s):
        return True
    # Pure numbers/punctuation
    letters = re.findall(r"[A-Za-zА-Яа-яЁё]", s)
    if len(letters) < 2:
        return True
    # Column numbering rows like "1 2 3 4"
    if re.fullmatch(r"[\d\s.,/-]+", s):
        return True
    # Section total lines
    low = s.lower()
    if low.startswith(("итого", "всего по", "всего:", "итог по", "в том числе:", "в т.ч.", "итого с", "итого без")):
        return True
    if re.match(r"^\d+/\d+\s+(специальная|основные|оборотные|сырь|материал|инвентар)", low):
        return True
    if re.match(r"^раздел\s+\d", low):
        return True
    # Signature/footer boilerplate
    if any(k in low for k in ["управляющий по делу", "подпись", "м.п.", "сведения об имуществе",
                               "настоящий перечень", "составил", "утвердил", "принял", "сдал",
                               "протокол собрания", "решением собрания", "банкротств", "плана ликвидации"]):
        if len(s) > 35:
            return True
    return False


def is_cyrillic_readable(text):
    if not text:
        return False
    cyr = len(re.findall(r"[А-Яа-яЁё]", text))
    alpha = len(re.findall(r"[A-Za-zА-Яа-яЁё]", text))
    if alpha < 10:
        return False
    return (cyr / alpha) >= 0.45


def date_in_header_active(hdr):
    """Checks if header mentions a date range like 'с 19.11.2026 по 18.12.2026' covering TODAY."""
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{4})\s*(?:по|-|—)\s*(\d{2})\.(\d{2})\.(\d{4})", hdr)
    if not m:
        return False
    try:
        d1 = datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        d2 = datetime.date(int(m.group(6)), int(m.group(5)), int(m.group(4)))
        return d1 <= TODAY <= d2
    except Exception:
        return False


def detect_columns(header_rows):
    """
    Takes 1-3 merged header rows (list of lists of strings) and maps column indices:
    name, unit, qty, unit_price, total_price, price_note, fallback_prices
    Forward-fills blank horizontal cells in upper header rows (for merged Excel/PDF headers).
    """
    ncols = max((len(r) for r in header_rows), default=0)
    if ncols == 0:
        return None
    filled_rows = []
    for ri, r in enumerate(header_rows):
        fr = []
        last = ""
        for c in range(ncols):
            v = clean_str(r[c]) if c < len(r) else ""
            if v:
                last = v
                fr.append(v)
            elif ri < len(header_rows) - 1 and last and re.search(r"стоимост|оценочн|снижен|скидк|цен", last.lower()) and not re.search(r"план\s+ликвидац|имущество\s+ооо", last.lower()):
                fr.append(last)
            else:
                fr.append("")
        filled_rows.append(fr)

    col_texts = []
    bottom_texts = []
    for c in range(ncols):
        parts = []
        for r in filled_rows:
            t = r[c]
            if t and (not parts or parts[-1] != t):
                parts.append(t)
        col_texts.append(" ".join(parts).lower())
        bottom_texts.append(filled_rows[-1][c].lower() if filled_rows else "")

    name_idx = None
    unit_idx = None
    qty_candidates = []
    unit_price_candidates = []   # (score, idx, label)
    total_price_candidates = []  # (score, idx, label)
    any_price_candidates = []    # (score, idx, label)

    for i, t in enumerate(col_texts):
        bt = bottom_texts[i]
        if not t:
            continue
        if re.fullmatch(r"(№|n|№\s*п/п|п/п|№\s*списка|№\s*из\s*аво|код|арт\.?|инв\.?\s*№|номер|id)", bt or t):
            continue
        if re.search(r"номенклатур.*номер|инв\.?\s*№|артикул", bt or t):
            continue
        if re.search(r"наименован|названи|номенклатур|имуществ|оборотн\w*\s+актив|объект\s+оценк|основн\w*\s+средств|товар|специальная\s+оснастка", bt or t):
            if "вид" not in (bt or t) or "наименован" in (bt or t):
                if not re.search(r"колич|сумма|цена|руб|ед\.?\s*изм|оценочн|снижен|скидк", bt or t):
                    if name_idx is None:
                        name_idx = i
                    continue
        if re.search(r"ед\.?\s*изм|единица\s+изм", bt or t):
            if unit_idx is None:
                unit_idx = i
            continue
        if re.search(r"кол-?\s*во|количеств|коли-?\s*чество", bt or t):
            qty_candidates.append(i)
            continue

        is_price = bool(re.search(r"цен[аы]|стоимост|сумма|byn|бел\.?\s*руб|ликвидацион|результат|оценочн", t))
        if not is_price:
            continue
        # Exclude pure note/decision columns or qty sub-columns inside price groups
        if re.search(r"документ|подтверждающ|протокол|решение", t):
            continue
        if bt and re.fullmatch(r"количество|кол-во", bt.strip()):
            qty_candidates.append(i)
            continue

        score = 10
        if date_in_header_active(t):
            score += 60
        if re.search(r"снижен|скидк|продаж|реализац|ликвидац|текущ|итогов\w*\s+цен|-\s*\d+\s*%", t):
            score += 35
        if re.search(r"с\s+ндс|с\s+учетом\s+ндс", t):
            score += 12
        if re.search(r"первоначальн|начальн", t):
            score -= 10
        if re.search(r"19\.01\.2027|последующ", t):
            score -= 30
        if re.search(r"по\s+18\.11\.2026|по\s+\d{2}\.10\.2026|по\s+\d{2}\.09\.2026", t):
            score -= 25

        short_lbl = col_texts[i][:70].strip()
        is_unit = bool(re.search(r"за\s+ед|на\s+ед|за\s+1|единиц|цена\b", t)) and not re.search(r"итого|общая\s+цен|общая\s+стоим|сумма|с\s+учетом\s+колич", t)
        is_total = bool(re.search(r"стоимост|итого|общая\s+цен|общая\s+стоим|сумма|с\s+учетом\s+колич", t)) and not re.search(r"за\s+ед|на\s+ед", t)

        if is_unit:
            unit_price_candidates.append((score, i, short_lbl))
        elif is_total:
            total_price_candidates.append((score, i, short_lbl))
        else:
            any_price_candidates.append((score, i, short_lbl))

    # Fallback: if header row had custom name title (like "10/10 Специальная оснастка") right before unit/qty
    if name_idx is None and unit_idx is not None and unit_idx > 0:
        name_idx = unit_idx - 1

    unit_price_candidates.sort(key=lambda x: (-x[0], -x[1]))
    total_price_candidates.sort(key=lambda x: (-x[0], -x[1]))
    any_price_candidates.sort(key=lambda x: (-x[0], -x[1]))

    qty_idx = qty_candidates[-1] if qty_candidates else None
    up_idx, up_lbl = (unit_price_candidates[0][1], unit_price_candidates[0][2]) if unit_price_candidates else (None, "")
    tp_idx, tp_lbl = (total_price_candidates[0][1], total_price_candidates[0][2]) if total_price_candidates else (None, "")

    if up_idx is None and tp_idx is None and any_price_candidates:
        up_idx, up_lbl = any_price_candidates[0][1], any_price_candidates[0][2]
    elif up_idx is None and any_price_candidates:
        for sc, idx, lbl in any_price_candidates:
            if idx != tp_idx:
                up_idx, up_lbl = idx, lbl
                break

    if name_idx is None:
        return None
    if up_idx is None and tp_idx is None:
        return None

    prefer_total_for_unit = False
    if tp_idx is not None and up_idx is not None:
        t_score = total_price_candidates[0][0] if total_price_candidates else -99
        u_score = unit_price_candidates[0][0] if unit_price_candidates else -99
        if t_score > u_score + 10:
            prefer_total_for_unit = True

    all_fallbacks = []
    for lst in (unit_price_candidates, total_price_candidates, any_price_candidates):
        for sc, idx, lbl in lst:
            all_fallbacks.append((sc, idx, lbl))
    all_fallbacks.sort(key=lambda x: (-x[0], -x[1]))

    return {
        "name": name_idx,
        "unit": unit_idx,
        "qty": qty_idx,
        "unit_price": up_idx,
        "total_price": tp_idx,
        "price_note": (tp_lbl if (prefer_total_for_unit or not up_lbl) else up_lbl),
        "prefer_total_for_unit": prefer_total_for_unit,
        "fallbacks": [(idx, lbl) for _, idx, lbl in all_fallbacks],
    }


def is_header_row(row):
    joined = " ".join(clean_str(c).lower() for c in row if c is not None)
    if not joined or len(joined) > 600:
        return False
    hits = 0
    for kw in ["наименован", "названи", "номенклатур", "оборудован", "товар", "объект оценки",
               "имуществ", "цен", "стоимост", "кол-во", "колич", "ед. изм", "ед.изм", "единица", "сумма"]:
        if kw in joined:
            hits += 1
    # Check it's not a regular product row mentioning "стоимость" accidentally
    nums = sum(1 for c in row if parse_num(c) is not None and len(clean_str(c)) <= 14)
    return hits >= 2 and nums <= 1


def extract_rows_from_table(rows, meta, source_label, file_name):
    """Generic table extractor used for xlsx, xls, docx, and pdfplumber tables."""
    items = []
    col_map = None
    pending_group_name = None
    i = 0
    n = len(rows)
    while i < n:
        r = [clean_str(c) for c in rows[i]]
        if not any(r):
            i += 1
            continue

        # Detect header (possibly 1-2 rows deep)
        if is_header_row(r):
            hdr_rows = [r]
            j = i + 1
            while j < min(i + 3, n):
                rn = [clean_str(c) for c in rows[j]]
                rj = " ".join(rn).lower()
                if any(k in rj for k in ["наименован", "колич", "сумма", "цена", "руб", "вид,", "номенклат", "1 2 3"]) and \
                        not (len(rn) > 1 and re.fullmatch(r"\d+\.?", rn[0]) and sum(1 for x in rn if parse_num(x) is not None) >= 2):
                    if re.fullmatch(r"[\d\s]+", rj.strip()):
                        j += 1
                        break
                    hdr_rows.append(rn)
                    j += 1
                else:
                    break
            cm = detect_columns(hdr_rows)
            if cm:
                col_map = cm
                pending_group_name = None
                i = j
                continue

        if col_map is None:
            i += 1
            continue

        # Skip pure column-index row ("1", "2", "3", ...)
        non_empty = [c for c in r if c]
        if len(non_empty) >= 2 and all(re.fullmatch(r"\d{1,2}\.?", c) for c in non_empty[:4]):
            try:
                vals = [int(c.rstrip(".")) for c in non_empty[:4]]
                if vals == list(range(vals[0], vals[0] + len(vals))):
                    i += 1
                    continue
            except Exception:
                pass

        ni = col_map["name"]
        raw_name = r[ni] if ni < len(r) else ""
        qty = parse_num(r[col_map["qty"]]) if (col_map["qty"] is not None and col_map["qty"] < len(r)) else None
        unit = r[col_map["unit"]] if (col_map["unit"] is not None and col_map["unit"] < len(r)) else ""
        if unit and len(unit) > 14:
            unit = ""

        up = parse_num(r[col_map["unit_price"]]) if (col_map["unit_price"] is not None and col_map["unit_price"] < len(r)) else None
        tp = parse_num(r[col_map["total_price"]]) if (col_map["total_price"] is not None and col_map["total_price"] < len(r)) else None
        price_note = col_map["price_note"]

        # Fallback if primary price column holds text like "договорная"
        if (up is None or up <= 0) and (tp is None or tp <= 0):
            for f_idx, f_lbl in col_map.get("fallbacks", []):
                if f_idx < len(r):
                    fv = parse_num(r[f_idx])
                    if fv is not None and fv > 0:
                        up = fv
                        tp = round(fv * qty, 2) if (qty and qty > 0) else fv
                        price_note = f_lbl + " (резервный столбец)"
                        break

        # Track group name for PDFs that put part name on row above invoice line ("Втулка" -> "0948950 от 31.05.22")
        if (up is None or up <= 0) and (tp is None or tp <= 0):
            if raw_name and not is_junk_name(raw_name) and not INVOICE_ONLY_RE.match(raw_name):
                pending_group_name = raw_name
            i += 1
            continue

        if not raw_name:
            i += 1
            continue

        if INVOICE_ONLY_RE.match(raw_name) and pending_group_name:
            name = f"{pending_group_name} ({raw_name})"
        else:
            name = raw_name
            if not is_junk_name(raw_name):
                pending_group_name = None

        if is_junk_name(name):
            i += 1
            continue

        if qty is not None and (qty <= 0 or qty > 1_000_000):
            qty = None

        if col_map["prefer_total_for_unit"] and tp is not None and tp > 0:
            if qty and qty > 0:
                up = round(tp / qty, 2)
            else:
                up = tp
        else:
            if up is None and tp is not None:
                if qty and qty > 0:
                    up = round(tp / qty, 2)
                else:
                    up = tp
            elif tp is None and up is not None and qty is not None:
                tp = round(up * qty, 2)

        name = re.sub(r"^\d{1,4}\.\s+", "", name).strip()
        if len(name) > 260:
            name = name[:257].rstrip() + "…"

        items.append({
            "category": classify(name),
            "name": name,
            "unitPrice": round(up, 2) if up is not None else None,
            "totalPrice": round(tp, 2) if tp is not None else None,
            "qty": round(qty, 3) if qty is not None else None,
            "unit": unit,
            "priceNote": price_note,
            "source": source_label,
            "fileName": file_name,
            "uid": meta["uid"],
            "region": meta["regionName"],
            "debtor": meta["debtorName"],
            "manager": meta["managerName"],
            "phone": meta["phones"],
            "email": meta["emails"],
            "published": meta["published"],
            "siteUrl": meta["siteUrl"],
        })
        i += 1

    return items


def parse_pdf_fallback_coords(pdf_path, meta, file_name):
    """Fallback for borderless text PDFs: groups words by Y line and finds rightmost numeric price."""
    items = []
    doc = pymupdf.open(pdf_path)
    for pg in doc:
        words = pg.get_text("words")  # (x0,y0,x1,y1,word,blk,ln,wn)
        if not words:
            continue
        words.sort(key=lambda w: (round(w[1] / 3.0), w[0]))
        lines = []
        for w in words:
            if not lines or abs(w[1] - lines[-1][0][1]) > 4.5:
                lines.append([w])
            else:
                lines[-1].append(w)
        for lw in lines:
            lw.sort(key=lambda w: w[0])
            txt = " ".join(w[4] for w in lw).strip()
            if len(txt) < 8 or is_junk_name(txt):
                continue
            # Look for trailing price pattern: "... 12,34" or "... 1 234,56"
            m = re.match(r"^(?:\d{1,4}\.?\s+)?(.+?)\s+(\d{1,3}(?:[\s\xa0]\d{3})*[.,]\d{2})(?:\s+\d{1,3}(?:[\s\xa0]\d{3})*[.,]\d{2})*\s*$", txt)
            if not m:
                continue
            nm = clean_str(m.group(1))
            # Capture last price on line (usually discounted/final price!)
            prices = re.findall(r"\d{1,3}(?:[\s\xa0]\d{3})*[.,]\d{2}", txt)
            price_val = parse_num(prices[-1]) if prices else None
            if not price_val or price_val <= 0 or is_junk_name(nm):
                continue
            # Strip trailing unit/qty tokens from name if present
            nm = re.sub(r"\s+(шт\.?|компл\.?|кг|м2|м²|м3|уп\.?|пара|рул\.?|л)\s+\d+(?:[.,]\d+)?$", "", nm, flags=re.I).strip()
            if is_junk_name(nm):
                continue
            items.append({
                "category": classify(nm),
                "name": nm[:260],
                "unitPrice": round(price_val, 2),
                "totalPrice": round(price_val, 2),
                "qty": None,
                "unit": "",
                "priceNote": "PDF текст (проверьте цену/кол-во)",
                "source": "PDF (текст)",
                "fileName": file_name,
                "uid": meta["uid"],
                "region": meta["regionName"],
                "debtor": meta["debtorName"],
                "manager": meta["managerName"],
                "phone": meta["phones"],
                "email": meta["emails"],
                "published": meta["published"],
                "siteUrl": meta["siteUrl"],
            })
    doc.close()
    return items


def parse_file(m):
    p = m["path"]
    ext = m["ext"]
    fn = m["name"]
    if not m.get("ok") or not os.path.exists(p):
        return [], "Ошибка скачивания", m.get("error", "")

    try:
        if ext == "xlsx":
            wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
            all_items = []
            for sn in wb.sheetnames:
                rows = list(wb[sn].iter_rows(values_only=True))
                all_items.extend(extract_rows_from_table(rows, m, "XLSX", fn))
            wb.close()
            if all_items:
                return all_items, "OK", f"Разобрано позиций: {len(all_items)}"
            return [], "Пусто/нестандартная таблица", "Не удалось определить колонки цен"

        if ext == "xls":
            wb = xlrd.open_workbook(p)
            all_items = []
            for sn in wb.sheet_names():
                sh = wb.sheet_by_name(sn)
                rows = [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
                all_items.extend(extract_rows_from_table(rows, m, "XLS", fn))
            if all_items:
                return all_items, "OK", f"Разобрано позиций: {len(all_items)}"
            return [], "Пусто/нестандартная таблица", "Не удалось определить колонки цен"

        if ext == "docx":
            dd = docx.Document(p)
            all_items = []
            for t in dd.tables:
                rows = [[c.text for c in tr.cells] for tr in t.rows]
                all_items.extend(extract_rows_from_table(rows, m, "DOCX", fn))
            if all_items:
                return all_items, "OK", f"Разобрано позиций: {len(all_items)}"
            return [], "Пусто/нестандартная таблица", "Не найдено таблиц с ценами"

        if ext == "pdf":
            doc = pymupdf.open(p)
            sample_text = "\n".join(pg.get_text("text") for pg in doc[:3])
            pages = len(doc)
            doc.close()
            if len(sample_text.strip()) < 60:
                return [], "Скан (нужен OCR)", f"Изображение без текстового слоя ({pages} стр.)"
            if not is_cyrillic_readable(sample_text):
                return [], "Битый текстовый слой (OCR)", f"Нечитаемая кодировка текста ({pages} стр.)"

            all_items = []
            # pdfplumber table extraction across all pages, carrying col_map across pages!
            with pdfplumber.open(p) as pdf:
                all_rows = []
                for pg in pdf.pages:
                    tbls = pg.extract_tables() or []
                    for tbl in tbls:
                        all_rows.extend(tbl)
            if all_rows:
                all_items = extract_rows_from_table(all_rows, m, "PDF (таблица)", fn)

            # Fallback if pdfplumber missed tables or returned almost nothing
            if len(all_items) < 2:
                fb = parse_pdf_fallback_coords(p, m, fn)
                if len(fb) > len(all_items):
                    all_items = fb

            if all_items:
                return all_items, "OK", f"Разобрано позиций: {len(all_items)} ({pages} стр.)"
            return [], "Нестандартная вёрстка PDF", f"Текст есть ({pages} стр.), но таблицу цен распознать не удалось"

        return [], f"Неподдерживаемый формат .{ext}", ""
    except Exception as e:
        return [], "Ошибка разбора", str(e)[:120]


def main():
    cache = json.load(open(CACHE_PATH, encoding="utf-8"))
    manifest = json.load(open(MANIFEST_PATH, encoding="utf-8"))

    act_directs = [x for x in cache["items"] if x["type"] == "direct" and x["isActive"]]
    print(f"Active direct announcements: {len(act_directs)}")

    all_items = []
    file_report = []

    # 1. API-structured direct lots (announcements WITHOUT docs, OR with >=2 real lots already in API!)
    api_ann_count = 0
    for x in act_directs:
        lots = x.get("lots") or []
        docs = x.get("documents") or []
        # Skip single placeholder lot like "товары согласно списка" when docs exist
        if docs and len(lots) == 1:
            continue
        if lots:
            api_ann_count += 1
            meta_phones = ", ".join((x.get("contacts") or {}).get("phones") or [])
            meta_emails = ", ".join((x.get("contacts") or {}).get("emails") or [])
            for l in lots:
                nm = clean_str(l.get("name"))
                if not nm:
                    continue
                price = l.get("startPrice") or l.get("minimalPrice")
                if not price or price <= 0:
                    continue
                raw_fb = l.get("categoryName") or "Иное"
                fb_cat = API_CAT_MAP.get(raw_fb, raw_fb)
                all_items.append({
                    "category": classify(nm, fallback=fb_cat),
                    "name": nm[:260],
                    "unitPrice": round(float(price), 2),
                    "totalPrice": round(float(price), 2),
                    "qty": 1.0,
                    "unit": "лот",
                    "priceNote": "Лот напрямую из API ЕГРСБ",
                    "source": "API ЕГРСБ",
                    "fileName": "",
                    "uid": x["uid"],
                    "region": x.get("regionName") or "",
                    "debtor": x.get("debtorName") or "",
                    "manager": x.get("managerName") or "",
                    "phone": meta_phones,
                    "email": meta_emails,
                    "published": (x.get("published") or "")[:10],
                    "siteUrl": x.get("siteUrl") or "",
                })

    print(f"API-structured direct items: {len(all_items)} (from {api_ann_count} announcements)")

    # 2. Parse all 48 attached files
    parsed_files_ok = 0
    file_items_total = 0
    for m in manifest:
        f_items, status, note = parse_file(m)
        all_items.extend(f_items)
        file_items_total += len(f_items)
        if status == "OK":
            parsed_files_ok += 1
        file_report.append({
            "uid": m["uid"],
            "doc_id": m["doc_id"],
            "fileName": m["name"],
            "ext": m["ext"].upper(),
            "sizeKb": round((m.get("size") or 0) / 1024, 1),
            "status": status,
            "itemsCount": len(f_items),
            "note": note,
            "debtor": m["debtorName"],
            "region": m["regionName"],
            "phone": m["phones"],
            "siteUrl": m["siteUrl"],
        })
        print(f"  [{status:24s}] {m['ext']:4s} {m['doc_id']}  cnt={len(f_items):5d}  {m['name'][:55]}")

    print(f"\nFiles parsed OK: {parsed_files_ok}/{len(manifest)}  |  File items: {file_items_total}  |  GRAND TOTAL ITEMS: {len(all_items)}")

    # Stats
    by_cat = Counter(it["category"] for it in all_items)
    by_reg = Counter(it["region"] for it in all_items)
    by_src = Counter(it["source"] for it in all_items)
    print("\n=== BY CATEGORY ===")
    for k, v in by_cat.most_common():
        print(f"  {k:34s} {v:6d}")
    print("\n=== BY SOURCE ===")
    for k, v in by_src.most_common():
        print(f"  {k:20s} {v:6d}")

    # Save JSON
    payload = {
        "generatedAt": f"{TODAY.isoformat()}T22:25:00+03:00",
        "announcementsCount": len(act_directs),
        "filesTotal": len(manifest),
        "filesParsedOk": parsed_files_ok,
        "itemsCount": len(all_items),
        "byCategory": [{"name": k, "count": v} for k, v in by_cat.most_common()],
        "byRegion": [{"name": k, "count": v} for k, v in by_reg.most_common()],
        "files": file_report,
        "items": all_items,
    }
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, separators=(",", ":"))
    print(f"\nSaved JSON: {OUT_JSON} ({os.path.getsize(OUT_JSON)/1024:.1f} KB)")

    # Build Excel workbook
    build_xlsx(payload, OUT_XLSX)
    print(f"Saved XLSX: {OUT_XLSX} ({os.path.getsize(OUT_XLSX)/1024:.1f} KB)")


def build_xlsx(payload, path):
    wb = openpyxl.Workbook()

    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    sub_fill = PatternFill("solid", fgColor="E8EEF6")
    ok_fill = PatternFill("solid", fgColor="DEF7EC")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")
    hdr_font = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
    bold_font = Font(bold=True, size=10, name="Calibri")
    link_font = Font(color="1D4ED8", underline="single", size=10, name="Calibri")
    thin = Side(border_style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- Sheet 1: Сводка ---
    ws1 = wb.active
    ws1.title = "Сводка"
    ws1.views.sheetView[0].showGridLines = True

    ws1["A1"] = "Каталог позиций — прямые продажи bankrot.gov.by"
    ws1["A1"].font = Font(bold=True, size=14, color="1E3A5F")
    ws1.merge_cells("A1:D1")
    ws1["A2"] = f"Сформировано: {TODAY.strftime('%d.%m.%Y')}  •  Активных объявлений: {payload['announcementsCount']}  •  Всего позиций: {payload['itemsCount']:,}".replace(",", " ")
    ws1["A2"].font = Font(size=10, color="4B5563")
    ws1.merge_cells("A2:D2")

    kpis = [
        ("Активных объявлений прямых продаж", payload["announcementsCount"]),
        ("Всего прикреплённых файлов", payload["filesTotal"]),
        ("Файлов успешно разобрано", payload["filesParsedOk"]),
        ("Файлов-сканов / без авторазбора", payload["filesTotal"] - payload["filesParsedOk"]),
        ("Всего позиций в каталоге (лист «Позиции»)", payload["itemsCount"]),
    ]
    r = 4
    ws1.cell(r, 1, "Показатель").font = hdr_font
    ws1.cell(r, 1).fill = navy_fill
    ws1.cell(r, 2, "Значение").font = hdr_font
    ws1.cell(r, 2).fill = navy_fill
    r += 1
    for lbl, val in kpis:
        ws1.cell(r, 1, lbl).border = border
        c = ws1.cell(r, 2, val)
        c.font = bold_font
        c.number_format = "#,##0"
        c.border = border
        r += 1

    r += 1
    ws1.cell(r, 1, "По категориям").font = hdr_font
    ws1.cell(r, 1).fill = navy_fill
    ws1.cell(r, 2, "Позиций").font = hdr_font
    ws1.cell(r, 2).fill = navy_fill
    ws1.cell(r, 3, "По регионам").font = hdr_font
    ws1.cell(r, 3).fill = navy_fill
    ws1.cell(r, 4, "Позиций").font = hdr_font
    ws1.cell(r, 4).fill = navy_fill
    r += 1
    cats = payload["byCategory"]
    regs = payload["byRegion"]
    for idx in range(max(len(cats), len(regs))):
        if idx < len(cats):
            ws1.cell(r, 1, cats[idx]["name"]).border = border
            cc = ws1.cell(r, 2, cats[idx]["count"])
            cc.number_format = "#,##0"
            cc.border = border
        if idx < len(regs):
            ws1.cell(r, 3, regs[idx]["name"]).border = border
            cr = ws1.cell(r, 4, regs[idx]["count"])
            cr.number_format = "#,##0"
            cr.border = border
        r += 1

    ws1.column_dimensions["A"].width = 40
    ws1.column_dimensions["B"].width = 14
    ws1.column_dimensions["C"].width = 24
    ws1.column_dimensions["D"].width = 14

    # --- Sheet 2: Позиции ---
    ws2 = wb.create_sheet("Позиции")
    headers2 = [
        "Категория",
        "Наименование позиции",
        "Цена за ед. (BYN)",
        "Кол-во",
        "Ед. изм.",
        "Сумма / цена строки (BYN)",
        "Откуда цена (примечание)",
        "Регион",
        "Должник",
        "Управляющий",
        "Телефон",
        "Источник",
        "Файл",
        "Дата публ.",
        "Ссылка ЕГРСБ",
    ]
    widths2 = [28, 52, 16, 10, 10, 18, 34, 16, 28, 26, 20, 14, 34, 12, 24]
    ws2.append(headers2)
    ws2.row_dimensions[1].height = 28
    for c_idx, w in enumerate(widths2, 1):
        cell = ws2.cell(1, c_idx)
        cell.font = hdr_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws2.column_dimensions[get_column_letter(c_idx)].width = w

    # Sort nicely: category -> unitPrice ascending (nulls last)
    sorted_items = sorted(
        payload["items"],
        key=lambda x: (x["category"], x["unitPrice"] is None, x["unitPrice"] or 0, x["name"].lower())
    )
    for row_idx, it in enumerate(sorted_items, 2):
        ws2.append([
            it["category"],
            it["name"],
            it["unitPrice"],
            it["qty"],
            it["unit"],
            it["totalPrice"],
            it["priceNote"],
            it["region"],
            it["debtor"],
            it["manager"],
            it["phone"],
            it["source"],
            it["fileName"],
            it["published"],
            it["siteUrl"],
        ])
        if it["unitPrice"] is not None:
            ws2.cell(row_idx, 3).number_format = "#,##0.00"
        if it["totalPrice"] is not None:
            ws2.cell(row_idx, 6).number_format = "#,##0.00"
        if it["siteUrl"]:
            lc = ws2.cell(row_idx, 15)
            lc.hyperlink = it["siteUrl"]
            lc.value = "Открыть объявление"
            lc.font = link_font

    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:{get_column_letter(len(headers2))}{len(sorted_items) + 1}"

    # --- Sheet 3: Статус всех 48 файлов ---
    ws3 = wb.create_sheet("Статус файлов")
    headers3 = ["Статус", "Формат", "Позиций", "Имя файла", "Размер (КБ)", "Комментарий", "Регион", "Должник", "Телефон", "Ссылка ЕГРСБ"]
    widths3 = [24, 9, 10, 44, 12, 34, 16, 28, 20, 22]
    ws3.append(headers3)
    ws3.row_dimensions[1].height = 26
    for c_idx, w in enumerate(widths3, 1):
        cell = ws3.cell(1, c_idx)
        cell.font = hdr_font
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws3.column_dimensions[get_column_letter(c_idx)].width = w

    for row_idx, fr in enumerate(sorted(payload["files"], key=lambda x: (x["status"] != "OK", -x["itemsCount"])), 2):
        ws3.append([
            fr["status"], fr["ext"], fr["itemsCount"], fr["fileName"], fr["sizeKb"],
            fr["note"], fr["region"], fr["debtor"], fr["phone"], fr["siteUrl"],
        ])
        sc = ws3.cell(row_idx, 1)
        sc.fill = ok_fill if fr["status"] == "OK" else warn_fill
        if fr["siteUrl"]:
            lc = ws3.cell(row_idx, 10)
            lc.hyperlink = fr["siteUrl"]
            lc.value = "Открыть объявление"
            lc.font = link_font

    ws3.freeze_panes = "A2"
    ws3.auto_filter.ref = f"A1:{get_column_letter(len(headers3))}{len(payload['files']) + 1}"

    wb.save(path)


if __name__ == "__main__":
    main()
