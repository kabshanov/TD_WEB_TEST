from django.db import models

# ВАЖНО: managed=False, db_table=... — чтобы Django ничего не создавал/менял.
# Схема и связи повторяют твою SQLite. Поля названы по-русски через verbose_name.

class Part(models.Model):
    drawing_no = models.CharField('Шифр', primary_key=True, max_length=255, db_column='drawing_no')
    name = models.CharField('Наименование', max_length=1024)
    width_mm = models.FloatField('Ширина, мм', null=True, blank=True)
    length_mm = models.FloatField('Длина, мм', null=True, blank=True)
    height_mm = models.FloatField('Высота, мм', null=True, blank=True)
    mass_kg = models.FloatField('Масса, кг', null=True, blank=True)

    class Meta:
        managed = False
        db_table = 'parts'
        verbose_name = 'Позиция номенклатуры'
        verbose_name_plural = 'Номенклатура'

    def __str__(self):
        return f'{self.drawing_no} — {self.name}'


class PartHSCode(models.Model):
    # первичный ключ у нас составной: (drawing_no, hs_code)
    # Django не умеет нормально составной PK до конца, но
    # мы можем сделать "искусственный" PK сами.
    #
    # Вариант простой: объявим своё поле как PK. Самое логичное — (drawing_no + hs_code) нам не хочется склеивать вручную,
    # поэтому мы просто сделаем отдельный surrogate PK, но не хотим менять БД.
    #
    # Значит делаем наоборот: говорим Django, что primary_key это drawing_no ИЛИ hs_code.
    # Обычно разумнее считать уникальным сочетание, но если у тебя по факту одна деталь может иметь несколько hs_code (история кодов),
    # то (drawing_no, hs_code) реально уникальна.
    #
    # Мы можем выбрать один из них как PK, а второй оставить как обычное поле. Для админки этого хватает.

    part = models.ForeignKey(
        Part,
        models.DO_NOTHING,
        db_column='drawing_no',
        to_field='drawing_no',
        related_name='hs_codes',
        verbose_name='Шифр',
        primary_key=True,  # <- ВАЖНО: говорим Django "это PK"
    )
    hs_code = models.CharField('Код ТН ВЭД', max_length=32)
    created_at = models.DateTimeField('Добавлен', auto_now_add=False)

    class Meta:
        managed = False
        db_table = 'parts_hs_codes'
        # В базе на самом деле уникальность по (drawing_no, hs_code)
        unique_together = (('part', 'hs_code'),)
        verbose_name = 'Код ТН ВЭД'
        verbose_name_plural = 'Коды ТН ВЭД'
        # ordering уберём отсюда, перенесём в админку руками

    def __str__(self):
        return f'{self.part_id} — {self.hs_code}'



class Client(models.Model):
    client_id = models.AutoField('ID', primary_key=True)
    name = models.CharField('Название клиента', max_length=255, unique=True)

    class Meta:
        managed = False
        db_table = 'clients'
        verbose_name = 'Клиент'
        verbose_name_plural = 'Клиенты'

    def __str__(self):
        return self.name


class Letter(models.Model):
    KIND_PRICE = 'PRICE'
    KIND_DISCOUNT = 'DISCOUNT'
    KIND_CHOICES = [
        (KIND_PRICE, 'Базовая цена'),
        (KIND_DISCOUNT, 'Снижение цены'),
    ]

    letter_id = models.AutoField('ID', primary_key=True)
    letter_no = models.CharField('Номер письма', max_length=255)
    letter_date = models.DateField('Дата письма')
    kind = models.CharField('Тип', max_length=16, choices=KIND_CHOICES)

    class Meta:
        managed = False
        db_table = 'letters'
        unique_together = (('letter_no', 'letter_date'),)
        verbose_name = 'Письма цен'
        verbose_name_plural = 'Письма цен'
        ordering = ['-letter_date', '-letter_id']

    def __str__(self):
        return f'{self.letter_no} от {self.letter_date:%d.%m.%Y} · {self.get_kind_display()}'


class LetterLine(models.Model):
    line_id = models.AutoField('ID', primary_key=True)
    letter = models.ForeignKey(
        Letter, models.DO_NOTHING,
        db_column='letter_id', related_name='lines',
        verbose_name='Письмо'
    )
    part = models.ForeignKey(
        Part, models.DO_NOTHING,
        db_column='drawing_no', to_field='drawing_no',
        related_name='lines', verbose_name='Шифр'
    )
    base_price = models.DecimalField('Цена базовая', max_digits=15, decimal_places=2, null=True, blank=True)
    discount_price = models.DecimalField('Цена со снижением', max_digits=15, decimal_places=2, null=True, blank=True)
    comment = models.TextField('Примечание', null=True, blank=True)
    requested_by_client = models.ForeignKey(
        Client, models.DO_NOTHING,
        db_column='requested_by_client_id', null=True, blank=True,
        related_name='letter_lines', verbose_name='Запросил клиент'
    )

    class Meta:
        managed = False
        db_table = 'letter_lines'
        unique_together = (('letter', 'part'),)
        verbose_name = 'Строки писем'
        verbose_name_plural = 'Строки писем'

    def __str__(self):
        return f'{self.part_id} · {self.letter_id}'


class ImportCursor(models.Model):
    kind = models.CharField('Вид импорта', primary_key=True, max_length=16)  # PRICE | DISCOUNT
    last_row = models.IntegerField('Последняя строка')
    updated_at = models.DateTimeField('Обновлено')

    class Meta:
        managed = False
        db_table = 'import_cursors'
        verbose_name = 'Курсор импорта'
        verbose_name_plural = 'Курсоры импорта'


class UserAccess(models.Model):
    tg_id = models.BigIntegerField('Telegram ID', primary_key=True)
    active = models.IntegerField('Активен (1/0)')
    display_name = models.CharField('Отображаемое имя', max_length=255, null=True, blank=True)
    invited_by = models.BigIntegerField('Кем приглашен', null=True, blank=True)
    created_at = models.DateTimeField('Добавлен')

    class Meta:
        managed = False
        db_table = 'users_access'
        verbose_name = 'Доступ к боту'
        verbose_name_plural = 'Доступ к боту'

    def __str__(self):
        return f'{self.display_name or self.tg_id} ({self.tg_id})'
