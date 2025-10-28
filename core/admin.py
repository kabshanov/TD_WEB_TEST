from django.contrib import admin
from . import models

# Базовый read-only для всех таблиц tmz.db
class ReadOnlyAdmin(admin.ModelAdmin):
    actions = None

    def has_add_permission(self, request):
        return False

    def has_change_permission(self, request, obj=None):
        return False

    def has_delete_permission(self, request, obj=None):
        return False

class LetterLineInline(admin.TabularInline):
    model = models.LetterLine
    extra = 0
    can_delete = False
    show_change_link = False
    verbose_name = "Позиция письма"
    verbose_name_plural = "Состав письма (позиции и цены)"

    # какие колонки показать внутри письма
    fields = (
        'part_link',
        'base_price',
        'discount_price',
        'comment',
        'requested_by_client',
    )
    readonly_fields = fields  # всё только для чтения

    def has_add_permission(self, request, obj=None):
        return False

    def has_change_permission(self, request, obj=None):
        return False

    def has_delete_permission(self, request, obj=None):
        return False

    # Красиво показать шифр + имя детали
    def part_link(self, obj):
        part = obj.part
        if not part:
            return "-"
        name = part.name or ""
        return f"{part.drawing_no} — {name}"
    part_link.short_description = "Деталь"


@admin.register(models.Letter)
class LetterAdmin(ReadOnlyAdmin):
    list_display = ('letter_no', 'letter_date', 'kind_ru', 'letters_count')
    list_filter = ('kind',)
    search_fields = ('letter_no',)
    date_hierarchy = 'letter_date'
    ordering = ('-letter_date', '-letter_id')

    inlines = [LetterLineInline]

    def kind_ru(self, obj):
        return obj.get_kind_display()
    kind_ru.short_description = 'Тип'

    def letters_count(self, obj):
        return obj.lines.count()
    letters_count.short_description = 'Строк (позиций)'


@admin.register(models.LetterLine)
class LetterLineAdmin(ReadOnlyAdmin):
    list_display = ('part', 'price_pref', 'base_price', 'discount_price', 'letter', 'requested_by_client')
    list_select_related = ('part', 'letter', 'requested_by_client')
    search_fields = ('part__drawing_no', 'letter__letter_no', 'requested_by_client__name')
    list_filter = ('letter__kind',)
    ordering = ('-letter__letter_date', 'part__drawing_no')

    def price_pref(self, obj):
        # «Показываемая цена» — скидка, если есть, иначе базовая
        return obj.discount_price if obj.discount_price is not None else obj.base_price
    price_pref.short_description = 'Цена (предпочт.)'


@admin.register(models.Part)
class PartAdmin(ReadOnlyAdmin):
    list_display = ('drawing_no', 'name', 'dims', 'mass_kg')
    search_fields = ('drawing_no', 'name')
    ordering = ('drawing_no',)

    def dims(self, obj):
        w = obj.width_mm or 0
        l = obj.length_mm or 0
        h = obj.height_mm or 0
        if any([obj.width_mm, obj.length_mm, obj.height_mm]):
            return f'{w:.0f}×{l:.0f}×{h:.0f}'
        return '—'
    dims.short_description = 'Габариты (мм)'


@admin.register(models.PartHSCode)
class PartHSCodeAdmin(ReadOnlyAdmin):
    list_display = ('part', 'hs_code', 'created_at')
    search_fields = ('part__drawing_no', 'hs_code')
    ordering = ('part__drawing_no', '-created_at')


@admin.register(models.Client)
class ClientAdmin(ReadOnlyAdmin):
    list_display = ('name', 'client_id',)
    search_fields = ('name',)
    ordering = ('name',)


@admin.register(models.UserAccess)
class UserAccessAdmin(ReadOnlyAdmin):
    list_display = ('tg_id', 'display_name', 'active', 'invited_by', 'created_at')
    search_fields = ('tg_id', 'display_name')
    list_filter = ('active',)
    ordering = ('-created_at',)


@admin.register(models.ImportCursor)
class ImportCursorAdmin(ReadOnlyAdmin):
    list_display = ('kind', 'last_row', 'updated_at')
    ordering = ('kind',)
