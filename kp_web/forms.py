from django import forms

class RequestPriceForm(forms.Form):
    months = forms.IntegerField(
        label="Срок актуальности сниженной цены (мес.)",
        min_value=1, max_value=60, initial=6
    )
    xlsx = forms.FileField(
        label="Заявка (.xlsx)",
        help_text="A: Наименование, B: Шифр, C: Кол-во (опц.)"
    )
