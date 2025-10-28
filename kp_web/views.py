from django.shortcuts import render
from django.views.decorators.http import require_http_methods
from .forms import RequestPriceForm
from .services import run_request_price

@require_http_methods(["GET", "POST"])
def request_price_view(request):
    if request.method == "POST":
        form = RequestPriceForm(request.POST, request.FILES)
        if form.is_valid():
            months = form.cleaned_data["months"]
            xlsx   = form.cleaned_data["xlsx"]
            result = run_request_price(xlsx, months)
            return render(request, "kp_web/request_price_result.html", {
                "summary": result["summary"],
                "files": result["files"]
            })
    else:
        form = RequestPriceForm()
    return render(request, "kp_web/request_price_form.html", {"form": form})
