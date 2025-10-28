from django.urls import path
from .views import request_price_view

app_name = "kp_web"

urlpatterns = [
    path("request-price/", request_price_view, name="request_price"),
]
