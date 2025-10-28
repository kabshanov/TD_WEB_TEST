# Роутер отправляет модели приложения "core" в БД 'tmz' (живая SQLite),
# запрещая любые миграции по этим моделям.

class CoreRouter:
    route_app_labels = {'core'}

    def db_for_read(self, model, **hints):
        if model._meta.app_label in self.route_app_labels:
            return 'tmz'
        return None

    def db_for_write(self, model, **hints):
        if model._meta.app_label in self.route_app_labels:
            return 'tmz'
        return None

    def allow_migrate(self, db, app_label, model_name=None, **hints):
        if app_label in self.route_app_labels:
            return False  # не мигрируем таблицы из tmz.db
        return db == 'default'
