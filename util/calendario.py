import pandas as pd
from datetime import datetime, timedelta

class Calendario:
    """Classe utilitária para cálculo de dias úteis."""
    
    def __init__(self, holidays=None):
        self.holidays = holidays or []
        
    def soma_dias_uteis(self, start_date, days_to_add):
        current_date = pd.to_datetime(start_date)
        added_days = 0
        direction = 1 if days_to_add >= 0 else -1
        abs_days = abs(days_to_add)
        
        while added_days < abs_days:
            current_date += timedelta(days=direction)
            # 5 = Sábado, 6 = Domingo
            if current_date.weekday() < 5 and current_date not in self.holidays:
                added_days += 1
        return current_date
