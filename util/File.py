import os
import pandas as pd
from datetime import date

class PATH:
    def __init__(self):
        pass

    def _get_sorted_files(self, path):
        #path = teste
        files_with_dates = []
        for file_name in os.listdir(path):
            # break
            full_path = os.path.join(path, file_name)
            if os.path.isfile(full_path):
                creation_time = os.path.getmtime(full_path)
                files_with_dates.append((creation_time, full_path))
        
        files_with_dates.sort(key=lambda x: x[0], reverse=True)
        return files_with_dates

    def the_most_file(self, path):
        sorted_files = self._get_sorted_files(path)
        if sorted_files:
            return sorted_files[0][1]
        return None

    def the_second_most_file(self, path):
        sorted_files = self._get_sorted_files(path)
        if len(sorted_files) > 1:
            return sorted_files[1][1]
        return None

    def the_most_file_before_today(self, path):
        sorted_files = self._get_sorted_files(path)
        today = pd.Timestamp(date.today())
        
        for creation_time, full_path in sorted_files:
            # break
            file_date = pd.to_datetime(creation_time, unit="s")
            if file_date < today:
                # break
                return full_path
        
        return None
    
if __name__ == "__main__":
    self = PATH()