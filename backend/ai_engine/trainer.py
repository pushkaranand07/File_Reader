"""
AI Trainer — logic for fine-tuning models based on user corrections.
"""

from .column_mapper import AIColumnMapper

class AITrainer:
    def __init__(self):
        self.mapper = AIColumnMapper()

    def fine_tune_mapper(self):
        """
        Rebuilds the AI index based on the latest training data in the database.
        This effectively "trains" the model on the fly.
        """
        print("Rebuilding AI Column Mapper index...")
        self.mapper._build_index()
        return True

    def record_correction(self, raw_col, correct_field):
        """
        Saves a user correction and triggers a re-index.
        """
        self.mapper.learn_from_correction(raw_col, correct_field)
        return {"status": "success", "message": f"Learned that '{raw_col}' is '{correct_field}'"}
