"""
AI Column Mapper — takes a messy column name and predicts the standard field.

How it works:
1. We use a pre-trained sentence transformer to convert column names to embeddings
2. We compare against known examples using cosine similarity
3. Over time, we fine-tune with user corrections
"""

from sentence_transformers import SentenceTransformer, util
import torch
import json
import os
import re

# These are your standard fields
STANDARD_FIELDS = [
    "serial_number", "floor", "zone", "description",
    "specification", "brand", "unit", "quantity", "rate", "total", "images"
]

# Seed examples
SEED_EXAMPLES = {
    "serial_number": [
        "sr", "sno", "sr no", "s no", "serial", "serial no", "item no", "#",
        "sl no", "sr.", "sr.no", "item number", "entry no", "no.", "no",
    ],
    "description": [
        "desc", "description", "particular", "particulars", "product",
        "specification", "item description", "details", "product description",
        "item name", "item", "goods", "article", "commodity",
    ],
    "specification": [
        "model", "code", "model code", "product code", "item code", "sku",
        "model no", "product id", "part no", "article", "product number",
    ],
    "quantity": [
        "qty", "qty.", "quantity", "units", "unit count", "number",
        "count", "total qty", "area", "QTY", "oty",
    ],
    "rate": [
        "rate", "price", "unit price", "cost", "unit cost", "selling price",
        "price per unit", "mrp", "mrp(rs)", "discounted rate", "inr",
        "rupees", "rs.", "unit rate", "selling rate",
    ],
    "total": [
        "amount", "total", "value", "net amount", "subtotal",
        "line total", "item total", "amt", "amont",
    ],
    "unit": [
        "unit", "uom", "measure", "unit of measure",
    ],
    "brand": [
        "brand", "make", "manufacturer", "company", "label",
    ],
    "floor": ["floor", "fl", "floor no", "level"],
    "zone": ["zone", "area", "section", "block", "wing"],
}


class AIColumnMapper:
    """
    Uses sentence-transformers to map raw column names to standard fields.
    """

    def __init__(self, model_name="all-MiniLM-L6-v2"):
        """
        all-MiniLM-L6-v2 is a small, fast model.
        """
        self.model = SentenceTransformer(model_name)
        self._build_index()

    def _build_index(self):
        """Build a lookup index from SEED_EXAMPLES + any saved training data."""
        self.example_texts = []
        self.example_labels = []

        # Load seed examples
        for standard_field, examples in SEED_EXAMPLES.items():
            for example in examples:
                self.example_texts.append(example.lower().strip())
                self.example_labels.append(standard_field)

        # Load user-corrected examples from DB
        try:
            from file_reader.models import AITrainingData
            for item in AITrainingData.objects.all():
                self.example_texts.append(item.raw_column_name.lower().strip())
                self.example_labels.append(item.standard_field)
        except Exception:
            pass

        # Encode all examples into vectors
        self.example_embeddings = self.model.encode(
            self.example_texts, convert_to_tensor=True, show_progress_bar=False
        )

    def predict(self, raw_column_name: str) -> dict:
        """
        Given a raw column name, return the best matching standard field and confidence score.
        """
        cleaned = raw_column_name.lower().strip()
        cleaned = re.sub(r'[^\w\s.]', '', cleaned).strip()

        # Encode the query
        query_embedding = self.model.encode(cleaned, convert_to_tensor=True)

        # Compute cosine similarity against all examples
        scores = util.cos_sim(query_embedding, self.example_embeddings)[0]

        # Get top 3 matches
        top_indices = scores.topk(3).indices.tolist()
        top_scores = scores.topk(3).values.tolist()

        best_field = self.example_labels[top_indices[0]]
        best_score = float(top_scores[0])

        alternatives = [
            {'field': self.example_labels[idx], 'score': float(sc)}
            for idx, sc in zip(top_indices[1:], top_scores[1:])
        ]

        return {
            'raw': raw_column_name,
            'predicted': best_field,
            'confidence': best_score,
            'alternatives': alternatives,
        }

    def predict_batch(self, column_names: list) -> list:
        """Predict for a list of column names at once."""
        return [self.predict(col) for col in column_names]

    def predict_and_save(self, column_mapping: dict, uploaded_file) -> list:
        """
        Predict mappings AND save them to the database.
        """
        from file_reader.models import ColumnMapping
        results = []
        for raw_col, standard_field in column_mapping.items():
            prediction = self.predict(raw_col)
            ColumnMapping.objects.create(
                uploaded_file=uploaded_file,
                raw_column_name=raw_col,
                standard_field=standard_field,
                confidence_score=prediction['confidence'],
            )
            results.append(prediction)
        return results

    def learn_from_correction(self, raw_column_name: str, correct_field: str):
        """
        User corrected a mapping — save it and rebuild the index.
        """
        from file_reader.models import AITrainingData, ColumnMapping
        AITrainingData.objects.create(
            raw_column_name=raw_column_name,
            standard_field=correct_field,
            source='user_corrected',
        )
        ColumnMapping.objects.filter(
            raw_column_name=raw_column_name
        ).update(was_corrected_by_user=True)
        # Rebuild the index to include new example
        self._build_index()
