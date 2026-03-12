"""AI-powered field mapping between data sources and templates."""

import json
import re
from difflib import SequenceMatcher
from typing import Optional, List, Dict

from rich.console import Console
from rich.table import Table

from easy_sheet_template.parser.structure import (
    TemplateInfo,
    DataSourceInfo,
    FieldMapping,
)


class FieldMapper:
    """AI-powered field mapper for Excel templates."""

    def __init__(
        self,
        api_key: Optional[str] = None,
        model: str = "claude-sonnet-4-6-20250514",
    ):
        """
        Initialize field mapper.

        Args:
            api_key: API key for AI service (optional for rule-based mapping)
            model: AI model to use
        """
        self.api_key = api_key
        self.model = model
        self._client = None
        self.console = Console()

    def _get_client(self):
        """Get or create AI client."""
        if self._client is None and self.api_key:
            try:
                import anthropic
                self._client = anthropic.Anthropic(api_key=self.api_key)
            except ImportError:
                self.console.print(
                    "[yellow]Warning: anthropic package not installed. "
                    "Using rule-based mapping only.[/yellow]"
                )
        return self._client

    def _similarity_score(self, s1: str, s2: str) -> float:
        """Calculate similarity between two strings."""
        # Normalize strings
        s1_norm = re.sub(r'[_\s-]', '', str(s1).lower())
        s2_norm = re.sub(r'[_\s-]', '', str(s2).lower())

        # Exact match
        if s1_norm == s2_norm:
            return 1.0

        # One contains the other
        if s1_norm in s2_norm or s2_norm in s1_norm:
            return 0.9

        # Sequence matcher for fuzzy matching
        return SequenceMatcher(None, s1_norm, s2_norm).ratio()

    def rule_based_mapping(
        self,
        template_headers: List[str],
        data_headers: List[str],
    ) -> List[FieldMapping]:
        """
        Generate field mappings using rule-based matching.

        Args:
            template_headers: Headers from template
            data_headers: Headers from data source

        Returns:
            List of FieldMapping objects
        """
        mappings = []
        used_data_headers = set()

        for template_field in template_headers:
            best_match = None
            best_score = 0.0

            for data_field in data_headers:
                if data_field in used_data_headers:
                    continue

                score = self._similarity_score(template_field, data_field)
                if score > best_score:
                    best_score = score
                    best_match = data_field

            if best_match and best_score >= 0.5:
                mappings.append(FieldMapping(
                    template_field=template_field,
                    source_field=best_match,
                    confidence=best_score,
                ))
                used_data_headers.add(best_match)
            else:
                # No good match found, leave unmapped
                mappings.append(FieldMapping(
                    template_field=template_field,
                    source_field="",
                    confidence=0.0,
                ))

        return mappings

    def ai_mapping(
        self,
        template_headers: List[str],
        data_headers: List[str],
    ) -> List[FieldMapping]:
        """
        Generate field mappings using AI.

        Args:
            template_headers: Headers from template
            data_headers: Headers from data source

        Returns:
            List of FieldMapping objects
        """
        client = self._get_client()
        if not client:
            # Fallback to rule-based
            return self.rule_based_mapping(template_headers, data_headers)

        prompt = f"""You are a data mapping expert. Map the data source fields to the template fields.

Template fields: {json.dumps(template_headers)}
Data source fields: {json.dumps(data_headers)}

Return a JSON array of mappings with this format:
[
  {{"template_field": "field_name", "source_field": "matching_field", "confidence": 0.95}},
  ...
]

Rules:
1. Match fields with similar meanings (e.g., "姓名" matches "name", "用户名")
2. Use confidence score 0.0-1.0 (1.0 for exact matches, lower for fuzzy matches)
3. If no good match exists, use empty string for source_field and 0.0 for confidence
4. Return only the JSON array, no other text"""

        try:
            message = client.messages.create(
                model=self.model,
                max_tokens=1024,
                messages=[{"role": "user", "content": prompt}],
            )

            response_text = message.content[0].text

            # Extract JSON from response
            json_match = re.search(r'\[.*\]', response_text, re.DOTALL)
            if json_match:
                mappings_data = json.loads(json_match.group())
                return [
                    FieldMapping(
                        template_field=m["template_field"],
                        source_field=m.get("source_field", ""),
                        confidence=m.get("confidence", 0.0),
                    )
                    for m in mappings_data
                ]
        except Exception as e:
            self.console.print(f"[red]AI mapping failed: {e}[/red]")
            self.console.print("[yellow]Falling back to rule-based mapping[/yellow]")

        return self.rule_based_mapping(template_headers, data_headers)

    def suggest_mapping(
        self,
        template: TemplateInfo,
        data_sources: List[DataSourceInfo],
        use_ai: bool = True,
    ) -> List[FieldMapping]:
        """
        Suggest field mappings between template and data sources.

        Args:
            template: Template information
            data_sources: List of data source information
            use_ai: Whether to use AI for mapping (falls back to rules if unavailable)

        Returns:
            List of FieldMapping objects
        """
        # Get template headers from active sheet
        template_sheet = template.get_sheet(template.active_sheet)
        if not template_sheet:
            raise ValueError(f"Template active sheet not found: {template.active_sheet}")

        template_headers = template_sheet.headers

        # Collect all data source headers
        all_data_headers = []
        for ds in data_sources:
            all_data_headers.extend(ds.headers)

        # Remove duplicates while preserving order
        seen = set()
        data_headers = []
        for h in all_data_headers:
            if h not in seen:
                seen.add(h)
                data_headers.append(h)

        # Generate mappings
        if use_ai and self.api_key:
            return self.ai_mapping(template_headers, data_headers)
        else:
            return self.rule_based_mapping(template_headers, data_headers)

    def display_mapping(self, mappings: List[FieldMapping]):
        """Display field mappings in a formatted table."""
        table = Table(title="Field Mappings")
        table.add_column("Template Field", style="cyan")
        table.add_column("Data Source Field", style="green")
        table.add_column("Confidence", justify="right")

        for m in mappings:
            confidence_style = "green" if m.confidence >= 0.8 else "yellow" if m.confidence >= 0.5 else "red"
            table.add_row(
                m.template_field,
                m.source_field or "(unmapped)",
                f"[{confidence_style}]{m.confidence:.2f}[/{confidence_style}]",
            )

        self.console.print(table)

    def interactive_adjust(
        self,
        mappings: List[FieldMapping],
        data_headers: List[str],
    ) -> List[FieldMapping]:
        """
        Interactively adjust mappings (placeholder for interactive mode).

        In a real implementation, this would prompt the user to adjust mappings.
        For now, it just returns the original mappings.

        Args:
            mappings: Current mappings
            data_headers: Available data source headers

        Returns:
            Adjusted mappings
        """
        # TODO: Implement interactive adjustment
        self.console.print(
            "[yellow]Interactive adjustment not implemented in this version[/yellow]"
        )
        return mappings

    def apply_manual_mapping(
        self,
        mappings: List[FieldMapping],
        manual_overrides: Dict[str, str],
    ) -> List[FieldMapping]:
        """
        Apply manual mapping overrides.

        Args:
            mappings: Current mappings
            manual_overrides: Dict of template_field -> source_field

        Returns:
            Updated mappings
        """
        result = []
        for m in mappings:
            if m.template_field in manual_overrides:
                result.append(FieldMapping(
                    template_field=m.template_field,
                    source_field=manual_overrides[m.template_field],
                    confidence=1.0,  # Manual override has full confidence
                ))
            else:
                result.append(m)
        return result

    def validate_mapping(self, mappings: List[FieldMapping]) -> List[str]:
        """
        Validate field mappings and return any issues.

        Args:
            mappings: Field mappings to validate

        Returns:
            List of warning messages
        """
        warnings = []

        for m in mappings:
            if not m.source_field:
                warnings.append(f"Field '{m.template_field}' is not mapped")
            elif m.confidence < 0.5:
                warnings.append(
                    f"Field '{m.template_field}' has low confidence mapping "
                    f"to '{m.source_field}' ({m.confidence:.2f})"
                )

        # Check for duplicate source field mappings
        source_fields = [m.source_field for m in mappings if m.source_field]
        duplicates = set(f for f in source_fields if source_fields.count(f) > 1)
        for dup in duplicates:
            warnings.append(f"Source field '{dup}' is mapped to multiple template fields")

        return warnings
