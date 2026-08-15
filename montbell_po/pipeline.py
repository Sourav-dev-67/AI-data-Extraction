"""Mont-bell  — stage orchestrator: rules → text_llm → vlm."""

from __future__ import annotations

from typing import Any

from core.extract_stages import buyer_stage_enabled, extract_stage_snapshot
from core.buyers.montbell_po.rules import extract_montbell_rules
#from core.buyers.montbell.text_llm import extract_montbell_text_llm


def extract_montbell(path: str) -> tuple[dict[str, Any], dict[str, Any]]:
    """

    Order: rules (deterministic) → text_llm → vlm.
    Returns (payload_dict, phases_dict).
    Raises ValueError when all enabled stages produce no rows.
    """
    phases: dict[str, Any] = {
        #"extract_stages": extract_stage_snapshot("itxtrading"),
        "extract_stages": extract_stage_snapshot("montbell"),
        "flavor": "montbell"
    }

     #---- Stage 1: rules ----
    
    if buyer_stage_enabled("montbell", "rules"):
         try:
             payload = extract_montbell_rules(path)
             n = len(payload.get("purchaseOrders") or [])
             phases["rules_rows"] = n
             if n > 0:
                 phases["extractor_path"] = "rules"
                 return payload, phases
         except ValueError as exc:
             phases["rules_error"] = str(exc)
    
    # ---- Stage 2: text LLM ----
    """
    if buyer_stage_enabled("montbell", "text_llm"):
        payload, llm_phases = extract_montbell_text_llm(path)
        phases.update(llm_phases)
        n = len(payload.get("purchaseOrders") or [])
        if n > 0:
            phases["extractor_path"] = "text_llm"
            return payload, phases
        phases["text_llm_rows"] = n

    """

    raise ValueError(
        phases.get("rules_error")
        or "Mont-bell: all enabled stages produced no purchase order rows."
    )


__all__ = ["extract_montbell"]
