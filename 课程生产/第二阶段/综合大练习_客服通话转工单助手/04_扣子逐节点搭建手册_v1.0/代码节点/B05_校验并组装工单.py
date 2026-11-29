import json

async def main(args: Args) -> Output:
    p = args.params
    call_id = str(p.get("call_id", "")).strip()
    transcript = p.get("transcript", "")
    facts = p.get("facts")
    decision = p.get("decision")
    errors = []
    warnings = ["这是待人工复核草稿，格式校验通过不代表业务事实正确"]
    if not call_id:
        errors.append("call_id为空")
    if not isinstance(transcript, str) or not transcript.strip():
        errors.append("transcript为空或类型错误")
        transcript = ""
    if p.get("rule_version") != "1.0":
        errors.append("规则版本不匹配，应为1.0")
    # 输入类型应通过节点绑定保证；不自动解析错误绑定，防止掩盖接线问题。
    if not isinstance(facts, dict):
        errors.append("facts必须是Object，请绑定B03.facts，不是整个节点或文本")
        facts = {}
    if not isinstance(decision, dict):
        errors.append("decision必须是Object，请绑定B04.decision")
        decision = {}

    string_fields = ["order_id", "order_raw", "product", "problem", "final_request"]
    list_fields = ["request_changes", "customer_claims", "agent_commitments",
                   "completed_actions", "approved_results", "missing_information"]
    bool_fields = ["has_explicit_complaint", "has_compensation_dispute", "unresolved"]
    for key in string_fields:
        if not isinstance(facts.get(key), str):
            errors.append("facts." + key + "必须为String；未知用空字符串")
    for key in list_fields:
        value = facts.get(key)
        if not isinstance(value, list) or not all(isinstance(x, str) for x in value):
            errors.append("facts." + key + "必须为Array<String>")
    for key in bool_fields:
        if type(facts.get(key)) is not bool:
            errors.append("facts." + key + "必须为Boolean")
    count = facts.get("contact_count")
    if type(count) is not int or count < 0:
        errors.append("facts.contact_count必须为非负Integer，未知用0")
        count = 0
    evidence = facts.get("evidence")
    if not isinstance(evidence, list) or not evidence:
        errors.append("facts.evidence不能为空，需至少一项原话证据")
        evidence = []
    supported_fields = set(string_fields + list_fields + bool_fields + ["contact_count"])
    if set(facts) - (supported_fields | {"evidence"}):
        errors.append("facts包含输出结构之外的字段，请检查模型输出结构")
    supported_speakers = {"客户", "客服", "无法确认"}
    for index, item in enumerate(evidence):
        if not isinstance(item, dict):
            errors.append("证据项必须为Object")
            continue
        if set(item) - {"field", "speaker", "quote"}:
            errors.append("证据项只允许field/speaker/quote，不接收模型推测的时间戳")
        quote = item.get("quote")
        if not isinstance(quote, str) or not quote or quote not in transcript:
            errors.append("第%d项证据原话不在transcript中" % (index + 1))
        if item.get("speaker") not in supported_speakers:
            errors.append("证据speaker只能是客户/客服/无法确认")
        if item.get("field") not in supported_fields:
            errors.append("证据field不是支持的事实字段名")
    # 检查重要的非空字段和升级信号是否至少有对应证据。
    cited = {x.get("field") for x in evidence if isinstance(x, dict)}
    for key in ["order_id", "product", "problem", "final_request"]:
        if facts.get(key) and key not in cited:
            errors.append(key + "缺少对应原话证据")
    for key in ["agent_commitments", "completed_actions", "approved_results"]:
        if facts.get(key) and key not in cited:
            errors.append(key + "缺少对应原话证据")
    for key in ["has_explicit_complaint", "has_compensation_dispute"]:
        if facts.get(key) is True and key not in cited:
            errors.append(key + "缺少对应原话证据")
    if count >= 2 and "contact_count" not in cited:
        errors.append("重复联系次数缺少证据")
    if facts.get("order_id") and not facts.get("order_raw"):
        errors.append("有订单号但没有order_raw口述依据")
    if facts.get("order_raw") and facts["order_raw"] not in transcript:
        errors.append("order_raw不是转写中的连续原话")

    categories = {"商品破损", "错发/少件", "物流异常", "非质量退货", "使用咨询", "售后进度", "待确认"}
    states = {"待补充", "待核查", "待跟进", "已结案"}
    owners = {"售后专员", "物流专员", "售后主管", "一线客服", "待确认"}
    if set(decision) - {"primary_category", "secondary_categories", "suggested_business_status", "suggested_owner", "collaborators", "pending_items", "next_actions", "deadline_text", "rule_ids", "reason"}:
        errors.append("decision包含输出结构之外的字段")
    if decision.get("primary_category") not in categories:
        errors.append("primary_category不在规定枚举中")
    if decision.get("suggested_business_status") not in states:
        errors.append("suggested_business_status不在规定枚举中")
    if decision.get("suggested_owner") not in owners:
        errors.append("suggested_owner不在规定枚举中")
    for key in ["secondary_categories", "collaborators", "pending_items", "next_actions", "rule_ids"]:
        value = decision.get(key)
        if not isinstance(value, list) or not all(isinstance(x, str) for x in value):
            errors.append("decision." + key + "必须为Array<String>")
    for key in ["deadline_text", "reason"]:
        if not isinstance(decision.get(key), str):
            errors.append("decision." + key + "必须为String")
    if isinstance(decision.get("collaborators"), list):
        if any(x not in owners - {"待确认"} for x in decision["collaborators"]):
            errors.append("collaborators含未知角色")
    rule_ids = decision.get("rule_ids") if isinstance(decision.get("rule_ids"), list) else []
    if not rule_ids or any(x not in {"R%02d" % i for i in range(1, 16)} for x in rule_ids):
        errors.append("rule_ids需引用R01至R15中的有效规则")
    if decision.get("suggested_business_status") == "已结案":
        if facts.get("unresolved") is not False:
            errors.append("仍有未解决或不确定事项，不能建议结案")
        if "unresolved" not in cited:
            errors.append("结案建议缺少客户明确确认解决的证据")
        if facts.get("missing_information") or decision.get("pending_items"):
            errors.append("结案建议与待补/待核实事项冲突")

    ticket = {}
    if not errors:
        # 合并待补项，不让下游摘要抹掉上游提取的信息；不证明这些信息语义正确。
        pending = list(dict.fromkeys(facts["missing_information"] + decision["pending_items"]))
        routed = dict(decision)
        routed["pending_items"] = pending
        upgrade = facts["has_explicit_complaint"] or (count >= 2 and facts["unresolved"]) or facts["has_compensation_dispute"]
        if upgrade:
            if routed["suggested_owner"] != "售后主管":
                previous = routed["suggested_owner"]
                if previous not in {"待确认", "售后主管"}:
                    routed["collaborators"] = list(dict.fromkeys(routed["collaborators"] + [previous]))
                routed["suggested_owner"] = "售后主管"
                warnings.append("根据R10将主负责人调整为售后主管，请人工核对升级信号")
            routed["rule_ids"] = list(dict.fromkeys(routed["rule_ids"] + ["R10"]))
        routed["collaborators"] = [x for x in routed["collaborators"] if x != routed["suggested_owner"]]
        if facts["approved_results"]:
            warnings.append("提取到批准结果陈述，需逐项核对说话人及上下文，未验证真实批准或到账")
        if not facts["order_id"]:
            warnings.append("订单号未知；是否需要补充由业务场景和人工决定")
        ticket = {
            "call_id": call_id,
            "draft_status": "待复核",
            "needs_human_review": True,
            "rule_version": "1.0",
            "facts": facts,
            "decision": routed
        }
    return {
        "ok": not errors,
        "call_id": call_id,
        "status": "draft_ready" if not errors else "validation_failed",
        "transcript": transcript,
        "ticket_json": json.dumps(ticket, ensure_ascii=False) if ticket else "",
        "warnings_json": json.dumps(warnings, ensure_ascii=False),
        "error_json": json.dumps({"stage": "validation", "errors": errors} if errors else {}, ensure_ascii=False)
    }
