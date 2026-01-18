from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Iterable, List

import argparse
import random
import sys

import pandas as pd
from docx import Document


@dataclass
class PatientRow:
    name: str
    dob: str
    phone: str
    policy_number: str
    diagnosis: str


EVALUATION_PARAGRAPH_PAIRS = [
    (
        "Telephone follow-up evaluation completed today by Phillip Bryant, M.A., MCC, on behalf of Dr. Stone. The member agreed to participate and understood this call did not establish a provider-patient relationship but was to confirm reasonable safety after recent hospitalization. The member can obtain outpatient mental health services and reviewed brief safety steps to use before the next visit.",
        "The member denied current suicidal intent, self-harm plans, or danger to others, and no psychotic-level anxiety was reported. They recently discharged from inpatient care, describe functioning as stable, and report adequate supports at home. The member lives in their own residence, follows prescribed medications, and carries diagnoses consistent with their primary mental health condition."
    ),
    (
        "Today a brief telephone safety check was completed by Phillip Bryant, M.A., MCC, calling on behalf of Dr. Stone. The member consented to the call and understood it was not creating a provider-patient relationship, but confirming safety following a recent hospital stay. The member is able to access outpatient therapy and medication management and could state basic steps to follow if risk increases before the next appointment.",
        "The member reported no imminent suicidal thoughts, self-harm urges, or intent to harm others, and did not endorse delusional or paranoid ideas. They recently left an acute setting, report modest improvement, and identify supportive family. The member currently lives with relatives, remains on prescribed medications, and carries mood/psychotic disorder diagnoses."
    ),
    (
        "A focused telephone follow-up was completed today by Phillip Bryant, M.A., MCC, on behalf of Dr. Stone. The patient agreed to the call and understood it was solely for post-discharge safety review, not to form a provider-patient relationship. The member can arrange outpatient psychiatric care and briefly reviewed their personal safety steps to use between visits.",
        "During this contact the member denied active suicidal intent, self-harm plans, or foreseeable violence toward others, and no psychotic-level anxiety was evident. They were recently discharged from inpatient treatment, report adequate functioning, and note reliable supports. The member lives independently, is prescribed several psychotropic medications, and reports taking them as directed."
    ),
    (
        "Telephone follow-up evaluation was completed today by Phillip Bryant, M.A., MCC, acting on behalf of Dr. Stone. The member willingly participated and understood the call was a safety check after hospitalization, not establishment of a new treatment relationship. They demonstrated ability to seek outpatient counseling and psychiatric follow-up and to use simple safety measures if distress increases.",
        "The member denied imminent suicide risk, self-harm behavior, or expected harm to others, with no anxiety suggestive of delusional thinking. They recently left an inpatient unit, describe functioning as generally stable, and endorse having supportive contacts. The member is in a group or supported setting, carries psychotic/mood diagnoses, and remains on multiple medications."
    ),
    (
        "On this date, a brief telephone safety-focused follow-up was performed by Phillip Bryant, M.A., MCC, on behalf of Dr. Stone. The member agreed to the outreach and understood it did not create a provider-patient relationship but was intended to confirm safety after a recent psychiatric admission. They are able to obtain outpatient services and reviewed key steps to take if safety concerns arise.",
        "The member denied current suicidal plans, self-harm intent, or danger to others and did not endorse delusional or paranoid ideas. They recently left a psychiatric facility, describe functioning as good, and report consistent supports. The member resides in supervised housing, has severe and persistent mental illness diagnoses, and is adherent to medications."
    ),
    (
        "A short telephone follow-up evaluation was conducted today by Phillip Bryant, M.A., MCC, calling on behalf of Dr. Stone. The member consented, understood the purpose was safety review after hospitalization, and that this did not establish a provider-patient relationship. They confirmed ability to connect with outpatient psychiatric and therapy services and to use basic safety planning steps if needed.",
        "The member denied immediate suicide risk, self-harm urges, or intent to harm others, and did not report psychotic-level anxiety. They were recently discharged from acute care, describe stable functioning, and report dependable supports. The member currently lives with family, has mood/thought disorder diagnoses, and understands their medication regimen."
    ),
    (
        "Today a concise telephone safety follow-up was completed by Phillip Bryant, M.A., MCC, on behalf of Dr. Stone. The member agreed to participate and acknowledged that this was a post-discharge safety check, not a provider-patient relationship. They can engage with outpatient mental health services and could describe simple steps to follow if risk increases before the next visit.",
        "The member denied acute suicidal ideation, self-harm plans, or foreseeable harm to others, and no delusional anxiety was reported. They recently completed an inpatient stay, note improving functioning, and identify helpful supports. The member lives in their own apartment, carries severe mental illness diagnoses, and reports good medication adherence."
    ),
    (
        "The member completed a brief telephone follow-up evaluation today with Phillip Bryant, M.A., MCC, on behalf of Dr. Stone. The member consented and understood the call was for safety monitoring after a recent hospital discharge, not to establish a treatment relationship. They demonstrated capacity to contact outpatient psychiatry/therapy and reviewed practical safety actions to use between visits.",
        "The member denied immediate suicidal thoughts, self-harm behavior, or danger to others, and no psychotic-level anxiety was evident. They were recently discharged from a psychiatric program, report adequate functioning, and acknowledge available supports. The member lives in a supportive setting, has psychotic/affective disorder diagnoses, and is taking multiple prescribed medications."
    ),
    (
        "A telephone safety review was conducted today by Phillip Bryant, M.A., MCC, acting on behalf of Dr. Stone. The member agreed to the call and understood it was limited to safety follow-up after hospitalization and did not create a provider-patient relationship. They are able to seek outpatient mental health care and could summarize safety steps to use before the next appointment.",
        "The member denied imminent suicide risk, self-harm intent, or plans to harm others, with no anxiety consistent with delusional ideas of reference. They were recently discharged from an inpatient unit, report stable or improving functioning, and identify adequate supports. The member resides in independent or supported housing, carries severe mental illness diagnoses, and reports consistent medication use."
    ),
    (
        "Today the member participated in a short telephone follow-up evaluation completed by Phillip Bryant, M.A., MCC, on behalf of Dr. Stone. The member consented, acknowledged that this did not establish a provider-patient relationship, and understood the purpose was to confirm safety after a recent psychiatric stay. They can access outpatient treatment and reviewed basic steps to follow if they feel unsafe before the next visit.",
        "The member denied current suicidal intent, self-harm planning, or risk to others and did not report delusional paranoia. They recently left an inpatient program, describe stable or improving functioning, and report available supports. The member lives in residential or treatment housing, has mood/psychotic diagnoses, and is prescribed multiple medications with good adherence."
    ),
]

HPI_PARAGRAPH_CHOICES = [
    (
        "This follow-up focuses on management of {diagnosis_description}. The "
        "patient denies hallucinations, delusions, or manic symptoms. Medication "
        "adherence is reported with minimal side effects. Mood, sleep, and appetite "
        "remain stable, and the member stays engaged with recommended supports."
    ),
    (
        "Ongoing care for {diagnosis_description} was reviewed. The member reports "
        "steady symptom control, no acute safety concerns, and consistent adherence to "
        "the prescribed regimen. Energy, motivation, and restorative sleep have "
        "continued to improve since discharge."
    ),
    (
        "Today’s discussion addressed {diagnosis_description}. The patient "
        "describes manageable symptoms, denies suicidal or homicidal ideation, and "
        "notes good tolerance of medications. They remain connected with therapy and "
        "supportive services and report adequate sleep and nutrition."
    ),
    (
        "The patient continues follow-up for {diagnosis_description}. They report "
        "stable mood with no psychotic features and confirm use of coping skills "
        "between sessions. Treatment adherence is strong, and the patient maintains "
        "contact with community resources."
    ),
]

MSE_BULLET_SETS = [
    [
        "Appearance: Telephone session",
        "Behavior: Calm and cooperative",
        "Speech: Normal rate and volume",
        "Mood: Euthymic",
        "Affect: Congruent with stated mood and context",
        "Thought Process: Linear, coherent, no disorganization",
        "Thought Content: Denies delusions, obsessions, paranoia, or SI/HI",
        "Cognition: Alert and oriented x4",
        "Insight: Fair, recognizes need for treatment",
        "Judgment: Intact and appropriate",
    ],
    [
        "Appearance: Telephone encounter",
        "Behavior: Engaged and respectful",
        "Speech: Clear, spontaneous, and goal directed",
        "Mood: Described as stable",
        "Affect: Appropriate to conversation",
        "Thought Process: Logical flow, no thought blocking",
        "Thought Content: No evidence of psychosis or self-harm intent",
        "Cognition: Grossly intact",
        "Insight: Adequate, accepts recommendations",
        "Judgment: Sound with safety planning",
    ],
    [
        "Appearance: Audio visit only",
        "Behavior: Cooperative throughout call",
        "Speech: Normal prosody",
        "Mood: Reports feeling balanced",
        "Affect: Consistent with reported mood",
        "Thought Process: Organized and focused",
        "Thought Content: Denies intrusive thoughts, SI/HI, or paranoia",
        "Cognition: Fully oriented",
        "Insight: Demonstrates understanding of condition",
        "Judgment: Appropriate and reliable",
    ],
]

PLAN_PARAGRAPH_CHOICES = [
    (
        "Continue the existing treatment plan without modification. The patient has "
        "crisis resources, including 211, 911, the Riverside Health Crisis Line at "
        "951-686-HELP, and local emergency departments, should risk escalate. No "
        "immediate intervention is indicated."
    ),
    (
        "Maintain current therapeutic interventions. The member was reminded of crisis "
        "supports such as 211, 911, the Riverside Health Crisis Line (951-686-HELP), "
        "and nearby emergency services. No acute risk was identified during today’s "
        "contact."
    ),
    (
        "No changes are recommended at this time. The patient is equipped with crisis "
        "contacts including 211, 911, the Riverside Health Crisis Line at "
        "951-686-HELP, and local emergency departments. The member voiced readiness to "
        "utilize these resources if necessary."
    ),
]

PROVIDER_NAME = "Charles Stone, DO"

DIAGNOSIS_MAP = {
    "F209": "Schizophrenia, unspecified",
    "F250": "Schizoaffective disorder, bipolar type",
    "F251": "Schizoaffective disorder, depressive type",
    "F322": "Major depressive disorder, single episode, severe without psychotic features",
    "F332": "Major depressive disorder, recurrent, severe without psychotic features",
    "F333": "Major depressive disorder, recurrent, severe with psychotic features",
}


def extract_start_date(path: Path, df: pd.DataFrame) -> datetime:
    match = re.search(r"(\d{1,2})[._-](\d{1,2})[._-](\d{2,4})", path.stem)
    if match:
        month, day, year = match.groups()
        if len(year) == 2:
            year = f"20{year}"
        return datetime(int(year), int(month), int(day))

    first_cell = df.iat[0, 0]
    if isinstance(first_cell, datetime):
        return first_cell
    if isinstance(first_cell, str) and first_cell.strip():
        text = first_cell.strip()
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y"):
            try:
                return datetime.strptime(text, fmt)
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(text)
        except ValueError:
            pass

    raise ValueError(f"Unable to infer start date for {path.name}")


def normalize_records(df: pd.DataFrame) -> List[PatientRow]:
    headers = df.iloc[1].fillna("")
    df = df.iloc[2:].copy()
    df.columns = [str(col).strip().lower() for col in headers]
    rename_map = {
        "name": "name",
        "dob": "dob",
        "phone number": "phone",
        "phone": "phone",
        "id number": "policy_number",
        "iehp policy #": "policy_number",
        "diagnosis": "diagnosis",
    }

    df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})

    required = {"name", "dob", "policy_number", "diagnosis"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"Missing required columns: {', '.join(sorted(missing))}")

    records: List[PatientRow] = []
    for _, row in df.iterrows():
        name = str(row.get("name", "")).strip()
        if not name or name.lower() == "nan":
            continue

        dob_val = row.get("dob")
        if isinstance(dob_val, datetime):
            dob_str = dob_val.strftime("%m/%d/%y")
        else:
            try:
                dob_parsed = pd.to_datetime(dob_val, errors="coerce")
                if pd.isna(dob_parsed):
                    dob_str = str(dob_val)
                else:
                    dob_str = dob_parsed.strftime("%m/%d/%y")
            except Exception:
                dob_str = str(dob_val)

        patient = PatientRow(
            name=name.replace("  ", " ").strip(),
            dob=dob_str,
            phone=str(row.get("phone", "")).strip(),
            policy_number=str(row.get("policy_number", "")).strip(),
            diagnosis=str(row.get("diagnosis", "")).strip(),
        )
        records.append(patient)

    return records


def chunked(items: Iterable[PatientRow], size: int) -> Iterable[List[PatientRow]]:
    chunk: List[PatientRow] = []
    for item in items:
        chunk.append(item)
        if len(chunk) == size:
            yield chunk
            chunk = []
    if chunk:
        yield chunk


def describe_diagnosis(code: str) -> str:
    code = (code or "").strip().upper()
    if not code:
        return "unspecified condition"
    description = DIAGNOSIS_MAP.get(code)
    if description:
        return f"{description} (ICD-10 {code})"
    return f"diagnosis code {code}"


def build_document(patients: List[PatientRow], service_date: datetime, destination: Path) -> None:
    doc = Document()
    service_date_str = service_date.strftime("%m-%d-%Y")

    for patient in patients:
        rng = random.Random(f"{patient.name}|{patient.policy_number}|{service_date_str}")

        header_line = f"Date of Service: {service_date_str}\t\tPatient Name: {patient.name}"
        doc.add_paragraph(header_line)

        second_line = f"Date of Birth: {patient.dob}"
        if patient.policy_number:
            second_line += f"\t\tIEHP Policy #: {patient.policy_number}"
        doc.add_paragraph(second_line)

        evaluation_paragraphs = rng.choice(EVALUATION_PARAGRAPH_PAIRS)
        doc.add_paragraph(evaluation_paragraphs[0])
        doc.add_paragraph(evaluation_paragraphs[1])

        doc.add_paragraph("History of Present Illness (HPI):")
        diagnosis_code = (patient.diagnosis or "unspecified").strip()
        diagnosis_description = describe_diagnosis(patient.diagnosis)
        hpi_text = rng.choice(HPI_PARAGRAPH_CHOICES).format(
            diagnosis_code=diagnosis_code,
            diagnosis_description=diagnosis_description,
            diagnosis=diagnosis_description,
        )
        doc.add_paragraph(hpi_text)

        doc.add_paragraph("Mental Status Examination (MSE):")
        for bullet in rng.choice(MSE_BULLET_SETS):
            doc.add_paragraph(bullet, style="List Bullet")

        doc.add_paragraph("Plan:")
        doc.add_paragraph(rng.choice(PLAN_PARAGRAPH_CHOICES))

        doc.add_paragraph("")
        doc.add_paragraph(
            "I have read and reviewed the documentation prepared above. I agree with the plan as outlined and confirm that I was available for consultation & discussion, that no patient-provider relationship was established or promised, and that the individual contacted has been given the information necessary to make autonomous decisions about further care and services."
        )
        doc.add_paragraph("")
        doc.add_paragraph("Signature: ________________________")
        doc.add_paragraph(f"Name: {PROVIDER_NAME}")
        doc.add_paragraph("")

    destination.parent.mkdir(parents=True, exist_ok=True)
    try:
        doc.save(destination)
    except PermissionError:
        fallback = destination.with_name(f"{destination.stem}_new{destination.suffix}")
        doc.save(fallback)
        print(
            f"Warning: could not write to {destination.name} (in use). "
            f"Wrote to {fallback.name} instead.",
            file=sys.stderr,
        )


def process_workbook(path: Path, output_dir: Path) -> List[Path]:
    df = pd.read_excel(path, header=None)
    start_date = extract_start_date(path, df)
    patient_rows = normalize_records(df)
    if not patient_rows:
        raise ValueError(f"No patient rows found in {path.name}")

    records = random.sample(patient_rows, k=len(patient_rows))

    workbook_output_dir = output_dir / path.stem
    generated_files: List[Path] = []
    for index, chunk in enumerate(chunked(records, 10)):
        service_date = start_date + timedelta(days=index)
        filename = f"IEHP Patient Follow Up-{service_date.strftime('%m.%d.%Y')}.docx"
        destination = workbook_output_dir / filename
        build_document(chunk, service_date, destination)
        generated_files.append(destination)

    return generated_files


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate follow-up Word reports from IEHP Excel rosters.")
    parser.add_argument(
        "--workbooks",
        nargs="*",
        help="Specific Excel files to process. Defaults to all 'IEHP verified list *.xlsx' in the script directory.",
    )
    parser.add_argument(
        "--output-dir",
        default="generated_reports",
        help="Directory where generated reports will be saved (default: generated_reports).",
    )
    args = parser.parse_args()

    base_dir = Path(__file__).parent
    output_dir = (base_dir / args.output_dir).resolve()

    if args.workbooks:
        workbook_paths = [Path(w).expanduser().resolve() if not Path(w).is_absolute() else Path(w) for w in args.workbooks]
    else:
        workbook_paths = sorted(base_dir.glob("IEHP verified list *.xlsx"))

    if not workbook_paths:
        print("No workbooks found to process.", file=sys.stderr)
        sys.exit(1)

    for workbook in workbook_paths:
        print(f"\nProcessing {workbook.name} ...")
        generated = process_workbook(workbook, output_dir)
        if generated:
            print(f"  Generated {len(generated)} files in {output_dir / workbook.stem}:")
            for path in generated:
                print(f"    {path.name}")
        else:
            print("  No files generated (no patient rows found).")


if __name__ == "__main__":
    main()

