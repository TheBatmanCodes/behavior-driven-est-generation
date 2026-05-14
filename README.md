# behavior-driven-est-generation
Behavior-driven EST generation system that converts ESI-style implementation documents into structured behavioral JSON and automotive validation procedures using LLMs.
# Overview
This project explores how Large Language Models (LLMs) can automate the generation of engineering validation procedures from implementation-level system documents.
Traditional automotive/system validation workflows require engineers to:
1)Read implementation/system behavior documents
2)Understand feature logic and arbitration
3)Identify interlocks and fault behavior
4)Manually write validation procedures and EST documents

This project attempts to automate that workflow using:
1)structured extraction
2)behavioral modeling
3)validation planning
4)EST-style procedural generation

# What is an ESI Document?
An ESI-style document describes:
1)feature behavior
2)arbitration logic   
3)state transitions
4)electrical behavior
5)CAN communication
6)diagnostics
7)timing parameters
8)fault handling
9)safety interlocks

# What is an EST Document?
An EST-style document verifies whether the system behaves correctly.
It typically contains:
setup conditions
test procedures
expected outputs
timing validation
diagnostic validation
fault injection procedures
pass/fail behavior

# System Architecture
ESI Document
    ↓
Document Reader
    ↓
Hierarchical Section Splitter
    ↓
Behavioral Extraction
    ↓
Behavioral JSON
    ↓
Validation Intent Modeling
    ↓
Coverage Planning
    ↓
Fault & Timing Validation Generation
    ↓
Procedure Sequencing
    ↓
EST Document Generation

# Behavioral JSON Layer
The project uses a structured intermediate representation called: Behavioral Skeleton JSON

The JSON captures:
1)arbitration blocks
2)derived statuses
3)system states
4)transitions
5)interlocks
6)outputs
7)fault conditions
8)timing parameters
9)physical behaviors
10)CAN signals
11)electrical validation logic

Example concepts modeled:
1)Feature availability
2)Vehicle operational states
3)Door open/close arbitration
4)Unsafe speed inhibition
5)Diagnostic fault behavior
6)Voltage-based signal validation

# Current Features
1)Behavioral extraction from ESI-style documents
2)Arbitration/state modeling
3)Derived signal/status modeling
4)Fault condition extraction
5)Timing parameter extraction
6)EST-style validation generation
7)Electrical validation generation
8)Diagnostic validation generation
9)DOCX-based EST generation

# Current Limitations
The project is still a research-oriented PoC.

Current limitations include:
1)No full traceability layer yet
2)No confidence attribution for extracted logic
3)Validation coverage optimization still limited
4)Some signal grounding still relies on LLM reasoning
5)JSON complexity grows rapidly for large systems
6)Risk-based prioritization not yet implemented

