#!/usr/bin/env python3
"""
md2ppt - Convert Markdown files to PowerPoint presentations.

This tool is designed for use with a LiteLLM proxy. You must have access to a
LiteLLM proxy server and configure the environment variables below. Direct
OpenAI/Anthropic API keys are not supported - all requests go through your proxy.

Environment variables:
    LITELLM_API_KEY: API key for your LiteLLM proxy
    LITELLM_API_BASE: Base URL for your LiteLLM proxy
"""

import argparse
import json
import os
from pathlib import Path

import litellm
import mistune
from dotenv import load_dotenv
from pptx import Presentation
from pptx.util import Inches, Pt

load_dotenv()


DEFAULT_MODEL = "gpt-5.1"


def get_litellm_config() -> dict:
    """Get LiteLLM configuration from environment variables."""
    config = {}

    if api_key := os.environ.get("LITELLM_API_KEY"):
        config["api_key"] = api_key

    if api_base := os.environ.get("LITELLM_API_BASE"):
        config["api_base"] = api_base

    return config


def generate_questions(content: str, model: str = DEFAULT_MODEL) -> list[dict]:
    """
    Analyze the presentation content and generate clarifying questions.
    Returns a list of questions with context about why they're being asked.
    """
    prompt = f"""Analyze this markdown presentation and generate 2-4 clarifying questions
that would help improve it. Focus on:
- Audience and purpose clarity
- Missing context or details
- Structure and flow improvements
- Key points that could be expanded

Return a JSON array of objects with "question" and "context" fields.
Example: [{{"question": "Who is the target audience?", "context": "This helps tailor technical depth"}}]

Markdown content:
{content}

Return ONLY valid JSON, no other text."""

    try:
        response = litellm.completion(
            model=model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.7,
            **get_litellm_config(),
        )

        response_text = response.choices[0].message.content.strip()
        # Handle markdown code blocks if present
        if response_text.startswith("```"):
            response_text = response_text.split("```")[1]
            if response_text.startswith("json"):
                response_text = response_text[4:]

        return json.loads(response_text)

    except json.JSONDecodeError as e:
        raise RuntimeError(f"Failed to parse LLM response as JSON: {e}") from e
    except Exception as e:
        raise RuntimeError(f"LLM call failed: {e}") from e


def refine_presentation(content: str, qa_pairs: list[dict], model: str = DEFAULT_MODEL) -> str:
    """
    Refine the presentation markdown based on Q&A responses.
    """
    qa_text = "\n".join(
        f"Q: {qa['question']}\nA: {qa['answer']}"
        for qa in qa_pairs
    )

    prompt = f"""Improve this markdown presentation based on the Q&A clarifications below.

Original markdown:
{content}

Clarifications from the author:
{qa_text}

Instructions:
- Maintain the same markdown structure (# for slides, ## for subtitles, - for bullets)
- Incorporate the clarifications naturally into the content
- Keep it concise - this is for slides, not a document
- Don't add excessive slides; enhance existing ones where possible

Return ONLY the improved markdown, no explanations."""

    try:
        response = litellm.completion(
            model=model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.7,
            **get_litellm_config(),
        )

        result = response.choices[0].message.content.strip()
        # Remove markdown code blocks if present
        if result.startswith("```markdown"):
            result = result[11:]
        elif result.startswith("```"):
            result = result[3:]
        if result.endswith("```"):
            result = result[:-3]

        return result.strip()

    except Exception as e:
        raise RuntimeError(f"LLM call failed during refinement: {e}") from e


def interactive_refinement(content: str, model: str = DEFAULT_MODEL) -> str:
    """
    Run interactive Q&A session to refine the presentation.
    """
    print("\nAnalyzing your presentation...")

    questions = generate_questions(content, model)

    if not questions:
        print("No clarifying questions needed. Your presentation looks good!")
        return content

    print(f"\nI have {len(questions)} questions to help improve your presentation:\n")

    qa_pairs = []
    for i, q in enumerate(questions, 1):
        print(f"Question {i}/{len(questions)}: {q['question']}")
        if q.get('context'):
            print(f"  (Context: {q['context']})")
        answer = input("Your answer (or press Enter to skip): ").strip()

        if answer:
            qa_pairs.append({
                "question": q["question"],
                "answer": answer
            })
        print()

    if not qa_pairs:
        print("No answers provided. Using original content.")
        return content

    print("Refining your presentation based on your answers...")
    refined = refine_presentation(content, qa_pairs, model)

    return refined


def extract_text(token: dict) -> str:
    """Recursively extract plain text from a token and its children."""
    if token['type'] == 'text':
        return token['raw']
    if 'children' in token:
        return ''.join(extract_text(child) for child in token['children'])
    if 'text' in token:
        return token['text']
    return token.get('raw', '')


def parse_list_items(tokens: list, level: int = 0) -> list[dict]:
    """Parse list items recursively to handle nesting."""
    items = []
    for token in tokens:
        if token['type'] == 'list_item':
            children = token.get('children', [])
            for child in children:
                if child['type'] == 'paragraph':
                    text = extract_text(child)
                    items.append({'type': 'bullet', 'text': text, 'level': level})
                elif child['type'] == 'list':
                    # Nested list
                    items.extend(parse_list_items(child.get('children', []), level + 1))
    return items


def parse_markdown(content: str) -> list[dict]:
    """
    Parse markdown content into a list of slides using mistune.

    Each H1 (#) creates a new slide.
    H2 (##) becomes a subtitle or section header.
    Bullet points and paragraphs become slide content.
    """
    md = mistune.create_markdown(renderer=None)
    tokens = md(content)

    slides = []
    current_slide = None

    for token in tokens:
        token_type = token['type']

        if token_type == 'heading':
            level = token['attrs']['level']
            text = extract_text(token)

            if level == 1:
                # H1 - New slide
                if current_slide:
                    slides.append(current_slide)
                current_slide = {
                    'title': text,
                    'subtitle': None,
                    'content': []
                }
            elif level == 2:
                # H2 - Subtitle or section
                if current_slide:
                    if current_slide['subtitle'] is None and not current_slide['content']:
                        current_slide['subtitle'] = text
                    else:
                        current_slide['content'].append({'type': 'heading', 'text': text})
                else:
                    current_slide = {
                        'title': text,
                        'subtitle': None,
                        'content': []
                    }

        elif token_type == 'list' and current_slide:
            items = parse_list_items(token.get('children', []))
            current_slide['content'].extend(items)

        elif token_type == 'paragraph' and current_slide:
            text = extract_text(token)
            current_slide['content'].append({'type': 'text', 'text': text})

    if current_slide:
        slides.append(current_slide)

    return slides


def create_presentation(slides: list[dict], output_path: Path) -> None:
    """
    Create a PowerPoint presentation from parsed slides.
    """
    prs = Presentation()

    # Set slide dimensions (16:9 widescreen)
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    for slide_data in slides:
        # Choose layout based on content
        if slide_data['subtitle'] and not slide_data['content']:
            # Title slide layout
            layout = prs.slide_layouts[0]  # Title Slide
            slide = prs.slides.add_slide(layout)
            slide.shapes.title.text = slide_data['title']
            if slide.placeholders[1]:
                slide.placeholders[1].text = slide_data['subtitle']
        else:
            # Title and Content layout
            layout = prs.slide_layouts[1]  # Title and Content
            slide = prs.slides.add_slide(layout)
            slide.shapes.title.text = slide_data['title']

            # Add content to the body placeholder
            if slide_data['content'] and len(slide.placeholders) > 1:
                body = slide.placeholders[1]
                tf = body.text_frame
                tf.clear()

                first_item = True
                for item in slide_data['content']:
                    if first_item:
                        p = tf.paragraphs[0]
                        first_item = False
                    else:
                        p = tf.add_paragraph()

                    p.text = item['text']

                    if item['type'] == 'bullet':
                        p.level = item.get('level', 0)
                    elif item['type'] == 'heading':
                        p.font.bold = True
                        p.font.size = Pt(24)

    prs.save(str(output_path))


def convert_markdown_to_pptx(
    input_path: Path,
    output_path: Path | None = None,
    interactive: bool = False,
    model: str = DEFAULT_MODEL,
) -> Path:
    """
    Main conversion function.
    """
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    if output_path is None:
        output_path = input_path.with_suffix('.pptx')

    # Read markdown content
    content = input_path.read_text(encoding='utf-8')

    # Interactive refinement if requested
    if interactive:
        content = interactive_refinement(content, model)

    # Parse into slides
    slides = parse_markdown(content)

    if not slides:
        raise ValueError("No slides found in markdown. Use # headings to create slides.")

    # Create presentation
    create_presentation(slides, output_path)

    return output_path


def main():
    parser = argparse.ArgumentParser(
        description='Convert Markdown files to PowerPoint presentations'
    )
    parser.add_argument(
        'input',
        type=Path,
        help='Input markdown file'
    )
    parser.add_argument(
        '-o', '--output',
        type=Path,
        default=None,
        help='Output PowerPoint file (default: same name as input with .pptx extension)'
    )
    parser.add_argument(
        '-i', '--interactive',
        action='store_true',
        help='Enable interactive Q&A mode to refine the presentation using AI'
    )
    parser.add_argument(
        '-m', '--model',
        type=str,
        default=DEFAULT_MODEL,
        help=f'LLM model to use for interactive mode (default: {DEFAULT_MODEL})'
    )

    args = parser.parse_args()

    output = convert_markdown_to_pptx(
        args.input,
        args.output,
        interactive=args.interactive,
        model=args.model,
    )
    print(f"Created presentation: {output}")


if __name__ == '__main__':
    main()
