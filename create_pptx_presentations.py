#!/usr/bin/env python3
"""
Malnutrition Module PPTX Generator
Converts markdown chapters to PowerPoint presentations for MBBS Community Medicine curriculum
"""

import re
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

class MalnutritionPPTXGenerator:
    """Generate PowerPoint presentations from malnutrition module chapters"""

    def __init__(self):
        self.chapters = {
            1: "Introduction to Malnutrition and Nutritional Epidemiology",
            2: "Classification Systems and Nutritional Assessment",
            3: "Etiology and Risk Factors of Malnutrition",
            4: "Protein-Energy Malnutrition (PEM)",
            5: "Micronutrient Deficiencies",
            6: "Management and Rehabilitation of Malnutrition",
            7: "Prevention and Public Health Strategies for Malnutrition",
            8: "Special Situations and Vulnerable Groups",
            9: "Nutritional Assessment in Special Scenarios",
            10: "Community Nutrition Programs and Monitoring"
        }

        # Color scheme for different content types
        self.colors = {
            'title': RGBColor(0, 51, 102),      # Dark blue
            'subtitle': RGBColor(0, 102, 204),   # Blue
            'content': RGBColor(51, 51, 51),     # Dark gray
            'highlight': RGBColor(204, 0, 0),    # Red
            'success': RGBColor(0, 153, 51)      # Green
        }

    def read_markdown_file(self, chapter_num):
        """Read markdown content for a specific chapter"""
        # Use actual filename pattern from the drafts directory
        chapter_names = {
            1: "chapter1_introduction_malnutrition_epidemiology",
            2: "chapter2_classification_malnutrition",
            3: "chapter3_etiology_risk_factors_malnutrition",
            4: "chapter4_protein_energy_malnutrition_pem",
            5: "chapter5_micronutrient_deficiencies",
            6: "chapter6_management_rehabilitation",
            7: "chapter7_prevention_public_health_strategies",
            8: "chapter8_special_situations_vulnerable_groups",
            9: "chapter9_nutritional_assessment_special_scenarios",
            10: "chapter10_community_nutrition_programs_monitoring"
        }

        filename = f"drafts/{chapter_names[chapter_num]}.md"
        filepath = Path(filename)

        if not filepath.exists():
            print(f"Warning: {filename} not found")
            return None

        with open(filepath, 'r', encoding='utf-8') as file:
            return file.read()

    def parse_markdown_content(self, content):
        """Parse markdown content into structured data for slides"""
        slides_data = []

        # Split by major sections (headers with ---)
        sections = re.split(r'\n---\n', content)

        for section in sections:
            if not section.strip():
                continue

            slide_content = {
                'title': '',
                'content': [],
                'slide_type': 'content'
            }

            lines = section.split('\n')
            current_list = []

            for line in lines:
                line = line.strip()
                if not line:
                    continue

                # Main title (first line after ---)
                if line.startswith('# Chapter') and not slide_content['title']:
                    slide_content['title'] = line.replace('# ', '')
                    slide_content['slide_type'] = 'title'

                # Learning objectives
                elif '## Learning Objectives' in line:
                    slide_content['title'] = 'Learning Objectives'
                    slide_content['slide_type'] = 'objectives'

                # Section headers
                elif line.startswith('## ') and 'Learning Objectives' not in line:
                    if slide_content['title'] and slide_content['content']:
                        slides_data.append(slide_content)
                        slide_content = {
                            'title': line.replace('## ', ''),
                            'content': [],
                            'slide_type': 'section'
                        }

                # Subsections
                elif line.startswith('### '):
                    if current_list:
                        slide_content['content'].append(current_list)
                        current_list = []
                    slide_content['content'].append({
                        'type': 'subsection',
                        'text': line.replace('### ', '')
                    })

                # Bullet points
                elif line.startswith('- '):
                    current_list.append(line.replace('- ', ''))

                # Numbered lists
                elif re.match(r'^\d+\. ', line):
                    current_list.append(line)

                # Key statistics or important points
                elif any(keyword in line.lower() for keyword in ['global burden', 'india:', 'prevalence', 'mortality']):
                    slide_content['content'].append({
                        'type': 'highlight',
                        'text': line
                    })

                # Regular content
                elif slide_content['title']:
                    slide_content['content'].append({
                        'type': 'text',
                        'text': line
                    })

            # Add final list if exists
            if current_list:
                slide_content['content'].append(current_list)

            # Only add if we have content
            if slide_content['title'] or slide_content['content']:
                slides_data.append(slide_content)

        return slides_data

    def create_title_slide(self, presentation, chapter_num, chapter_title):
        """Create a title slide for the chapter"""
        slide = presentation.slides.add_slide(presentation.slide_layouts[0])

        # Title
        title_box = slide.shapes.title
        title_box.text = f"Chapter {chapter_num}"
        title_box.text_frame.paragraphs[0].font.size = Pt(44)
        title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

        # Subtitle
        subtitle_box = slide.placeholders[1]
        subtitle_box.text = chapter_title
        subtitle_box.text_frame.paragraphs[0].font.size = Pt(32)
        subtitle_box.text_frame.paragraphs[0].font.color.rgb = self.colors['subtitle']

        # Footer
        left = width = Inches(1)
        top = Inches(6.5)
        height = Inches(0.5)
        footer = slide.shapes.add_textbox(left, top, width, height)
        footer.text = "MBBS Community Medicine - Malnutrition Module"
        footer.text_frame.paragraphs[0].font.size = Pt(14)
        footer.text_frame.paragraphs[0].font.color.rgb = RGBColor(128, 128, 128)

    def create_content_slide(self, presentation, slide_data):
        """Create a content slide"""
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])

        # Title
        title_box = slide.shapes.title
        title_box.text = slide_data['title']
        title_box.text_frame.paragraphs[0].font.size = Pt(32)
        title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

        # Content
        content_box = slide.placeholders[1]
        tf = content_box.text_frame

        for item in slide_data['content']:
            if isinstance(item, list):
                # Bullet points
                for bullet in item:
                    p = tf.add_paragraph()
                    p.text = f"• {bullet}"
                    p.font.size = Pt(18)
                    p.font.color.rgb = self.colors['content']
                    p.level = 0
            elif isinstance(item, dict):
                p = tf.add_paragraph()
                p.text = item['text']
                p.font.size = Pt(18)

                if item['type'] == 'highlight':
                    p.font.color.rgb = self.colors['highlight']
                elif item['type'] == 'subsection':
                    p.font.color.rgb = self.colors['subtitle']
                    p.font.bold = True
                else:
                    p.font.color.rgb = self.colors['content']
            else:
                p = tf.add_paragraph()
                p.text = str(item)
                p.font.size = Pt(18)
                p.font.color.rgb = self.colors['content']

    def create_objectives_slide(self, presentation, content):
        """Create a slide for learning objectives"""
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])

        # Title
        title_box = slide.shapes.title
        title_box.text = "Learning Objectives"
        title_box.text_frame.paragraphs[0].font.size = Pt(32)
        title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

        # Objectives
        content_box = slide.placeholders[1]
        tf = content_box.text_frame

        # Extract objectives from content
        objectives = re.findall(r'\d+\.\s*\*\*(.*?)\*\*', content, re.DOTALL)

        for obj in objectives:
            p = tf.add_paragraph()
            p.text = f"• {obj.replace('*', '')}"
            p.font.size = Pt(20)
            p.font.color.rgb = self.colors['content']
            p.level = 0

    def generate_chapter_pptx(self, chapter_num):
        """Generate PowerPoint presentation for a specific chapter"""
        print(f"Generating PPTX for Chapter {chapter_num}...")

        chapter_title = self.chapters[chapter_num]
        content = self.read_markdown_file(chapter_num)

        if not content:
            print(f"Skipping Chapter {chapter_num} - file not found")
            return

        # Create presentation
        presentation = Presentation()

        # Set slide dimensions (16:9 aspect ratio)
        presentation.slide_width = Inches(13.33)
        presentation.slide_height = Inches(7.5)

        # Parse content
        slides_data = self.parse_markdown_content(content)

        # Create slides
        slide_count = 0

        for slide_data in slides_data:
            if slide_data['slide_type'] == 'title':
                self.create_title_slide(presentation, chapter_num, chapter_title)
                slide_count += 1
            elif slide_data['slide_type'] == 'objectives':
                self.create_objectives_slide(presentation, content)
                slide_count += 1
            else:
                self.create_content_slide(presentation, slide_data)
                slide_count += 1

                # Break into multiple slides if content is too long
                if len(str(slide_data['content'])) > 1000:
                    # Create continuation slide
                    cont_slide = presentation.slides.add_slide(presentation.slide_layouts[1])
                    title_box = cont_slide.shapes.title
                    title_box.text = f"{slide_data['title']} (Continued)"
                    title_box.text_frame.paragraphs[0].font.size = Pt(28)
                    title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

        # Save presentation
        output_filename = f"Malnutrition_Chapter_{chapter_num}_{chapter_title.replace(' ', '_').replace('(', '').replace(')', '')}.pptx"
        presentation.save(output_filename)
        print(f"✅ Generated: {output_filename} ({slide_count} slides)")

    def generate_all_chapters(self):
        """Generate PowerPoint presentations for all chapters"""
        print("🚀 Starting PPTX generation for all malnutrition chapters...")

        for chapter_num in range(1, 11):
            try:
                self.generate_chapter_pptx(chapter_num)
            except Exception as e:
                print(f"❌ Error generating Chapter {chapter_num}: {str(e)}")

        print("🎉 PPTX generation completed!")

    def generate_summary_pptx(self):
        """Generate a summary presentation with all chapters overview"""
        print("Generating summary presentation...")

        presentation = Presentation()
        presentation.slide_width = Inches(13.33)
        presentation.slide_height = Inches(7.5)

        # Title slide
        slide = presentation.slides.add_slide(presentation.slide_layouts[0])
        title_box = slide.shapes.title
        title_box.text = "Malnutrition Module"
        title_box.text_frame.paragraphs[0].font.size = Pt(48)
        title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

        subtitle_box = slide.placeholders[1]
        subtitle_box.text = "MBBS Community Medicine Curriculum"
        subtitle_box.text_frame.paragraphs[0].font.size = Pt(32)
        subtitle_box.text_frame.paragraphs[0].font.color.rgb = self.colors['subtitle']

        # Module overview slide
        slide = presentation.slides.add_slide(presentation.slide_layouts[1])
        title_box = slide.shapes.title
        title_box.text = "Module Overview"
        title_box.text_frame.paragraphs[0].font.size = Pt(36)
        title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

        content_box = slide.placeholders[1]
        tf = content_box.text_frame

        overview_content = [
            "• 10 comprehensive chapters covering malnutrition",
            "• Evidence-based content aligned with WHO guidelines",
            "• Indian context with NFHS-5 data integration",
            "• Practical skills for clinical and community settings",
            "• CBME-aligned learning objectives",
            "• Interactive case studies and assessments"
        ]

        for item in overview_content:
            p = tf.add_paragraph()
            p.text = item
            p.font.size = Pt(20)
            p.font.color.rgb = self.colors['content']

        # Chapter listing slides
        chapters_per_slide = 5
        chapter_list = list(self.chapters.items())

        for i in range(0, len(chapter_list), chapters_per_slide):
            slide = presentation.slides.add_slide(presentation.slide_layouts[1])
            title_box = slide.shapes.title
            title_box.text = "Chapters Covered"
            title_box.text_frame.paragraphs[0].font.size = Pt(32)
            title_box.text_frame.paragraphs[0].font.color.rgb = self.colors['title']

            content_box = slide.placeholders[1]
            tf = content_box.text_frame

            for j in range(i, min(i + chapters_per_slide, len(chapter_list))):
                chap_num, chap_title = chapter_list[j]
                p = tf.add_paragraph()
                p.text = f"Chapter {chap_num}: {chap_title}"
                p.font.size = Pt(18)
                if chap_num <= 4:
                    p.font.color.rgb = RGBColor(128, 128, 128)  # Gray for existing
                else:
                    p.font.color.rgb = self.colors['highlight']  # Red for new

        # Save summary presentation
        presentation.save("Malnutrition_Module_Summary.pptx")
        print("✅ Generated: Malnutrition_Module_Summary.pptx")

def main():
    """Main function to generate all presentations"""
    generator = MalnutritionPPTXGenerator()

    print("🍎 Malnutrition Module PPTX Generator")
    print("=" * 50)

    # Generate individual chapter presentations
    generator.generate_all_chapters()

    # Generate summary presentation
    generator.generate_summary_pptx()

    print("\n📊 Generation Summary:")
    print("• Individual chapter presentations created")
    print("• Summary presentation with module overview")
    print("• All files saved in current directory")
    print("\n🎓 Ready for use in MBBS Community Medicine teaching!")

if __name__ == "__main__":
    main()
