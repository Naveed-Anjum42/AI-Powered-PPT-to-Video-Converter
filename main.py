import openai
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from PIL import Image
import os
import base64
import time
import platform
import subprocess
from moviepy.editor import ImageClip, AudioFileClip, concatenate_videoclips
from elevenlabs import ElevenLabs
from dotenv import load_dotenv
import re

# Fix for PIL compatibility issue
try:
    # For newer Pillow versions
    if not hasattr(Image, 'ANTIALIAS'):
        Image.ANTIALIAS = Image.LANCZOS
except AttributeError:
    pass

load_dotenv()
openai.api_key = os.getenv("OPENAI_API_KEY")
ELEVENLABS_API_KEY = os.getenv("ELEVENLABS_API_KEY")


# Utility function to ensure dirs exist
def ensure_dir(directory):
    if not os.path.exists(directory):
        os.makedirs(directory)
    return directory


# Temp folders setup
TEMP_DIR = ensure_dir("./temp")
OUTPUT_DIR = ensure_dir("./output")
SLIDES_DIR = ensure_dir("./slides")


def cleanup_temp_files(pattern="temp_image_*.png"):
    import glob

    for file in glob.glob(os.path.join(TEMP_DIR, pattern)):
        try:
            os.remove(file)
            print(f"Cleaned up {file}")
        except Exception as e:
            print(f"Could not remove {file}: {e}")


def extract_slide_data_enhanced(ppt_path):
    """Enhanced extraction of text, tables, and images from PowerPoint slides."""
    try:
        presentation = Presentation(ppt_path)
        slide_data = []

        for slide_idx, slide in enumerate(presentation.slides):
            slide_info = {
                "text": "",
                "tables": [],
                "images": [],
                "bullet_points": [],
                "title": "",
                "content_type": "unknown",
            }

            for shape in slide.shapes:
                # Skip date/footer placeholders (slide-level footers & dates)
                if (
                    slide_idx > 0
                    and getattr(shape, "is_placeholder", False)
                    and shape.placeholder_format.type
                    in (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER)
                ):
                    continue

                # Detect "real" Title placeholder by its placeholder type
                is_title = False
                if getattr(shape, "is_placeholder", False):
                    phf = shape.placeholder_format
                    if phf.type == PP_PLACEHOLDER.TITLE and not slide_info["title"]:
                        is_title = True

                # Extract text content (always treat every paragraph as a bullet)
                if shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        para_text = "".join(run.text for run in paragraph.runs).strip()
                        if slide_idx > 0:
                            # Remove any date-like text such as "01-02 of June 2022"
                            para_text = re.sub(
                                r"\b\d{1,2}[-/]\d{1,2}[-/]\d{2,4}\b", "", para_text
                            )
                        if not para_text:
                            continue

                        # If this is the Title placeholder, capture the first non-empty line as title
                        if is_title and not slide_info["title"]:
                            slide_info["title"] = para_text

                        # Always append every non-empty paragraph to bullet_points
                        slide_info["bullet_points"].append(
                            {"level": paragraph.level, "text": para_text}
                        )
                        # Also keep a flat text field if needed
                        slide_info["text"] += para_text + " "

                # Extract tables
                elif hasattr(shape, "has_table") and shape.has_table:
                    table_data = []
                    for row in shape.table.rows:
                        row_data = [cell.text.strip() for cell in row.cells]
                        table_data.append(row_data)
                    slide_info["tables"].append(table_data)

                # Extract images
                elif getattr(shape, "shape_type", None) == 13:
                    image = shape.image
                    img_name = (
                        f"slide{slide_idx + 1}_img_{len(slide_info['images'])}.png"
                    )
                    image_path = os.path.join(TEMP_DIR, img_name)
                    with open(image_path, "wb") as f:
                        f.write(image.blob)
                    slide_info["images"].append(image_path)

            # Determine content type and complexity
            slide_info["content_type"] = determine_content_type(slide_info)
            slide_data.append(slide_info)

        return slide_data
    except Exception as e:
        print(f"Error extracting slide data: {e}")
        return []


def determine_content_type(slide_info):
    """Determine the type and complexity of slide content."""
    if slide_info["tables"]:
        return "data_heavy"
    elif len(slide_info["bullet_points"]) > 5:
        return "list_heavy"
    elif len(slide_info["images"]) > 0 and len(slide_info["text"].split()) < 20:
        return "visual_heavy"
    elif len(slide_info["text"].split()) > 100:
        return "text_heavy"
    elif slide_info["title"] and len(slide_info["text"].split()) < 10:
        return "title_only"
    else:
        return "balanced"


def analyze_image_enhanced(image_path):
    """Enhanced image analysis with focus on charts, graphs, and data visualization."""
    try:
        if not os.path.exists(image_path):
            return ""

        with open(image_path, "rb") as image_file:
            base64_image = base64.b64encode(image_file.read()).decode("utf-8")

        response = openai.chat.completions.create(
            model="gpt-4o",
            messages=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "text",
                            "text": """
Analyze this image and describe it for presentation narration. Focus on:
1. If it's a chart/graph: mention the type, key trends, and important data points
2. If it's a diagram: explain the process or relationships shown
3. If it's a photo: describe how it relates to the content
4. Keep description concise but informative
5. Highlight timeline cues or symbolic meaning.
6. Mention specific numbers or percentages if visible and important
7. Avoid generic phrases like "this image shows" or "this is a chart"
8. if image relates to past attacks or events or any history, mention those details as well.

Format: Give a brief, meaningful narration insight into the image content, focusing on key elements and their relevance to the presentation.""",
                        },
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:image/png;base64,{base64_image}"
                            },
                        },
                    ],
                }
            ],
            max_tokens=300,
        )
        return response.choices[0].message.content
    except Exception as e:
        print(f"Error analyzing image: {e}")
        return ""


def analyze_table_content(table_data):
    """Analyze table content to extract key insights."""
    if not table_data:
        return ""

    try:
        # Convert table to text for analysis
        table_text = ""
        for row_idx, row in enumerate(table_data):
            if row_idx == 0:  # Header row
                table_text += "Headers: " + ", ".join(row) + ". "
            else:
                table_text += f"Row {row_idx}: " + ", ".join(row) + ". "

        # Use GPT to summarize table insights
        response = openai.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {
                    "role": "user",
                    "content": f"""Analyze this table data and provide key insights for presentation narration:

{table_text}

Instructions:
- Highlight the most important data points or trends
- Keep it concise (2-3 sentences max)
- Focus on what a presenter should emphasize
- Don't read every cell, just the key takeaways""",
                }
            ],
            max_tokens=200,
        )
        return response.choices[0].message.content
    except Exception as e:
        print(f"Error analyzing table: {e}")
        return ""


def generate_enhanced_script(
    slide_info, slide_index, previous_script="", total_slides=1
):
    """Generate enhanced narration script with better content analysis."""
    try:
        # Prepare content analysis
        content_analysis = {
            "title": slide_info.get("title", ""),
            "main_text": slide_info.get("text", "").strip(),
            "bullet_points": slide_info.get("bullet_points", []),
            "tables": slide_info.get("tables", []),
            "images": slide_info.get("images", []),
            "content_type": slide_info.get("content_type", "balanced"),
        }

        # Analyze images
        visual_insights = []
        for img_path in content_analysis["images"]:
            insight = analyze_image_enhanced(img_path)
            if insight:
                visual_insights.append(insight)

        # Analyze tables
        table_insights = []
        for table in content_analysis["tables"]:
            insight = analyze_table_content(table)
            if insight:
                table_insights.append(insight)

        # Format bullet points
        bullet_summary = ""
        if content_analysis["bullet_points"]:
            main_points = [
                bp["text"] for bp in content_analysis["bullet_points"][:5]
            ]  # Limit to 5
            bullet_summary = ". ".join(main_points)

        # Create context-aware prompt
        if slide_index == 0:
            prompt = f"""You are an expert presenter creating a narration script for Slide {slide_index + 1} of {total_slides}.

SLIDE CONTENT ANALYSIS:
- Title: "{content_analysis["title"]}"
- Content Type: {content_analysis["content_type"]}
- Main Text: "{content_analysis["main_text"]}"
- Key Points: {bullet_summary}
- Visual Elements: {len(content_analysis["images"])} images, {len(content_analysis["tables"])} tables

VISUAL INSIGHTS:
{chr(10).join(visual_insights)}

TABLE INSIGHTS:
{chr(10).join(table_insights)}

INSTRUCTIONS:
- This is the OPENING slide - greet briefly and introduce the topic
- Don't read the title word-for-word, present it naturally
- Don't read the dates in every slide
- Dont include script like text on this slide
- Don't need to mention our current slide titled...
- Incorporate key visual/table insights smoothly
- Match script length to content richness
- If minimal content, keep script short (1-2 sentences)
- If rich content, provide more detail (3-4 sentences max)
- Avoid repetitive words and filler phrases
- Be conversational and engaging

Generate a natural, flowing script:"""

        else:
            prompt = f"""You are an expert presenter creating a narration script for Slide {slide_index + 1} of {total_slides}.

PREVIOUS SCRIPT CONTEXT:
"{previous_script[-200:]}"

CURRENT SLIDE ANALYSIS:
- Title: "{content_analysis["title"]}"
- Content Type: {content_analysis["content_type"]}
- Main Text: "{content_analysis["main_text"]}"
- Key Points: {bullet_summary}
- Visual Elements: {len(content_analysis["images"])} images, {len(content_analysis["tables"])} tables

VISUAL INSIGHTS:
{chr(10).join(visual_insights)}

TABLE INSIGHTS:
{chr(10).join(table_insights)}

INSTRUCTIONS:
- Create smooth transition from previous slide
- Don't repeat greeting or previous content or previous dates
- Dont include script like text on this slide
- Don't need to mention our current slide titled...
- Focus on THIS slide's unique content
- Incorporate visual/data insights naturally
- Match script length to content richness:
  * Title-only slides: 1 sentence
  * Light content: 1-2 sentences  
  * Rich content: 2-4 sentences
  * Data-heavy: Focus on key insights, not all details
- Avoid repetitive words from previous scripts
- Be specific about data/visuals when relevant
- Keep it conversational and smooth

Generate a natural, flowing script:"""

        response = openai.chat.completions.create(
            model="gpt-4",
            messages=[{"role": "user", "content": prompt}],
            max_tokens=400,
            temperature=0.7,
        )

        script = response.choices[0].message.content.strip()

        # Post-process to remove repetitive elements
        script = clean_repetitive_content(script, previous_script)

        return script

    except Exception as e:
        print(f"Error generating enhanced script: {e}")
        # Fallback script
        fallback = f"Moving to slide {slide_index + 1}."
        if content_analysis["title"]:
            fallback += f" {content_analysis['title']}."
        return fallback


def clean_repetitive_content(current_script, previous_script):
    """Remove repetitive words and phrases between consecutive scripts."""
    if not previous_script:
        return current_script

    # Split into words
    current_words = current_script.lower().split()
    previous_words = previous_script.lower().split()

    # Find common phrases (3+ words)
    common_phrases = []
    for i in range(len(current_words) - 2):
        phrase = " ".join(current_words[i : i + 3])
        if phrase in previous_script.lower():
            common_phrases.append(phrase)

    # Remove obvious repetitive starters
    repetitive_starters = [
        "as we can see",
        "as you can see",
        "now let's look at",
        "let's move on to",
        "next we have",
        "moving forward",
        "continuing on",
    ]

    cleaned_script = current_script
    for starter in repetitive_starters:
        if cleaned_script.lower().startswith(starter):
            cleaned_script = cleaned_script[len(starter) :].strip()
            break

    return cleaned_script


def create_enhanced_slide_scripts(ppt_path):
    """Create enhanced narration scripts for all slides."""
    slide_data = extract_slide_data_enhanced(ppt_path)
    if not slide_data:
        print("No slide data extracted!")
        return {}

    slide_scripts = {}
    previous_script = ""
    total_slides = len(slide_data)

    for i, slide_info in enumerate(slide_data):
        slide_name = f"slide{i + 1}"
        print(f"Processing {slide_name} ({slide_info['content_type']})...")

        script = generate_enhanced_script(
            slide_info=slide_info,
            slide_index=i,
            previous_script=previous_script,
            total_slides=total_slides,
        )

        slide_scripts[slide_name] = script
        previous_script = script

        print(f"Generated script ({len(script.split())} words): {script[:100]}...")

    return slide_scripts


def save_slides_as_images_libreoffice(ppt_path, output_folder):
    """Use LibreOffice to convert PowerPoint to images."""
    try:
        # Ensure absolute paths
        abs_ppt_path = os.path.abspath(ppt_path)
        abs_output_folder = os.path.abspath(output_folder)

        # Command to convert PPT to PDF using LibreOffice
        cmd = [
            "soffice",
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            abs_output_folder,
            abs_ppt_path,
        ]

        # Execute the command
        subprocess.run(cmd, check=True)

        # Get the PDF file path
        pdf_filename = os.path.splitext(os.path.basename(abs_ppt_path))[0] + ".pdf"
        pdf_path = os.path.join(abs_output_folder, pdf_filename)

        # Now convert PDF to images using pdf2image
        from pdf2image import convert_from_path

        images = convert_from_path(pdf_path)

        # Save each page as an image
        for i, image in enumerate(images):
            image_path = os.path.join(abs_output_folder, f"slide{i + 1}.png")
            image.save(image_path, "PNG")
            print(f"Created image for slide {i + 1}")

        # Remove the temporary PDF
        os.remove(pdf_path)

        return True
    except Exception as e:
        print(f"Error converting slides with LibreOffice: {e}")
        return False


def generate_audio(slide_scripts, output_dir):
    """Generate audio from scripts using ElevenLabs."""
    try:
        client = ElevenLabs(api_key=ELEVENLABS_API_KEY)
        audio_mapping = {}

        for slide_name, script in slide_scripts.items():
            audio_path = os.path.join(output_dir, f"{slide_name}.mp3")
            print(f"Generating audio for {slide_name}...")

            with open(audio_path, "wb") as f:
                for chunk in client.text_to_speech.convert(
                    voice_id="VrHlAhN8yP4PtLtpFuWu",
                    output_format="mp3_44100_128",
                    text=script,
                    model_id="eleven_multilingual_v2",
                ):
                    f.write(chunk)

            audio_mapping[slide_name] = audio_path
            print(f"Audio saved to {audio_path}")

        return audio_mapping
    except Exception as e:
        print(f"Error generating audio: {e}")
        return {}


def create_video_web_optimized(slide_images_dir, audio_mapping, output_path):
    """Create a web and mobile optimized video with better error handling."""
    try:
        video_clips = []

        for slide_name, audio_path in audio_mapping.items():
            image_path = os.path.join(slide_images_dir, f"{slide_name}.png")

            if os.path.exists(image_path) and os.path.exists(audio_path):
                print(f"Adding {slide_name} to video...")
                try:
                    audio_clip = AudioFileClip(audio_path)
                    
                    # Create image clip with better error handling
                    image_clip = ImageClip(image_path).set_duration(audio_clip.duration)
                    
                    # Resize using a safer method
                    try:
                        image_clip = image_clip.resize(height=720)
                    except Exception as resize_error:
                        print(f"Resize failed for {slide_name}, using original size: {resize_error}")
                        # Continue without resizing
                    
                    video_clip = image_clip.set_audio(audio_clip)
                    video_clips.append(video_clip)
                    
                except Exception as clip_error:
                    print(f"Error processing {slide_name}: {clip_error}")
                    continue
            else:
                print(f"Missing image or audio for {slide_name}")
                if not os.path.exists(image_path):
                    print(f"Missing image: {image_path}")
                if not os.path.exists(audio_path):
                    print(f"Missing audio: {audio_path}")

        if not video_clips:
            print("No video clips created!")
            return False

        print("Concatenating video clips...")
        final_video = concatenate_videoclips(video_clips)

        print("Writing final video file...")
        # Ultra-compatible settings
        final_video.write_videofile(
            output_path,
            fps=30,  # Standard frame rate
            codec='libx264',
            bitrate='2000k',  # Good quality bitrate
            ffmpeg_params=[
                '-profile:v', 'main',      # More features than baseline
                '-level', '4.0',           # Modern standard
                '-pix_fmt', 'yuv420p',     # Most compatible pixel format
                '-movflags', '+faststart', # Fast web loading
                '-preset', 'slow',         # Better compression
                '-crf', '23',              # Good quality constant rate factor
                '-x264-params', 'keyint=48:min-keyint=48:scenecut=-1'  # Regular keyframes
            ],
            audio_codec='aac',
            audio_bitrate='192k',
            temp_audiofile='temp-audio.m4a',
            remove_temp=True,
            verbose=False,  # Reduce output noise
            logger=None     # Disable moviepy logger
        )
        
        # Clean up resources
        print("Cleaning up video resources...")
        final_video.close()
        for clip in video_clips:
            try:
                clip.close()
            except:
                pass
            
        print(f"✅ Web-optimized video created: {output_path}")
        return True
        
    except Exception as e:
        print(f"Error creating video: {e}")
        import traceback
        traceback.print_exc()
        return False


def main():
    """Main function to run the entire process with enhanced script generation."""
    # Clean up temp files from previous runs
    cleanup_temp_files()

    # Define input file
    ppt_file = "./PMU_Presentation.pptx"

    if not os.path.exists(ppt_file):
        print(f"PowerPoint file not found: {ppt_file}")
        return

    # Create enhanced slide scripts
    print("1. Generating enhanced slide scripts...")
    slide_scripts = create_enhanced_slide_scripts(ppt_file)

    if not slide_scripts:
        print("Failed to generate slide scripts!")
        return

    # Print generated scripts with analysis
    print("\n===== Generated Enhanced Scripts =====")
    for slide_name, script in slide_scripts.items():
        word_count = len(script.split())
        print(f"\n{slide_name} ({word_count} words):\n{script}")

    # Save slides as images using LibreOffice
    print("\n2. Saving slides as images...")
    save_result = save_slides_as_images_libreoffice(ppt_file, SLIDES_DIR)

    if not save_result:
        print("Failed to save slides as images. Trying fallback method...")
        # Fallback: Use python-pptx for basic slide extraction
        presentation = Presentation(ppt_file)
        for i, _ in enumerate(presentation.slides):
            # Create a blank image as placeholder
            img = Image.new("RGB", (1280, 720), "white")
            img.save(os.path.join(SLIDES_DIR, f"slide{i + 1}.png"))

    # Generate audio from scripts
    print("\n3. Generating audio...")
    audio_mapping = generate_audio(slide_scripts, TEMP_DIR)

    if not audio_mapping:
        print("Failed to generate audio!")
        return

    # Create final video with web optimization
    print("\n4. Creating web-optimized video...")
    video_created = create_video_web_optimized(SLIDES_DIR, audio_mapping, "final_presentation.mp4")

    if video_created:
        print("\n✨ Video creation completed successfully! 🎥")
        print("📱 Video should now work on:")
        print("  - iPhone/iPad Safari")
        print("  - Android phones")
        print("  - Windows Media Player")
        print("  - QuickTime")
        print("  - Standard video players")
        print("  - VLC (of course)")
        print("\nEnhanced features used:")
        print("- Smart content analysis (tables, images, charts)")
        print("- Context-aware script generation")
        print("- Automatic length adjustment based on content")
        print("- Repetition avoidance between slides")
        print("- Universal video compatibility")
    else:
        print("\n❌ Failed to create video.")

    # Clean up temp files
    cleanup_temp_files()


if __name__ == "__main__":
    main()