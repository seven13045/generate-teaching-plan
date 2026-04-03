# YAML Template Reference

Complete YAML template specification for lesson plan generation.

## Required Structure

Every YAML file must contain the following complete structure. **Missing any field will cause conversion to fail.**

```yaml
# ==================== Basic Info ====================
lesson_number: "{N}"           # Lesson number: "1", "2"...
sequence_number: "{NN}"        # Two-digit: "01", "02"...
class_hours: "2"               # Fixed: "2"
location: "{Location}"         # e.g., "Training Room 302"
topic: "{Topic Name}"          # Lesson topic

# ==================== Teaching Objectives ====================
teaching_objectives:
  knowledge:                   # 3-6 items, start with "Understand/Comprehend/Master"
    - "Understand..."
    - "Comprehend..."
    - "Master..."
  ability:                     # 3-5 items, start with "Can be able to"
    - "Can be able to..."
    - "Can be able to..."
  literacy:                    # 3-4 items, start with "Cultivate/Through/Understand"
    - "Cultivate students..."
    - "Through...cultivate..."

# ==================== Key Points ====================
teaching_key_points:
  content:                     # 2 items, format: "Point: Description"
    - "{Point 1}: {Description}"
    - "{Point 2}: {Description}"
  solutions:                   # 2 items, teaching methods
    - "{Solution 1}"
    - "{Solution 2}"

# ==================== Difficulties ====================
teaching_difficulties:
  difficulty_1:
    description: "{Difficulty 1}"
    solution: "{Solution 1; multiple methods separated by semicolons}"
  difficulty_2:
    description: "{Difficulty 2}"
    solution: "{Solution 2; multiple methods separated by semicolons}"

# ==================== Teaching Process ====================
teaching_process:
  pre_class:
    name: "Pre-class Guidance"
    content: "{Preview content overview, separated by semicolons}"
    teacher_activities: "{Teacher pre-class activities}"
    student_activities: "{Student pre-class activities}"
    design_intent: "{Design intent}"

  in_class:
    session_1:
      name: "Course Introduction"
      duration: "10min"
      content: "{Introduction content}"
      teacher_activities: "{Teacher introduction activities}"
      student_activities: "{Student introduction activities}"
      design_intent: "{Design intent}"
    session_2:
      name: "Knowledge Explanation - {Sub-topic 1}"
      duration: "25min"
      content: "{Explanation points}"
      teacher_activities: "{Teacher explanation activities}"
      student_activities: "{Student learning activities}"
      design_intent: "{Design intent}"
    session_3:
      name: "Knowledge Explanation - {Sub-topic 2}"
      duration: "15min"
      content: "{Explanation points}"
      teacher_activities: "{Teacher explanation activities}"
      student_activities: "{Student learning activities}"
      design_intent: "{Design intent}"
    session_4:
      name: "Comprehensive Practice"
      duration: "30min"
      content: "{Practice content}"
      teacher_activities: "{Teacher guidance activities}"
      student_activities: "{Student practice tasks}"
      design_intent: "{Design intent}"
    session_5:
      name: "Class Summary"
      duration: "10min"
      content: "{Summary; next lesson preview}"
      teacher_activities: "{Teacher summary; assign homework}"
      student_activities: "{Student summary; record homework}"
      design_intent: "{Design intent}"

  post_class:
    name: "Post-class Extension"
    content: "{Post-class learning content}"
    teacher_activities: "{Teacher post-class activities}"
    student_activities: "{Student post-class activities}"
    design_intent: "{Design intent}"

# ==================== Reflection ====================
teaching_reflection:
  effectiveness: "{Analysis of goal achievement}"
  improvement: ""

# ==================== Optional Fields ====================
resources:
  - "PPT slides"
  - "{Resource 1}"
  - "{Resource 2}"
homework:
  - "{Task 1}"
  - "{Task 2}"
preview:
  - "Preview {next lesson topic}"
```

## Field Guidelines

### Teaching Objectives
- **knowledge**: Start with "Understand", "Comprehend", or "Master"
- **ability**: Start with "Can be able to"
- **literacy**: Start with "Cultivate", "Through", or "Understand"

### Teaching Process
- All 5 in-class sessions must be present
- Duration should sum to approximately 90 minutes (for 2-hour class)
- Use semicolons to separate multiple items in content fields

### Preview Field
- Must reference the next lesson's topic
- Last lesson can use "Review all course content"

## Common Mistakes

1. Missing required fields
2. Incorrect field names (case-sensitive)
3. Forgetting to connect preview to next lesson
4. Duration not summing correctly
