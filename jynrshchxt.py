import os
import time
import requests
from typing import Dict, List, Any
from langgraph.graph import StateGraph

# Ollama 配置
OLLAMA_API_BASE = "http://localhost:11434/api"
DEFAULT_MODEL = "llama3"

# 禁用 LangSmith 追踪（除非您有有效API密钥）
os.environ["LANGCHAIN_TRACING_V2"] = "false"
# 如需启用，请替换为您的实际API密钥
# os.environ["LANGCHAIN_API_KEY"] = "your_actual_api_key_here"
# os.environ["LANGCHAIN_PROJECT"] = "课程创建-LangGraph"

# 课程结构定义
course_structure = {
    "课程名称": "Python数据分析与可视化",
    "章节": [
        {
            "章节名称": "Python数据分析基础",
            "简介": "介绍Python在数据分析中的基本应用。",
            "学习目标": ["理解数据分析的基本概念", "掌握Python数据处理基础语法"]
        },
        {
            "章节名称": "数据可视化入门",
            "简介": "学习常用数据可视化方法与工具。",
            "学习目标": ["了解数据可视化的意义", "掌握常见可视化库的使用"]
        }
    ]
}

# 提示词模板
prompt_templates = {
    "概念理解": """
    你是一位教育专家，正在为《{course_name}》课程的《{chapter_name}》章节创建概念理解学习材料。

    章节介绍: {chapter_intro}
    学习目标: {chapter_goals}

    请创建一份全面的概念理解材料，包含核心概念定义、背景知识、相关概念联系等。
    输出格式使用 Markdown，确保标题层级正确，内容应该全部使用中文。
    """,
    "实践应用": """
    你是一位教育专家，正在为《{course_name}》课程的《{chapter_name}》章节创建实践应用案例。

    章节介绍: {chapter_intro}
    学习目标: {chapter_goals}

    请设计一个实际应用案例，展示如何使用Python解决相关问题。
    输出格式使用 Markdown，包含案例背景、实现步骤和代码示例。
    """,
    "知识评估": """
    你是一位教育专家，正在为《{course_name}》课程的《{chapter_name}》章节创建知识评估内容。

    章节介绍: {chapter_intro}
    学习目标: {chapter_goals}

    请创建5-10道测试题，包含选择题、判断题和简答题。
    输出格式使用 Markdown，确保题目类型多样，难度适中。
    """
}


# Ollama API 调用函数
def generate_with_ollama(prompt, model=DEFAULT_MODEL, temperature=0.7, max_tokens=2000):
    """使用 Ollama API 生成内容"""
    try:
        response = requests.post(
            f"{OLLAMA_API_BASE}/generate",
            json={
                "model": model,
                "prompt": prompt,
                "temperature": temperature,
                "stream": False
            },
            timeout=60
        )

        if response.status_code == 200:
            result = response.json()
            return result.get("response", "")
        else:
            print(f"Ollama API 返回错误状态码: {response.status_code}")
            return f"API调用失败，状态码: {response.status_code}"
    except Exception as e:
        print(f"调用 Ollama API 出错: {e}")
        return f"内容生成失败，请检查 Ollama 服务。错误: {e}"


# 1. 章节生成节点
def chapter_generator(state: Dict[str, Any]) -> Dict[str, Any]:
    """生成课程章节"""
    # 确保返回的字典包含所有需要的键
    return {
        **state,  # 保留现有状态
        "章节列表": course_structure["章节"],
        "课程名称": course_structure["课程名称"]
    }


# 2. 学习对象生成节点
def learning_object_generator(state: Dict[str, Any]) -> Dict[str, Any]:
    """为每个章节生成学习对象"""
    if "章节列表" not in state:
        raise ValueError("状态中缺少'章节列表'键")

    chapters = state["章节列表"]
    learning_objects = []

    for chapter in chapters:
        chapter_name = chapter["章节名称"]

        # 创建基础学习对象
        chapter_objects = {
            "章节名称": chapter_name,
            "学习对象": [
                {"类型": "概念理解", "内容": ""},
                {"类型": "实践应用", "内容": ""},
                {"类型": "知识评估", "内容": ""}
            ]
        }

        learning_objects.append(chapter_objects)

    return {
        **state,
        "章节学习对象": learning_objects
    }


# 3. 内容增强节点
def content_enhancer(state: Dict[str, Any]) -> Dict[str, Any]:
    """使用 Ollama 生成详细内容"""
    print("开始内容增强...")

    try:
        # 检查必要状态是否存在
        required_keys = ["章节列表", "章节学习对象", "课程名称"]
        for key in required_keys:
            if key not in state:
                raise ValueError(f"状态中缺少'{key}'键")

        chapter_list = state["章节列表"]
        learning_objects_list = state["章节学习对象"]
        course_name = state["课程名称"]

        # 创建映射以便后续查找
        learning_objects_map = {}
        for lo in learning_objects_list:
            chapter_name = lo.get("章节名称", "")
            if chapter_name:
                learning_objects_map[chapter_name] = lo.get("学习对象", [])

        # 存储增强后的章节内容
        enhanced_chapters = []

        # 处理每个章节
        for chapter in chapter_list:
            try:
                # 提取章节信息
                chapter_name = chapter["章节名称"]
                chapter_intro = chapter.get("简介", "无介绍")
                chapter_goals = chapter.get("学习目标", [])

                if isinstance(chapter_goals, list):
                    chapter_goals_str = "\n".join([f"- {goal}" for goal in chapter_goals])
                else:
                    chapter_goals_str = str(chapter_goals)

                # 创建增强章节对象
                enhanced_chapter = {
                    "章节名称": chapter_name,
                    "章节介绍": chapter_intro,
                    "学习目标": chapter_goals_str,
                    "学习对象": []
                }

                # 获取该章节的学习对象
                chapter_objects = learning_objects_map.get(chapter_name, [])

                # 为每个学习对象生成内容
                for obj in chapter_objects:
                    obj_type = obj["类型"]

                    # 创建提示词
                    prompt = prompt_templates.get(obj_type, "").format(
                        course_name=course_name,
                        chapter_name=chapter_name,
                        chapter_intro=chapter_intro,
                        chapter_goals=chapter_goals_str
                    )

                    # 使用 Ollama 生成内容
                    print(f"正在为章节 '{chapter_name}' 生成 {obj_type} 内容...")
                    enhanced_content = generate_with_ollama(prompt)

                    # 添加到章节对象
                    enhanced_chapter["学习对象"].append({
                        "类型": obj_type,
                        "内容": enhanced_content
                    })

                # 添加到增强章节列表
                enhanced_chapters.append(enhanced_chapter)
                print(f"章节 '{chapter_name}' 内容增强完成")

            except Exception as e:
                print(f"处理章节 '{chapter_name}' 时发生错误: {e}")

        # 更新状态
        return {
            **state,
            "章节增强内容": enhanced_chapters
        }

    except Exception as e:
        print(f"内容增强过程中发生错误: {e}")
        return state


# 4. Markdown 写入节点
def markdown_writer(state: Dict[str, Any]) -> Dict[str, Any]:
    """保存章节与学习对象到本地 Markdown 文件"""
    try:
        if "章节增强内容" not in state:
            raise ValueError("状态中缺少'章节增强内容'键")

        course_name = state.get("课程名称", "未命名课程")
        enhanced_chapters = state["章节增强内容"]

        # 创建输出目录
        output_dir = f"course_output_{int(time.time())}"
        os.makedirs(output_dir, exist_ok=True)

        # 创建索引文件
        index_path = os.path.join(output_dir, "课程索引.md")
        with open(index_path, "w", encoding="utf-8") as f:
            f.write(f"# {course_name}\n\n")
            f.write("## 课程章节\n\n")

            for chapter in enhanced_chapters:
                chapter_name = chapter["章节名称"]
                chapter_intro = chapter["章节介绍"]
                chapter_goals = chapter["学习目标"]

                # 写入章节信息
                f.write(f"### {chapter_name}\n\n")
                f.write(f"{chapter_intro}\n\n")
                f.write("**学习目标**:\n")
                f.write(f"{chapter_goals}\n")

                # 创建章节目录
                chapter_dir = os.path.join(output_dir, chapter_name.replace("/", "_"))
                os.makedirs(chapter_dir, exist_ok=True)

                # 添加学习对象链接
                f.write("\n**学习内容**:\n")

                # 写入每个学习对象
                for obj in chapter["学习对象"]:
                    obj_type = obj["类型"]
                    obj_content = obj["content"] if "content" in obj else obj["内容"]

                    # 写入文件链接
                    obj_filename = f"{obj_type}.md"
                    obj_path = os.path.join(chapter_dir, obj_filename)
                    f.write(f"- [{obj_type}](./{chapter_name.replace('/', '_')}/{obj_filename})\n")

                    # 创建学习对象文件
                    with open(obj_path, "w", encoding="utf-8") as obj_file:
                        obj_file.write(f"# {chapter_name} - {obj_type}\n\n")
                        obj_file.write(obj_content)

                f.write("\n")

        print(f"课程内容已成功生成到目录: {output_dir}")
        return state

    except Exception as e:
        print(f"写入Markdown文件时发生错误: {e}")
        return state


# 创建工作流图
def create_workflow():
    builder = StateGraph(Dict[str, Any])

    # 添加节点
    builder.add_node("章节生成", chapter_generator)
    builder.add_node("学习对象生成", learning_object_generator)
    builder.add_node("内容增强", content_enhancer)
    builder.add_node("Markdown写入", markdown_writer)

    # 设置起点
    builder.set_entry_point("章节生成")

    # 添加边（连接节点）
    builder.add_edge("章节生成", "学习对象生成")
    builder.add_edge("学习对象生成", "内容增强")
    builder.add_edge("内容增强", "Markdown写入")

    # 编译图
    return builder.compile()


# 执行工作流
if __name__ == "__main__":
    # 初始状态为空
    state = {}

    # 创建工作流
    workflow = create_workflow()

    print("开始执行课程生成流程...")
    print("确保Ollama服务正在运行 (http://localhost:11434)")

    try:
        # 执行工作流
        result = workflow.invoke(state)
        print("课程生成流程执行完成!")
    except Exception as e:
        print(f"工作流执行失败: {e}")
