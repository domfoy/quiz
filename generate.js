import _ from "lodash";
import fs from "fs";
import path from "path";
import PptxGenJS from "pptxgenjs";
import yaml from "js-yaml";

const ROOT = process.cwd();
const DATA_FILE = path.join(ROOT, "data/questions.yaml");
const OUTPUT_DIR = path.join(ROOT, "output");

const CHOICE_ITEM_INDEX = [
  'A',
  'B',
  'C',
  'D'
];

function generateAnswerSheet(questions, filename) {
  const totalPoints = _.sumBy(questions, 'points');
  const firstContent = [
    `Total points: ${totalPoints}`,
  ].join("\n");
  const questionsContent = questions.map(q => {
    const lines = [];

    lines.push(`## Question ${q.id} — ${q.points} pts`);
    lines.push("");
    lines.push(q.question);
    lines.push("---");
    lines.push(q.answer);
    lines.push("");
    lines.push(`Sources: ${q.sources.map(source => `<${source}>`).join(', ')}`);

    return lines.join("\n");
  }).join("\n---\n");
  const content = [
    firstContent,
    questionsContent
  ].join("\n");

  fs.writeFileSync(
    filename,
    content,
    "utf-8"
  );
}

function createDeck(questions, includeAnswers, filename) {
  const ppt = new PptxGenJS();

  ppt.defineSlideMaster({
    title: "MASTER",
    background: { color: "FFFFFF" },
    margin: [10, 20, 10, 20]
  });

  for (const q of questions) {
    const id = q.id;
    const points = q.points;
    const question = q.question;
    const choice = q.choice.length > 0;
    const answer = q.answer;
    const slide = ppt.addSlide({masterName: "MASTER"});

    slide.addText(
      `Question ${id} : ${points} ${points > 1 ? 'pts' : 'pt'}`,
      {
        align: "center",
        fontFace: "Lobster",
        fontSize: 30,
        // line:{ width:'2', color:'FF0000' },
        h: "10%",
        w: "100%"
      }
    );

    slide.addText(
      includeAnswers ? question.replace(/\s*\n\s*/g, ' ') : question,
      {
        align: "center",
        bold: true,
        color: "595959",
        fontSize: includeAnswers
          ? 18
          : choice
            ? 24
            : 36,
        h: includeAnswers
          ? "20%"
          : choice
            ? "30%"
            : "90%",
        // line:{ width:'2', color:'00FF00' },
        w: "100%",
        y: "10%"
      }
    );

    if (!includeAnswers && choice) {
      const choiceDisplay = _(q.sortedChoice)
        .map((item, index) => `${CHOICE_ITEM_INDEX[index]}. ${item}`)
        .value()
        .join('\n');

      slide.addText(
        choiceDisplay,
        {
          align: "center",
          bold: true,
          color: "595959",
          fontSize: 18,
          h: "30%",
          // line:{ width:'2', color:'0000FF' },
          w: "100%",
          y: "40%"
        }
      );
    }

    if (includeAnswers) {
      slide.addText(
        answer,
        {
          align: "center",
          bold: true,
          color: "000000",
          fontSize: 36,
          h: "60%",
          // line:{ width:'2', color:'FF0000' },
          y: "30%",
          w: "100%",
        }
      );

      slide.addText(
        q.sources.map((source, index) => ({
          text: source,
          options: {
            breakLine: index < q.sources.length - 1,
            hyperlink: { url: source }
          }
        })),
        {
          align: "center",
          fontSize: 8,
          h: "10%",
          w: "100%",
          y: "90%"
        }
      );
    }
  }

  return ppt.writeFile({fileName: path.join(OUTPUT_DIR, filename)});
}

function buildQuestion(rawQuestion) {
  if (_.isEmpty(rawQuestion.sources)) {
    throw new Error(`Question ${rawQuestion.id} has no source`);
  }

  const question = _.trim(rawQuestion.question?.main
      ?? rawQuestion.question);
    let answer = _.isArray(rawQuestion.answer)
      ? _.map(rawQuestion.answer, item => _.trim(item)).join(', ')
      : _.trim(rawQuestion.answer);
    const choice = _.map(rawQuestion.question?.choice, choiceItem => _.trim(choiceItem));
    const sortedChoice = _.sortBy(choice);
    const answerChoiceIndex = _.findIndex(
      sortedChoice,
      value => value === answer
    );
    const choicePrefix = sortedChoice.length
      ? CHOICE_ITEM_INDEX[answerChoiceIndex]
      : '';
    answer = choicePrefix
      ? `${choicePrefix}. ${answer}`
      : answer;

  return {
    answer,
    choice,
    id: rawQuestion.id,
    points: rawQuestion.points,
    question,
    raw: rawQuestion,
    sortedChoice,
    sources: rawQuestion.sources,
  };
}

function prepare() {
  fs.mkdirSync(OUTPUT_DIR, { recursive: true });
  const raw = fs.readFileSync(DATA_FILE, "utf8");

  return yaml.load(raw);
}

async function main() {
  const rawQuestions = prepare();
  const questions = _.map(
    rawQuestions,
    question => buildQuestion(question)
  );

  await createDeck(questions, false, "questions.pptx");
  await createDeck(questions, true, "answers.pptx");

  generateAnswerSheet(questions, path.join(OUTPUT_DIR, "answers.md"));
  console.log("Generation complete.");
}

main();
