Imports System.IO
Imports CompuMaster.Excel.ExcelOps
Imports CompuMaster.Excel.ExcelOps.ExcelDataOperationsBase
Imports NUnit.Framework

Partial Public Class OpenXmlExcelOpsTest

    <Test>
    Public Sub ThreadedCommentsRoundTripPeopleRepliesResolvedStateAndMentions()
        Dim options As New ExcelDataOperationsOptions(ExcelDataOperationsOptions.WriteProtectionMode.ReadWrite)
        Dim anchor = New ExcelRange("Sheet1", "C4").AddressStart
        Dim other = New ExcelRange("Sheet1", "D4").AddressStart
        Dim author = Guid.NewGuid()
        Dim mention = Guid.NewGuid()
        Using book As New OpenXmlExcelDataOperations(DirectCast(Nothing, String), OpenMode.CreateFile, options), output As New MemoryStream()
            book.SetThreadedCommentPerson(New ExcelThreadedCommentPerson(author, "Reviewer"))
            book.SetThreadedCommentPerson(New ExcelThreadedCommentPerson(mention, "Owner", "owner@example.test", "PeoplePicker"))
            Dim anonymous = Guid.NewGuid()
            book.SetThreadedCommentPerson(New ExcelThreadedCommentPerson(anonymous, "Anonymous", providerId:=Nothing))
            Assert.That(book.GetThreadedCommentPeople().Single(Function(person) person.Id = anonymous).UserId, [Is].Null)
            book.SetCellNote(other, New ExcelCellNote("Unrelated note", "QA"))
            Dim root = book.AddCellThreadedComment(anchor, author, "Check @Owner", mentions:={New ExcelThreadedCommentMention(mention, 6, 6)})
            Dim reply = book.AddCellThreadedComment(anchor, mention, "Confirmed.", parentId:=root)
            book.SetCellThreadedCommentResolved(anchor, True)
            Assert.That(book.GetCellNote(anchor), [Is].Null)
            Assert.That(book.FindSpecialCells(New ExcelRange("Sheet1", "C4:D4"), ExcelSpecialCellKind.Notes).Single().AddressStart.Address, [Is].EqualTo("D4"))
            Assert.Throws(Of NotSupportedException)(Sub() book.SetCellNote(anchor, New ExcelCellNote("Overwrite", "QA")))
            Assert.Throws(Of ArgumentException)(Sub() book.AddCellThreadedComment(anchor, mention, "Wrong parent", parentId:=reply))

            book.SaveCopyTo(output, SaveOptionsForDisabledCalculationEngines.NoReset, recalculateWorkbook:=False)
            AssertWorkbookSchema(output)
            output.Position = 0
            Using reopened As New OpenXmlExcelDataOperations(output, options)
                Dim entries = reopened.GetCellThreadedComments(anchor)
                Assert.That(entries.Select(Function(entry) entry.Id), [Is].EqualTo({root, reply}))
                Assert.That(entries.Select(Function(entry) entry.Resolved), [Is].EqualTo({True, True}))
                Assert.That(entries(1).ParentId, [Is].EqualTo(root))
                Assert.That(entries(0).Mentions.Single().PersonId, [Is].EqualTo(mention))
                Assert.That(entries(0).Mentions.Single().StartIndex, [Is].EqualTo(6))
                Assert.That(entries(0).CreatedUtc.Value.Kind, [Is].EqualTo(DateTimeKind.Utc))
                Assert.That(reopened.GetThreadedCommentPeople().Single(Function(person) person.Id = author).UserId, [Is].EqualTo("Reviewer"))
                reopened.SetCellThreadedCommentResolved(anchor, False)
                Assert.That(reopened.GetCellThreadedComments(anchor).Any(Function(entry) entry.Resolved), [Is].False)
                Assert.That(reopened.RemoveCellThreadedComment(anchor), [Is].True)
                Assert.That(reopened.RemoveCellThreadedComment(anchor), [Is].False)
                Assert.That(reopened.GetCellThreadedComments(anchor), [Is].Empty)
                Assert.That(reopened.GetCellNote(other).Text, [Is].EqualTo("Unrelated note"))
                reopened.SetCellNote(anchor, New ExcelCellNote("Now a note", "QA"))
            End Using
        End Using
    End Sub

End Class
